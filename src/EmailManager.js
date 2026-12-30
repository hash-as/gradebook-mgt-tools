/**
 * Email Progress Summary Manager
 *
 * Features:
 * - Multi-column (or 2-column) summary table grouped by configurable header separator
 * - Preferred name extraction from `(...)` or `/` (pronoun-safe) + RFC 5322 To display name
 * - Optional direct "Open Your Course Workbook" button from each student's Workbook ID column
 * - Interactive in-Sheets HTML Email Preview modal (browse students before sending)
 * - Random-student Test Preview email
 * - Send via Gmail (keeps Sent copy) OR Save as Gmail Drafts, with live progress & Date Sent log
 */

function getSavedEmailSettings() {
  const props = PropertiesService.getDocumentProperties();
  const data = props.getProperty('emailProgressSettings');
  const saved = data ? JSON.parse(data) : {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  saved.sheets = ss.getSheets().map(s => s.getName());
  saved.activeSheet = ss.getActiveSheet().getName();
  saved.userEmail = getCurrentUserEmail_();
  saved.remainingQuota = getRemainingEmailQuota_();

  return saved;
}

function saveEmailSettings(settings) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('emailProgressSettings', JSON.stringify(settings));
}

/**
 * Reads the configured header row from the selected sheet and returns all non-empty
 * columns so the sidebar can render interactive checkboxes and column dropdowns.
 */
function getEmailSheetColumns(options) {
  return getSheetHeaders(options);
}

/**
 * Scans eligible student rows and returns recipient preview details + quota.
 */
function previewProgressEmails(options) {
  const scan = scanEmailRecipients_(options);
  return {
    total: scan.recipients.length,
    skippedSent: scan.skippedSent,
    skippedDrafts: scan.skippedDrafts,
    skippedInvalid: scan.skippedInvalid,
    remainingQuota: getRemainingEmailQuota_(),
    tableSummary: {
      columns: [scan.structure.itemHeaderLabel, ...scan.structure.valueColumns],
      itemCount: scan.structure.items.length,
      items: scan.structure.items.map(it => it.name),
    },
    recipients: scan.recipients.map(r => ({
      row: r.row,
      rawName: r.rawName,
      name: r.name,
      firstName: r.firstName,
      preferredUsed: r.preferredUsed,
      toHeader: formatRecipientAddress_(r.name, r.email),
      workbookUrl: r.workbookUrl || '',
      email: r.email,
    })),
  };
}

/**
 * Opens an interactive HTML Email Preview modal right inside Google Sheets so the
 * instructor can flip through rendered student emails before sending or drafting.
 */
function showEmailPreviewModal(options) {
  // Include all valid students in range so preview works even if Date Sent is populated
  const scan = scanEmailRecipients_(Object.assign({}, options, { skipAlreadySent: false }));
  if (scan.recipients.length === 0) {
    throw new Error('No students with valid email addresses found in the selected row range.');
  }

  const maxPreview = 40;
  const previews = scan.recipients.slice(0, maxPreview).map(student => {
    const rows = buildStudentTableRows_(student.rowValues, scan.structure, Boolean(options.skipBlankItems));
    const toHeader = formatRecipientAddress_(student.name, student.email);
    const rendered = buildEmailPayloads_(student, rows, scan.structure, options, {
      isTest: false,
      toHeader: toHeader,
    });
    return {
      row: student.row,
      toHeader: toHeader,
      subject: rendered.subject,
      htmlBody: rendered.htmlBody,
    };
  });

  const template = HtmlService.createTemplateFromFile('EmailPreviewModal');
  // Escape closing script tags safely before embedding JSON into template
  template.previewsJson = JSON.stringify(previews).replace(/<\//g, '<\\/');
  const modalOptions = Object.assign({}, options, {
    testEmail: String(options.testEmail || getCurrentUserEmail_() || '').trim(),
  });
  template.emailOptionsJson = JSON.stringify(modalOptions).replace(/<\//g, '<\\/');
  template.testEmail = modalOptions.testEmail;
  template.totalCount = scan.recipients.length;
  template.deliveryMode = options.saveAsDraft ? 'Gmail Draft' : 'Send via Gmail';

  const output = template.evaluate().setWidth(700).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(output, 'Email Preview');

  return { previewed: previews.length, total: scan.recipients.length };
}

/**
 * Returns the current remaining Gmail daily quota for refreshing the sidebar badge.
 */
function getEmailQuota() {
  return { remainingQuota: getRemainingEmailQuota_() };
}

/**
 * Sends a preview copy of a student's formatted email to the test recipient.
 * If `options.targetRow` is specified, sends that exact student's email; otherwise
 * picks a random eligible student. Does NOT modify Date Sent.
 */
function sendTestProgressEmail(options) {
  const testEmail = String(options.testEmail || getCurrentUserEmail_() || '').trim();
  if (!isValidEmail_(testEmail)) {
    throw new Error('Please enter a valid test recipient email address.');
  }

  const scan = scanEmailRecipients_(Object.assign({}, options, { skipAlreadySent: false }));
  if (scan.recipients.length === 0) {
    throw new Error('No students with valid email addresses found in the selected row range.');
  }

  const targetRow = options.targetRow ? parseInt(options.targetRow, 10) : 0;
  let sample;
  let isRandom = true;

  if (targetRow > 0) {
    sample = scan.recipients.find(r => r.row === targetRow);
    if (!sample) {
      throw new Error(`Could not find eligible student at Row ${targetRow}.`);
    }
    isRandom = false;
  } else {
    const randomIndex = Math.floor(Math.random() * scan.recipients.length);
    sample = scan.recipients[randomIndex];
  }

  const rows = buildStudentTableRows_(sample.rowValues, scan.structure, Boolean(options.skipBlankItems));
  const toHeader = formatRecipientAddress_(sample.name, sample.email);
  const rendered = buildEmailPayloads_(sample, rows, scan.structure, options, {
    isTest: true,
    isRandomSample: isRandom,
    originalEmail: sample.email,
    toHeader: toHeader,
  });

  const mailOptions = { htmlBody: rendered.htmlBody };
  if (options.senderName && options.senderName.trim()) {
    mailOptions.name = options.senderName.trim();
  }
  if (options.replyTo && options.replyTo.trim()) {
    mailOptions.replyTo = options.replyTo.trim();
  }

  GmailApp.sendEmail(testEmail, rendered.subject, rendered.textBody, mailOptions);

  return {
    testEmail: testEmail,
    studentName: sample.name,
    studentFirstName: sample.firstName,
    studentRawName: sample.rawName,
    studentEmail: sample.email,
    studentToHeader: toHeader,
    studentRow: sample.row,
    isRandomSample: isRandom,
    itemCount: rows.length,
    remainingQuota: getRemainingEmailQuota_(),
  };
}

/**
 * Sends (or saves as a Gmail Draft) a single student's progress summary email
 * and logs the timestamp to Date Sent column if configured.
 */
function sendSingleProgressEmail(options) {
  const rowNum = parseInt(options.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(options.sheetName) || ss.getActiveSheet();
  if (!sheet) return { success: 0, errors: [`Sheet "${options.sheetName}" not found.`] };

  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const rowValues = sheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];

  const nameColIdx = letterToColumn(options.nameCol);
  const emailColIdx = letterToColumn(options.emailCol);
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const workbookColIdx = options.workbookCol ? letterToColumn(options.workbookCol) : 0;

  const rawName = nameColIdx ? String(rowValues[nameColIdx - 1] || '').trim() : '';
  const email = emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim() : '';
  const usePreferred = options.usePreferredName !== false;
  const parsedName = parseStudentName_(rawName, usePreferred);

  if (!isValidEmail_(email)) {
    return { success: 0, errors: [`Row ${rowNum}: Missing or invalid email ("${email}").`] };
  }

  if (options.skipAlreadySent && dateColIdx) {
    const existingDate = String(rowValues[dateColIdx - 1] || '').trim();
    if (existingDate) {
      return { success: 0, skipped: 1, errors: [] };
    }
  }

  try {
    const structure = parseEmailTableStructure_(
      headers,
      options.selectedCols,
      options.separator,
      options.itemHeaderLabel,
      options.defaultValueHeader
    );

    if (structure.items.length === 0) {
      return { success: 0, errors: [`Row ${rowNum}: No table columns selected.`] };
    }

    const wbId = workbookColIdx ? readSingleCellId_(sheet, rowNum, workbookColIdx, rowValues[workbookColIdx - 1]) : '';
    const workbookUrl = wbId ? `https://docs.google.com/spreadsheets/d/${wbId}/edit` : '';

    const student = {
      row: rowNum,
      rawName: parsedName.raw,
      name: parsedName.displayName,
      firstName: parsedName.firstName,
      preferredUsed: parsedName.preferredUsed,
      email: email,
      workbookUrl: workbookUrl,
      rowValues: rowValues,
    };
    const rows = buildStudentTableRows_(rowValues, structure, Boolean(options.skipBlankItems));

    if (rows.length === 0) {
      return { success: 0, errors: [`Row ${rowNum} (${student.name}): Skipped — all selected items are blank.`] };
    }

    const recipientTo = formatRecipientAddress_(student.name, email);
    const rendered = buildEmailPayloads_(student, rows, structure, options, {
      isTest: false,
      toHeader: recipientTo,
    });
    const mailOptions = { htmlBody: rendered.htmlBody };
    if (options.senderName && options.senderName.trim()) {
      mailOptions.name = options.senderName.trim();
    }
    if (options.replyTo && options.replyTo.trim()) {
      mailOptions.replyTo = options.replyTo.trim();
    }
    if (options.cc && options.cc.trim()) {
      mailOptions.cc = options.cc.trim();
    }

    if (options.saveAsDraft) {
      GmailApp.createDraft(recipientTo, rendered.subject, rendered.textBody, mailOptions);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(`Draft: ${formatTimestamp_()}`);
      }
    } else {
      GmailApp.sendEmail(recipientTo, rendered.subject, rendered.textBody, mailOptions);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
      }
    }

    return { success: 1, draft: Boolean(options.saveAsDraft), errors: [] };
  } catch (e) {
    return { success: 0, errors: [`Row ${rowNum} (${parsedName.displayName || email}): ${e.message}`] };
  }
}

/* ==================== INTERNAL HELPERS ==================== */

function scanEmailRecipients_(options) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(options.sheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Sheet "${options.sheetName}" not found.`);

  if (!options.emailCol) throw new Error('Email column is required.');
  if (!options.selectedCols || options.selectedCols.length === 0) {
    throw new Error('Select at least one column to include in the summary table.');
  }

  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const startRow = Math.max(headerRow + 1, parseInt(options.startRow, 10) || headerRow + 1);
  const endRow = options.endRow ? Math.min(lastRow, parseInt(options.endRow, 10)) : lastRow;

  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const structure = parseEmailTableStructure_(
    headers,
    options.selectedCols,
    options.separator,
    options.itemHeaderLabel,
    options.defaultValueHeader
  );

  if (structure.items.length === 0) {
    throw new Error('None of the selected columns matched a valid header.');
  }

  if (startRow > endRow || endRow < 1) {
    return { structure: structure, recipients: [], skippedSent: 0, skippedDrafts: 0, skippedInvalid: 0 };
  }

  const nameColIdx = options.nameCol ? letterToColumn(options.nameCol) : 0;
  const emailColIdx = letterToColumn(options.emailCol);
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const workbookColIdx = options.workbookCol ? letterToColumn(options.workbookCol) : 0;

  const numRows = endRow - startRow + 1;
  const data = sheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const workbookIds = workbookColIdx ? readColumnIds_(sheet, startRow, numRows, workbookColIdx, data) : [];

  const recipients = [];
  let skippedSent = 0;
  let skippedDrafts = 0;
  let skippedInvalid = 0;
  const usePreferred = options.usePreferredName !== false;

  for (let i = 0; i < data.length; i++) {
    const rowNum = startRow + i;
    const rowValues = data[i];
    const rawName = nameColIdx ? String(rowValues[nameColIdx - 1] || '').trim() : '';
    const email = String(rowValues[emailColIdx - 1] || '').trim();
    const dateSent = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

    if (!rawName && !email) continue;

    if (!isValidEmail_(email)) {
      skippedInvalid++;
      continue;
    }

    if (options.skipAlreadySent && dateSent) {
      if (/^draft:/i.test(dateSent)) skippedDrafts++;
      else skippedSent++;
      continue;
    }

    const parsedName = parseStudentName_(rawName, usePreferred);
    const wbId = workbookColIdx ? workbookIds[i] : '';
    const workbookUrl = wbId ? `https://docs.google.com/spreadsheets/d/${wbId}/edit` : '';

    recipients.push({
      row: rowNum,
      rawName: parsedName.raw,
      name: parsedName.displayName,
      firstName: parsedName.firstName,
      preferredUsed: parsedName.preferredUsed,
      email: email,
      workbookUrl: workbookUrl,
      rowValues: rowValues,
    });
  }

  return {
    structure: structure,
    recipients: recipients,
    skippedSent: skippedSent,
    skippedDrafts: skippedDrafts,
    skippedInvalid: skippedInvalid,
  };
}

function parseEmailTableStructure_(headers, selectedCols, separator, itemHeaderLabel, defaultValueHeader) {
  const sep = separator !== undefined && separator !== null ? String(separator) : ' - ';
  const itemLabel = String(itemHeaderLabel || 'Item').trim() || 'Item';
  const fallbackValHeader = String(defaultValueHeader || '% Complete').trim() || 'Status';

  const valueColumns = [];
  const itemOrder = [];
  const itemByName = {};

  (selectedCols || []).forEach(colLetter => {
    const colIdx = letterToColumn(colLetter);
    if (!colIdx || colIdx > headers.length) return;

    const rawHeader = String(headers[colIdx - 1] || '').trim();
    if (!rawHeader) return;

    let itemName = rawHeader;
    let metricName = fallbackValHeader;

    if (sep.length > 0) {
      const sepPos = rawHeader.lastIndexOf(sep);
      if (sepPos > 0 && sepPos < rawHeader.length - sep.length) {
        const left = rawHeader.slice(0, sepPos).trim();
        const right = rawHeader.slice(sepPos + sep.length).trim();
        if (left && right) {
          itemName = left;
          metricName = right;
        }
      }
    }

    if (!valueColumns.includes(metricName)) {
      valueColumns.push(metricName);
    }

    if (!itemByName[itemName]) {
      itemByName[itemName] = { name: itemName, colMap: {} };
      itemOrder.push(itemByName[itemName]);
    }
    itemByName[itemName].colMap[metricName] = colIdx - 1;
  });

  return {
    itemHeaderLabel: itemLabel,
    valueColumns: valueColumns,
    items: itemOrder,
  };
}

function buildStudentTableRows_(rowValues, structure, skipBlankItems) {
  const rows = [];
  structure.items.forEach(item => {
    const cells = structure.valueColumns.map(colName => {
      const idx = item.colMap[colName];
      if (idx === undefined) return '';
      return String(rowValues[idx] || '').trim();
    });

    const hasAnyValue = cells.some(v => v !== '');
    if (skipBlankItems && !hasAnyValue) return;

    rows.push({
      item: item.name,
      values: cells,
    });
  });
  return rows;
}

function buildEmailPayloads_(student, rows, structure, options, meta) {
  const rawSubject = String(options.subject || 'Course Progress Summary').trim();
  const baseSubject = applyEmailPlaceholders_(rawSubject, student);
  const subject = meta.isTest ? `[TEST - ${student.name}] ${baseSubject}` : baseSubject;

  const introRaw = String(
    options.introText ||
      'Hi <FirstName>,\n\nHere is a summary of what I currently have recorded for your work in the course. Please review the table below and reach out if anything looks unexpected or if you have questions.'
  ).trim();
  const closingRaw = String(options.closingText || 'Best regards,').trim();

  const introText = applyEmailPlaceholders_(introRaw, student);
  const closingText = applyEmailPlaceholders_(closingRaw, student);
  const toHeader = meta.toHeader || formatRecipientAddress_(student.name, student.email);

  const enableStatusBadges = options.enableStatusBadges !== false;

  const htmlBody = renderProgressEmailHtml_({
    subject: baseSubject,
    introText: introText,
    closingText: closingText,
    structure: structure,
    rows: rows,
    isTest: meta.isTest,
    isRandomSample: meta.isRandomSample !== false,
    toHeader: toHeader,
    enableStatusBadges: enableStatusBadges,
    student: student,
  });

  const textBody = renderProgressEmailText_({
    introText: introText,
    closingText: closingText,
    structure: structure,
    rows: rows,
    isTest: meta.isTest,
    toHeader: toHeader,
    student: student,
  });

  return { subject: subject, htmlBody: htmlBody, textBody: textBody };
}

function renderProgressEmailHtml_({
  subject,
  introText,
  closingText,
  structure,
  rows,
  isTest,
  isRandomSample,
  toHeader,
  enableStatusBadges,
  student,
}) {
  const sampleOrigin = isRandomSample === false ? `Row ${student.row}` : `randomly from Row ${student.row}`;
  const testBanner = isTest
    ? `<div style="background:#fef7e0;border:1px solid #fbbc04;border-radius:6px;padding:10px 14px;margin-bottom:16px;font-size:12.5px;color:#5f4b00;">
         <strong>Test Preview</strong> — Sampled ${sampleOrigin}.<br>
         <strong>To header on real send:</strong> <code>${escapeHtml_(toHeader)}</code><br>
         No email was sent to the student and no Date Sent was recorded.
       </div>`
    : '';

  const introHtml = textToParagraphsHtml_(introText);
  const closingHtml = textToParagraphsHtml_(closingText);

  // Detect compact value columns (e.g. "% Complete", "Status") so they stay crisp & single-line
  const compactColFlags = structure.valueColumns.map((colName, cIdx) => {
    if (colName.length > 20) return false;
    return rows.every(r => {
      const v = r.values[cIdx] || '';
      return !v.includes('\n') && v.length <= 18;
    });
  });

  const headersHtml = [structure.itemHeaderLabel, ...structure.valueColumns]
    .map(
      (h, idx) =>
        `<th style="text-align:left;padding:10px 12px;background:#1f3a5f;color:#ffffff;font-size:13px;font-weight:600;border:1px solid #1f3a5f;${
          idx === 0 || compactColFlags[idx - 1] ? 'white-space:nowrap;' : ''
        }">${escapeHtml_(h)}</th>`
    )
    .join('');

  const bodyRowsHtml =
    rows.length > 0
      ? rows
          .map((r, rIdx) => {
            const bg = rIdx % 2 === 1 ? '#f8f9fa' : '#ffffff';
            const itemCell = `<td style="padding:9px 12px;border:1px solid #dadce0;font-weight:600;color:#202124;vertical-align:top;white-space:nowrap;">${escapeHtml_(
              r.item
            )}</td>`;
            const valCells = r.values
              .map((v, cIdx) => {
                const nowrap = compactColFlags[cIdx] ? 'white-space:nowrap;' : '';
                const display = formatStatusCellHtml_(v, enableStatusBadges !== false);
                return `<td style="padding:9px 12px;border:1px solid #dadce0;color:#3c4043;vertical-align:top;${nowrap}">${display}</td>`;
              })
              .join('');
            return `<tr style="background:${bg};">${itemCell}${valCells}</tr>`;
          })
          .join('')
      : `<tr><td colspan="${1 + structure.valueColumns.length}" style="padding:12px;border:1px solid #dadce0;color:#5f6368;font-style:italic;">No recorded items to display.</td></tr>`;

  const workbookButtonHtml = student.workbookUrl
    ? `<div style="margin:18px 0 20px 0;">
         <a href="${escapeHtml_(student.workbookUrl)}" target="_blank" style="display:inline-block;background:#1a73e8;color:#ffffff;text-decoration:none;font-weight:600;font-size:13.5px;padding:10px 18px;border-radius:6px;">Open Your Course Workbook &rarr;</a>
       </div>`
    : '';

  return `<!DOCTYPE html>
<html>
  <body style="margin:0;padding:0;background:#f4f6f8;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;color:#202124;">
    <div style="max-width:640px;margin:20px auto;background:#ffffff;border:1px solid #dadce0;border-radius:8px;overflow:hidden;">
      <div style="background:#1f3a5f;padding:18px 24px;">
        <div style="font-size:18px;font-weight:600;color:#ffffff;line-height:1.3;">${escapeHtml_(subject)}</div>
      </div>
      <div style="padding:22px 24px;font-size:14px;line-height:1.55;color:#202124;">
        ${testBanner}
        ${introHtml}
        <table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;margin:18px 0;font-size:13.5px;">
          <thead>
            <tr>${headersHtml}</tr>
          </thead>
          <tbody>
            ${bodyRowsHtml}
          </tbody>
        </table>
        ${workbookButtonHtml}
        ${closingHtml}
      </div>
    </div>
  </body>
</html>`;
}

function renderProgressEmailText_({ introText, closingText, structure, rows, isTest, toHeader, student }) {
  const lines = [];
  if (isTest) {
    lines.push(`[TEST PREVIEW — Row ${student.row} | To: ${toHeader}]`);
    lines.push('');
  }
  lines.push(introText);
  lines.push('');

  const headerLine = [structure.itemHeaderLabel, ...structure.valueColumns].join(' | ');
  lines.push(headerLine);
  lines.push('-'.repeat(Math.min(72, Math.max(20, headerLine.length))));

  rows.forEach(r => {
    const vals = r.values.map(v => (v ? v.replace(/\r?\n/g, ' ') : '—'));
    lines.push([r.item, ...vals].join(' | '));
  });

  if (student.workbookUrl) {
    lines.push('');
    lines.push(`Course Workbook: ${student.workbookUrl}`);
  }

  lines.push('');
  lines.push(closingText);
  return lines.join('\n');
}

function applyEmailPlaceholders_(text, student) {
  const parsed =
    student && student.firstName
      ? { displayName: student.name || 'Student', firstName: student.firstName }
      : parseStudentName_(student ? student.name : '', true);
  return String(text || '')
    .replace(/<Name>/gi, parsed.displayName)
    .replace(/<FirstName>/gi, parsed.firstName)
    .replace(/<WorkbookUrl>/gi, (student && student.workbookUrl) || '');
}

/**
 * Classifies compact status/percentage text into a subtle visual badge tier
 * ('positive' | 'partial' | 'attention' | null) for scannable progress tables.
 */
function classifyStatusBadge_(rawValue) {
  const v = String(rawValue || '').trim();
  if (!v || v.length > 32 || v.includes('\n')) return null;

  // Percentage values (e.g. "100%", "75.5%", "0%")
  const pctMatch = v.match(/^(\d+(?:\.\d+)?)\s*%$/);
  if (pctMatch) {
    const pct = parseFloat(pctMatch[1]);
    if (pct >= 90) return 'positive';
    if (pct >= 50) return 'partial';
    return 'attention';
  }

  if (/^(complete[d]?|done|yes|pass(ed)?|meets(\s+expectations)?|exceeds(\s+expectations)?|satisfactory|mastered|proficient|on\s+track|submitted|strong|exemplary)$/i.test(v)) {
    return 'positive';
  }
  if (/^(in\s+progress|partial(ly)?|revis(e|ion|ing)|needs\s+revision|developing|approaching|working|late|pending|check-?in)$/i.test(v)) {
    return 'partial';
  }
  if (/^(missing|incomplete|not\s+submitted|not\s+started|no|absent|needs\s+attention|unsubmitted|not\s+yet)$/i.test(v)) {
    return 'attention';
  }

  return null;
}

/**
 * Formats a table cell value as HTML, optionally rendering a subtle pill badge
 * for recognized completion/ungrading status terms and percentages.
 */
function formatStatusCellHtml_(rawValue, enableStatusBadges) {
  const v = String(rawValue || '').trim();
  if (!v) return '<span style="color:#9aa0a6;">&mdash;</span>';

  if (enableStatusBadges) {
    const tier = classifyStatusBadge_(v);
    if (tier) {
      const styles = {
        positive: 'background:#e6f4ea;color:#137333;border:1px solid #ceead6;',
        partial: 'background:#fef7e0;color:#b06000;border:1px solid #fde293;',
        attention: 'background:#fce8e6;color:#c5221f;border:1px solid #fad2cf;',
      };
      return `<span style="display:inline-block;padding:2px 8px;border-radius:12px;font-size:12px;font-weight:600;${styles[tier]}">${escapeHtml_(v)}</span>`;
    }
  }

  return escapeHtml_(v).replace(/\r?\n/g, '<br>');
}

function textToParagraphsHtml_(text) {
  return String(text || '')
    .split(/\r?\n\r?\n+/)
    .map(p => `<p style="margin:0 0 12px 0;">${escapeHtml_(p.trim()).replace(/\r?\n/g, '<br>')}</p>`)
    .join('');
}

function getCurrentUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (e) {
    return '';
  }
}

function getRemainingEmailQuota_() {
  try {
    return MailApp.getRemainingDailyQuota();
  } catch (e) {
    return null;
  }
}
