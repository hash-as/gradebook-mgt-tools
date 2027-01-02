/**
 * Email Progress Summary Manager
 *
 * Features:
 * - Zero, one, or multiple named table sections (separate titled tables or unified sectioned table)
 * - No-table / cell-content emails via `{{Column Name}}` placeholders in Subject & Message
 * - Optional shaded callout boxes for standalone `{{Column}}` blocks + blank-placeholder skip safety
 * - Multi-column header grouping via configurable separator (e.g. "HW1 - % Complete", "HW1 - Notes")
 * - Preferred name extraction from `(...)` or `/` (pronoun-safe) + RFC 5322 To display name
 * - Optional direct "Open Your Course Workbook" button & status/percentage highlight badges
 * - Interactive in-Sheets HTML Email Preview modal with targeted "Send Test for This Student"
 * - Send via Gmail (keeps Sent copy) OR Save as Gmail Drafts, with live progress & Date Sent log
 * - Optional single-condition "Send only if" row filter (e.g. column E is "Yes")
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
 * Reads the configured header row from the selected sheet and returns all non-empty columns.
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
    emailMode: scan.isReplyMode ? 'reply' : 'new',
    skippedSent: scan.skippedSent,
    skippedDrafts: scan.skippedDrafts,
    skippedBlankContent: scan.skippedBlankContent,
    skippedInvalid: scan.skippedInvalid,
    skippedFilter: scan.skippedFilter,
    skippedNoThread: scan.skippedNoThread || 0,
    skippedMaxReminders: scan.skippedMaxReminders || 0,
    skippedMissingRoster: scan.skippedMissingRoster || 0,
    missingRosterNames: scan.missingRosterNames || [],
    missingThreads: scan.missingThreads || [],
    remainingQuota: getRemainingEmailQuota_(),
    sectionSummaries: scan.sections.map(sec => ({
      title: sec.title,
      columns: [sec.itemHeaderLabel, ...sec.valueColumns],
      itemCount: sec.items.length,
      items: sec.items.map(it => it.name),
    })),
    recipients: scan.recipients.map(r => ({
      row: r.row,
      rawName: r.rawName,
      name: r.name,
      firstName: r.firstName,
      preferredUsed: r.preferredUsed,
      toHeader: formatRecipientAddress_(r.name, r.email),
      workbookUrl: r.workbookUrl || '',
      email: r.email,
      matchedThreadId: r.matchedThreadId || '',
      matchedThreadSubject: r.matchedThreadSubject || '',
      matchedThreadDate: r.matchedThreadDate || '',
    })),
  };
}

/**
 * Opens an interactive HTML Email Preview modal right inside Google Sheets so the
 * instructor can flip through rendered student emails before sending or drafting.
 */
function showEmailPreviewModal(options) {
  const scan = scanEmailRecipients_(options);
  if (scan.recipients.length === 0) {
    if (scan.isReplyMode && (scan.skippedNoThread || 0) > 0) {
      throw new Error(
        `No prior sent email threads matched "${String(options.replySubject || '').trim()}" for ${scan.skippedNoThread} student(s). Check the subject keyword or Search Window.`
      );
    }
    const alreadyDone = (scan.skippedSent || 0) + (scan.skippedDrafts || 0);
    if (alreadyDone > 0 && options.skipAlreadySent) {
      throw new Error(
        scan.isReplyMode
          ? `All ${alreadyDone} eligible student(s) already have a Reply timestamp in Date Sent. Uncheck "Skip students already reminded" to preview them.`
          : `All ${alreadyDone} eligible student(s) already have a Date Sent entry. Uncheck "Skip students already emailed" to preview them.`
      );
    }
    throw new Error('No eligible students found in the selected row range.');
  }

  const maxPreview = 40;
  const previews = scan.recipients.slice(0, maxPreview).map(student => {
    const builtSections = buildStudentSections_(student.rowValues, scan.sections, Boolean(options.skipBlankItems));
    const toHeader = formatRecipientAddress_(student.name, student.email);
    const rendered = buildEmailPayloads_(student, builtSections, scan.headers, options, {
      isTest: false,
      isReply: scan.isReplyMode && Boolean(student.matchedThreadId),
      replyThreadSubject: student.matchedThreadSubject || '',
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
  template.previewsJson = JSON.stringify(previews).replace(/<\//g, '<\\/');
  const modalOptions = Object.assign({}, options, {
    testEmail: String(options.testEmail || getCurrentUserEmail_() || '').trim(),
  });
  template.emailOptionsJson = JSON.stringify(modalOptions).replace(/<\//g, '<\\/');
  template.testEmail = modalOptions.testEmail;
  template.totalCount = scan.recipients.length;
  template.deliveryMode = scan.isReplyMode
    ? options.saveAsDraft
      ? 'Gmail Draft Reply'
      : 'Follow-up Reply'
    : options.saveAsDraft
      ? 'Gmail Draft'
      : 'Send via Gmail';
  template.ccDisplay = String(options.cc || '').trim();
  template.replyToDisplay = String(options.replyTo || '').trim();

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

  const scan = scanEmailRecipients_(options);
  if (scan.recipients.length === 0) {
    const alreadyDone = (scan.skippedSent || 0) + (scan.skippedDrafts || 0);
    if (alreadyDone > 0 && options.skipAlreadySent) {
      throw new Error(
        `All ${alreadyDone} eligible student(s) already have a Date Sent entry. Uncheck "Skip students already emailed" to send a test copy.`
      );
    }
    throw new Error('No eligible students found in the selected row range.');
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

  const builtSections = buildStudentSections_(sample.rowValues, scan.sections, Boolean(options.skipBlankItems));
  const totalItems = builtSections.reduce((acc, s) => acc + s.rows.length, 0);
  const toHeader = formatRecipientAddress_(sample.name, sample.email);
  const rendered = buildEmailPayloads_(sample, builtSections, scan.headers, options, {
    isTest: true,
    isReply: scan.isReplyMode && Boolean(sample.matchedThreadId),
    replyThreadSubject: sample.matchedThreadSubject || '',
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
    sectionCount: builtSections.length,
    itemCount: totalItems,
    remainingQuota: getRemainingEmailQuota_(),
  };
}

function emailNeedsCentralRoster_(options) {
  const opts = options || {};
  if (isRosterSentinel_(opts.emailCol) || isRosterSentinel_(opts.workbookCol)) return true;
  const combined = `${opts.subject || ''}\n${opts.introText || ''}\n${opts.closingText || ''}\n${opts.replySubject || ''}`;
  return /\{\{[^}]+\}\}/.test(combined);
}

/**
 * Sends (or saves as a Gmail Draft) a single student's email and logs the
 * timestamp to Date Sent column if configured.
 * Accepts an optional `preloadedCtx` ({ ss, sheet, headers, rosterMap, sections, referencedCols })
 * so chunked & scheduled sends never re-read headers or the Central Roster per student.
 */
function sendSingleProgressEmail(options, preloadedCtx) {
  const rowNum = parseInt(options.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ctx.sheet || ss.getSheetByName(options.sheetName) || ss.getActiveSheet();
  if (!sheet) return { success: 0, errors: [`Sheet "${options.sheetName}" not found.`] };

  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastCol = ctx.lastCol || sheet.getLastColumn();
  const headers = ctx.headers || sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const rowValues = sheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];

  const nameColIdx = letterToColumn(options.nameCol);
  const useRosterEmail = isRosterSentinel_(options.emailCol);
  const emailColIdx = useRosterEmail ? 0 : letterToColumn(options.emailCol);
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const useRosterWorkbook = isRosterSentinel_(options.workbookCol);

  const rawName = nameColIdx ? String(rowValues[nameColIdx - 1] || '').trim() : '';
  const rosterMap = Object.prototype.hasOwnProperty.call(ctx, 'rosterMap')
    ? ctx.rosterMap
    : emailNeedsCentralRoster_(options)
      ? loadCentralRosterMap_(ss)
      : null;
  const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;

  if ((useRosterEmail || useRosterWorkbook) && !rosterMap) {
    return {
      success: 0,
      errors: [`Row ${rowNum}: Central Roster sheet is not configured in ⚙ Course Defaults.`],
    };
  }

  const email = useRosterEmail
    ? (rosterEntry ? rosterEntry.email : '')
    : (emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim() : '');
  const usePreferred = options.usePreferredName !== false;
  const parsedName = parseStudentName_(rawName, usePreferred);

  if (!rowMatchesEmailFilter_(rowValues, options)) {
    return { success: 0, skipped: 1, errors: [] };
  }

  if (useRosterEmail && !rosterEntry) {
    return {
      success: 0,
      errors: [`Row ${rowNum} (${rawName || 'blank name'}): Not found in Central Roster ("${rosterMap.sheetName}").`],
    };
  }

  if (!isValidEmail_(email)) {
    return { success: 0, errors: [`Row ${rowNum}: Missing or invalid email ("${email}").`] };
  }

  const isReplyMode = options.emailMode === 'reply';
  const existingDate = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';
  const maxReminders = parseInt(options.maxReminders, 10) || 0;

  if (maxReminders > 0 && dateColIdx && countRemindersSent_(existingDate) >= maxReminders) {
    return { success: 0, skipped: 1, errors: [] };
  }

  if (options.skipAlreadySent && dateColIdx) {
    if (isReplyMode) {
      if (hasReminderSentToday_(existingDate)) {
        return { success: 0, skipped: 1, errors: [] };
      }
    } else if (existingDate) {
      return { success: 0, skipped: 1, errors: [] };
    }
  }

  try {
    const sections = ctx.sections || parseEmailSections_(headers, options);
    const introText = String(options.introText || '').trim();
    if (sections.length === 0 && !introText) {
      return { success: 0, errors: [`Row ${rowNum}: Add a message or at least one table section.`] };
    }

    const referencedCols =
      ctx.referencedCols ||
      findReferencedColumnIndices_([options.subject, options.introText, options.closingText], headers);
    if (options.skipIfPlaceholdersBlank && referencedCols.length > 0) {
      const hasAnyPlaceholderValue = referencedCols.some(idx => String(rowValues[idx] || '').trim() !== '');
      if (!hasAnyPlaceholderValue) {
        return { success: 0, skipped: 1, errors: [] };
      }
    }

    const workbookUrl = useRosterWorkbook
      ? (rosterEntry ? rosterEntry.workbookUrl : '')
      : resolveSingleCtaUrl_(sheet, rowNum, rowValues, options);

    const student = {
      row: rowNum,
      rawName: parsedName.raw,
      name: parsedName.displayName,
      firstName: parsedName.firstName,
      preferredUsed: parsedName.preferredUsed,
      email: email,
      workbookUrl: workbookUrl,
      rowValues: rowValues,
      rosterHeaders: rosterMap ? rosterMap.headers : [],
      rosterValues: rosterEntry ? rosterEntry.rowValues : null,
    };

    const builtSections = buildStudentSections_(rowValues, sections, Boolean(options.skipBlankItems));
    const totalTableRows = builtSections.reduce((acc, s) => acc + s.rows.length, 0);

    // If tables were configured, all table rows were blank/skipped, and no cell placeholders exist, skip cleanly
    if (sections.length > 0 && totalTableRows === 0 && referencedCols.length === 0) {
      return { success: 0, errors: [`Row ${rowNum} (${student.name}): Skipped — all selected table items are blank.`] };
    }

    const recipientTo = formatRecipientAddress_(student.name, email);

    let matchedThread = null;
    if (isReplyMode) {
      if (options.matchedThreadId && typeof GmailApp.getThreadById === 'function') {
        try {
          const byId = GmailApp.getThreadById(options.matchedThreadId);
          if (byId) {
            matchedThread = {
              thread: byId,
              threadId: options.matchedThreadId,
              subject: typeof byId.getFirstMessageSubject === 'function' ? byId.getFirstMessageSubject() : '',
            };
          }
        } catch (e) {}
      }
      if (!matchedThread) {
        const resolvedQuery = applyEmailPlaceholders_(String(options.replySubject || '').trim(), student, headers);
        matchedThread = findPriorSentThread_(email, resolvedQuery, options.replyLookbackDays);
      }
      if (!matchedThread && options.noThreadBehavior !== 'send_new') {
        const subjNote = String(options.replySubject || '').trim();
        return {
          success: 0,
          errors: [
            `Row ${rowNum} (${student.name}): No prior sent email found${subjNote ? ` matching "${subjNote}"` : ''}.`,
          ],
        };
      }
    }

    const willReply = isReplyMode && Boolean(matchedThread && matchedThread.thread);
    const rendered = buildEmailPayloads_(student, builtSections, headers, options, {
      isTest: false,
      isReply: willReply,
      replyThreadSubject: matchedThread ? matchedThread.subject : '',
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

    if (willReply) {
      sendOrDraftThreadReply_(
        matchedThread.thread,
        email,
        recipientTo,
        rendered.subject,
        rendered.textBody,
        mailOptions,
        Boolean(options.saveAsDraft)
      );
      if (dateColIdx) {
        const dateCell = sheet.getRange(rowNum, dateColIdx);
        dateCell.setValue(
          formatDateSentWithReply_(existingDate, Boolean(options.saveAsDraft), formatShortTimestamp_())
        );
        if (typeof dateCell.setWrap === 'function') dateCell.setWrap(true);
      }
    } else if (options.saveAsDraft) {
      GmailApp.createDraft(recipientTo, rendered.subject, rendered.textBody, mailOptions);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(`Draft: ${formatShortTimestamp_()}`);
      }
    } else {
      GmailApp.sendEmail(recipientTo, rendered.subject, rendered.textBody, mailOptions);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(formatShortTimestamp_());
      }
    }

    return { success: 1, draft: Boolean(options.saveAsDraft), replied: willReply, errors: [] };
  } catch (e) {
    return { success: 0, errors: [`Row ${rowNum} (${parsedName.displayName || email}): ${e.message}`] };
  }
}

/**
 * Chunked Email sender: loads sheet headers, Central Roster, and section definitions ONCE
 * and sends/drafts a small batch of 4–5 students in a single Apps Script call.
 */
function sendProgressEmailChunk(options) {
  const opts = options || {};
  const students = Array.isArray(opts.students) ? opts.students : [];
  if (students.length === 0) return { results: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(opts.sheetName) || ss.getActiveSheet();
  if (!sheet) {
    return {
      results: students.map(s => ({
        row: s.row,
        name: s.name,
        success: 0,
        errors: [`Sheet "${opts.sheetName}" not found.`],
      })),
    };
  }

  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  const lastCol = sheet.getLastColumn();
  const headers = lastCol > 0 ? sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0] : [];
  const rosterMap = emailNeedsCentralRoster_(opts) ? loadCentralRosterMap_(ss) : null;
  const sections = parseEmailSections_(headers, opts);
  const referencedCols = findReferencedColumnIndices_([opts.subject, opts.introText, opts.closingText], headers);

  const preloadedCtx = { ss, sheet, lastCol, headers, rosterMap, sections, referencedCols };
  const results = students.map(s => {
    const res = sendSingleProgressEmail(
      Object.assign({}, opts, {
        currentRow: s.row,
        matchedThreadId: s.matchedThreadId || '',
      }),
      preloadedCtx
    );
    return {
      row: s.row,
      name: s.name,
      success: res && res.success ? 1 : 0,
      skipped: res && res.skipped ? 1 : 0,
      draft: Boolean(res && res.draft),
      replied: Boolean(res && res.replied),
      errors: (res && res.errors) || [],
    };
  });

  return {
    results: results,
    remainingQuota: getRemainingEmailQuota_(),
  };
}

/* ==================== INTERNAL HELPERS ==================== */

function scanEmailRecipients_(options) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(options.sheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Sheet "${options.sheetName}" not found.`);

  if (!options.emailCol) throw new Error('Email column is required.');

  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const startRow = Math.max(headerRow + 1, parseInt(options.startRow, 10) || headerRow + 1);
  const endRow = options.endRow ? Math.min(lastRow, parseInt(options.endRow, 10)) : lastRow;

  const headers = lastCol > 0 ? sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0] : [];
  const sections = parseEmailSections_(headers, options);
  const introText = String(options.introText || '').trim();

  if (sections.length === 0 && !introText) {
    throw new Error('Add a message or select at least one table section.');
  }

  if (startRow > endRow || endRow < 1) {
    return {
      headers: headers,
      sections: sections,
      recipients: [],
      skippedSent: 0,
      skippedDrafts: 0,
      skippedBlankContent: 0,
      skippedInvalid: 0,
      skippedFilter: 0,
    };
  }

  const nameColIdx = options.nameCol ? letterToColumn(options.nameCol) : 0;
  const useRosterEmail = isRosterSentinel_(options.emailCol);
  const emailColIdx = useRosterEmail ? 0 : letterToColumn(options.emailCol);
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const ctaMode = resolveCtaMode_(options);
  const useRosterWorkbook = ctaMode === 'column' && isRosterSentinel_(options.workbookCol);
  const workbookColIdx =
    ctaMode === 'column' && !useRosterWorkbook && options.workbookCol ? letterToColumn(options.workbookCol) : 0;
  const fixedCtaUrl = ctaMode === 'fixed' ? normalizeDirectUrl_(options.ctaFixedUrl) : '';

  const rosterMap = loadCentralRosterMap_(ss);
  if ((useRosterEmail || useRosterWorkbook) && !rosterMap) {
    throw new Error('Central Roster sheet is not configured. Set it in ⚙ Course Defaults, or choose a column on this sheet.');
  }
  if (useRosterEmail && !nameColIdx) {
    throw new Error('Select a Name Col so students can be matched to the Central Roster.');
  }

  const referencedCols = findReferencedColumnIndices_(
    [options.subject, options.introText, options.closingText],
    headers
  );

  const numRows = endRow - startRow + 1;
  const data = sheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const workbookUrls = workbookColIdx ? readColumnUrls_(sheet, startRow, numRows, workbookColIdx, data) : [];
  const selectedRowSet = getSelectedRowSet_(sheet, options);

  const isReplyMode = options.emailMode === 'reply';
  const maxReminders = parseInt(options.maxReminders, 10) || 0;
  const recipients = [];
  const missingThreads = [];
  const missingRosterNames = [];
  let skippedSent = 0;
  let skippedDrafts = 0;
  let skippedBlankContent = 0;
  let skippedInvalid = 0;
  let skippedFilter = 0;
  let skippedNoThread = 0;
  let skippedMaxReminders = 0;
  let skippedMissingRoster = 0;
  const usePreferred = options.usePreferredName !== false;

  for (let i = 0; i < data.length; i++) {
    const rowNum = startRow + i;
    if (selectedRowSet && !selectedRowSet[rowNum]) continue;
    const rowValues = data[i];
    const rawName = nameColIdx ? String(rowValues[nameColIdx - 1] || '').trim() : '';
    const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
    const email = useRosterEmail
      ? (rosterEntry ? rosterEntry.email : '')
      : (emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim() : '');
    const dateSent = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

    if (!rawName && !email) continue;

    if (!rowMatchesEmailFilter_(rowValues, options)) {
      skippedFilter++;
      continue;
    }

    if (useRosterEmail && !rosterEntry) {
      skippedMissingRoster++;
      missingRosterNames.push({ row: rowNum, name: rawName });
      continue;
    }

    if (!isValidEmail_(email)) {
      skippedInvalid++;
      continue;
    }

    if (maxReminders > 0 && dateColIdx && countRemindersSent_(dateSent) >= maxReminders) {
      skippedMaxReminders++;
      continue;
    }

    if (options.skipAlreadySent && dateSent) {
      if (isReplyMode) {
        const remToday = getReminderSentTodayKind_(dateSent);
        if (remToday === 'draft') {
          skippedDrafts++;
          continue;
        }
        if (remToday === 'sent') {
          skippedSent++;
          continue;
        }
      } else {
        if (/^draft:/i.test(dateSent)) skippedDrafts++;
        else skippedSent++;
        continue;
      }
    }

    if (options.skipIfPlaceholdersBlank && referencedCols.length > 0) {
      const hasAnyVal = referencedCols.some(idx => String(rowValues[idx] || '').trim() !== '');
      if (!hasAnyVal) {
        skippedBlankContent++;
        continue;
      }
    }

    const parsedName = parseStudentName_(rawName, usePreferred);
    let workbookUrl = '';
    if (ctaMode === 'fixed') {
      workbookUrl = fixedCtaUrl;
    } else if (useRosterWorkbook) {
      workbookUrl = rosterEntry ? rosterEntry.workbookUrl : '';
    } else if (workbookColIdx) {
      workbookUrl = workbookUrls[i] || '';
    }

    const studentObj = {
      row: rowNum,
      rawName: parsedName.raw,
      name: parsedName.displayName,
      firstName: parsedName.firstName,
      preferredUsed: parsedName.preferredUsed,
      email: email,
      workbookUrl: workbookUrl,
      rowValues: rowValues,
      rosterHeaders: rosterMap ? rosterMap.headers : [],
      rosterValues: rosterEntry ? rosterEntry.rowValues : null,
      matchedThreadId: '',
      matchedThreadSubject: '',
      matchedThreadDate: '',
    };

    if (isReplyMode) {
      const resolvedQuery = applyEmailPlaceholders_(String(options.replySubject || '').trim(), studentObj, headers);
      const found = findPriorSentThread_(email, resolvedQuery, options.replyLookbackDays);
      if (found) {
        studentObj.matchedThreadId = found.threadId;
        studentObj.matchedThreadSubject = found.subject;
        studentObj.matchedThreadDate = found.lastDateLabel;
      } else if (options.noThreadBehavior !== 'send_new') {
        skippedNoThread++;
        missingThreads.push({ row: rowNum, name: parsedName.displayName, email: email });
        continue;
      }
    }

    recipients.push(studentObj);
  }

  return {
    isReplyMode: isReplyMode,
    headers: headers,
    sections: sections,
    recipients: recipients,
    missingThreads: missingThreads,
    skippedSent: skippedSent,
    skippedDrafts: skippedDrafts,
    skippedBlankContent: skippedBlankContent,
    skippedInvalid: skippedInvalid,
    skippedFilter: skippedFilter,
    skippedNoThread: skippedNoThread,
    skippedMaxReminders: skippedMaxReminders,
    skippedMissingRoster: skippedMissingRoster,
    missingRosterNames: missingRosterNames,
  };
}

/**
 * Searches the instructor's Sent folder for the most recent email thread sent to
 * `studentEmail` matching `subjectQuery` within `lookbackDays` (0 = any time).
 */
function findPriorSentThread_(studentEmail, subjectQuery, lookbackDays) {
  if (typeof GmailApp === 'undefined' || typeof GmailApp.search !== 'function') return null;
  const email = String(studentEmail || '').trim();
  if (!email) return null;

  const parts = ['in:sent', `to:${email}`];
  const cleanSubj = String(subjectQuery || '')
    .replace(/"/g, ' ')
    .trim();
  if (cleanSubj) {
    parts.push(`subject:"${cleanSubj}"`);
  }
  const days = parseInt(lookbackDays, 10);
  if (days > 0) {
    parts.push(`newer_than:${days}d`);
  }

  const threads = GmailApp.search(parts.join(' '), 0, 5) || [];
  if (threads.length === 0) return null;

  let best = threads[0];
  let bestMs = typeof best.getLastMessageDate === 'function' ? best.getLastMessageDate().getTime() : 0;
  for (let i = 1; i < threads.length; i++) {
    const t = threads[i];
    const ms = typeof t.getLastMessageDate === 'function' ? t.getLastMessageDate().getTime() : 0;
    if (ms > bestMs) {
      best = t;
      bestMs = ms;
    }
  }

  const lastDate = typeof best.getLastMessageDate === 'function' ? best.getLastMessageDate() : null;
  let lastDateLabel = '';
  if (lastDate && !isNaN(lastDate.getTime())) {
    try {
      lastDateLabel = Utilities.formatDate(lastDate, Session.getScriptTimeZone(), 'M/d');
    } catch (e) {
      lastDateLabel = `${lastDate.getMonth() + 1}/${lastDate.getDate()}`;
    }
  }

  return {
    thread: best,
    threadId: typeof best.getId === 'function' ? best.getId() : '',
    subject: typeof best.getFirstMessageSubject === 'function' ? best.getFirstMessageSubject() : cleanSubj,
    lastDate: lastDate,
    lastDateLabel: lastDateLabel,
  };
}

/**
 * Returns today's compact date prefix (e.g. "1/1") and full MM/dd/yyyy for reminder-today checks.
 */
function getTodayDateTokens_(dateObj) {
  const d = dateObj || new Date();
  let shortDay = '';
  let fullDay = '';
  try {
    const tz = Session.getScriptTimeZone();
    shortDay = Utilities.formatDate(d, tz, 'M/d');
    fullDay = Utilities.formatDate(d, tz, 'MM/dd/yyyy');
  } catch (e) {
    shortDay = `${d.getMonth() + 1}/${d.getDate()}`;
  }
  return { shortDay: shortDay, fullDay: fullDay };
}

/**
 * Checks whether `dateSentVal` already contains a Reminder/Reply logged today.
 * Returns 'draft', 'sent', or '' if none today.
 */
function getReminderSentTodayKind_(dateSentVal, dateObj) {
  const raw = String(dateSentVal || '').trim();
  if (!raw) return '';
  const { shortDay, fullDay } = getTodayDateTokens_(dateObj);
  const lines = raw.split(/\r?\n|\s*\|\s*/);
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!/^(?:draft\s+)?(?:reminder\s*\d*|reply)\s*:/i.test(line)) continue;
    const afterColon = line.replace(/^(?:draft\s+)?(?:reminder\s*\d*|reply)\s*:\s*/i, '').trim();
    if (
      (shortDay && (afterColon === shortDay || afterColon.indexOf(shortDay + ' ') === 0)) ||
      (fullDay && (afterColon === fullDay || afterColon.indexOf(fullDay + ' ') === 0))
    ) {
      return /^draft\s+/i.test(line) ? 'draft' : 'sent';
    }
  }
  return '';
}

function hasReminderSentToday_(dateSentVal, dateObj) {
  return Boolean(getReminderSentTodayKind_(dateSentVal, dateObj));
}

/**
 * Builds an RFC 2822 MIME `multipart/alternative` message with proper `In-Reply-To`
 * and `References` headers so Gmail guarantees in-thread grouping even when the
 * instructor sent the previous message in the thread.
 */
function buildThreadedReplyMime_({ recipientTo, subject, textBody, htmlBody, mailOptions, inReplyTo, references }) {
  const opts = mailOptions || {};
  const boundary = `wb_reply_${Date.now()}_${Math.floor(Math.random() * 1e6)}`;
  const sanitizeHeader = str => String(str || '').replace(/[\r\n]+/g, ' ').trim();
  const encodeHeader = str => `=?UTF-8?B?${Utilities.base64Encode(sanitizeHeader(str), Utilities.Charset.UTF_8)}?=`;
  const encodeMimeAddress = addr => {
    const clean = sanitizeHeader(addr);
    const m = clean.match(/^"([^"]+)"\s*(<[^>]+>)$/);
    if (m && /[^\x20-\x7E]/.test(m[1])) {
      return `${encodeHeader(m[1])} ${m[2]}`;
    }
    return clean;
  };
  const encodeBody = str => Utilities.base64Encode(String(str || ''), Utilities.Charset.UTF_8);

  const headers = ['MIME-Version: 1.0'];
  if (opts.name) {
    const myEmail = getCurrentUserEmail_();
    if (myEmail) {
      headers.push(`From: ${encodeMimeAddress(formatRecipientAddress_(opts.name, myEmail))}`);
    }
  }
  headers.push(`To: ${encodeMimeAddress(recipientTo)}`);
  if (opts.cc) headers.push(`Cc: ${sanitizeHeader(opts.cc)}`);
  if (opts.replyTo) headers.push(`Reply-To: ${sanitizeHeader(opts.replyTo)}`);
  headers.push(`Subject: ${encodeHeader(subject)}`);
  if (inReplyTo) headers.push(`In-Reply-To: ${sanitizeHeader(inReplyTo)}`);
  if (references) headers.push(`References: ${sanitizeHeader(references)}`);
  headers.push(`Content-Type: multipart/alternative; boundary="${boundary}"`);

  const parts = [
    headers.join('\r\n'),
    '',
    `--${boundary}`,
    'Content-Type: text/plain; charset="UTF-8"',
    'Content-Transfer-Encoding: base64',
    '',
    encodeBody(textBody),
    '',
    `--${boundary}`,
    'Content-Type: text/html; charset="UTF-8"',
    'Content-Transfer-Encoding: base64',
    '',
    encodeBody(htmlBody || textBody),
    '',
    `--${boundary}--`,
  ];

  return parts.join('\r\n');
}

/**
 * Sends (or drafts) a follow-up reply to a student's existing thread safely:
 * 1. If the student sent the last message, uses native `lastMessage.reply()` / `createDraftReply()`.
 * 2. If the instructor sent the last message (so `thread.reply()` would email the instructor!),
 *    uses the Gmail Advanced Service (`Gmail.Users.Messages.send` / `Drafts.create`) with
 *    `threadId`, `In-Reply-To`, and `References` so it always goes to the student AND stays
 *    inside the exact same Gmail conversation chain.
 */
function sendOrDraftThreadReply_(thread, studentEmail, recipientTo, subject, textBody, mailOptions, saveAsDraft) {
  const targetEmail = String(studentEmail || '').trim().toLowerCase();
  let lastMsg = null;
  let lastMsgFromStudent = null;

  try {
    if (thread && typeof thread.getMessages === 'function') {
      const msgs = thread.getMessages() || [];
      if (msgs.length > 0) {
        lastMsg = msgs[msgs.length - 1];
        const fromStr = String((typeof lastMsg.getFrom === 'function' ? lastMsg.getFrom() : '') || '').toLowerCase();
        if (targetEmail && fromStr.indexOf(targetEmail) !== -1) {
          lastMsgFromStudent = lastMsg;
        }
      }
    }
  } catch (e) {}

  if (lastMsgFromStudent) {
    if (saveAsDraft) {
      lastMsgFromStudent.createDraftReply(textBody, mailOptions);
    } else {
      lastMsgFromStudent.reply(textBody, mailOptions);
    }
    return;
  }

  // Instructor sent the last message: use Gmail API with threadId + In-Reply-To + References
  const threadId = thread && typeof thread.getId === 'function' ? thread.getId() : '';
  const hasGmailApi =
    typeof Gmail !== 'undefined' &&
    Gmail &&
    Gmail.Users &&
    ((saveAsDraft && Gmail.Users.Drafts && typeof Gmail.Users.Drafts.create === 'function') ||
      (!saveAsDraft && Gmail.Users.Messages && typeof Gmail.Users.Messages.send === 'function'));

  if (threadId && hasGmailApi) {
    let origMsgId = '';
    let origRefs = '';
    try {
      if (lastMsg && typeof lastMsg.getHeader === 'function') {
        origMsgId = String(lastMsg.getHeader('Message-ID') || lastMsg.getHeader('Message-Id') || '').trim();
        origRefs = String(lastMsg.getHeader('References') || '').trim();
      }
    } catch (e) {}

    const refParts = [];
    if (origRefs) refParts.push(origRefs);
    if (origMsgId && (!origRefs || origRefs.indexOf(origMsgId) === -1)) refParts.push(origMsgId);
    const references = refParts.join(' ').trim();

    const rawMime = buildThreadedReplyMime_({
      recipientTo: recipientTo,
      subject: subject,
      textBody: textBody,
      htmlBody: (mailOptions && mailOptions.htmlBody) || textBody,
      mailOptions: mailOptions,
      inReplyTo: origMsgId,
      references: references,
    });
    const encodedRaw = Utilities.base64EncodeWebSafe(rawMime, Utilities.Charset.UTF_8).replace(/=+$/, '');

    if (saveAsDraft) {
      Gmail.Users.Drafts.create({ message: { raw: encodedRaw, threadId: threadId } }, 'me');
    } else {
      Gmail.Users.Messages.send({ raw: encodedRaw, threadId: threadId }, 'me');
    }
    return;
  }

  // Graceful fallback if Gmail Advanced Service is not enabled
  if (saveAsDraft) {
    GmailApp.createDraft(recipientTo, subject, textBody, mailOptions);
  } else {
    GmailApp.sendEmail(recipientTo, subject, textBody, mailOptions);
  }
}

/**
 * Counts how many reminders/replies have already been logged in a Date Sent cell.
 * By default counts only sent reminders (excluding "Draft Reminder" entries so drafts
 * do not consume `maxReminders`); pass `{ includeDrafts: true }` when numbering the next line.
 */
function countRemindersSent_(dateSentVal, opts) {
  const prev = String(dateSentVal || '').trim();
  if (!prev) return 0;
  const includeDrafts = Boolean(opts && opts.includeDrafts);
  const pattern = includeDrafts
    ? /(?:^|\n|\|\s*)(?:draft\s+)?(?:reminder\s*\d*|reply)\s*:/gi
    : /(?:^|\n|\|\s*)(?:reminder\s*\d*|reply)\s*:/gi;
  const matches = prev.match(pattern) || [];
  return matches.length;
}

/**
 * Formats Date Sent when logging a follow-up reminder, preserving prior timestamps
 * and stacking auto-numbered reminders with line breaks:
 *   12/20 9:00 AM
 *   Reminder 1: 12/28 10:15 AM
 *   Reminder 2: 1/1 9:12 AM
 */
function formatDateSentWithReply_(existingVal, isDraft, timestamp) {
  const prev = String(existingVal || '').trim();
  const nextNum = countRemindersSent_(prev, { includeDrafts: true }) + 1;
  const prefix = isDraft ? `Draft Reminder ${nextNum}` : `Reminder ${nextNum}`;
  const newLine = `${prefix}: ${timestamp}`;
  return prev ? `${prev}\n${newLine}` : newLine;
}

/**
 * Returns true if the row passes the optional single-condition "Send only if" filter.
 * Delegates to the shared `rowMatchesColumnFilter_` helper in Utils.js.
 */
function rowMatchesEmailFilter_(rowValues, options) {
  return rowMatchesColumnFilter_(rowValues, options);
}

function resolveCtaMode_(options) {
  const opts = options || {};
  if (opts.ctaMode === 'fixed' || opts.ctaMode === 'column' || opts.ctaMode === 'none') {
    return opts.ctaMode;
  }
  return opts.workbookCol ? 'column' : 'none';
}

function normalizeDirectUrl_(raw) {
  const s = String(raw || '').trim();
  return /^(?:https?:\/\/|mailto:)/i.test(s) ? s : '';
}

function resolveSingleCtaUrl_(sheet, rowNum, rowValues, options) {
  const mode = resolveCtaMode_(options);
  if (mode === 'none') return '';
  if (mode === 'fixed') return normalizeDirectUrl_(options.ctaFixedUrl);

  const colIdx = options.workbookCol ? letterToColumn(options.workbookCol) : 0;
  if (!colIdx) return '';

  const displayVal = colIdx <= rowValues.length ? rowValues[colIdx - 1] : '';
  return readSingleCellUrl_(sheet, rowNum, colIdx, displayVal);
}

/**
 * Normalizes modern `options.tableSections` OR legacy `options.selectedCols` into
 * an array of section definitions (may be empty for no-table emails).
 */
function normalizeTableSections_(options) {
  if (Array.isArray(options.tableSections)) {
    return options.tableSections
      .map(sec => ({
        title: String(sec.title || '').trim(),
        itemHeaderLabel: String(sec.itemHeaderLabel || options.itemHeaderLabel || 'Item').trim() || 'Item',
        selectedCols: Array.isArray(sec.selectedCols) ? sec.selectedCols.filter(Boolean) : [],
      }))
      .filter(sec => sec.selectedCols.length > 0);
  }
  if (Array.isArray(options.selectedCols) && options.selectedCols.length > 0) {
    return [
      {
        title: '',
        itemHeaderLabel: String(options.itemHeaderLabel || 'Item').trim() || 'Item',
        selectedCols: options.selectedCols.filter(Boolean),
      },
    ];
  }
  return [];
}

/**
 * Parses all configured table sections against the sheet's header row.
 */
function parseEmailSections_(headers, options) {
  const defs = normalizeTableSections_(options);
  return defs
    .map(def => {
      const struct = parseEmailTableStructure_(
        headers,
        def.selectedCols,
        options.separator,
        def.itemHeaderLabel,
        options.defaultValueHeader
      );
      return Object.assign({ title: def.title }, struct);
    })
    .filter(sec => sec.items.length > 0);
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

/**
 * Builds student-specific rows for every configured table section, automatically
 * omitting sections that end up empty when `skipBlankItems` is enabled.
 */
function buildStudentSections_(rowValues, sections, skipBlankItems) {
  const out = [];
  (sections || []).forEach(sec => {
    const rows = buildStudentTableRows_(rowValues, sec, skipBlankItems);
    if (skipBlankItems && rows.length === 0) return;
    out.push({
      title: sec.title || '',
      structure: sec,
      rows: rows,
    });
  });
  return out;
}

/**
 * Resolves a `{{Token}}` placeholder name to a 0-based column index in `headers`,
 * matching case-insensitively against column header names or explicit column letters.
 * Returns -1 for built-in tokens (`Name`, `FirstName`, `WorkbookUrl`) or unknown tokens.
 */
function resolveHeaderTokenIndex_(token, headers) {
  const key = String(token || '').trim();
  if (!key) return -1;
  const lower = key.toLowerCase();
  if (lower === 'name' || lower === 'firstname' || lower === 'workbookurl') return -1;

  // 1. Exact case-insensitive header name match
  for (let i = 0; i < (headers || []).length; i++) {
    if (String(headers[i] || '').trim().toLowerCase() === lower) {
      return i;
    }
  }

  // 2. Explicit "Col:K" syntax
  const colPrefix = key.match(/^col\s*:\s*([A-Za-z]+)$/i);
  if (colPrefix) {
    const idx = letterToColumn(colPrefix[1]) - 1;
    if (idx >= 0 && idx < (headers || []).length) return idx;
  }

  // 3. Bare column letter fallback (e.g. "{{K}}")
  if (/^[A-Za-z]{1,2}$/.test(key)) {
    const idx = letterToColumn(key) - 1;
    if (idx >= 0 && idx < (headers || []).length) return idx;
  }

  return -1;
}

/**
 * Scans template texts for `{{Column}}` placeholders and returns unique 0-based column indices.
 */
function findReferencedColumnIndices_(texts, headers) {
  const found = [];
  const seen = {};
  (texts || []).forEach(txt => {
    const matches = String(txt || '').match(/\{\{([^}]+)\}\}/g) || [];
    matches.forEach(raw => {
      const inner = raw.slice(2, -2);
      const idx = resolveHeaderTokenIndex_(inner, headers);
      if (idx !== -1 && !seen[idx]) {
        seen[idx] = true;
        found.push(idx);
      }
    });
  });
  return found;
}

/**
 * Builds the subject, HTML email body, and plain-text fallback body for one student.
 * Accepts either modern `builtSections` (array) or legacy `(rows, structure)` signature.
 */
function buildEmailPayloads_(student, rowsOrSections, headersOrStructure, options, meta) {
  let builtSections;
  let headers;

  // Backwards-compatible overload: buildEmailPayloads_(student, rows, structure, options, meta)
  if (headersOrStructure && !Array.isArray(headersOrStructure) && headersOrStructure.valueColumns) {
    builtSections = [
      {
        title: headersOrStructure.title || '',
        structure: headersOrStructure,
        rows: rowsOrSections || [],
      },
    ];
    headers = [];
  } else {
    builtSections = Array.isArray(rowsOrSections) ? rowsOrSections : [];
    headers = Array.isArray(headersOrStructure) ? headersOrStructure : [];
  }

  const rawSubject = String(options.subject || 'Course Progress Summary').trim();
  const baseSubject = meta.isReply && meta.replyThreadSubject
    ? (/^re:/i.test(meta.replyThreadSubject) ? meta.replyThreadSubject : `Re: ${meta.replyThreadSubject}`)
    : applyEmailPlaceholders_(rawSubject, student, headers);
  const subject = meta.isTest
    ? `[TEST${meta.isReply ? ' REPLY' : ''} - ${student.name}] ${baseSubject}`
    : baseSubject;

  const introRaw = String(
    options.introText !== undefined && options.introText !== null
      ? options.introText
      : 'Hi <FirstName>,\n\nHere is a summary of what I currently have recorded for your work in the course. Please review the table below and reach out if anything looks unexpected or if you have questions.'
  ).trim();
  const closingRaw = String(options.closingText !== undefined ? options.closingText : 'Best regards,').trim();

  const toHeader = meta.toHeader || formatRecipientAddress_(student.name, student.email);
  const badgeConfig = resolveBadgeConfig_(options);
  const calloutStyle = options.calloutStyle !== false;
  const tableLayout = options.tableLayout === 'sectioned' ? 'sectioned' : 'separate';
  const emailStyle = options.emailStyle === 'minimal' ? 'minimal' : 'card';
  const accentColor = String(options.accentColor || 'navy').trim().toLowerCase();
  const rawCourseLabel = String(options.courseLabel || '').trim();
  const courseLabel = rawCourseLabel ? applyEmailPlaceholders_(rawCourseLabel, student, headers) : '';
  const rawFooter =
    options.footerText !== undefined && options.footerText !== null
      ? String(options.footerText).trim()
      : 'Questions or want to talk through any of this? Just reply directly to this email.';
  const footerText = rawFooter ? applyEmailPlaceholders_(rawFooter, student, headers) : '';
  const rawButtonLabel = String(options.workbookButtonLabel || '').trim();
  const workbookButtonLabel = rawButtonLabel ? applyEmailPlaceholders_(rawButtonLabel, student, headers) : '';
  const secondaryLinkUrl = normalizeDirectUrl_(options.secondaryLinkUrl);
  const rawSecondaryLabel = String(options.secondaryLinkLabel || '').trim();
  const secondaryLinkLabel = rawSecondaryLabel ? applyEmailPlaceholders_(rawSecondaryLabel, student, headers) : '';
  const ctaMode = resolveCtaMode_(options);
  const resolvedCtaUrl =
    (student && student.workbookUrl) || (ctaMode === 'fixed' ? normalizeDirectUrl_(options.ctaFixedUrl) : '');
  const effectiveStudent =
    resolvedCtaUrl && (!student || !student.workbookUrl)
      ? Object.assign({}, student, { workbookUrl: resolvedCtaUrl })
      : student;

  const htmlBody = renderProgressEmailHtml_({
    subject: baseSubject,
    introRaw: introRaw,
    closingRaw: closingRaw,
    headers: headers,
    builtSections: builtSections,
    tableLayout: tableLayout,
    emailStyle: emailStyle,
    accentColor: accentColor,
    courseLabel: courseLabel,
    footerText: footerText,
    ctaMode: ctaMode,
    secondaryLinkUrl: secondaryLinkUrl,
    secondaryLinkLabel: secondaryLinkLabel,
    isTest: meta.isTest,
    isReply: Boolean(meta.isReply),
    isRandomSample: meta.isRandomSample !== false,
    toHeader: toHeader,
    badgeConfig: badgeConfig,
    calloutStyle: calloutStyle,
    workbookButtonLabel: workbookButtonLabel,
    student: effectiveStudent,
  });

  const textBody = renderProgressEmailText_({
    introText: applyEmailPlaceholders_(introRaw, effectiveStudent, headers),
    closingText: applyEmailPlaceholders_(closingRaw, effectiveStudent, headers),
    builtSections: builtSections,
    isTest: meta.isTest,
    toHeader: toHeader,
    workbookButtonLabel: workbookButtonLabel,
    secondaryLinkUrl: secondaryLinkUrl,
    secondaryLinkLabel: secondaryLinkLabel,
    student: effectiveStudent,
  });

  return { subject: subject, htmlBody: htmlBody, textBody: textBody };
}

/**
 * Returns a cohesive email color palette for the selected accent theme.
 */
function getEmailAccentTheme_(accentKey) {
  const themes = {
    navy: { accent: '#1f3a5f', tint: '#e8f0fe', calloutBg: '#f4f7fb', calloutBorder: '#d2e3fc' },
    blue: { accent: '#1a56db', tint: '#eff6ff', calloutBg: '#f5f9ff', calloutBorder: '#bfdbfe' },
    slate: { accent: '#334155', tint: '#f1f5f9', calloutBg: '#f8fafc', calloutBorder: '#cbd5e1' },
    forest: { accent: '#166534', tint: '#ecfdf5', calloutBg: '#f4fbf7', calloutBorder: '#bbf7d0' },
    burgundy: { accent: '#7f1d1d', tint: '#fef2f2', calloutBg: '#fdf6f6', calloutBorder: '#fecaca' },
  };
  return themes[accentKey] || themes.navy;
}

/**
 * Extracts a clean 1-line inbox preheader snippet from the opening message text.
 */
function buildEmailPreheader_(introRaw, student, headers) {
  const resolved = applyEmailPlaceholders_(introRaw, student, headers);
  const plain = String(resolved || '')
    .replace(/\[([^\]\r\n]+)\]\((?:https?:\/\/|mailto:)[^\s)]+\)/g, '$1')
    .replace(/[#*_~`>]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!plain) return '';
  return plain.length > 140 ? plain.slice(0, 137) + '...' : plain;
}

function renderProgressEmailHtml_({
  subject,
  introRaw,
  closingRaw,
  headers,
  builtSections,
  tableLayout,
  emailStyle,
  accentColor,
  courseLabel,
  footerText,
  ctaMode,
  secondaryLinkUrl,
  secondaryLinkLabel,
  isTest,
  isReply,
  isRandomSample,
  toHeader,
  badgeConfig,
  calloutStyle,
  workbookButtonLabel,
  student,
}) {
  const theme = getEmailAccentTheme_(accentColor);
  const preheaderText = buildEmailPreheader_(introRaw, student, headers);
  const preheaderHtml = preheaderText
    ? `<div style="display:none;max-height:0;overflow:hidden;opacity:0;mso-hide:all;font-size:1px;line-height:1px;color:transparent;">${escapeHtml_(
        preheaderText
      )}&nbsp;&zwnj;&nbsp;&zwnj;&nbsp;&zwnj;&nbsp;&zwnj;</div>`
    : '';

  const sampleOrigin = isRandomSample === false ? `Row ${student.row}` : `randomly from Row ${student.row}`;
  const testBanner = isTest
    ? `<div style="background:#fef7e0;border:1px solid #fbbc04;border-radius:7px;padding:11px 14px;margin-bottom:18px;font-size:12.5px;line-height:1.5;color:#5f4b00;">
         <strong>Test Preview</strong> — Sampled ${sampleOrigin}.<br>
         <strong>To header on real send:</strong> <code>${escapeHtml_(toHeader)}</code><br>
         No email was sent to the student and no Date Sent was recorded.
       </div>`
    : '';

  const introHtml = renderMessageBlocksHtml_(introRaw, student, headers, calloutStyle, theme);
  const closingHtml = renderMessageBlocksHtml_(closingRaw, student, headers, calloutStyle, theme);
  const tablesHtml = renderEmailTablesHtml_(builtSections, tableLayout, badgeConfig, theme);

  const defaultBtnText = ctaMode === 'fixed' ? 'Open Link' : 'Open Your Course Workbook';
  const buttonText = workbookButtonLabel || defaultBtnText;
  const primaryBtnHtml = student.workbookUrl
    ? `<a href="${escapeHtml_(student.workbookUrl)}" target="_blank" style="display:inline-block;background:${theme.accent};color:#ffffff;text-decoration:none;font-weight:600;font-size:13.5px;letter-spacing:0.1px;padding:11px 20px;border-radius:7px;">${escapeHtml_(buttonText)} &rarr;</a>`
    : '';
  const secondaryHtml = secondaryLinkUrl
    ? `<a href="${escapeHtml_(secondaryLinkUrl)}" target="_blank" style="display:inline-block;${
        primaryBtnHtml ? 'margin-left:14px;' : ''
      }margin-top:6px;color:${theme.accent};text-decoration:none;font-weight:600;font-size:13.5px;border-bottom:1px solid ${theme.calloutBorder};padding-bottom:1px;">${escapeHtml_(
        secondaryLinkLabel || 'Book Office Hours'
      )} &rarr;</a>`
    : '';
  const workbookButtonHtml =
    primaryBtnHtml || secondaryHtml
      ? `<div style="margin:20px 0 22px 0;">${primaryBtnHtml}${secondaryHtml}</div>`
      : '';

  const colorSchemeHead = `<head>
    <meta name="color-scheme" content="light only">
    <meta name="supported-color-schemes" content="light only">
  </head>`;

  const hasBodyAboveClosing = Boolean(introHtml || tablesHtml || workbookButtonHtml);
  const closingSectionHtml = closingHtml
    ? hasBodyAboveClosing
      ? `<div style="margin-top:20px;">${closingHtml}</div>`
      : closingHtml
    : '';

  if (emailStyle === 'minimal') {
    const eyebrowHtml = courseLabel
      ? `<div style="font-size:11px;font-weight:700;letter-spacing:0.8px;text-transform:uppercase;color:${theme.accent};margin-bottom:12px;">${escapeHtml_(
          courseLabel
        )}</div>`
      : '';
    const footerHtml = footerText
      ? `<div style="padding:14px 28px;background:#f8fafc;font-size:12px;color:#64748b;line-height:1.45;">${escapeHtml_(
          footerText
        )}</div>`
      : '';

    return `<!DOCTYPE html>
<html>
  ${colorSchemeHead}
  <body style="margin:0;padding:0;background:#f1f5f9;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;color:#1e293b;">
    ${preheaderHtml}
    <div style="background:#f1f5f9;padding:24px 12px;">
      <div style="max-width:620px;margin:0 auto;background:#ffffff;border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;">
        <div style="padding:26px 28px;font-size:14.5px;line-height:1.65;color:#1e293b;">
          ${testBanner}
          ${eyebrowHtml}
          ${introHtml}
          ${tablesHtml}
          ${workbookButtonHtml}
          ${closingSectionHtml}
        </div>
        ${footerHtml}
      </div>
    </div>
  </body>
</html>`;
  }

  // Default: Refined Card with Header
  const eyebrowHtml = courseLabel
    ? `<div style="font-size:11px;font-weight:700;letter-spacing:0.8px;text-transform:uppercase;color:${theme.accent};margin-bottom:5px;">${escapeHtml_(
        courseLabel
      )}</div>`
    : '';
  const footerHtml = footerText
    ? `<div style="padding:14px 28px;background:#f8fafc;font-size:12px;color:#64748b;line-height:1.45;">${escapeHtml_(
        footerText
      )}</div>`
    : '';

  return `<!DOCTYPE html>
<html>
  <body style="margin:0;padding:0;background:#f1f5f9;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Arial,sans-serif;color:#1e293b;">
    ${preheaderHtml}
    <div style="background:#f1f5f9;padding:24px 12px;">
      <div style="max-width:620px;margin:0 auto;background:#ffffff;border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;">
        <div style="height:4px;background:${theme.accent};font-size:0;line-height:0;">&nbsp;</div>
        <div style="padding:24px 28px 6px 28px;">
          ${eyebrowHtml}
          <div style="font-size:19px;font-weight:700;color:#0f172a;line-height:1.3;letter-spacing:-0.2px;">${escapeHtml_(
            subject
          )}</div>
        </div>
        <div style="padding:16px 28px 26px 28px;font-size:14.5px;line-height:1.65;color:#1e293b;">
          ${testBanner}
          ${introHtml}
          ${tablesHtml}
          ${workbookButtonHtml}
          ${closingSectionHtml}
        </div>
        ${footerHtml}
      </div>
    </div>
  </body>
</html>`;
}

/**
 * Renders one or more table sections as either separate titled HTML tables (default)
 * or a single combined table with shaded section divider rows. Returns "" when 0 sections.
 */
function renderEmailTablesHtml_(builtSections, tableLayout, enableStatusBadges, theme) {
  if (!builtSections || builtSections.length === 0) return '';
  const t = theme || getEmailAccentTheme_('navy');

  if (tableLayout === 'sectioned' && builtSections.length > 1) {
    return renderUnifiedSectionedTableHtml_(builtSections, enableStatusBadges, t);
  }

  return builtSections
    .map(sec => {
      const headingHtml = sec.title
        ? `<h3 style="margin:22px 0 8px 0;font-size:14px;font-weight:700;letter-spacing:0.2px;color:${t.accent};">${escapeHtml_(
            sec.title
          )}</h3>`
        : '';
      return headingHtml + renderSingleTableHtml_(sec.structure, sec.rows, enableStatusBadges);
    })
    .join('');
}

function renderSingleTableHtml_(structure, rows, enableStatusBadges) {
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
        `<th style="text-align:left;padding:10px 14px;background:#f8fafc;color:#475569;font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:0.5px;border-bottom:2px solid #e2e8f0;${
          idx === 0 || compactColFlags[idx - 1] ? 'white-space:nowrap;' : ''
        }">${escapeHtml_(h)}</th>`
    )
    .join('');

  const bodyRowsHtml =
    rows.length > 0
      ? rows
          .map((r, rIdx) => {
            const bg = rIdx % 2 === 1 ? '#fafbfc' : '#ffffff';
            const borderBottom = rIdx < rows.length - 1 ? 'border-bottom:1px solid #eef2f6;' : '';
            const itemCell = `<td style="padding:11px 14px;${borderBottom}font-weight:600;color:#0f172a;vertical-align:top;white-space:nowrap;">${escapeHtml_(
              r.item
            )}</td>`;
            const valCells = r.values
              .map((v, cIdx) => {
                const nowrap = compactColFlags[cIdx] ? 'white-space:nowrap;' : '';
                const display = formatStatusCellHtml_(v, enableStatusBadges);
                return `<td style="padding:11px 14px;${borderBottom}color:#334155;vertical-align:top;${nowrap}">${display}</td>`;
              })
              .join('');
            return `<tr style="background:${bg};">${itemCell}${valCells}</tr>`;
          })
          .join('')
      : `<tr><td colspan="${1 + structure.valueColumns.length}" style="padding:12px 14px;color:#64748b;font-style:italic;">No recorded items to display.</td></tr>`;

  return `<div style="border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;margin:8px 0 20px 0;">
    <table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;font-size:13.5px;">
      <thead>
        <tr>${headersHtml}</tr>
      </thead>
      <tbody>
        ${bodyRowsHtml}
      </tbody>
    </table>
  </div>`;
}

function renderUnifiedSectionedTableHtml_(builtSections, enableStatusBadges, theme) {
  const t = theme || getEmailAccentTheme_('navy');
  const unifiedCols = [];
  builtSections.forEach(sec => {
    sec.structure.valueColumns.forEach(c => {
      if (!unifiedCols.includes(c)) unifiedCols.push(c);
    });
  });

  const itemHeader = builtSections[0].structure.itemHeaderLabel || 'Item';
  const totalCols = 1 + unifiedCols.length;
  const headersHtml = [itemHeader, ...unifiedCols]
    .map(
      (h, idx) =>
        `<th style="text-align:left;padding:10px 14px;background:#f8fafc;color:#475569;font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:0.5px;border-bottom:2px solid #e2e8f0;${
          idx === 0 ? 'white-space:nowrap;' : ''
        }">${escapeHtml_(h)}</th>`
    )
    .join('');

  const bodyParts = [];
  builtSections.forEach((sec, secIdx) => {
    if (sec.title) {
      bodyParts.push(
        `<tr style="background:${t.tint};"><td colspan="${totalCols}" style="padding:8px 14px;border-bottom:1px solid #e2e8f0;font-weight:700;color:${t.accent};font-size:12.5px;letter-spacing:0.2px;">${escapeHtml_(
          sec.title
        )}</td></tr>`
      );
    }

    sec.rows.forEach((r, rIdx) => {
      const bg = rIdx % 2 === 1 ? '#fafbfc' : '#ffffff';
      const isVeryLast = secIdx === builtSections.length - 1 && rIdx === sec.rows.length - 1;
      const borderBottom = isVeryLast ? '' : 'border-bottom:1px solid #eef2f6;';
      const itemCell = `<td style="padding:11px 14px;${borderBottom}font-weight:600;color:#0f172a;vertical-align:top;white-space:nowrap;">${escapeHtml_(
        r.item
      )}</td>`;
      const valCells = unifiedCols
        .map(colName => {
          const secColIdx = sec.structure.valueColumns.indexOf(colName);
          const v = secColIdx !== -1 ? r.values[secColIdx] : '';
          return `<td style="padding:11px 14px;${borderBottom}color:#334155;vertical-align:top;">${formatStatusCellHtml_(
            v,
            enableStatusBadges
          )}</td>`;
        })
        .join('');
      bodyParts.push(`<tr style="background:${bg};">${itemCell}${valCells}</tr>`);
    });
  });

  return `<div style="border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;margin:14px 0 20px 0;">
    <table role="presentation" cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;font-size:13.5px;">
      <thead>
        <tr>${headersHtml}</tr>
      </thead>
      <tbody>
        ${bodyParts.join('')}
      </tbody>
    </table>
  </div>`;
}

function renderProgressEmailText_({
  introText,
  closingText,
  builtSections,
  isTest,
  toHeader,
  workbookButtonLabel,
  secondaryLinkUrl,
  secondaryLinkLabel,
  student,
}) {
  const lines = [];
  if (isTest) {
    lines.push(`[TEST PREVIEW — Row ${student.row} | To: ${toHeader}]`);
    lines.push('');
  }
  if (introText) {
    lines.push(introText);
    lines.push('');
  }

  (builtSections || []).forEach(sec => {
    if (sec.title) {
      lines.push(`=== ${sec.title} ===`);
    }
    const headerLine = [sec.structure.itemHeaderLabel, ...sec.structure.valueColumns].join(' | ');
    lines.push(headerLine);
    lines.push('-'.repeat(Math.min(72, Math.max(20, headerLine.length))));
    sec.rows.forEach(r => {
      const vals = r.values.map(v => (v ? v.replace(/\r?\n/g, ' ') : '—'));
      lines.push([r.item, ...vals].join(' | '));
    });
    lines.push('');
  });

  if (student.workbookUrl) {
    lines.push(`${workbookButtonLabel || 'Course Workbook'}: ${student.workbookUrl}`);
    lines.push('');
  }
  if (secondaryLinkUrl) {
    lines.push(`${secondaryLinkLabel || 'Link'}: ${secondaryLinkUrl}`);
    lines.push('');
  }

  if (closingText) {
    lines.push(closingText);
  }
  return lines.join('\n').trim();
}

/**
 * Replaces built-in placeholders (`<Name>`, `<FirstName>`, `<WorkbookUrl>`) and
 * sheet-column placeholders (`{{Column Name}}` or `{{Col:K}}`) with student values.
 */
function applyEmailPlaceholders_(text, student, headers) {
  const parsed =
    student && student.firstName
      ? { displayName: student.name || 'Student', firstName: student.firstName }
      : parseStudentName_(student ? student.name : '', true);

  let out = String(text || '')
    .replace(/<Name>/gi, parsed.displayName)
    .replace(/<FirstName>/gi, parsed.firstName)
    .replace(/<WorkbookUrl>/gi, (student && student.workbookUrl) || '');

  out = out.replace(/\{\{([^}]+)\}\}/g, (match, token) => {
    const key = String(token || '').trim();
    const lower = key.toLowerCase();
    if (lower === 'name') return parsed.displayName;
    if (lower === 'firstname') return parsed.firstName;
    if (lower === 'workbookurl') return (student && student.workbookUrl) || '';

    // Explicit Central Roster prefix: {{Roster:GitHub}} or {{Roster:Section}}
    const rosterPrefix = key.match(/^roster\s*:\s*(.+)$/i);
    if (rosterPrefix && student && Array.isArray(student.rosterValues) && Array.isArray(student.rosterHeaders)) {
      const rIdx = resolveHeaderTokenIndex_(rosterPrefix[1], student.rosterHeaders);
      if (rIdx !== -1) return String(student.rosterValues[rIdx] || '').trim();
      return match;
    }

    const idx = resolveHeaderTokenIndex_(key, headers);
    if (idx !== -1 && student && Array.isArray(student.rowValues)) {
      return String(student.rowValues[idx] || '').trim();
    }

    // Fallback to Central Roster headers if column isn't on the active sheet
    if (student && Array.isArray(student.rosterValues) && Array.isArray(student.rosterHeaders)) {
      const rIdx = resolveHeaderTokenIndex_(key, student.rosterHeaders);
      if (rIdx !== -1) return String(student.rosterValues[rIdx] || '').trim();
    }
    return match;
  });

  return out;
}

/**
 * Renders inline Markdown formatting (`**bold**`, `*italic*`, `~~strike~~`, `` `code` ``,
 * and `[label](https://...)` links) into safe, email-client-compatible inline HTML.
 * Escapes all raw HTML first so student text like `Nice <work>!` is never treated as markup.
 */
function renderMarkdownInlineHtml_(text) {
  const codeTokens = [];
  // Extract inline `code` spans first so Markdown markers inside them are left untouched
  let working = String(text || '').replace(/`([^`\r\n]+)`/g, (_m, code) => {
    const idx = codeTokens.length;
    codeTokens.push(
      `<code style="background:#f1f3f4;padding:1px 4px;border-radius:3px;font-family:ui-monospace,SFMono-Regular,Consolas,monospace;font-size:12.5px;">${escapeHtml_(
        code
      )}</code>`
    );
    return `\u0000CODE${idx}\u0000`;
  });

  // Extract [label](url) links before escaping so & in URLs is escaped cleanly once
  const linkTokens = [];
  working = working.replace(/\[([^\]\r\n]+)\]\((https?:\/\/[^\s)]+|mailto:[^\s)]+)\)/g, (_m, label, url) => {
    const idx = linkTokens.length;
    linkTokens.push({ label: label, url: url });
    return `\u0000LINK${idx}\u0000`;
  });

  let html = escapeHtml_(working);

  // Bold + italic, bold, italic, strikethrough
  html = html.replace(/\*\*\*([^\s*](?:[^*]*?[^\s*])?)\*\*\*/g, '<strong><em>$1</em></strong>');
  html = html.replace(/\*\*([^\s*](?:[^*]*?[^\s*])?)\*\*/g, '<strong>$1</strong>');
  html = html.replace(/(^|[\s(>])__([^\s_](?:[^_]*?[^\s_])?)__(?=$|[\s.,;:!?<)])/g, '$1<strong>$2</strong>');
  html = html.replace(/\*([^\s*](?:[^*]*?[^\s*])?)\*/g, '<em>$1</em>');
  html = html.replace(/(^|[\s(>])_([^\s_](?:[^_]*?[^\s_])?)_(?=$|[\s.,;:!?<)])/g, '$1<em>$2</em>');
  html = html.replace(/~~([^\s~](?:[^~]*?[^\s~])?)~~/g, '<s>$1</s>');

  // Restore links (allowing inline bold/italic inside the link label too)
  html = html.replace(/\u0000LINK(\d+)\u0000/g, (_m, idxStr) => {
    const link = linkTokens[Number(idxStr)];
    if (!link) return '';
    const inner = renderMarkdownInlineHtml_(link.label);
    return `<a href="${escapeHtml_(link.url)}" target="_blank" style="color:#1a73e8;text-decoration:underline;">${inner}</a>`;
  });

  // Restore code spans
  html = html.replace(/\u0000CODE(\d+)\u0000/g, (_m, idxStr) => codeTokens[Number(idxStr)] || '');

  return html;
}

/**
 * Renders a Markdown text block (supporting headings, bullet/numbered lists,
 * blockquotes, horizontal rules, and paragraphs) into inline-styled HTML.
 */
function renderMarkdownBlockHtml_(blockText, opts) {
  const compact = Boolean(opts && opts.compact);
  const lines = String(blockText || '').split(/\r?\n/);
  const nodes = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];
    const trimmed = line.trim();
    if (!trimmed) {
      i++;
      continue;
    }

    // Horizontal rule
    if (/^(?:---+|\*\*\*+|___+)$/.test(trimmed)) {
      nodes.push({ type: 'hr' });
      i++;
      continue;
    }

    // Heading (#, ##, ###)
    const headingMatch = trimmed.match(/^(#{1,3})\s+(.+)$/);
    if (headingMatch) {
      nodes.push({ type: 'heading', level: headingMatch[1].length, text: headingMatch[2].trim() });
      i++;
      continue;
    }

    // Unordered list (- item, * item, • item)
    if (/^(?:[-*•])\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^(?:[-*•])\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^(?:[-*•])\s+/, ''));
        i++;
      }
      nodes.push({ type: 'ul', items: items });
      continue;
    }

    // Ordered list (1. item, 2. item)
    if (/^\d+\.\s+/.test(trimmed)) {
      const items = [];
      while (i < lines.length && /^\d+\.\s+/.test(lines[i].trim())) {
        items.push(lines[i].trim().replace(/^\d+\.\s+/, ''));
        i++;
      }
      nodes.push({ type: 'ol', items: items });
      continue;
    }

    // Blockquote (> line)
    if (/^>\s?/.test(trimmed)) {
      const quoteLines = [];
      while (i < lines.length && /^>\s?/.test(lines[i].trim())) {
        quoteLines.push(lines[i].trim().replace(/^>\s?/, ''));
        i++;
      }
      nodes.push({ type: 'quote', lines: quoteLines });
      continue;
    }

    // Regular paragraph (consume until next block syntax)
    const paraLines = [];
    while (i < lines.length) {
      const cur = lines[i].trim();
      if (
        !cur ||
        /^(?:---+|\*\*\*+|___+)$/.test(cur) ||
        /^#{1,3}\s+/.test(cur) ||
        /^(?:[-*•])\s+/.test(cur) ||
        /^\d+\.\s+/.test(cur) ||
        /^>\s?/.test(cur)
      ) {
        break;
      }
      paraLines.push(cur);
      i++;
    }
    if (paraLines.length > 0) {
      nodes.push({ type: 'p', lines: paraLines });
    }
  }

  return nodes
    .map((node, idx) => {
      const isLast = idx === nodes.length - 1;
      const mb = compact && isLast ? '0' : compact ? '8px' : '12px';

      if (node.type === 'hr') {
        return `<hr style="border:none;border-top:1px solid #dadce0;margin:14px 0;">`;
      }
      if (node.type === 'heading') {
        const sizes = { 1: '17px', 2: '15.5px', 3: '14.5px' };
        const tag = node.level === 1 ? 'h2' : node.level === 2 ? 'h3' : 'h4';
        return `<${tag} style="margin:0 0 ${compact && isLast ? '0' : '8px'} 0;font-size:${sizes[node.level]};font-weight:700;color:#1f3a5f;line-height:1.3;">${renderMarkdownInlineHtml_(
          node.text
        )}</${tag}>`;
      }
      if (node.type === 'ul' || node.type === 'ol') {
        const tag = node.type;
        const itemsHtml = node.items
          .map(
            (it, itemIdx) =>
              `<li style="margin:0 0 ${itemIdx < node.items.length - 1 ? '4px' : '0'} 0;">${renderMarkdownInlineHtml_(
                it
              )}</li>`
          )
          .join('');
        return `<${tag} style="margin:0 0 ${mb} 0;padding-left:20px;">${itemsHtml}</${tag}>`;
      }
      if (node.type === 'quote') {
        const inner = node.lines.map(renderMarkdownInlineHtml_).join('<br>');
        return `<blockquote style="margin:0 0 ${mb} 0;padding:8px 12px;border-left:3px solid #dadce0;color:#5f6368;background:#f8f9fa;border-radius:0 4px 4px 0;">${inner}</blockquote>`;
      }
      const paraHtml = node.lines.map(renderMarkdownInlineHtml_).join('<br>');
      return `<p style="margin:0 0 ${mb} 0;">${paraHtml}</p>`;
    })
    .join('');
}

/**
 * Renders message text (with Markdown support) into HTML blocks, optionally styling
 * standalone `{{Column}}` blocks as shaded left-accent callout boxes when `calloutStyle` is enabled.
 */
function renderMessageBlocksHtml_(rawText, student, headers, calloutStyle, theme) {
  const trimmed = String(rawText || '').trim();
  if (!trimmed) return '';
  const t = theme || getEmailAccentTheme_('navy');

  const blocks = trimmed.split(/\r?\n\r?\n+/);
  return blocks
    .map(block => {
      const cleanBlock = block.trim();
      if (!cleanBlock) return '';

      // Standalone {{Column}} block -> shaded callout box when calloutStyle is enabled
      const standaloneMatch = calloutStyle ? cleanBlock.match(/^\{\{([^}]+)\}\}$/) : null;
      if (standaloneMatch) {
        const idx = resolveHeaderTokenIndex_(standaloneMatch[1], headers);
        if (idx !== -1 && student && Array.isArray(student.rowValues)) {
          const cellVal = String(student.rowValues[idx] || '').trim();
          if (!cellVal) return ''; // Omit empty callout card cleanly
          const cellBlocks = cellVal.split(/\r?\n\r?\n+/).filter(p => p.trim());
          const innerHtml = cellBlocks
            .map((p, i, arr) => renderMarkdownBlockHtml_(p.trim(), { compact: i === arr.length - 1 }))
            .join('');
          return `<div style="background:${t.calloutBg};border-left:4px solid ${t.accent};border-radius:0 7px 7px 0;padding:13px 16px;margin:16px 0;color:#1e293b;font-size:14px;line-height:1.6;">${innerHtml}</div>`;
        }
      }

      const resolved = applyEmailPlaceholders_(cleanBlock, student, headers).trim();
      if (!resolved) return '';
      return renderMarkdownBlockHtml_(resolved, { compact: false });
    })
    .filter(Boolean)
    .join('');
}

/**
 * Classifies compact status/percentage text into a subtle visual badge tier
 * ('positive' | 'partial' | 'attention' | null) for scannable progress tables.
 */
function classifyStatusBadge_(rawValue) {
  const v = String(rawValue || '').trim();
  if (!v || v.length > 32 || v.includes('\n')) return null;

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
 * Normalizes badge settings (supports modern `badgeMode` + `customBadgeRules`
 * as well as legacy boolean `enableStatusBadges`).
 */
function resolveBadgeConfig_(options) {
  const opts = options || {};
  let mode = opts.badgeMode;
  if (mode !== 'off' && mode !== 'builtin' && mode !== 'custom') {
    mode = opts.enableStatusBadges === false ? 'off' : 'builtin';
  }
  return {
    mode: mode,
    rules: {
      positive: String(opts.badgeGreen || '').trim(),
      partial: String(opts.badgeAmber || '').trim(),
      attention: String(opts.badgeRed || '').trim(),
    },
  };
}

/**
 * Matches a cell value against a comma-separated list of custom badge tokens.
 * Supports exact text (case-insensitive), comparisons (`>=90%`, `<50%`, `>=3`),
 * and inclusive ranges (`50-89%`, `2-3`).
 */
function matchesCustomBadgeRuleList_(rawValue, ruleListStr) {
  const list = String(ruleListStr || '').trim();
  if (!list) return false;

  const v = String(rawValue || '').trim();
  const vLower = v.toLowerCase();
  const numMatch = v.match(/^(-?\d+(?:\.\d+)?)\s*(%)?$/);
  const hasNum = Boolean(numMatch);
  const numVal = hasNum ? parseFloat(numMatch[1]) : NaN;
  const isPctVal = Boolean(numMatch && numMatch[2]);

  const tokens = list.split(',').map(t => t.trim()).filter(Boolean);
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];

    // Range: e.g. "50-89%", "50%–89%", "2-3"
    const rangeMatch = tok.match(/^(-?\d+(?:\.\d+)?)\s*(%)?\s*[-–]\s*(-?\d+(?:\.\d+)?)\s*(%)?$/);
    if (rangeMatch) {
      const ruleIsPct = Boolean(rangeMatch[2] || rangeMatch[4]);
      if (hasNum && (!ruleIsPct || isPctVal)) {
        const min = parseFloat(rangeMatch[1]);
        const max = parseFloat(rangeMatch[3]);
        if (numVal >= min && numVal <= max) return true;
      }
      continue;
    }

    // Comparison: e.g. ">=90%", "<50%", ">=3", "<2"
    const cmpMatch = tok.match(/^(>=|<=|>|<|=)\s*(-?\d+(?:\.\d+)?)\s*(%)?$/);
    if (cmpMatch) {
      const ruleIsPct = Boolean(cmpMatch[3]);
      if (hasNum && (!ruleIsPct || isPctVal)) {
        const op = cmpMatch[1];
        const target = parseFloat(cmpMatch[2]);
        if (op === '>=' && numVal >= target) return true;
        if (op === '<=' && numVal <= target) return true;
        if (op === '>' && numVal > target) return true;
        if (op === '<' && numVal < target) return true;
        if (op === '=' && numVal === target) return true;
      }
      continue;
    }

    // Exact text match (case-insensitive)
    if (vLower === tok.toLowerCase()) return true;
  }

  return false;
}

function classifyCustomBadge_(rawValue, rules) {
  const v = String(rawValue || '').trim();
  if (!v || v.length > 48 || v.includes('\n')) return null;
  const r = rules || {};
  if (matchesCustomBadgeRuleList_(v, r.positive)) return 'positive';
  if (matchesCustomBadgeRuleList_(v, r.partial)) return 'partial';
  if (matchesCustomBadgeRuleList_(v, r.attention)) return 'attention';
  return null;
}

/**
 * Formats a table cell value as HTML, optionally rendering a subtle pill badge
 * using built-in rules or custom instructor-defined rules.
 */
function formatStatusCellHtml_(rawValue, badgeConfig) {
  const v = String(rawValue || '').trim();
  if (!v) return '<span style="color:#9aa0a6;">&mdash;</span>';

  let tier = null;
  if (badgeConfig === true) {
    tier = classifyStatusBadge_(v);
  } else if (badgeConfig && typeof badgeConfig === 'object') {
    if (badgeConfig.mode === 'custom') {
      tier = classifyCustomBadge_(v, badgeConfig.rules);
    } else if (badgeConfig.mode !== 'off') {
      tier = classifyStatusBadge_(v);
    }
  }

  if (tier) {
    const styles = {
      positive: 'background:#e6f4ea;color:#137333;border:1px solid #ceead6;',
      partial: 'background:#fef7e0;color:#b06000;border:1px solid #fde293;',
      attention: 'background:#fce8e6;color:#c5221f;border:1px solid #fad2cf;',
    };
    return `<span style="display:inline-block;padding:2px 8px;border-radius:12px;font-size:12px;font-weight:600;${styles[tier]}">${escapeHtml_(v)}</span>`;
  }

  return escapeHtml_(v).replace(/\r?\n/g, '<br>');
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
