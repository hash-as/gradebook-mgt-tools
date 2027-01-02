/**
 * Student 360° Profile Manager
 *
 * Aggregates everything recorded about a single student across selected tabs
 * of the master course workbook in one fast modal view (with tab selection,
 * blank-field filtering, search, copyable summary, and jump-to-row navigation).
 */

const STUDENT_PROFILE_SETTINGS_KEY_ = 'STUDENT_PROFILE_SETTINGS';

/**
 * Opens the Student 360° Profile modal dialog inside Google Sheets.
 */
function showStudentProfileModal() {
  const html = HtmlService.createHtmlOutputFromFile('StudentProfileModal')
    .setWidth(980)
    .setHeight(660);
  SpreadsheetApp.getUi().showModalDialog(html, 'Student 360° Profile');
  return { opened: true };
}

/**
 * Reads saved Student Profile preferences from DocumentProperties.
 */
function getSavedStudentProfileSettings_() {
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(STUDENT_PROFILE_SETTINGS_KEY_);
    if (!raw) return {};
    return JSON.parse(raw) || {};
  } catch (_) {
    return {};
  }
}

/**
 * Saves Student Profile preferences (selected tabs & display toggles) to DocumentProperties.
 */
function saveStudentProfileSettings_(prefs) {
  try {
    PropertiesService.getDocumentProperties().setProperty(
      STUDENT_PROFILE_SETTINGS_KEY_,
      JSON.stringify(prefs || {})
    );
  } catch (_) {}
}

/**
 * Normalizes a student name with parenthetical preferred names removed so
 * "Jane (Janie) Doe" and "Jane Doe" still match across tabs.
 */
function normalizeBaseStudentName_(name) {
  return String(name || '')
    .replace(/\([^)]*\)/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/**
 * Detects header row index (0-based) and Name / Email / Workbook column indices (0-based)
 * for a sheet from its preloaded display values matrix.
 */
function detectProfileSheetLayout_(sheetName, values, courseDefaults) {
  if (!Array.isArray(values) || values.length === 0) {
    return { headerRowIdx: 0, nameColIdx: 0, emailColIdx: -1, workbookColIdx: -1 };
  }

  const defs = courseDefaults || {};
  const rosterName = String(defs.rosterSheetName || '').trim();
  if (rosterName && sheetName === rosterName) {
    const hdrIdx = Math.min(values.length - 1, Math.max(0, (parseInt(defs.rosterHeaderRow, 10) || 1) - 1));
    const nCol = Math.max(0, (letterToColumn(defs.rosterNameCol || 'A') || 1) - 1);
    const eCol = defs.rosterEmailCol ? (letterToColumn(defs.rosterEmailCol) || 0) - 1 : -1;
    const wCol = defs.rosterWorkbookCol ? (letterToColumn(defs.rosterWorkbookCol) || 0) - 1 : -1;
    return { headerRowIdx: hdrIdx, nameColIdx: nCol, emailColIdx: eCol, workbookColIdx: wCol };
  }

  const maxScan = Math.min(3, values.length);
  let bestRowIdx = 0;
  let bestScore = -1;

  for (let r = 0; r < maxScan; r++) {
    const row = values[r] || [];
    let score = 0;
    let nonEmpty = 0;
    for (let c = 0; c < row.length; c++) {
      const h = String(row[c] || '').trim();
      if (!h) continue;
      nonEmpty++;
      if (/^(?:student\s*)?name$|^student$/i.test(h)) score += 10;
      else if (/\bname\b|\bstudent\b/i.test(h) && !/file|sheet|tab|workbook/i.test(h)) score += 6;
      if (/e-?mail/i.test(h)) score += 5;
    }
    score += Math.min(nonEmpty, 5);
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
    }
  }

  const hdrRow = values[bestRowIdx] || [];
  let nameColIdx = -1;
  let fallbackNameColIdx = -1;
  let emailColIdx = -1;
  let workbookColIdx = -1;

  for (let c = 0; c < hdrRow.length; c++) {
    const h = String(hdrRow[c] || '').trim();
    if (!h) continue;
    if (nameColIdx === -1 && /^(?:student\s*)?name$|^student$/i.test(h)) {
      nameColIdx = c;
    } else if (
      fallbackNameColIdx === -1 &&
      /\bname\b|\bstudent\b/i.test(h) &&
      !/file|sheet|tab|workbook/i.test(h)
    ) {
      fallbackNameColIdx = c;
    }
    if (emailColIdx === -1 && /e-?mail/i.test(h)) {
      emailColIdx = c;
    }
    if (
      workbookColIdx === -1 &&
      /workbook|wkbk|tracker|sheet.*(?:id|url|link)|file.*(?:id|url|link)/i.test(h)
    ) {
      workbookColIdx = c;
    }
  }

  if (nameColIdx === -1) nameColIdx = fallbackNameColIdx !== -1 ? fallbackNameColIdx : 0;

  return {
    headerRowIdx: bestRowIdx,
    nameColIdx: nameColIdx,
    emailColIdx: emailColIdx,
    workbookColIdx: workbookColIdx,
  };
}

/**
 * Extracts a student list from a single sheet (used as fallback when Central Roster
 * is not configured).
 */
function loadStudentsFromSheet_(sheet, courseDefaults) {
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const layout = detectProfileSheetLayout_(sheet.getName(), values, courseDefaults);
  const startIdx = layout.headerRowIdx + 1;
  if (startIdx >= values.length) return [];

  const numDataRows = values.length - startIdx;
  const wbCol1Based = layout.workbookColIdx >= 0 ? layout.workbookColIdx + 1 : 0;
  const wbIds = wbCol1Based ? readColumnIds_(sheet, startIdx + 1, numDataRows, wbCol1Based, values.slice(startIdx)) : [];
  const wbUrls = wbCol1Based ? readColumnUrls_(sheet, startIdx + 1, numDataRows, wbCol1Based, values.slice(startIdx)) : [];

  const seen = {};
  const students = [];
  for (let i = 0; i < numDataRows; i++) {
    const rowArr = values[startIdx + i] || [];
    const name = String(rowArr[layout.nameColIdx] || '').trim();
    const key = normalizeRosterKey_(name);
    if (!key || seen[key]) continue;
    seen[key] = true;
    const email = layout.emailColIdx >= 0 ? String(rowArr[layout.emailColIdx] || '').trim() : '';
    const wbId = wbIds[i] || '';
    const wbUrl = wbUrls[i] || (wbId ? `https://docs.google.com/spreadsheets/d/${wbId}/edit` : '');
    students.push({
      name: name,
      email: email,
      workbookId: wbId,
      workbookUrl: wbUrl,
      row: startIdx + i + 1,
    });
  }
  return students;
}

/**
 * Loads the student list (preferring Central Roster, falling back to active sheet
 * or first non-hidden sheet with student rows).
 */
function loadProfileStudentList_(ss, courseDefaults) {
  let rosterMap = null;
  try {
    rosterMap = loadCentralRosterMap_(ss);
  } catch (_) {
    rosterMap = null;
  }

  if (rosterMap && rosterMap.byName) {
    const entries = Object.keys(rosterMap.byName)
      .map(k => rosterMap.byName[k])
      .filter(Boolean)
      .sort((a, b) => (a.row || 0) - (b.row || 0));
    if (entries.length > 0) {
      return {
        sourceSheetName: rosterMap.sheetName,
        students: entries.map(e => ({
          name: e.name,
          email: e.email || '',
          workbookId: e.workbookId || '',
          workbookUrl: e.workbookUrl || (e.workbookId ? `https://docs.google.com/spreadsheets/d/${e.workbookId}/edit` : ''),
          row: e.row,
        })),
      };
    }
  }

  const activeSheet = ss.getActiveSheet();
  if (activeSheet) {
    const fromActive = loadStudentsFromSheet_(activeSheet, courseDefaults);
    if (fromActive.length > 0) {
      return { sourceSheetName: activeSheet.getName(), students: fromActive };
    }
  }

  const sheets = ss.getSheets() || [];
  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (typeof sh.isSheetHidden === 'function' && sh.isSheetHidden()) continue;
    const list = loadStudentsFromSheet_(sh, courseDefaults);
    if (list.length > 0) {
      return { sourceSheetName: sh.getName(), students: list };
    }
  }

  return { sourceSheetName: '', students: [] };
}

/**
 * Detects which student (if any) is on the user's currently active row in Google Sheets.
 */
function detectActiveRowStudentName_(ss, students, courseDefaults) {
  if (!students || students.length === 0) return '';
  try {
    const activeSheet = ss.getActiveSheet();
    if (!activeSheet) return '';
    const activeRange = activeSheet.getActiveRange();
    if (!activeRange) return '';
    const activeRow = activeRange.getRow();
    const lastRow = activeSheet.getLastRow();
    const lastCol = activeSheet.getLastColumn();
    if (activeRow < 2 || activeRow > lastRow || lastCol < 1) return '';

    const headerScanRows = Math.min(3, lastRow);
    const topValues = activeSheet.getRange(1, 1, headerScanRows, lastCol).getDisplayValues();
    const layout = detectProfileSheetLayout_(activeSheet.getName(), topValues, courseDefaults);
    if (activeRow <= layout.headerRowIdx + 1) return '';

    const rowVals = activeSheet.getRange(activeRow, 1, 1, lastCol).getDisplayValues()[0] || [];
    const candName = String(rowVals[layout.nameColIdx] || '').trim();
    const candEmail = layout.emailColIdx >= 0 ? String(rowVals[layout.emailColIdx] || '').trim().toLowerCase() : '';
    const candKey = normalizeRosterKey_(candName);
    const candBase = normalizeBaseStudentName_(candName);

    if (candKey) {
      const exact = students.find(s => normalizeRosterKey_(s.name) === candKey);
      if (exact) return exact.name;
    }
    if (candEmail) {
      const byEmail = students.find(s => String(s.email || '').trim().toLowerCase() === candEmail);
      if (byEmail) return byEmail.name;
    }
    if (candBase) {
      const byBase = students.find(s => normalizeBaseStudentName_(s.name) === candBase);
      if (byBase) return byBase.name;
    }
  } catch (_) {}
  return '';
}

/**
 * Bootstrap endpoint for StudentProfileModal.html: returns tabs, students,
 * saved preferences, and the auto-detected active student.
 */
function getStudentProfileBootstrap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let courseDefaults = {};
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('COURSE_DEFAULTS');
    courseDefaults = raw ? JSON.parse(raw) : {};
  } catch (_) {}

  const saved = getSavedStudentProfileSettings_();
  const sheets = ss.getSheets() || [];
  const tabs = sheets.map(s => ({
    name: s.getName(),
    gid: s.getSheetId(),
    lastRow: s.getLastRow(),
    lastCol: s.getLastColumn(),
    hidden: typeof s.isSheetHidden === 'function' ? s.isSheetHidden() : false,
    tabColor: typeof s.getTabColor === 'function' ? s.getTabColor() || '' : '',
  }));

  const existingTabSet = {};
  tabs.forEach(t => {
    existingTabSet[t.name] = true;
  });

  const defaultVisibleTabs = tabs.filter(t => !t.hidden).map(t => t.name);
  let selectedTabs = Array.isArray(saved.selectedTabs)
    ? saved.selectedTabs.filter(name => existingTabSet[name])
    : [];
  if (selectedTabs.length === 0) {
    selectedTabs = defaultVisibleTabs.length > 0 ? defaultVisibleTabs : tabs.map(t => t.name);
  }

  const loaded = loadProfileStudentList_(ss, courseDefaults);
  const detectedName = detectActiveRowStudentName_(ss, loaded.students, courseDefaults);
  const initialStudentName = detectedName || (loaded.students[0] ? loaded.students[0].name : '');

  return {
    spreadsheetName: typeof ss.getName === 'function' ? ss.getName() : 'Workbook',
    spreadsheetUrl: typeof ss.getUrl === 'function' ? ss.getUrl() : '',
    activeSheetName: ss.getActiveSheet() ? ss.getActiveSheet().getName() : '',
    rosterSourceSheet: loaded.sourceSheetName,
    tabs: tabs,
    students: loaded.students,
    initialStudentName: initialStudentName,
    selectedTabs: selectedTabs,
    hideBlankFields: saved.hideBlankFields !== false,
    includeHiddenTabs: Boolean(saved.includeHiddenTabs),
  };
}

/**
 * Extracts a clickable URL from a RichTextValue or plain cell display text.
 */
function extractCellLinkUrl_(richTextVal, displayText) {
  if (richTextVal) {
    try {
      if (typeof richTextVal.getLinkUrl === 'function' && richTextVal.getLinkUrl()) {
        return richTextVal.getLinkUrl();
      }
      if (typeof richTextVal.getRuns === 'function') {
        const runs = richTextVal.getRuns() || [];
        for (let i = 0; i < runs.length; i++) {
          const u = runs[i] && typeof runs[i].getLinkUrl === 'function' ? runs[i].getLinkUrl() : '';
          if (u) return u;
        }
      }
    } catch (_) {}
  }
  const m = String(displayText || '').match(/https?:\/\/[^\s<>"]+/i);
  return m ? m[0] : '';
}

/**
 * Aggregates all matching rows and fields for a single student across the requested tabs.
 *
 * @param {{
 *   studentName: string,
 *   studentEmail?: string,
 *   selectedTabs?: string[],
 *   hideBlankFields?: boolean,
 *   includeHiddenTabs?: boolean,
 *   savePrefs?: boolean
 * }} payload
 */
function getStudentProfileData(payload) {
  const opts = payload || {};
  const studentName = String(opts.studentName || '').trim();
  if (!studentName) throw new Error('Select a student to view their profile.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let courseDefaults = {};
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('COURSE_DEFAULTS');
    courseDefaults = raw ? JSON.parse(raw) : {};
  } catch (_) {}

  // Resolve student email & workbook link from Central Roster if available
  let studentEmail = String(opts.studentEmail || '').trim();
  let workbookId = String(opts.workbookId || '').trim();
  let workbookUrl = String(opts.workbookUrl || '').trim();

  try {
    const rosterMap = loadCentralRosterMap_(ss);
    const entry = rosterMap ? lookupCentralRosterEntry_(rosterMap, studentName) : null;
    if (entry) {
      if (!studentEmail && entry.email) studentEmail = entry.email;
      if (!workbookId && entry.workbookId) workbookId = entry.workbookId;
      if (!workbookUrl && entry.workbookUrl) workbookUrl = entry.workbookUrl;
    }
  } catch (_) {}

  const sheets = ss.getSheets() || [];
  let selectedList = Array.isArray(opts.selectedTabs) ? opts.selectedTabs.filter(Boolean) : [];
  if (opts.savePrefs) {
    saveStudentProfileSettings_({
      selectedTabs: selectedList,
      hideBlankFields: opts.hideBlankFields !== false,
      includeHiddenTabs: Boolean(opts.includeHiddenTabs),
    });
  }

  const selectedSet = {};
  if (selectedList.length > 0) {
    selectedList.forEach(n => {
      selectedSet[n] = true;
    });
  } else {
    sheets.forEach(s => {
      const isHidden = typeof s.isSheetHidden === 'function' && s.isSheetHidden();
      if (!isHidden) selectedSet[s.getName()] = true;
    });
  }

  const targetNameKey = normalizeRosterKey_(studentName);
  const targetBaseName = normalizeBaseStudentName_(studentName);
  const targetEmailLower = studentEmail.toLowerCase();

  const tabResults = [];
  let matchedTabCount = 0;

  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    if (!selectedSet[sheetName]) return;

    const gid = sheet.getSheetId();
    const tabColor = typeof sheet.getTabColor === 'function' ? sheet.getTabColor() || '' : '';
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    if (lastRow < 2 || lastCol < 1) {
      tabResults.push({
        sheetName: sheetName,
        gid: gid,
        tabColor: tabColor,
        matched: false,
        matchCount: 0,
        rows: [],
      });
      return;
    }

    const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    const layout = detectProfileSheetLayout_(sheetName, values, courseDefaults);
    const headerVals = values[layout.headerRowIdx] || [];
    const dataStart = layout.headerRowIdx + 1;

    const matchedIndices = [];
    for (let r = dataStart; r < values.length; r++) {
      const rowArr = values[r] || [];
      const cellName = layout.nameColIdx >= 0 ? String(rowArr[layout.nameColIdx] || '').trim() : '';
      const cellEmail = layout.emailColIdx >= 0 ? String(rowArr[layout.emailColIdx] || '').trim().toLowerCase() : '';

      let isMatch = false;
      if (cellName && normalizeRosterKey_(cellName) === targetNameKey) {
        isMatch = true;
      } else if (targetEmailLower && cellEmail && cellEmail === targetEmailLower) {
        isMatch = true;
      } else if (targetBaseName && cellName && normalizeBaseStudentName_(cellName) === targetBaseName) {
        isMatch = true;
      }

      if (isMatch) {
        matchedIndices.push(r);
      }
    }

    if (matchedIndices.length === 0) {
      tabResults.push({
        sheetName: sheetName,
        gid: gid,
        tabColor: tabColor,
        matched: false,
        matchCount: 0,
        rows: [],
      });
      return;
    }

    matchedTabCount++;
    const rows = matchedIndices.map(rIdx => {
      const rowNum = rIdx + 1;
      const rowArr = values[rIdx] || [];
      let richRow = null;
      try {
        richRow = sheet.getRange(rowNum, 1, 1, lastCol).getRichTextValues()[0];
      } catch (_) {
        richRow = null;
      }

      // Opportunistically fill missing student email / workbook URL from matched rows
      if (!studentEmail && layout.emailColIdx >= 0) {
        const foundEmail = String(rowArr[layout.emailColIdx] || '').trim();
        if (foundEmail) studentEmail = foundEmail;
      }
      if (!workbookUrl && layout.workbookColIdx >= 0) {
        const wbCellText = String(rowArr[layout.workbookColIdx] || '').trim();
        const wbRich = richRow ? richRow[layout.workbookColIdx] : null;
        const foundId = resolveCellId_(wbCellText, wbRich, '');
        if (foundId) {
          workbookId = workbookId || foundId;
          workbookUrl = `https://docs.google.com/spreadsheets/d/${foundId}/edit`;
        }
      }

      const fields = [];
      for (let c = 0; c < lastCol; c++) {
        const rawHeader = String(headerVals[c] || '').trim();
        const value = String(rowArr[c] || '').trim();
        if (!rawHeader && !value) continue;

        const colLetter = columnToLetter_(c + 1);
        const header = rawHeader || `Column ${colLetter}`;
        const linkUrl = extractCellLinkUrl_(richRow ? richRow[c] : null, value);

        fields.push({
          colLetter: colLetter,
          header: header,
          value: value,
          linkUrl: linkUrl,
          isNameCol: c === layout.nameColIdx,
        });
      }

      return {
        rowNum: rowNum,
        fields: fields,
      };
    });

    tabResults.push({
      sheetName: sheetName,
      gid: gid,
      tabColor: tabColor,
      matched: true,
      matchCount: rows.length,
      rows: rows,
    });
  });

  if (!workbookUrl && workbookId) {
    workbookUrl = `https://docs.google.com/spreadsheets/d/${workbookId}/edit`;
  }

  return {
    student: {
      name: studentName,
      email: studentEmail,
      workbookId: workbookId,
      workbookUrl: workbookUrl,
    },
    tabs: tabResults,
    matchedTabCount: matchedTabCount,
    totalSelectedTabs: tabResults.length,
  };
}

/**
 * Activates a specific sheet and row in Google Sheets so the instructor can jump
 * straight to a student's entry from the Student 360° modal.
 */
function jumpToStudentRow(payload) {
  const opts = payload || {};
  const sheetName = String(opts.sheetName || '').trim();
  const rowNum = Math.max(1, parseInt(opts.rowNum, 10) || 1);
  if (!sheetName) throw new Error('Sheet name is required.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error(`Sheet "${sheetName}" not found.`);

  ss.setActiveSheet(sheet);
  const safeRow = Math.min(rowNum, Math.max(1, sheet.getMaxRows()));
  sheet.setActiveRange(sheet.getRange(safeRow, 1));
  return { ok: true, sheetName: sheetName, rowNum: safeRow };
}

/* ==================== PDF EXPORT ==================== */

function sanitizePdfAccentColor_(color) {
  const c = String(color || '').trim();
  return /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(c) ? c : '#1a73e8';
}

function sanitizePdfFileSegment_(name) {
  return (
    String(name || 'Student')
      .replace(/[^a-zA-Z0-9]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 60) || 'Student'
  );
}

function formatPdfMultilineValue_(text, linkUrl) {
  const escaped = escapeHtml_(text).replace(/\r?\n/g, '<br />');
  if (linkUrl && /^https?:\/\//i.test(String(linkUrl).trim())) {
    return `<a href="${escapeHtml_(linkUrl)}" style="color:#1a73e8;text-decoration:underline;">${escaped}</a>`;
  }
  return escaped;
}

/**
 * Builds print-optimized HTML (table-based CSS2.1 layout for Apps Script's HTML-to-PDF engine)
 * representing a student's 360° profile across selected tabs.
 */
function buildStudentProfilePdfHtml_(profileData, options) {
  const opts = options || {};
  const data = profileData || {};
  const student = data.student || {};
  const studentName = String(student.name || 'Student').trim();
  const studentEmail = String(student.email || '').trim();
  const workbookUrl = String(student.workbookUrl || '').trim();
  const spreadsheetName = String(opts.spreadsheetName || 'Course Workbook').trim();
  const exportedAt = String(opts.exportedAt || '').trim();
  const hideBlankFields = opts.hideBlankFields !== false;
  const fieldFilter = String(opts.fieldFilter || '').trim();
  const filterLower = fieldFilter.toLowerCase();

  const tabs = Array.isArray(data.tabs) ? data.tabs : [];
  const matchedTabs = tabs.filter(t => t && t.matched);
  const unmatchedTabs = tabs.filter(t => t && !t.matched);

  const sectionsHtml = [];
  let totalShownFields = 0;

  matchedTabs.forEach(tab => {
    const filteredRows = (tab.rows || []).map(rowObj => {
      const fields = (rowObj.fields || []).filter(f => {
        if (hideBlankFields && !String(f.value || '').trim()) return false;
        if (filterLower) {
          const hay = `${f.header || ''} ${f.value || ''} ${tab.sheetName || ''}`.toLowerCase();
          if (hay.indexOf(filterLower) === -1) return false;
        }
        return true;
      });
      return { rowNum: rowObj.rowNum, fields: fields };
    });

    const tabFieldCount = filteredRows.reduce((sum, r) => sum + r.fields.length, 0);
    if (filterLower && tabFieldCount === 0) return;
    totalShownFields += tabFieldCount;

    const accent = sanitizePdfAccentColor_(tab.tabColor);
    const firstRow = tab.rows && tab.rows[0] ? tab.rows[0].rowNum : 1;
    const rowBadge = tab.matchCount > 1 ? `${tab.matchCount} entries` : `Row ${firstRow}`;

    const entryBlocks = filteredRows
      .map((rObj, rIdx) => {
        const subHeader =
          tab.matchCount > 1
            ? `<div class="entry-bar">Entry ${rIdx + 1} &middot; Row ${rObj.rowNum}</div>`
            : '';

        if (rObj.fields.length === 0) {
          return `${subHeader}<div class="empty-note">No non-blank fields on this row.</div>`;
        }

        // Pair short fields into 2-column table rows; render long/multiline fields full-width
        const tableRows = [];
        let pendingShort = null;

        const flushShort = () => {
          if (!pendingShort) return;
          tableRows.push(
            `<tr class="field-row">` +
              `<td class="field-cell" style="width:50%;">${pendingShort}</td>` +
              `<td class="field-cell" style="width:50%;"></td>` +
            `</tr>`
          );
          pendingShort = null;
        };

        const renderFieldInner = (f, isWide) => {
          const val = String(f.value || '').trim();
          const valHtml = val
            ? formatPdfMultilineValue_(val, f.linkUrl)
            : '<span class="blank-val">(blank)</span>';
          const boxClass = isWide ? 'field-val wide-box' : 'field-val';
          return (
            `<div class="field-label">${escapeHtml_(f.header || '')} ` +
              `<span class="col-tag">${escapeHtml_(f.colLetter || '')}</span>` +
            `</div>` +
            `<div class="${boxClass}">${valHtml}</div>`
          );
        };

        rObj.fields.forEach(f => {
          const val = String(f.value || '').trim();
          const isWide = val.length > 75 || val.indexOf('\n') !== -1;
          if (isWide) {
            flushShort();
            tableRows.push(
              `<tr class="field-row">` +
                `<td class="field-cell" colspan="2">${renderFieldInner(f, true)}</td>` +
              `</tr>`
            );
          } else {
            const inner = renderFieldInner(f, false);
            if (pendingShort) {
              tableRows.push(
                `<tr class="field-row">` +
                  `<td class="field-cell" style="width:50%;">${pendingShort}</td>` +
                  `<td class="field-cell" style="width:50%;">${inner}</td>` +
                `</tr>`
              );
              pendingShort = null;
            } else {
              pendingShort = inner;
            }
          }
        });
        flushShort();

        return `${subHeader}<table class="fields-table" cellspacing="0" cellpadding="0">${tableRows.join('')}</table>`;
      })
      .join('');

    sectionsHtml.push(
      `<div class="tab-card" style="border-left: 4px solid ${accent};">` +
        `<table class="tab-header" cellspacing="0" cellpadding="0">` +
          `<tr>` +
            `<td class="tab-title">${escapeHtml_(tab.sheetName || '')}</td>` +
            `<td class="tab-meta">${escapeHtml_(rowBadge)} &middot; ${tabFieldCount} field${tabFieldCount === 1 ? '' : 's'}</td>` +
          `</tr>` +
        `</table>` +
        `<div class="tab-body">${entryBlocks}</div>` +
      `</div>`
    );
  });

  const metaParts = [];
  if (studentEmail) metaParts.push(escapeHtml_(studentEmail));
  if (workbookUrl && /^https?:\/\//i.test(workbookUrl)) {
    metaParts.push(`<a href="${escapeHtml_(workbookUrl)}" style="color:#bfdbfe;text-decoration:underline;">Open Student Workbook</a>`);
  }
  metaParts.push(`Matched ${matchedTabs.length} of ${tabs.length} selected tab${tabs.length === 1 ? '' : 's'}`);
  if (fieldFilter) {
    metaParts.push(`Filter: "${escapeHtml_(fieldFilter)}"`);
  }

  const bodyContent =
    sectionsHtml.length > 0
      ? sectionsHtml.join('\n')
      : `<div class="empty-card">No matching fields found for ${escapeHtml_(studentName)}.</div>`;

  const unmatchedFooter =
    unmatchedTabs.length > 0 && !filterLower
      ? `<div class="unmatched-box"><strong>Not found on ${unmatchedTabs.length} selected tab${unmatchedTabs.length === 1 ? '' : 's'}:</strong> ${unmatchedTabs
          .map(t => escapeHtml_(t.sheetName || ''))
          .join(', ')}</div>`
      : '';

  return `<!DOCTYPE html>
<html>
  <head>
    <meta charset="UTF-8" />
    <style>
      @page {
        size: letter;
        margin: 0.5in 0.55in;
      }
      body {
        font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif;
        font-size: 10pt;
        color: #1f2937;
        margin: 0;
        padding: 0;
        line-height: 1.4;
      }
      .report-header {
        width: 100%;
        background-color: #1f3a5f;
        color: #ffffff;
        border-radius: 6px;
        margin-bottom: 14px;
        border-collapse: collapse;
      }
      .report-header td {
        padding: 14px 16px;
      }
      .kicker {
        font-size: 8pt;
        text-transform: uppercase;
        letter-spacing: 0.8px;
        color: #cbd5e1;
        margin-bottom: 4px;
      }
      .student-name {
        font-size: 17pt;
        font-weight: bold;
        color: #ffffff;
        margin: 0 0 5px 0;
      }
      .meta-line {
        font-size: 9pt;
        color: #e2e8f0;
      }
      .tab-card {
        border: 1px solid #d8dee6;
        border-radius: 5px;
        margin-bottom: 12px;
        background-color: #ffffff;
      }
      .tab-header {
        width: 100%;
        background-color: #f1f5f9;
        border-bottom: 1px solid #e2e8f0;
        border-collapse: collapse;
        page-break-after: avoid;
      }
      .tab-title {
        padding: 7px 11px;
        font-size: 11pt;
        font-weight: bold;
        color: #0f172a;
      }
      .tab-meta {
        padding: 7px 11px;
        font-size: 8.5pt;
        color: #475569;
        text-align: right;
        white-space: nowrap;
      }
      .tab-body {
        padding: 8px 11px 10px 11px;
      }
      .entry-bar {
        font-size: 8.5pt;
        font-weight: bold;
        color: #334155;
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        padding: 3px 7px;
        margin: 8px 0 6px 0;
        page-break-after: avoid;
      }
      .fields-table {
        width: 100%;
        border-collapse: collapse;
        table-layout: fixed;
      }
      .field-row {
        page-break-inside: avoid;
      }
      .field-cell {
        vertical-align: top;
        padding: 5px 8px 6px 0;
        border-bottom: 1px solid #f1f5f9;
        word-wrap: break-word;
      }
      .field-label {
        font-size: 8pt;
        font-weight: bold;
        color: #64748b;
        margin-bottom: 2px;
      }
      .col-tag {
        font-weight: normal;
        color: #94a3b8;
        font-size: 7.5pt;
      }
      .field-val {
        font-size: 9.5pt;
        color: #0f172a;
      }
      .wide-box {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 4px;
        padding: 6px 8px;
      }
      .blank-val {
        color: #94a3b8;
        font-style: italic;
      }
      .empty-note,
      .empty-card {
        color: #64748b;
        font-style: italic;
        font-size: 9pt;
        padding: 6px 0;
      }
      .unmatched-box {
        margin-top: 10px;
        padding: 7px 10px;
        border: 1px dashed #cbd5e1;
        background-color: #f8fafc;
        font-size: 8.5pt;
        color: #64748b;
      }
      .report-footer {
        margin-top: 14px;
        font-size: 8pt;
        color: #94a3b8;
        text-align: right;
      }
    </style>
  </head>
  <body>
    <table class="report-header" cellspacing="0" cellpadding="0">
      <tr>
        <td>
          <div class="kicker">Student 360&#xb0; Profile &middot; ${escapeHtml_(spreadsheetName)}${exportedAt ? ` &middot; Exported ${escapeHtml_(exportedAt)}` : ''}</div>
          <div class="student-name">${escapeHtml_(studentName)}</div>
          <div class="meta-line">${metaParts.join(' &nbsp;&middot;&nbsp; ')}</div>
        </td>
      </tr>
    </table>
    ${bodyContent}
    ${unmatchedFooter}
    <div class="report-footer">${totalShownFields} field${totalShownFields === 1 ? '' : 's'} shown &middot; Generated by Workbook Tools</div>
  </body>
</html>`;
}

/**
 * Generates a formatted PDF of the student's 360° profile and returns it as a
 * base64-encoded download payload for StudentProfileModal.html.
 */
function exportStudentProfilePdf(payload) {
  const opts = payload || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const spreadsheetName = typeof ss.getName === 'function' ? ss.getName() : 'Course Workbook';

  const profileData =
    opts.profileData && opts.profileData.student && Array.isArray(opts.profileData.tabs)
      ? opts.profileData
      : getStudentProfileData(opts);

  const studentName = String((profileData.student && profileData.student.name) || opts.studentName || 'Student').trim();
  const now = new Date();
  const tz = typeof getWorkbookTimeZone_ === 'function' ? getWorkbookTimeZone_() : Session.getScriptTimeZone();
  const dateStamp =
    typeof Utilities !== 'undefined' && typeof Utilities.formatDate === 'function'
      ? Utilities.formatDate(now, tz, 'yyyy-MM-dd')
      : now.toISOString().slice(0, 10);
  const exportedAt =
    typeof formatTimestamp_ === 'function' ? formatTimestamp_(now) : now.toISOString().slice(0, 16).replace('T', ' ');

  const html = buildStudentProfilePdfHtml_(profileData, {
    spreadsheetName: spreadsheetName,
    exportedAt: exportedAt,
    hideBlankFields: opts.hideBlankFields !== false,
    fieldFilter: opts.fieldFilter || '',
  });

  const baseName = `Student_360_${sanitizePdfFileSegment_(studentName)}_${dateStamp}`;
  const fileName = `${baseName}.pdf`;
  const pdfBlob = Utilities.newBlob(html, 'text/html', `${baseName}.html`)
    .getAs('application/pdf')
    .setName(fileName);

  return {
    fileName: fileName,
    mimeType: 'application/pdf',
    base64: Utilities.base64Encode(pdfBlob.getBytes()),
  };
}
