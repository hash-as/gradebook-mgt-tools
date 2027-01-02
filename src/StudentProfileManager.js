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
