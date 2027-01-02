/**
 * Weekly Review Round-Trip Manager (Pull → Review Deck → Push Feedback)
 *
 * Designed for recurring weekly activities stored on ONE tab in each student's
 * workbook (one row per week, matched by Match Col + Week Label), where the
 * instructor pulls 1+ answer cells (e.g. Plan & Reflection) into separate
 * weekly columns on one master sheet, reviews them (in the sheet or in the
 * SpeedGrader-style Review Deck modal), and pushes feedback back to the exact
 * same matched row in each student's workbook.
 */

const REVIEW_SETTINGS_KEY_ = 'REVIEW_SETTINGS';
const REVIEW_QUICK_COMMENTS_KEY_ = 'REVIEW_QUICK_COMMENTS';
const REVIEW_QUICK_COMMENTS_MAP_KEY_ = 'REVIEW_QUICK_COMMENTS_BY_ACTIVITY';
const ACTIVE_REVIEW_DECK_CTX_KEY_ = 'ACTIVE_REVIEW_DECK_CTX';

const DEFAULT_QUICK_COMMENTS_ = [
  'Great specificity and clear plan!',
  'Nice reflection on what worked and what to adjust.',
  'Try adding a concrete next step or deadline for this week.',
  'Please expand a bit more on your reflection next time.',
];

/* ==================== SETTINGS & QUICK COMMENTS ==================== */

function getSavedReviewSettings() {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty(REVIEW_SETTINGS_KEY_);
  if (!raw) return {};
  try {
    return JSON.parse(raw) || {};
  } catch (_) {
    return {};
  }
}

function saveReviewSettings(config) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty(REVIEW_SETTINGS_KEY_, JSON.stringify(config || {}));
  return { saved: true };
}

function getQuickComments_(activityKey) {
  const props = PropertiesService.getDocumentProperties();
  const key = String(activityKey || '').trim().toLowerCase() || 'default';
  const rawMap = props.getProperty(REVIEW_QUICK_COMMENTS_MAP_KEY_);
  if (rawMap) {
    try {
      const map = JSON.parse(rawMap) || {};
      if (Array.isArray(map[key])) {
        return map[key].filter(c => String(c || '').trim());
      }
    } catch (_) {}
  }
  // Fallback to Google Drive quick comments for this activity if not yet saved locally
  if (typeof readQuickCommentsFromDrive_ === 'function') {
    const fromDrive = readQuickCommentsFromDrive_(key);
    if (Array.isArray(fromDrive) && fromDrive.length > 0) {
      return fromDrive;
    }
  }
  // Fallback to legacy global quick comments if set
  const rawLegacy = props.getProperty(REVIEW_QUICK_COMMENTS_KEY_);
  if (rawLegacy) {
    try {
      const parsed = JSON.parse(rawLegacy);
      if (Array.isArray(parsed)) return parsed.filter(c => String(c || '').trim());
    } catch (_) {}
  }
  return DEFAULT_QUICK_COMMENTS_.slice();
}

function saveQuickComments(payload) {
  const props = PropertiesService.getDocumentProperties();
  const key = String((payload && payload.activityKey) || '').trim().toLowerCase() || 'default';
  const list = Array.isArray(payload && payload.comments) ? payload.comments : [];
  const cleaned = list
    .map(c => (c == null ? '' : String(c)))
    .filter(c => c.trim().length > 0)
    .slice(0, 40);

  let map = {};
  const rawMap = props.getProperty(REVIEW_QUICK_COMMENTS_MAP_KEY_);
  if (rawMap) {
    try {
      map = JSON.parse(rawMap) || {};
    } catch (_) {
      map = {};
    }
  }
  map[key] = cleaned;
  props.setProperty(REVIEW_QUICK_COMMENTS_MAP_KEY_, JSON.stringify(map));
  if (typeof autoSyncQuickCommentsToDrive_ === 'function') {
    autoSyncQuickCommentsToDrive_(key, cleaned);
  }
  return { activityKey: key, comments: cleaned };
}

/* ==================== TEMPLATE WORKBOOK METADATA ==================== */

/**
 * Loads tab names, column headers, and row labels from the Student Template Workbook
 * so the Review tab can populate dropdowns instead of requiring manual typing.
 */
function getReviewTemplateTabMetadata(payload) {
  const opts = payload || {};
  let rawTpl = String(opts.templateId || '').trim();
  if (!rawTpl && typeof getCourseDefaults === 'function') {
    const defs = getCourseDefaults();
    rawTpl = String((defs && defs.templateId) || '').trim();
  }
  if (!rawTpl) {
    return { hasTemplate: false, tabs: [], selectedTab: '', columns: [], rowLabels: [] };
  }

  const tplId = extractId_(rawTpl);
  const tplSs = SpreadsheetApp.openById(tplId);
  const sheets = tplSs.getSheets() || [];
  const tabs = sheets.map(s => ({ id: s.getSheetId(), name: s.getName() }));

  const requestedTab = String(opts.studentSheetName || '').trim();
  let targetSh = requestedTab
    ? sheets.find(s => s.getName().trim().toLowerCase() === requestedTab.toLowerCase())
    : null;
  if (!targetSh && sheets.length > 0) targetSh = sheets[0];

  if (!targetSh) {
    return { hasTemplate: true, tabs: tabs, selectedTab: '', columns: [], rowLabels: [] };
  }

  const headerRow = Math.max(1, parseInt(opts.templateHeaderRow, 10) || 1);
  const lastCol = targetSh.getLastColumn();
  const columns = [];
  if (lastCol >= 1 && headerRow <= targetSh.getMaxRows()) {
    const hdrVals = targetSh.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
    for (let c = 0; c < hdrVals.length; c++) {
      const letter = columnToLetter_(c + 1);
      const header = String(hdrVals[c] || '').trim();
      columns.push({ letter: letter, header: header || `Column ${letter}` });
    }
  }

  const matchColLetter = String(opts.matchCol || 'A').trim().toUpperCase() || 'A';
  const matchColIdx = letterToColumn(matchColLetter);
  const lastRow = targetSh.getLastRow();
  const rowLabels = [];
  const seen = new Set();
  if (lastRow > headerRow && matchColIdx <= Math.max(lastCol, matchColIdx)) {
    const vals = targetSh.getRange(headerRow + 1, matchColIdx, lastRow - headerRow, 1).getDisplayValues();
    for (let r = 0; r < vals.length; r++) {
      const v = String(vals[r][0] || '').trim();
      if (v && !seen.has(v.toLowerCase())) {
        seen.add(v.toLowerCase());
        rowLabels.push(v);
      }
    }
  }

  return {
    hasTemplate: true,
    templateName: tplSs.getName(),
    tabs: tabs,
    selectedTab: targetSh.getName(),
    columns: columns,
    rowLabels: rowLabels,
  };
}

/* ==================== COLUMN RESOLUTION ==================== */

function applyWeekPattern_(pattern, prefixOrWeek) {
  const pat = String(pattern || '').trim();
  const wk = String(prefixOrWeek || '').trim();
  if (!pat) return '';
  return pat.replace(/\{\{\s*(?:week|prefix)\s*\}\}/gi, wk).replace(/\s+/g, ' ').trim();
}

/**
 * Resolves (and optionally creates) the weekly Pull, Feedback, and Date Pushed columns
 * on the master sheet based on either explicit column letters or {{Week}}/{{Prefix}} header patterns.
 */
function resolveReviewColumns_(masterSheet, config, createMissing) {
  const headerRow = Math.max(1, parseInt(config.headerRow, 10) || 1);
  const weekLabel = String(config.weekLabel || '').trim();
  const masterPrefix = String(config.masterPrefix || '').trim() || weekLabel;
  const lastCol = Math.max(masterSheet.getLastColumn(), 1);
  const existingHeaders =
    masterSheet.getLastColumn() >= 1
      ? masterSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0].map(v => String(v || '').trim())
      : [];

  const headerIndexByLower = {};
  existingHeaders.forEach((h, idx) => {
    if (h) headerIndexByLower[h.toLowerCase()] = idx + 1;
  });

  let nextNewCol = masterSheet.getLastColumn() + 1;
  let createdCount = 0;

  function resolveOne(explicitCol, headerPattern, fallbackLabel) {
    const cleanExplicit = String(explicitCol || '').trim().toUpperCase();
    if (cleanExplicit && /^[A-Z]{1,3}$/.test(cleanExplicit)) {
      const colIndex = letterToColumn(cleanExplicit);
      const headerName = existingHeaders[colIndex - 1] || fallbackLabel || cleanExplicit;
      return {
        colIndex: colIndex,
        masterCol: cleanExplicit,
        headerName: headerName,
        exists: true,
        created: false,
      };
    }

    const desiredHeader = applyWeekPattern_(headerPattern, masterPrefix);
    if (!desiredHeader) return null;

    const existingIdx = headerIndexByLower[desiredHeader.toLowerCase()];
    if (existingIdx) {
      return {
        colIndex: existingIdx,
        masterCol: columnToLetter_(existingIdx),
        headerName: existingHeaders[existingIdx - 1] || desiredHeader,
        exists: true,
        created: false,
      };
    }

    if (!createMissing) {
      return {
        colIndex: null,
        masterCol: '',
        headerName: desiredHeader,
        exists: false,
        created: false,
      };
    }

    // Create the missing column at the right edge of the sheet
    const colIndex = nextNewCol++;
    const cell = masterSheet.getRange(headerRow, colIndex);
    cell.setValue(desiredHeader);
    try {
      cell.setFontWeight('bold');
    } catch (_) {
      // Optional styling
    }
    headerIndexByLower[desiredHeader.toLowerCase()] = colIndex;
    createdCount++;

    return {
      colIndex: colIndex,
      masterCol: columnToLetter_(colIndex),
      headerName: desiredHeader,
      exists: true,
      created: true,
    };
  }

  const rawPullItems = Array.isArray(config.pullItems) ? config.pullItems : [];
  const pullCols = [];
  rawPullItems.forEach((item, idx) => {
    const studentCol = String(item && item.studentCol || '').trim().toUpperCase();
    if (!studentCol) return;
    const label = String(item.label || `Answer ${idx + 1}`).trim();
    const pattern = String(item.masterHeaderPattern || `{{Week}} ${label}`).trim();
    const resolved = resolveOne(item.masterCol, pattern, label);
    if (resolved) {
      pullCols.push({
        studentCol: studentCol,
        label: label,
        headerName: resolved.headerName,
        masterCol: resolved.masterCol,
        colIndex: resolved.colIndex,
        exists: resolved.exists,
        created: resolved.created,
      });
    }
  });

  const feedbackCol = resolveOne(
    config.feedbackMasterCol,
    config.feedbackHeaderPattern || '{{Week}} Feedback',
    'Feedback'
  );

  const datePushedCol =
    config.datePushedMasterCol || config.datePushedHeaderPattern
      ? resolveOne(config.datePushedMasterCol, config.datePushedHeaderPattern, 'Date Pushed')
      : null;

  return {
    weekLabel: weekLabel,
    headerRow: headerRow,
    pullCols: pullCols,
    feedbackCol: feedbackCol,
    datePushedCol: datePushedCol,
    createdCount: createdCount,
  };
}

function ensureReviewColumns(payload) {
  const cfg = payload || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet();
  if (!sheet) throw new Error(`Master sheet "${cfg.masterSheetName}" not found.`);
  return resolveReviewColumns_(sheet, cfg, Boolean(cfg.createMissing));
}

/* ==================== TARGET SCANNING ==================== */

function scanReviewTargets_(sheet, cfg) {
  const headerRow = Math.max(1, parseInt(cfg.headerRow, 10) || 1);
  const startRow = Math.max(headerRow + 1, parseInt(cfg.startRow, 10) || headerRow + 1);
  const lastRow = sheet.getLastRow();
  const endRow = cfg.endRow ? Math.min(parseInt(cfg.endRow, 10) || lastRow, lastRow) : lastRow;

  if (endRow < startRow) return [];

  const numRows = endRow - startRow + 1;
  const maxCol = Math.max(sheet.getLastColumn(), 1);
  const allDisplay = sheet.getRange(startRow, 1, numRows, maxCol).getDisplayValues();

  const nameColIdx = cfg.nameCol ? letterToColumn(cfg.nameCol) : 1;
  const useRoster = cfg.workbookCol === ROSTER_COL_SENTINEL_;
  const rosterMap = useRoster ? loadCentralRosterMap_(SpreadsheetApp.getActiveSpreadsheet()) : null;

  let wbIds = [];
  let wbUrls = [];
  if (!useRoster && cfg.workbookCol) {
    const wbColIdx = letterToColumn(cfg.workbookCol);
    wbIds = readColumnIds_(sheet, startRow, numRows, wbColIdx, allDisplay);
    wbUrls = readColumnUrls_(sheet, startRow, numRows, wbColIdx, allDisplay);
  }

  const selectedSet =
    cfg.selectedOnly || cfg.selectedRowsOnly
      ? getSelectedRowSet_(sheet, { selectedRowsOnly: true, selectedRows: cfg.selectedRows })
      : null;
  const targets = [];
  let skippedFilter = 0;
  let skippedNoName = 0;
  let skippedNoWorkbook = 0;

  for (let i = 0; i < numRows; i++) {
    const rowNum = startRow + i;
    if (selectedSet && !selectedSet[rowNum]) continue;

    const rowArr = allDisplay[i] || [];
    if (!rowMatchesColumnFilter_(rowArr, cfg)) {
      skippedFilter++;
      continue;
    }

    const name = String(rowArr[nameColIdx - 1] || '').trim();
    if (!name) {
      skippedNoName++;
      continue;
    }

    let workbookId = '';
    let workbookUrl = '';
    if (useRoster) {
      const entry = lookupCentralRosterEntry_(rosterMap, name);
      if (entry) {
        workbookId = entry.workbookId || '';
        workbookUrl = entry.workbookUrl || (workbookId ? `https://docs.google.com/spreadsheets/d/${workbookId}/edit` : '');
      }
    } else {
      workbookId = wbIds[i] || '';
      workbookUrl = wbUrls[i] || (workbookId ? `https://docs.google.com/spreadsheets/d/${workbookId}/edit` : '');
    }

    if (!workbookId && cfg.requireWorkbook !== false) {
      skippedNoWorkbook++;
      continue;
    }

    targets.push({
      row: rowNum,
      name: name,
      workbookId: workbookId,
      workbookUrl: workbookUrl,
    });
  }

  targets._stats = {
    rowsScanned: numRows,
    skippedFilter: skippedFilter,
    skippedNoName: skippedNoName,
    skippedNoWorkbook: skippedNoWorkbook,
    useRoster: useRoster,
    workbookCol: cfg.workbookCol || '',
  };
  return targets;
}

function previewReviewTargets(payload) {
  const cfg = payload || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet();
  if (!sheet) throw new Error(`Master sheet "${cfg.masterSheetName}" not found.`);

  const cols = resolveReviewColumns_(sheet, cfg, Boolean(cfg.createMissing));
  const targets = scanReviewTargets_(sheet, cfg);
  const stats = targets._stats || {};

  let diagnostic = '';
  if (targets.length === 0) {
    if (cfg.selectedOnly) {
      diagnostic = 'No highlighted student rows matched. Highlight student rows or uncheck "Selected rows only".';
    } else if (stats.skippedNoWorkbook > 0) {
      diagnostic = stats.useRoster
        ? `${stats.skippedNoWorkbook} student(s) had no matching workbook in your Central Roster.`
        : `${stats.skippedNoWorkbook} student(s) had no valid Workbook URL/ID in Col ${stats.workbookCol || '?'}. Open "Sheet & Columns" to pick the right Workbook column (or Central Roster).`;
    } else if (stats.skippedFilter > 0) {
      diagnostic = `All ${stats.skippedFilter} row(s) were excluded by your "Only Include If" filter.`;
    } else {
      diagnostic = 'No student names found in the selected sheet / row range.';
    }
  }

  return {
    masterSheetName: sheet.getName(),
    totalStudents: targets.length,
    targets: targets,
    columns: cols,
    diagnostic: diagnostic,
  };
}

/* ==================== STUDENT ROW MATCHING HELPER ==================== */

function findStudentMatchedRow_(studentSs, studentSheetName, matchCol, matchLabel) {
  const targetName = String(studentSheetName || '').trim();
  let sh = studentSs.getSheetByName(targetName);
  if (!sh && targetName) {
    const lower = targetName.toLowerCase();
    sh = (studentSs.getSheets() || []).find(s => s.getName().trim().toLowerCase() === lower) || null;
  }
  if (!sh) {
    return { error: `Tab "${targetName}" not found.` };
  }

  const lastRow = sh.getLastRow();
  if (lastRow < 1) {
    return { sheet: sh, error: `Tab "${sh.getName()}" is empty.` };
  }

  const matchColIdx = letterToColumn(matchCol || 'A');
  const needle = String(matchLabel || '').trim().toLowerCase();
  const colVals = sh.getRange(1, matchColIdx, lastRow, 1).getDisplayValues();

  // Pass 1: Exact case-insensitive match
  for (let r = 0; r < colVals.length; r++) {
    if (String(colVals[r][0] || '').trim().toLowerCase() === needle) {
      return { sheet: sh, matchedRow: r + 1 };
    }
  }
  // Pass 2: Safe prefix match (e.g. "Week 7" matches "Week 7: 10/19-10/25", but "Week 1" won't match "Week 10")
  if (needle) {
    const shortNeedle = needle.split(':')[0].trim();
    for (let r = 0; r < colVals.length; r++) {
      const cellLower = String(colVals[r][0] || '').trim().toLowerCase();
      if (cellLower.startsWith(needle) && (cellLower.length === needle.length || /[:\s\-–—(]/.test(cellLower.charAt(needle.length)))) {
        return { sheet: sh, matchedRow: r + 1 };
      }
      if (shortNeedle && shortNeedle !== needle && cellLower.split(':')[0].trim() === shortNeedle) {
        return { sheet: sh, matchedRow: r + 1 };
      }
    }
  }
  return { sheet: sh, error: `Row "${matchLabel}" not found in col ${matchCol || 'A'} of "${sh.getName()}".` };
}

/* ==================== 1. PULL ANSWERS (PER STUDENT) ==================== */

function pullReviewSingleStudent(payload, preloadedCtx) {
  const cfg = payload || {};
  const rowNum = parseInt(cfg.row, 10);
  const name = String(cfg.name || `Row ${rowNum}`);
  const workbookId = String(cfg.workbookId || '').trim();
  const pullCols = Array.isArray(cfg.pullCols) ? cfg.pullCols : [];

  if (!workbookId) return { row: rowNum, name: name, status: 'error', detail: 'Missing workbook ID' };
  if (pullCols.length === 0) return { row: rowNum, name: name, status: 'error', detail: 'No pull columns configured' };

  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ctx.masterSheet || (cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet());
  if (!masterSheet) return { row: rowNum, name: name, status: 'error', detail: 'Master sheet not found' };

  try {
    const studentSs = SpreadsheetApp.openById(workbookId);
    const found = findStudentMatchedRow_(studentSs, cfg.studentSheetName, cfg.matchCol, cfg.weekLabel);
    if (found.error) {
      return { row: rowNum, name: name, status: 'not_found', detail: found.error };
    }

    const studentSheet = found.sheet;
    const matchedRow = found.matchedRow;
    let pulledCount = 0;
    let nonEmptyCount = 0;

    pullCols.forEach(colDef => {
      const sColIdx = letterToColumn(colDef.studentCol);
      const mColIdx = colDef.colIndex || letterToColumn(colDef.masterCol);
      const rawVal = String(studentSheet.getRange(matchedRow, sColIdx).getDisplayValue() || '').trim();
      if (rawVal) nonEmptyCount++;

      const destCell = masterSheet.getRange(rowNum, mColIdx);
      const existingVal = String(destCell.getDisplayValue() || '').trim();
      if (rawVal !== existingVal) {
        destCell.setValue(rawVal);
        try {
          destCell.setWrap(true);
        } catch (_) {
          // Optional
        }
        pulledCount++;
      }
    });

    if (nonEmptyCount === 0) {
      return { row: rowNum, name: name, status: 'blank', detail: 'Blank submission' };
    }
    if (pulledCount === 0) {
      return { row: rowNum, name: name, status: 'skipped_unchanged', detail: 'Already up to date' };
    }
    return { row: rowNum, name: name, status: 'pulled', detail: `Pulled ${pulledCount} cell(s)` };
  } catch (err) {
    return { row: rowNum, name: name, status: 'error', detail: err.message };
  }
}

/* ==================== 2. REVIEW DECK MODAL ==================== */

function openReviewDeckDialog(payload) {
  const cfg = payload || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet();
  if (!sheet) throw new Error(`Master sheet "${cfg.masterSheetName}" not found.`);

  const reviewMode = cfg.reviewMode === 'review_push' ? 'review_push' : 'pull_review';
  const requireWorkbook = !(reviewMode === 'review_push' && !cfg.studentSheetName);
  const cols = resolveReviewColumns_(sheet, cfg, true);
  if (!cols.feedbackCol || !cols.feedbackCol.colIndex) {
    throw new Error('Could not resolve Feedback column. Pick a Master Feedback column or enter a Week / Prefix.');
  }

  // Resolve optional Reference Columns for Review & Push mode
  const refCols = [];
  if (reviewMode === 'review_push' && Array.isArray(cfg.refCols)) {
    const hdrRow = cols.headerRow;
    const lc = Math.max(sheet.getLastColumn(), 1);
    const hdrs = sheet.getLastColumn() >= 1 ? sheet.getRange(hdrRow, 1, 1, lc).getDisplayValues()[0] : [];
    cfg.refCols.forEach(letter => {
      const clean = String(letter || '').trim().toUpperCase();
      if (!/^[A-Z]{1,3}$/.test(clean)) return;
      const colIndex = letterToColumn(clean);
      const headerName = String(hdrs[colIndex - 1] || `Column ${clean}`).trim();
      refCols.push({ label: headerName, headerName: headerName, masterCol: clean, colIndex: colIndex });
    });
  }

  const ctx = {
    reviewMode: reviewMode,
    requireWorkbook: requireWorkbook,
    masterSheetName: sheet.getName(),
    headerRow: cols.headerRow,
    startRow: cfg.startRow,
    endRow: cfg.endRow,
    nameCol: cfg.nameCol || 'A',
    workbookCol: cfg.workbookCol || '',
    filterCol: cfg.filterCol || '',
    filterOp: cfg.filterOp || 'is',
    filterValue: cfg.filterValue || '',
    filter2Col: cfg.filter2Col || '',
    filter2Op: cfg.filter2Op || 'is',
    filter2Value: cfg.filter2Value || '',
    selectedOnly: Boolean(cfg.selectedOnly),
    studentSheetName: cfg.studentSheetName || '',
    matchCol: cfg.matchCol || 'A',
    weekLabel: cols.weekLabel,
    studentFeedbackCol: cfg.studentFeedbackCol || '',
    studentFeedbackCell: String(cfg.studentFeedbackCell || '').trim().toUpperCase(),
    studentDateCol: cfg.studentDateCol || '',
    writeMode: cfg.writeMode || 'overwrite',
    pullCols: reviewMode === 'review_push' ? refCols : cols.pullCols,
    feedbackCol: cols.feedbackCol,
    datePushedCol: cols.datePushedCol,
  };

  PropertiesService.getDocumentProperties().setProperty(ACTIVE_REVIEW_DECK_CTX_KEY_, JSON.stringify(ctx));

  const html = HtmlService.createHtmlOutputFromFile('ReviewDeckModal')
    .setWidth(940)
    .setHeight(650);
  const dialogLabel = cols.weekLabel || sheet.getName();
  SpreadsheetApp.getUi().showModalDialog(html, `Review Deck — ${dialogLabel}`);
  return { opened: true, columns: cols };
}

function extractFirstUrlFromCell_(sheet, rowNum, colIdx, displayText) {
  try {
    const rich = sheet.getRange(rowNum, colIdx).getRichTextValue();
    if (rich) {
      const runs = rich.getRuns ? rich.getRuns() : [];
      for (let i = 0; i < runs.length; i++) {
        const u = runs[i].getLinkUrl && runs[i].getLinkUrl();
        if (u) return u;
      }
      if (rich.getLinkUrl && rich.getLinkUrl()) return rich.getLinkUrl();
    }
  } catch (_) {}
  const m = String(displayText || '').match(/https?:\/\/[^\s<>"]+/i);
  return m ? m[0] : '';
}

function getReviewDeckData() {
  const raw = PropertiesService.getDocumentProperties().getProperty(ACTIVE_REVIEW_DECK_CTX_KEY_);
  if (!raw) throw new Error('No active Review Deck session found. Re-open from the Review tab.');
  const ctx = JSON.parse(raw);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ctx.masterSheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Master sheet "${ctx.masterSheetName}" not found.`);

  const targets = scanReviewTargets_(sheet, ctx);
  const maxCol = Math.max(sheet.getLastColumn(), 1);
  const lastRow = sheet.getLastRow();
  const startRow = Math.max(ctx.headerRow + 1, parseInt(ctx.startRow, 10) || ctx.headerRow + 1);
  const allDisplay =
    lastRow >= startRow
      ? sheet.getRange(startRow, 1, lastRow - startRow + 1, maxCol).getDisplayValues()
      : [];

  const isDirectMode = ctx.reviewMode === 'review_push';
  const displayCols = ctx.pullCols || [];

  // Auto-detect the most recent earlier feedback column to the left for continuity in Review Deck
  let prevFeedbackColIdx = 0;
  let prevFeedbackHeader = '';
  if (ctx.feedbackCol && ctx.feedbackCol.colIndex > 1 && sheet.getLastColumn() >= 1) {
    const hdrRow = ctx.headerRow || 1;
    const hdrs = sheet.getRange(hdrRow, 1, 1, maxCol).getDisplayValues()[0].map(v => String(v || '').trim());
    for (let c = ctx.feedbackCol.colIndex - 2; c >= 0; c--) {
      const h = hdrs[c] || '';
      if (h && /feedback/i.test(h)) {
        prevFeedbackColIdx = c + 1;
        prevFeedbackHeader = h;
        break;
      }
    }
  }

  const students = targets.map(t => {
    const rowArr = allDisplay[t.row - startRow] || [];
    const answers = displayCols.map(pc => {
      const text = pc.colIndex ? String(rowArr[pc.colIndex - 1] || '').trim() : '';
      const linkUrl = isDirectMode && pc.colIndex ? extractFirstUrlFromCell_(sheet, t.row, pc.colIndex, text) : '';
      return {
        label: pc.label || pc.headerName,
        headerName: pc.headerName,
        masterCol: pc.masterCol,
        text: text,
        linkUrl: linkUrl,
      };
    });
    const feedback = ctx.feedbackCol && ctx.feedbackCol.colIndex
      ? String(rowArr[ctx.feedbackCol.colIndex - 1] || '').trim()
      : '';
    const prevFeedback = prevFeedbackColIdx
      ? String(rowArr[prevFeedbackColIdx - 1] || '').trim()
      : '';
    const datePushed = ctx.datePushedCol && ctx.datePushedCol.colIndex
      ? String(rowArr[ctx.datePushedCol.colIndex - 1] || '').trim()
      : '';
    const hasAnswer = isDirectMode && displayCols.length === 0 ? true : answers.some(a => Boolean(a.text || a.linkUrl));

    return {
      row: t.row,
      name: t.name,
      workbookId: t.workbookId,
      workbookUrl: t.workbookUrl,
      answers: answers,
      hasAnswer: hasAnswer,
      feedback: feedback,
      prevFeedback: prevFeedback,
      datePushed: datePushed,
    };
  });

  const activityName = String(ctx.studentSheetName || ctx.masterSheetName || 'Default').trim();

  return {
    context: ctx,
    activityName: activityName,
    prevFeedbackHeader: prevFeedbackHeader,
    students: students,
    quickComments: getQuickComments_(activityName),
  };
}

function bulkSaveReviewDeckFeedback(payload) {
  const opts = payload || {};
  const raw = PropertiesService.getDocumentProperties().getProperty(ACTIVE_REVIEW_DECK_CTX_KEY_);
  if (!raw) throw new Error('No active Review Deck session found.');
  const ctx = JSON.parse(raw);

  const rows = Array.isArray(opts.rows) ? opts.rows.map(r => parseInt(r, 10)).filter(r => r > 0) : [];
  const feedbackText = String(opts.feedbackText || '').trim();
  const overwriteExisting = Boolean(opts.overwriteExisting);

  if (rows.length === 0) return { updatedRows: [] };
  if (!feedbackText) throw new Error('Enter feedback text to apply.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ctx.masterSheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Master sheet "${ctx.masterSheetName}" not found.`);

  const minRow = Math.min.apply(null, rows);
  const maxRow = Math.max.apply(null, rows);
  const span = maxRow - minRow + 1;
  const colRange = sheet.getRange(minRow, ctx.feedbackCol.colIndex, span, 1);
  const existingCol = colRange.getDisplayValues();
  const rowSet = {};
  rows.forEach(r => (rowSet[r] = true));

  const updatedRows = [];
  for (let i = 0; i < span; i++) {
    const rowNum = minRow + i;
    if (!rowSet[rowNum]) continue;
    const cur = String(existingCol[i][0] || '').trim();
    if (!overwriteExisting && cur) continue;
    const cell = sheet.getRange(rowNum, ctx.feedbackCol.colIndex);
    cell.setValue(feedbackText);
    try {
      cell.setWrap(true);
    } catch (_) {}
    updatedRows.push(rowNum);
  }

  return { updatedRows: updatedRows };
}

function saveReviewDeckFeedback(payload) {
  const opts = payload || {};
  const raw = PropertiesService.getDocumentProperties().getProperty(ACTIVE_REVIEW_DECK_CTX_KEY_);
  if (!raw) throw new Error('No active Review Deck session found.');
  const ctx = JSON.parse(raw);

  const rowNum = parseInt(opts.row, 10);
  const feedbackText = String(opts.feedbackText != null ? opts.feedbackText : '');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(ctx.masterSheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Master sheet "${ctx.masterSheetName}" not found.`);

  const fbCell = sheet.getRange(rowNum, ctx.feedbackCol.colIndex);
  fbCell.setValue(feedbackText);
  try {
    fbCell.setWrap(true);
  } catch (_) {
    // Optional
  }

  let pushed = false;
  let pushDetail = '';
  let datePushed = '';

  if (opts.pushNow && opts.workbookId && (ctx.studentFeedbackCell || ctx.studentFeedbackCol) && feedbackText.trim()) {
    const pushRes = pushReviewSingleStudent({
      row: rowNum,
      name: opts.name || `Row ${rowNum}`,
      workbookId: opts.workbookId,
      masterSheetName: ctx.masterSheetName,
      feedbackColIndex: ctx.feedbackCol.colIndex,
      datePushedColIndex: ctx.datePushedCol ? ctx.datePushedCol.colIndex : null,
      studentSheetName: ctx.studentSheetName,
      matchCol: ctx.matchCol,
      weekLabel: ctx.weekLabel,
      studentFeedbackCol: ctx.studentFeedbackCol,
      studentFeedbackCell: ctx.studentFeedbackCell,
      studentDateCol: ctx.studentDateCol,
      writeMode: ctx.writeMode || 'overwrite',
    });
    pushed = pushRes.status === 'pushed';
    pushDetail = pushRes.detail || '';
    datePushed = pushRes.datePushed || '';
    if (pushRes.status === 'error' || pushRes.status === 'not_found') {
      throw new Error(`Saved to sheet, but push failed: ${pushRes.detail}`);
    }
  }

  return { saved: true, pushed: pushed, pushDetail: pushDetail, datePushed: datePushed };
}

/* ==================== 3. PUSH FEEDBACK (PER STUDENT) ==================== */

function pushReviewSingleStudent(payload, preloadedCtx) {
  const cfg = payload || {};
  const rowNum = parseInt(cfg.row, 10);
  const name = String(cfg.name || `Row ${rowNum}`);
  const workbookId = String(cfg.workbookId || '').trim();
  const writeMode = cfg.writeMode || 'overwrite';

  const fixedCellRaw = String(cfg.studentFeedbackCell || '').trim().toUpperCase();
  const fallbackCell = /^[A-Z]{1,3}\d+$/.test(String(cfg.studentFeedbackCol || '').trim().toUpperCase())
    ? String(cfg.studentFeedbackCol).trim().toUpperCase()
    : '';
  const fixedCell = /^[A-Z]{1,3}\d+$/.test(fixedCellRaw) ? fixedCellRaw : fallbackCell;

  if (!workbookId) return { row: rowNum, name: name, status: 'error', detail: 'Missing workbook ID' };
  if (!fixedCell && !cfg.studentFeedbackCol) {
    return { row: rowNum, name: name, status: 'error', detail: 'Missing student feedback column or cell' };
  }

  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ctx.masterSheet || (cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet());
  if (!masterSheet) return { row: rowNum, name: name, status: 'error', detail: 'Master sheet not found' };

  const fbColIdx = cfg.feedbackColIndex || letterToColumn(cfg.feedbackMasterCol);
  const sourceCell = masterSheet.getRange(rowNum, fbColIdx);
  const feedbackText = String(sourceCell.getDisplayValue() || '').trim();
  if (!feedbackText) {
    return { row: rowNum, name: name, status: 'skipped_blank', detail: 'No feedback to push' };
  }

  try {
    const studentSs = SpreadsheetApp.openById(workbookId);
    let studentSheet = null;
    let matchedRow = null;
    let destCell = null;
    let destLabel = '';

    if (fixedCell) {
      const targetName = String(cfg.studentSheetName || '').trim();
      studentSheet = studentSs.getSheetByName(targetName);
      if (!studentSheet && targetName) {
        const lower = targetName.toLowerCase();
        studentSheet = (studentSs.getSheets() || []).find(s => s.getName().trim().toLowerCase() === lower) || null;
      }
      if (!studentSheet) {
        return { row: rowNum, name: name, status: 'not_found', detail: `Tab "${targetName}" not found.` };
      }
      destCell = studentSheet.getRange(fixedCell);
      destLabel = `${studentSheet.getName()}!${fixedCell}`;
    } else {
      const found = findStudentMatchedRow_(studentSs, cfg.studentSheetName, cfg.matchCol, cfg.weekLabel);
      if (found.error) {
        return { row: rowNum, name: name, status: 'not_found', detail: found.error };
      }
      studentSheet = found.sheet;
      matchedRow = found.matchedRow;
      const destColIdx = letterToColumn(cfg.studentFeedbackCol);
      destCell = studentSheet.getRange(matchedRow, destColIdx);
      destLabel = `${studentSheet.getName()}!${cfg.studentFeedbackCol}${matchedRow}`;
    }

    const existingText = String(destCell.getDisplayValue() || '').trim();

    if (writeMode === 'skip_non_empty' && existingText) {
      return { row: rowNum, name: name, status: 'skipped_existing', detail: 'Student cell already has feedback' };
    }

    const now = new Date();
    const tz = getWorkbookTimeZone_(ss);
    const shortStamp = Utilities.formatDate(now, tz, 'M/d h:mm a');
    const dateTag = Utilities.formatDate(now, tz, 'MM/dd');

    if (writeMode === 'append' && existingText) {
      destCell.setValue(`${existingText}\n[${dateTag}] ${feedbackText}`);
    } else {
      // Preserve clickable RichText links if present
      let wroteRich = false;
      try {
        const rich = sourceCell.getRichTextValue();
        if (rich && rich.getRuns().some(r => r.getLinkUrl())) {
          destCell.setRichTextValue(rich);
          wroteRich = true;
        }
      } catch (_) {
        // Fallback to plain text
      }
      if (!wroteRich) {
        destCell.setValue(feedbackText);
      }
    }

    try {
      destCell.setWrap(true);
    } catch (_) {
      // Optional
    }

    if (cfg.studentDateCol) {
      const dateRef = String(cfg.studentDateCol).trim().toUpperCase();
      if (/^[A-Z]{1,3}\d+$/.test(dateRef)) {
        studentSheet.getRange(dateRef).setValue(shortStamp);
      } else if (matchedRow) {
        const sDateColIdx = letterToColumn(dateRef);
        studentSheet.getRange(matchedRow, sDateColIdx).setValue(shortStamp);
      }
    }

    if (cfg.datePushedColIndex) {
      masterSheet.getRange(rowNum, cfg.datePushedColIndex).setValue(shortStamp);
    }

    return { row: rowNum, name: name, status: 'pushed', detail: `Pushed to ${destLabel}`, datePushed: shortStamp };
  } catch (err) {
    return { row: rowNum, name: name, status: 'error', detail: err.message };
  }
}

/**
 * Chunked Review Pull: resolves master sheet ONCE and processes a small batch of students.
 */
function pullReviewStudentChunk(payload) {
  const cfg = payload || {};
  const students = Array.isArray(cfg.students) ? cfg.students : [];
  if (students.length === 0) return { results: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet();
  const preloadedCtx = { ss, masterSheet };

  const results = students.map(s => {
    const res = pullReviewSingleStudent(
      Object.assign({}, cfg, { row: s.row, name: s.name, workbookId: s.workbookId }),
      preloadedCtx
    );
    const failed = res.status === 'error' || res.status === 'not_found';
    return {
      row: s.row,
      name: s.name,
      status: res.status,
      detail: res.detail || '',
      success: failed ? 0 : 1,
      errors: failed ? [`Row ${s.row} (${s.name}): ${res.detail}`] : [],
    };
  });
  return { results: results };
}

/**
 * Chunked Review Push: resolves master sheet ONCE and processes a small batch of students.
 */
function pushReviewStudentChunk(payload) {
  const cfg = payload || {};
  const students = Array.isArray(cfg.students) ? cfg.students : [];
  if (students.length === 0) return { results: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = cfg.masterSheetName ? ss.getSheetByName(cfg.masterSheetName) : ss.getActiveSheet();
  const preloadedCtx = { ss, masterSheet };

  const results = students.map(s => {
    const res = pushReviewSingleStudent(
      Object.assign({}, cfg, { row: s.row, name: s.name, workbookId: s.workbookId }),
      preloadedCtx
    );
    const failed = res.status === 'error' || res.status === 'not_found';
    return {
      row: s.row,
      name: s.name,
      status: res.status,
      detail: res.detail || '',
      datePushed: res.datePushed || '',
      success: failed ? 0 : 1,
      errors: failed ? [`Row ${s.row} (${s.name}): ${res.detail}`] : [],
    };
  });
  return { results: results };
}
