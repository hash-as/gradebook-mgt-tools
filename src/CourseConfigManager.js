/**
 * Shared Course Defaults & Header Loader Manager
 *
 * Stores the shared Student Template Workbook URL/ID once per course workbook
 * in DocumentProperties, and exposes `getSheetHeaders()` so every sidebar tab
 * can populate human-readable column dropdowns for whichever sheet it uses.
 */

/**
 * Loads saved shared course defaults for the active workbook along with its sheet list.
 */
function getCourseDefaults() {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty('COURSE_DEFAULTS');
  const saved = raw ? JSON.parse(raw) : {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  saved.sheets = ss.getSheets().map(s => s.getName());
  saved.activeSheet = ss.getActiveSheet().getName();
  return saved;
}

/**
 * Persists shared course defaults per workbook in DocumentProperties.
 */
function saveCourseDefaults(defaults) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('COURSE_DEFAULTS', JSON.stringify(defaults || {}));
  return 'Course defaults saved.';
}

/**
 * Returns all non-empty header columns for a given sheet and header row so any
 * sidebar tab can populate human-readable column dropdowns (e.g. "H: Workbook ID").
 *
 * @param {{ sheetName?: string, headerRow?: number|string }} options
 */
function getSheetHeaders(options) {
  const opts = options || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = (opts.sheetName ? ss.getSheetByName(opts.sheetName) : null) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Sheet "${opts.sheetName || ''}" not found.`);

  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1 || headerRow > sheet.getMaxRows()) {
    return { sheetName: sheet.getName(), headerRow: headerRow, columns: [], lastRow: sheet.getLastRow() };
  }

  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const columns = [];
  for (let c = 0; c < headers.length; c++) {
    const label = String(headers[c] || '').trim();
    if (!label) continue;
    columns.push({
      colIndex: c + 1,
      colLetter: columnToLetter_(c + 1),
      header: label,
    });
  }

  return {
    sheetName: sheet.getName(),
    headerRow: headerRow,
    columns: columns,
    lastRow: sheet.getLastRow(),
  };
}

/**
 * Single-call sidebar bootstrap loader: returns Course Defaults, Named Presets,
 * sheet list, active sheet Row 1 headers, and all 6 tool settings in ONE RPC
 * (cutting ~14 startup round-trips down to 1).
 */
function getSidebarBootstrapData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets().map(s => s.getName());
  const activeSheetObj = ss.getActiveSheet();
  const activeSheet = activeSheetObj.getName();

  const props = PropertiesService.getDocumentProperties();
  const allProps = props.getProperties() || {};

  const parseJson = (key, fallback) => {
    const raw = allProps[key];
    if (!raw) return fallback;
    try {
      return JSON.parse(raw) || fallback;
    } catch (_) {
      return fallback;
    }
  };

  const courseDefaults = parseJson('COURSE_DEFAULTS', {});
  courseDefaults.sheets = sheets;
  courseDefaults.activeSheet = activeSheet;

  const activeSheetHeaders = getSheetHeaders({ sheetName: activeSheet, headerRow: 1 });
  const allPresets = typeof getAllToolPresets === 'function' ? getAllToolPresets() : {};

  // Match each tool's saved settings format (attaching sheets & activeSheet)
  const attachSheetMeta = obj => {
    const out = Object.assign({}, obj || {});
    out.sheets = sheets;
    out.activeSheet = activeSheet;
    return out;
  };

  // Generator falls back to legacy UserProperties if not yet migrated to DocumentProperties
  let generatorSaved = parseJson('GENERATOR_SETTINGS', null);
  if (!generatorSaved) {
    try {
      const legacyRaw =
        typeof PropertiesService.getUserProperties === 'function'
          ? PropertiesService.getUserProperties().getProperty('GENERATOR_SETTINGS')
          : null;
      generatorSaved = legacyRaw ? JSON.parse(legacyRaw) || {} : {};
    } catch (_) {
      generatorSaved = {};
    }
  }

  const emailSaved = attachSheetMeta(parseJson('emailProgressSettings', {}));
  if (typeof getCurrentUserEmail_ === 'function') {
    emailSaved.userEmail = getCurrentUserEmail_();
  }

  const saved = {
    generator: attachSheetMeta(generatorSaved),
    review: parseJson('REVIEW_SETTINGS', {}),
    feedback: attachSheetMeta(parseJson('feedbackSettings', {})),
    copysheet: attachSheetMeta(parseJson('copySheetSettings', {})),
    email: emailSaved,
    collect: attachSheetMeta(parseJson('collectSettings', {})),
  };

  return {
    sheetInfo: { sheets: sheets, activeSheet: activeSheet },
    courseDefaults: courseDefaults,
    allPresets: allPresets,
    activeSheetHeaders: activeSheetHeaders,
    saved: saved,
  };
}

/* ==================== RECENT RUN HISTORY / AUDIT LOG ==================== */

const RUN_HISTORY_KEY_ = 'WORKBOOK_RUN_HISTORY';
const RUN_HISTORY_MAX_ENTRIES_ = 25;

/**
 * Returns the recent batch run history for this workbook (newest first).
 */
function getRunHistory() {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty(RUN_HISTORY_KEY_);
  if (!raw) return { entries: [] };
  try {
    const parsed = JSON.parse(raw);
    return { entries: Array.isArray(parsed) ? parsed : [] };
  } catch (_) {
    return { entries: [] };
  }
}

/**
 * Appends a concise batch run summary to this workbook's Recent Run History ring buffer.
 * Keeps entries compact so DocumentProperties storage stays well under 5 KB.
 */
function logRunHistoryEntry(payload) {
  const opts = payload || {};
  const props = PropertiesService.getDocumentProperties();
  const current = getRunHistory().entries;

  const rawErrors = Array.isArray(opts.errors) ? opts.errors : [];
  const compactErrors = rawErrors.slice(0, 5).map(e => String(e || '').slice(0, 140));
  const entry = {
    id: `run_${Date.now()}_${Math.floor(Math.random() * 1000)}`,
    timestamp: opts.timestamp || (typeof formatShortTimestamp_ === 'function' ? formatShortTimestamp_() : new Date().toISOString()),
    tool: String(opts.tool || 'Tool').slice(0, 40),
    action: String(opts.action || 'Run').slice(0, 60),
    sheetName: String(opts.sheetName || '').slice(0, 60),
    presetName: String(opts.presetName || '').slice(0, 60),
    total: Number(opts.total) || 0,
    succeeded: Number(opts.succeeded) || 0,
    failed: Number(opts.failed) || 0,
    cancelled: Boolean(opts.cancelled),
    detail: String(opts.detail || '').slice(0, 140),
    errorCount: rawErrors.length,
    errors: compactErrors,
  };

  const next = [entry].concat(current).slice(0, RUN_HISTORY_MAX_ENTRIES_);
  props.setProperty(RUN_HISTORY_KEY_, JSON.stringify(next));
  return { entries: next };
}

/**
 * Clears this workbook's Recent Run History log.
 */
function clearRunHistory() {
  PropertiesService.getDocumentProperties().deleteProperty(RUN_HISTORY_KEY_);
  return { entries: [] };
}
