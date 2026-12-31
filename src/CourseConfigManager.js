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
