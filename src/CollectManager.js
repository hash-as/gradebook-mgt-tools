/**
 * Collect / Reverse-Sync Manager
 *
 * Pulls student-entered content (reflections, self-assessments, revision requests)
 * and/or Drive Last Modified timestamps from individual student workbooks back into
 * the master course workbook, row-by-row with live progress and retry support.
 */

function getSavedCollectSettings() {
  const props = PropertiesService.getDocumentProperties();
  const data = props.getProperty('collectSettings');
  const saved = data ? JSON.parse(data) : {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  saved.sheets = ss.getSheets().map(s => s.getName());
  saved.activeSheet = ss.getActiveSheet().getName();
  return saved;
}

function saveCollectSettings(settings) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('collectSettings', JSON.stringify(settings || {}));
}

/**
 * Scans the roster sheet in a single batched read and returns students with a valid
 * workbook ID ready to collect from.
 */
function previewCollectTargets(options) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!rosterSheet) throw new Error(`Sheet "${options.studentSheetName}" not found.`);

  const idColIdx = letterToColumn(options.studentIdCol);
  if (!idColIdx) throw new Error('A valid Workbook ID Column is required.');

  const nameColIdx = letterToColumn(options.studentNameCol) || 1;
  const destColIdx = options.destCol ? letterToColumn(options.destCol) : 0;
  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastRow = rosterSheet.getLastRow();
  const lastCol = rosterSheet.getLastColumn();
  const startRow = Math.max(headerRow + 1, parseInt(options.startRow, 10) || headerRow + 1);
  const endRow = options.endRow ? Math.min(lastRow, parseInt(options.endRow, 10)) : lastRow;

  if (startRow > endRow || endRow < 1) {
    return { total: 0, skippedExisting: 0, skippedFilter: 0, students: [] };
  }

  const numRows = endRow - startRow + 1;
  const rowsData = rosterSheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const workbookIds = readColumnIds_(rosterSheet, startRow, numRows, idColIdx, rowsData);

  const students = [];
  let skippedExisting = 0;
  let skippedFilter = 0;

  for (let i = 0; i < rowsData.length; i++) {
    const rowNum = startRow + i;
    const rowValues = rowsData[i];
    const wbId = workbookIds[i];
    if (!wbId) continue;

    if (!rowMatchesColumnFilter_(rowValues, options)) {
      skippedFilter++;
      continue;
    }

    if (options.skipExistingDest && destColIdx) {
      const existingVal = String(rowValues[destColIdx - 1] || '').trim();
      if (existingVal) {
        skippedExisting++;
        continue;
      }
    }

    const rawName = nameColIdx <= rowValues.length ? rowValues[nameColIdx - 1] : '';
    const studentName = rawName ? String(rawName).trim() : `Row ${rowNum}`;

    students.push({
      row: rowNum,
      name: studentName,
      id: wbId,
    });
  }

  return {
    total: students.length,
    skippedExisting: skippedExisting,
    skippedFilter: skippedFilter,
    students: students,
  };
}

/**
 * Pulls data (and/or Drive Last Modified timestamp) from a SINGLE student's workbook
 * back into the course workbook.
 *
 * Modes (`options.extractMode`):
 *   - "cell":          Reads a fixed A1 cell (`options.sourceCell`) from the student's tab.
 *   - "match_row":     Finds a label (from `options.matchLabel` or destination column header)
 *                      in `options.sourceMatchCol` and reads `options.sourceValueCol` on that row.
 *   - "last_modified": Only reads the student workbook's Drive Last Modified date (no sheet open).
 */
function collectFromSingleStudent(options) {
  const rowNum = parseInt(options.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!rosterSheet) return { success: 0, errors: ['Roster sheet not found.'] };

  const idColIdx = letterToColumn(options.studentIdCol);
  const destColIdx = options.destCol ? letterToColumn(options.destCol) : 0;
  const lastModColIdx = options.lastModifiedCol ? letterToColumn(options.lastModifiedCol) : 0;
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const mode = normalizeCollectMode_(options.extractMode);

  const lastCol = rosterSheet.getLastColumn();
  const rowValues = rosterSheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
  if (!rowMatchesColumnFilter_(rowValues, options)) {
    return { success: 0, skipped: 1, errors: [] };
  }
  const studentId = idColIdx ? readSingleCellId_(rosterSheet, rowNum, idColIdx, rowValues[idColIdx - 1]) : '';

  if (!studentId) {
    return { success: 0, skipped: 1, errors: [] };
  }

  if (options.skipExistingDest && destColIdx && String(rowValues[destColIdx - 1] || '').trim()) {
    return { success: 0, skipped: 1, errors: [] };
  }

  try {
    let lastUpdatedDate = null;
    if (lastModColIdx || mode === 'last_modified' || (options.onlyIfModified && dateColIdx)) {
      lastUpdatedDate = DriveApp.getFileById(studentId).getLastUpdated();
    }

    // Optional optimization: skip opening the workbook if unmodified since last collect
    if (options.onlyIfModified && dateColIdx && lastUpdatedDate) {
      const prevCollectRaw = String(rowValues[dateColIdx - 1] || '').trim();
      const prevCollectDate = prevCollectRaw ? new Date(prevCollectRaw) : null;
      if (prevCollectDate && !isNaN(prevCollectDate.getTime()) && lastUpdatedDate.getTime() <= prevCollectDate.getTime()) {
        if (lastModColIdx) {
          rosterSheet.getRange(rowNum, lastModColIdx).setValue(formatTimestamp_(lastUpdatedDate));
        }
        return { success: 1, unchanged: 1, errors: [] };
      }
    }

    if (mode !== 'last_modified') {
      if (!destColIdx) {
        return { success: 0, errors: [`Row ${rowNum}: Destination Column is required for "${mode}" mode.`] };
      }

      const studentSs = SpreadsheetApp.openById(studentId);
      const sourceSheet = findStudentTargetSheet_(studentSs, options.sourceGid, options.sourceSheetName);
      if (!sourceSheet) {
        const desc = options.sourceSheetName || `GID ${options.sourceGid}`;
        return { success: 0, errors: [`Row ${rowNum}: Source sheet (${desc}) not found.`] };
      }

      let pulledValue = '';
      if (mode === 'cell') {
        const cellRef = String(options.sourceCell || '').trim().toUpperCase();
        if (!cellRef) return { success: 0, errors: [`Row ${rowNum}: Source Cell (e.g. B5) is required.`] };
        pulledValue = String(sourceSheet.getRange(cellRef).getDisplayValue() || '').trim();
      } else {
        // match_row mode
        const matchColIdx = letterToColumn(options.sourceMatchCol || 'A');
        const valueColIdx = letterToColumn(options.sourceValueCol || 'B');
        if (!matchColIdx || !valueColIdx) {
          return { success: 0, errors: [`Row ${rowNum}: Valid Source Match Col and Source Value Col are required.`] };
        }

        const searchLabel =
          String(options.matchLabel || '').trim() ||
          String(rosterSheet.getRange(headerRow, destColIdx).getDisplayValue() || '').trim();
        if (!searchLabel) {
          return { success: 0, errors: [`Row ${rowNum}: Match Label (or Destination header) is empty.`] };
        }

        const lastSheetRow = Math.max(sourceSheet.getLastRow(), 1);
        const matchValues = sourceSheet.getRange(1, matchColIdx, lastSheetRow, 1).getDisplayValues();
        let foundRow = -1;
        for (let i = 0; i < matchValues.length; i++) {
          if (String(matchValues[i][0] || '').trim().toLowerCase() === searchLabel.toLowerCase()) {
            foundRow = i + 1;
            break;
          }
        }

        if (foundRow === -1) {
          return {
            success: 0,
            errors: [`Row ${rowNum}: "${searchLabel}" not found in column ${options.sourceMatchCol || 'A'} of "${sourceSheet.getName()}".`],
          };
        }

        pulledValue = String(sourceSheet.getRange(foundRow, valueColIdx).getDisplayValue() || '').trim();
      }

      const onlyIfNonEmpty = options.onlyOverwriteNonEmpty !== false;
      if (pulledValue || !onlyIfNonEmpty) {
        rosterSheet.getRange(rowNum, destColIdx).setValue(pulledValue);
      }
    }

    if (lastModColIdx && lastUpdatedDate) {
      rosterSheet.getRange(rowNum, lastModColIdx).setValue(formatTimestamp_(lastUpdatedDate));
    }
    if (dateColIdx) {
      rosterSheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
    }

    return { success: 1, errors: [] };
  } catch (e) {
    return { success: 0, errors: [`Row ${rowNum}: Failed - ${e.message}`] };
  }
}

/* ==================== INTERNAL HELPERS ==================== */

function normalizeCollectMode_(mode) {
  const m = String(mode || 'cell').trim().toLowerCase();
  if (m === 'cell' || m === 'match_row' || m === 'last_modified') return m;
  return 'cell';
}

function findStudentTargetSheet_(studentSs, gidRaw, sheetNameRaw) {
  const sheets = studentSs.getSheets();
  const targetGid = gidRaw !== undefined && String(gidRaw).trim() !== '' ? parseInt(gidRaw, 10) : NaN;
  const targetName = String(sheetNameRaw || '').trim();

  if (!isNaN(targetGid)) {
    const byGid = sheets.find(s => s.getSheetId() === targetGid);
    if (byGid) return byGid;
  }
  if (targetName) {
    const lowered = targetName.toLowerCase();
    const byName = sheets.find(s => s.getName().trim().toLowerCase() === lowered);
    if (byName) return byName;
  }
  return null;
}
