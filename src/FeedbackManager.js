/**
 * Push Feedback Manager
 *
 * Supports batched previews, configurable header row, skip-already-pushed toggle,
 * full URL or bare ID extraction, and targeting student sheets by GID or sheet name.
 */

function getSavedFeedbackSettings() {
  const props = PropertiesService.getDocumentProperties();
  const data = props.getProperty('feedbackSettings');
  const saved = data ? JSON.parse(data) : {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  saved.sheets = ss.getSheets().map(s => s.getName());
  saved.activeSheet = ss.getActiveSheet().getName();
  return saved;
}

function saveFeedbackSettings(settings) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('feedbackSettings', JSON.stringify(settings));
}

function previewFeedbackPush(options) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!rosterSheet) throw new Error('Roster sheet not found.');

  const idColIdx = letterToColumn(options.studentIdCol);
  const fbColIdx = letterToColumn(options.feedbackCol);
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;

  if (!idColIdx || !fbColIdx) {
    throw new Error('Valid Student ID Column and Feedback Column letters are required.');
  }

  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastRow = rosterSheet.getLastRow();
  const lastCol = rosterSheet.getLastColumn();
  const startRow = Math.max(headerRow + 1, parseInt(options.startRow, 10) || headerRow + 1);
  const endRow = options.endRow ? Math.min(lastRow, parseInt(options.endRow, 10)) : lastRow;

  if (startRow > endRow || endRow < 1) {
    return { total: 0, skippedPushed: 0, students: [] };
  }

  const numRows = endRow - startRow + 1;
  const rowsData = rosterSheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const workbookIds = readColumnIds_(rosterSheet, startRow, numRows, idColIdx, rowsData);

  const students = [];
  let skippedPushed = 0;

  for (let i = 0; i < rowsData.length; i++) {
    const rowNum = startRow + i;
    const rowValues = rowsData[i];
    const studentId = workbookIds[i];
    const fb = String(rowValues[fbColIdx - 1] || '').trim();
    const datePushed = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

    if (!studentId || !fb) continue;

    if (options.skipAlreadyPushed && datePushed) {
      skippedPushed++;
      continue;
    }

    students.push({
      row: rowNum,
      text: fb.substring(0, 35) + (fb.length > 35 ? '...' : ''),
    });
  }

  return {
    total: students.length,
    skippedPushed: skippedPushed,
    students: students,
  };
}

function runFeedbackPush(options) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!rosterSheet) return { success: 0, errors: ['Roster sheet not found.'] };

  const idColIdx = letterToColumn(options.studentIdCol);
  const fbColIdx = letterToColumn(options.feedbackCol);
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);

  const targetGid = options.targetGid !== undefined && String(options.targetGid).trim() !== ''
    ? parseInt(options.targetGid, 10)
    : NaN;
  const targetSheetName = String(options.targetSheetName || '').trim();
  const overrideCell = options.targetCell ? options.targetCell.toUpperCase().trim() : '';
  const autoDetectCol = options.targetColumn ? options.targetColumn.toUpperCase().trim() : 'B';
  const matchCol = options.matchCol ? options.matchCol.toUpperCase().trim() : 'A';
  const missingRowBehavior = options.missingRowBehavior === 'skip_error' ? 'skip_error' : 'append_with_label';
  const r = parseInt(options.currentRow, 10);

  if (!r || r < 1) return { success: 0, errors: ['Invalid row number.'] };

  const lastCol = rosterSheet.getLastColumn();
  const rowValues = rosterSheet.getRange(r, 1, 1, lastCol).getDisplayValues()[0];

  const studentId = idColIdx ? readSingleCellId_(rosterSheet, r, idColIdx, rowValues[idColIdx - 1]) : '';
  const feedbackText = fbColIdx ? String(rowValues[fbColIdx - 1] || '').trim() : '';
  const datePushed = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

  if (!studentId || !feedbackText) return { success: 0, errors: [] };
  if (options.skipAlreadyPushed && datePushed) return { success: 0, skipped: 1, errors: [] };

  const assignmentName = String(rosterSheet.getRange(headerRow, fbColIdx).getDisplayValue() || '').trim();

  try {
    const studentSs = SpreadsheetApp.openById(studentId);
    const sheets = studentSs.getSheets();

    let targetSheet = null;
    if (!isNaN(targetGid)) {
      targetSheet = sheets.find(s => s.getSheetId() === targetGid) || null;
    }
    if (!targetSheet && targetSheetName) {
      const lowered = targetSheetName.toLowerCase();
      targetSheet = sheets.find(s => s.getName().trim().toLowerCase() === lowered) || null;
    }

    if (!targetSheet) {
      const targetDesc = !isNaN(targetGid)
        ? `GID: ${targetGid}${targetSheetName ? ` / "${targetSheetName}"` : ''}`
        : `"${targetSheetName}"`;
      return { success: 0, errors: [`Row ${r}: Target sheet (${targetDesc}) not found.`] };
    }

    let destRange;
    if (overrideCell) {
      destRange = targetSheet.getRange(overrideCell);
    } else {
      const matchColIdx = letterToColumn(matchCol);
      const destColIdx = letterToColumn(autoDetectCol);
      if (!matchColIdx || !destColIdx) {
        return { success: 0, errors: [`Row ${r}: Invalid Match Column ("${matchCol}") or Auto-Detect Column ("${autoDetectCol}").`] };
      }

      const lastRow = Math.max(targetSheet.getLastRow(), 1);
      const searchData = targetSheet.getRange(1, matchColIdx, lastRow, 1).getDisplayValues();
      let foundRow = -1;
      for (let i = 0; i < searchData.length; i++) {
        if (String(searchData[i][0] || '').trim().toLowerCase() === assignmentName.toLowerCase()) {
          foundRow = i + 1;
          break;
        }
      }

      if (foundRow === -1) {
        if (missingRowBehavior === 'skip_error') {
          return {
            success: 0,
            errors: [`Row ${r}: Assignment "${assignmentName}" not found in column ${matchCol} of "${targetSheet.getName()}".`],
          };
        }
        const newRow = lastRow + 1;
        if (assignmentName && matchColIdx !== destColIdx) {
          targetSheet.getRange(newRow, matchColIdx).setValue(assignmentName);
        }
        destRange = targetSheet.getRange(newRow, destColIdx);
      } else {
        destRange = targetSheet.getRange(foundRow, destColIdx);
      }
    }

    destRange.setValue(feedbackText);

    if (dateColIdx) {
      rosterSheet.getRange(r, dateColIdx).setValue(formatTimestamp_());
    }
    return { success: 1, errors: [] };
  } catch (e) {
    return { success: 0, errors: [`Row ${r}: Failed - ${e.message}`] };
  }
}
