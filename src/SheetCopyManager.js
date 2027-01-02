/**
 * Copy Sheet to Student Workbooks Manager
 *
 * Supports full Google URL or bare ID inputs, batched previews, and both
 * row-by-row live progress execution (`copyTemplateSheetToSingleStudent`)
 * and legacy batch execution (`copyTemplateSheetToStudents`).
 */

/**
 * Saves sidebar options to DocumentProperties so they persist per workbook.
 */
function saveCopySheetSettings(settings) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('copySheetSettings', JSON.stringify(settings));
}

/**
 * Retrieves saved sidebar options from DocumentProperties.
 */
function getSavedCopySheetSettings() {
  const props = PropertiesService.getDocumentProperties();
  const data = props.getProperty('copySheetSettings');
  const saved = data ? JSON.parse(data) : {};

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  saved.sheets = ss.getSheets().map(s => s.getName());
  saved.activeSheet = ss.getActiveSheet().getName();

  return saved;
}

/**
 * Retrieves list of sheets from a template spreadsheet (accepts full URL or bare ID)
 * with their ID, name, visibility, and protection status.
 */
function getTemplateSheetDetails(templateUrlOrId) {
  const templateId = extractId_(templateUrlOrId);
  if (!templateId) throw new Error('A valid Template Workbook URL or ID is required.');

  const templateSs = SpreadsheetApp.openById(templateId);
  const sheets = templateSs.getSheets();

  return sheets.map(sheet => {
    const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    const sheetProtection = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];

    const lockedSummary = [];
    if (sheetProtection) {
      const unprotected = sheetProtection.getUnprotectedRanges().map(r => r.getA1Notation());
      lockedSummary.push(
        unprotected.length > 0 ? `Sheet locked (Editable: ${unprotected.join(', ')})` : 'Entire sheet locked'
      );
    }
    if (protections.length > 0) {
      const lockedRanges = protections.map(p => p.getRange().getA1Notation());
      lockedSummary.push(`Locked ranges: ${lockedRanges.join(', ')}`);
    }
    if (lockedSummary.length === 0) {
      lockedSummary.push('No cell protection');
    }

    return {
      id: sheet.getSheetId(),
      name: sheet.getName(),
      isHidden: sheet.isSheetHidden(),
      protectionInfo: lockedSummary.join(' | '),
    };
  });
}

/**
 * Previews which students will be affected based on sheet name, column, row range,
 * optional "Copy Only If" filter, Selected Rows Only, and optional Skip Already Copied.
 */
function previewStudentsToAffect(options) {
  const { studentSheetName, studentIdCol, studentNameCol = 'A', startRow = 2, endRow } = options;
  const activeSs = SpreadsheetApp.getActiveSpreadsheet();
  const infoSheet = activeSs.getSheetByName(studentSheetName) || activeSs.getActiveSheet();
  if (!infoSheet) throw new Error(`Sheet "${studentSheetName}" not found.`);

  const lastSheetRow = infoSheet.getLastRow();
  const actualStart = Math.max(1, parseInt(startRow, 10) || 2);
  const actualEnd = endRow ? Math.min(lastSheetRow, parseInt(endRow, 10)) : lastSheetRow;

  if (actualStart > actualEnd || actualEnd < 1) {
    return { total: 0, skippedFilter: 0, skippedCopied: 0, students: [] };
  }

  const useRosterId = isRosterSentinel_(studentIdCol);
  const idColIndex = useRosterId ? 0 : letterToColumn(studentIdCol);
  if (!useRosterId && !idColIndex) throw new Error('Valid Student Workbook ID Column letter is required.');
  const nameColIndex = letterToColumn(studentNameCol) || 1;
  const dateColIndex = options.dateCol ? letterToColumn(options.dateCol) : 0;

  const rosterMap = useRosterId ? loadCentralRosterMap_(activeSs) : null;
  if (useRosterId && !rosterMap) {
    throw new Error('Central Roster sheet is not configured. Set it in ⚙ Course Defaults, or choose a column on this sheet.');
  }

  const rowsCount = actualEnd - actualStart + 1;
  const rawData = infoSheet.getRange(actualStart, 1, rowsCount, infoSheet.getLastColumn()).getDisplayValues();
  const workbookIds = idColIndex ? readColumnIds_(infoSheet, actualStart, rowsCount, idColIndex, rawData) : [];
  const selectedRowSet = getSelectedRowSet_(infoSheet, options);

  const studentList = [];
  let skippedFilter = 0;
  let skippedCopied = 0;

  rawData.forEach((row, idx) => {
    const rowNum = actualStart + idx;
    if (selectedRowSet && !selectedRowSet[rowNum]) return;
    const rawName = nameColIndex <= row.length ? row[nameColIndex - 1] : '';
    const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
    const wbId = useRosterId ? (rosterEntry ? rosterEntry.workbookId : '') : workbookIds[idx];
    if (!wbId) return;

    if (!rowMatchesColumnFilter_(row, options)) {
      skippedFilter++;
      return;
    }

    if (options.skipAlreadyCopied && dateColIndex && String(row[dateColIndex - 1] || '').trim()) {
      skippedCopied++;
      return;
    }

    const studentName = rawName ? String(rawName).trim() : `Row ${rowNum}`;

    studentList.push({
      row: rowNum,
      name: studentName,
      id: wbId,
    });
  });

  return {
    total: studentList.length,
    skippedFilter: skippedFilter,
    skippedCopied: skippedCopied,
    students: studentList,
  };
}

/**
 * Resolves the list of numeric template sheet GIDs from `options.sheetIds` (multi-sheet)
 * or legacy `options.sheetId` (single sheet).
 */
function resolveCopySheetIds_(options) {
  const opts = options || {};
  if (Array.isArray(opts.sheetIds) && opts.sheetIds.length > 0) {
    return opts.sheetIds.map(v => parseInt(v, 10)).filter(n => !isNaN(n));
  }
  const single = parseInt(opts.sheetId, 10);
  return isNaN(single) ? [] : [single];
}

/**
 * Copies one or more selected template sheets into a SINGLE student workbook (called row-by-row
 * from ToolsSidebar for live progress bars, Cancel support, and timeout safety).
 */
function copyTemplateSheetToSingleStudent(options) {
  const rowNum = parseInt(options.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const templateId = extractId_(options.templateId);
  if (!templateId) {
    return { success: 0, errors: [`Row ${rowNum}: Valid Template Workbook URL or ID is required.`] };
  }

  const targetGids = resolveCopySheetIds_(options);
  if (targetGids.length === 0) {
    return { success: 0, errors: [`Row ${rowNum}: Select at least one template sheet to copy.`] };
  }

  const templateSs = SpreadsheetApp.openById(templateId);
  const allTemplateSheets = templateSs.getSheets();
  const templateSheets = targetGids
    .map(gid => allTemplateSheets.find(s => s.getSheetId() === gid))
    .filter(Boolean);

  if (templateSheets.length === 0) {
    return { success: 0, errors: [`Row ${rowNum}: Could not find selected sheet(s) in Template Workbook.`] };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;

  // Fast path: reuse studentWorkbookId already validated by previewStudentsToAffect
  let studentId = String(options.studentWorkbookId || '').trim();
  if (!studentId) {
    const useRosterId = isRosterSentinel_(options.studentIdCol);
    const idColIdx = useRosterId ? 0 : letterToColumn(options.studentIdCol);
    const nameColIdx = letterToColumn(options.studentNameCol || 'A') || 1;

    const lastCol = rosterSheet.getLastColumn();
    const rowValues = rosterSheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
    if (!rowMatchesColumnFilter_(rowValues, options)) {
      return { success: 0, skipped: 1, errors: [] };
    }
    if (options.skipAlreadyCopied && dateColIdx && String(rowValues[dateColIdx - 1] || '').trim()) {
      return { success: 0, skipped: 1, errors: [] };
    }

    if (useRosterId) {
      const rosterMap = loadCentralRosterMap_(ss);
      const rawName = nameColIdx <= rowValues.length ? rowValues[nameColIdx - 1] : '';
      const entry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
      studentId = entry ? entry.workbookId : '';
    } else {
      studentId = readSingleCellId_(rosterSheet, rowNum, idColIdx, rowValues[idColIdx - 1]);
    }
  }
  if (!studentId) {
    return { success: 0, skipped: 1, errors: [] };
  }

  try {
    const studentSs = SpreadsheetApp.openById(studentId);
    const errors = [];
    let copiedAny = false;
    const moveFirst = options.tabPosition === 'first';

    templateSheets.forEach((tplSheet, idx) => {
      const res = copySingleSheetIntoOpenWorkbook_(
        tplSheet,
        studentSs,
        tplSheet.getName(),
        tplSheet.getSheetId(),
        rowNum,
        options,
        moveFirst ? idx + 1 : 0
      );
      if (res.success) copiedAny = true;
      if (res.errors && res.errors.length) errors.push.apply(errors, res.errors);
    });

    if (copiedAny && dateColIdx) {
      rosterSheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
    }

    return { success: copiedAny ? 1 : 0, errors: errors };
  } catch (e) {
    return { success: 0, errors: [`Row ${rowNum}: Failed - ${e.message}`] };
  }
}

/**
 * Chunked copy: opens the Template Workbook ONCE and copies selected template sheet(s)
 * into a small batch of 4–5 student workbooks in a single Apps Script execution.
 */
function copyTemplateSheetToStudentChunk(options) {
  const opts = options || {};
  const students = Array.isArray(opts.students) ? opts.students : [];
  if (students.length === 0) return { results: [] };

  const templateId = extractId_(opts.templateId);
  if (!templateId) {
    return {
      results: students.map(s => ({
        row: s.row,
        name: s.name,
        success: 0,
        errors: [`Row ${s.row}: Valid Template Workbook URL or ID is required.`],
      })),
    };
  }

  const targetGids = resolveCopySheetIds_(opts);
  const templateSs = SpreadsheetApp.openById(templateId);
  const allTemplateSheets = templateSs.getSheets();
  const templateSheets = targetGids
    .map(gid => allTemplateSheets.find(s => s.getSheetId() === gid))
    .filter(Boolean);

  if (templateSheets.length === 0) {
    return {
      results: students.map(s => ({
        row: s.row,
        name: s.name,
        success: 0,
        errors: [`Row ${s.row}: Could not find selected sheet(s) in Template Workbook.`],
      })),
    };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(opts.studentSheetName) || ss.getActiveSheet();
  const dateColIdx = opts.dateCol ? letterToColumn(opts.dateCol) : 0;
  const moveFirst = opts.tabPosition === 'first';
  const results = [];

  for (let i = 0; i < students.length; i++) {
    const s = students[i];
    const rowNum = parseInt(s.row, 10);
    const studentId = String(s.id || '').trim();
    if (!studentId) {
      results.push({ row: rowNum, name: s.name, success: 0, skipped: 1, errors: [] });
      continue;
    }
    try {
      const studentSs = SpreadsheetApp.openById(studentId);
      const errors = [];
      let copiedAny = false;
      templateSheets.forEach((tplSheet, idx) => {
        const res = copySingleSheetIntoOpenWorkbook_(
          tplSheet,
          studentSs,
          tplSheet.getName(),
          tplSheet.getSheetId(),
          rowNum,
          opts,
          moveFirst ? idx + 1 : 0
        );
        if (res.success) copiedAny = true;
        if (res.errors && res.errors.length) errors.push.apply(errors, res.errors);
      });
      if (copiedAny && dateColIdx) {
        rosterSheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
      }
      results.push({ row: rowNum, name: s.name, success: copiedAny ? 1 : 0, errors: errors });
    } catch (e) {
      results.push({ row: rowNum, name: s.name, success: 0, errors: [`Row ${rowNum} (${s.name}): Failed - ${e.message}`] });
    }
  }

  return { results: results };
}

/**
 * Legacy single-call copy across all rows in range (kept for backwards compatibility).
 */
function copyTemplateSheetToStudents(options) {
  const templateId = extractId_(options.templateId);
  if (!templateId) throw new Error('A valid Template Workbook URL or ID is required.');

  const templateSs = SpreadsheetApp.openById(templateId);
  const targetGid = parseInt(options.sheetId, 10);
  const templateSheet = templateSs.getSheets().find(s => s.getSheetId() === targetGid);
  if (!templateSheet) {
    throw new Error('Could not find the selected sheet in the Template Workbook.');
  }

  const preview = previewStudentsToAffect(options);
  let successCount = 0;
  let errors = [];
  const originalName = templateSheet.getName();

  for (let i = 0; i < preview.students.length; i++) {
    const s = preview.students[i];
    const res = copySheetIntoStudentWorkbook_(templateSheet, s.id, originalName, targetGid, s.row, options);
    if (res.success) successCount++;
    if (res.errors && res.errors.length) errors = errors.concat(res.errors);
  }

  return { success: successCount, errors: errors };
}

/* ==================== INTERNAL HELPERS ==================== */

/**
 * Copies or overwrites a template sheet into a single student's spreadsheet,
 * preserving layout, dimensions, visibility, frozen panes, and protections.
 */
function copySheetIntoStudentWorkbook_(templateSheet, studentId, originalName, targetGid, rowNum, options) {
  try {
    const studentSs = SpreadsheetApp.openById(studentId);
    const targetPos = options && options.tabPosition === 'first' ? 1 : 0;
    return copySingleSheetIntoOpenWorkbook_(
      templateSheet,
      studentSs,
      originalName,
      targetGid,
      rowNum,
      options,
      targetPos
    );
  } catch (e) {
    return { success: 0, errors: [`Row ${rowNum}: Failed - ${e.message}`] };
  }
}

function copySingleSheetIntoOpenWorkbook_(templateSheet, studentSs, originalName, targetGid, rowNum, options, targetPos) {
  try {
    const existingSheet = studentSs
      .getSheets()
      .find(s => s.getSheetId() === targetGid || s.getName() === originalName);

    if (existingSheet) {
      // OVERWRITE MODE: Shrink target sheet to 1x1 (A1) for fast, spotless cleanup
      // (preserves existing GID), expand to exact template size, copy all content & formats,
      // then apply non-default widths/heights, hidden rows/cols, and protections.
      let tempSheet = null;
      try {
        existingSheet.setName(originalName);

        // Unfreeze first (Sheets blocks deleting frozen rows/cols), remove stale sheet-level rules
        existingSheet.setFrozenRows(0);
        existingSheet.setFrozenColumns(0);
        const oldFilter = existingSheet.getFilter();
        if (oldFilter) oldFilter.remove();
        existingSheet.clearConditionalFormatRules();
        existingSheet.getBandings().forEach(b => b.remove());

        // Shrink to 1x1 (A1) — wipes all stale merges, hidden rows/cols, custom widths/heights & data in 2 calls
        const oldCols = existingSheet.getMaxColumns();
        if (oldCols > 1) existingSheet.deleteColumns(2, oldCols - 1);
        const oldRows = existingSheet.getMaxRows();
        if (oldRows > 1) existingSheet.deleteRows(2, oldRows - 1);

        const a1 = existingSheet.getRange(1, 1);
        if (typeof a1.breakApart === 'function') a1.breakApart();
        if (typeof a1.clearDataValidations === 'function') a1.clearDataValidations();
        existingSheet.clear();
        existingSheet.setColumnWidth(1, 100);
        existingSheet.setRowHeight(1, 21);

        tempSheet = templateSheet.copyTo(studentSs);

        // 1. Expand cleanly from 1x1 to exact template dimensions (all new rows/cols start at 21px/100px visible)
        const maxRows = Math.max(1, tempSheet.getMaxRows());
        const maxCols = Math.max(1, tempSheet.getMaxColumns());
        if (maxCols > 1) existingSheet.insertColumnsAfter(1, maxCols - 1);
        if (maxRows > 1) existingSheet.insertRowsAfter(1, maxRows - 1);

        // 2. Sync view (frozen rows/cols, gridlines, tab color)
        existingSheet.setFrozenRows(tempSheet.getFrozenRows());
        existingSheet.setFrozenColumns(tempSheet.getFrozenColumns());
        existingSheet.setHiddenGridlines(tempSheet.hasHiddenGridlines());
        syncTabColor_(templateSheet, existingSheet);

        // 3. Copy all data, formats, data validations, and merges in one call
        tempSheet.getRange(1, 1, maxRows, maxCols).copyTo(existingSheet.getRange(1, 1));

        // 4. Re-apply conditional formatting rules & basic filter from template
        copyConditionalFormatting_(tempSheet, existingSheet);
        const templateFilter = tempSheet.getFilter();
        if (templateFilter) {
          try {
            existingSheet.getRange(templateFilter.getRange().getA1Notation()).createFilter();
          } catch (e) {}
        }

        // 5. Copy ONLY non-default (!= 100px) column widths (batched) & hidden columns
        let startHiddenCol = -1;
        let wRunStart = -1;
        let wRunVal = 100;
        for (let c = 1; c <= maxCols; c++) {
          const w = tempSheet.getColumnWidth(c);
          if (w !== 100) {
            if (wRunStart === -1) {
              wRunStart = c;
              wRunVal = w;
            } else if (w !== wRunVal) {
              applyColumnWidthRun_(existingSheet, wRunStart, c - wRunStart, wRunVal);
              wRunStart = c;
              wRunVal = w;
            }
          } else if (wRunStart !== -1) {
            applyColumnWidthRun_(existingSheet, wRunStart, c - wRunStart, wRunVal);
            wRunStart = -1;
          }
          if (tempSheet.isColumnHiddenByUser(c)) {
            if (startHiddenCol === -1) startHiddenCol = c;
          } else if (startHiddenCol !== -1) {
            existingSheet.hideColumns(startHiddenCol, c - startHiddenCol);
            startHiddenCol = -1;
          }
        }
        if (wRunStart !== -1) {
          applyColumnWidthRun_(existingSheet, wRunStart, maxCols - wRunStart + 1, wRunVal);
        }
        if (startHiddenCol !== -1) {
          existingSheet.hideColumns(startHiddenCol, maxCols - startHiddenCol + 1);
        }

        // 6. Copy ONLY non-default (!= 21px) row heights (batched; rows already default to 21px)
        const maxDataRow = tempSheet.getLastRow();
        let hRunStart = -1;
        let hRunVal = 21;
        for (let i = 1; i <= maxDataRow; i++) {
          const h = tempSheet.getRowHeight(i);
          if (h !== 21) {
            if (hRunStart === -1) {
              hRunStart = i;
              hRunVal = h;
            } else if (h !== hRunVal) {
              existingSheet.setRowHeights(hRunStart, i - hRunStart, hRunVal);
              hRunStart = i;
              hRunVal = h;
            }
          } else if (hRunStart !== -1) {
            existingSheet.setRowHeights(hRunStart, i - hRunStart, hRunVal);
            hRunStart = -1;
          }
        }
        if (hRunStart !== -1) {
          existingSheet.setRowHeights(hRunStart, maxDataRow - hRunStart + 1, hRunVal);
        }

        // 7. Copy hidden rows (batched, bounded to used rows + buffer)
        const hiddenScanLimit = Math.min(maxRows, Math.max(maxDataRow + 10, 50));
        let startHidden = -1;
        for (let i = 1; i <= hiddenScanLimit; i++) {
          if (tempSheet.isRowHiddenByUser(i)) {
            if (startHidden === -1) startHidden = i;
          } else if (startHidden !== -1) {
            existingSheet.hideRows(startHidden, i - startHidden);
            startHidden = -1;
          }
        }
        if (startHidden !== -1) {
          existingSheet.hideRows(startHidden, hiddenScanLimit - startHidden + 1);
        }

        // 8. Cleanup temp sheet
        studentSs.deleteSheet(tempSheet);
        tempSheet = null;

        // 9. Clone protections & repair any formulas Google turned into #REF! during cross-spreadsheet copy
        copyProtections(templateSheet, existingSheet);
        restoreCorruptedFormulas_(templateSheet, existingSheet);

        if (options.makeVisible) existingSheet.showSheet();
        if (targetPos > 0 && typeof studentSs.setActiveSheet === 'function' && typeof studentSs.moveActiveSheet === 'function') {
          try {
            studentSs.setActiveSheet(existingSheet);
            studentSs.moveActiveSheet(targetPos);
          } catch (e) {}
        }
        return { success: 1, errors: [] };
      } catch (inPlaceErr) {
        // Fallback 1: native tab replace (handles Tables/Pivot Tables when copyTo(destSs) succeeds)
        try {
          const replacement = tempSheet || templateSheet.copyTo(studentSs);
          tempSheet = null;
          const oldPos = typeof existingSheet.getIndex === 'function' ? existingSheet.getIndex() : 0;
          if (studentSs.getSheets().length > 1) {
            studentSs.deleteSheet(existingSheet);
          } else {
            existingSheet.setName(`${originalName} (old ${Date.now()})`);
          }
          replacement.setName(originalName);
          copyProtections(templateSheet, replacement);
          restoreCorruptedFormulas_(templateSheet, replacement);
          if (options.makeVisible) replacement.showSheet();
          const finalPos = targetPos > 0 ? targetPos : oldPos;
          if (finalPos > 0 && typeof studentSs.setActiveSheet === 'function' && typeof studentSs.moveActiveSheet === 'function') {
            try {
              studentSs.setActiveSheet(replacement);
              studentSs.moveActiveSheet(finalPos);
            } catch (e) {}
          }
          return { success: 1, errors: [] };
        } catch (fallbackErr) {
          if (tempSheet) {
            try {
              studentSs.deleteSheet(tempSheet);
            } catch (e) {}
          }
          // Fallback 2: pure batched API copy (bypasses broken cross-spreadsheet sheet.copyTo())
          copySheetViaApiFallback_(templateSheet, studentSs, originalName, existingSheet, options, targetPos);
          return { success: 1, errors: [] };
        }
      }
    }

    // NOT FOUND MODE: Create as a brand-new sheet if allowed
    if (options.allowNewSheet) {
      try {
        const newSheet = templateSheet.copyTo(studentSs);
        newSheet.setName(originalName);
        copyProtections(templateSheet, newSheet);
        restoreCorruptedFormulas_(templateSheet, newSheet);
        if (options.makeVisible) newSheet.showSheet();
        if (targetPos > 0 && typeof studentSs.setActiveSheet === 'function' && typeof studentSs.moveActiveSheet === 'function') {
          try {
            studentSs.setActiveSheet(newSheet);
            studentSs.moveActiveSheet(targetPos);
          } catch (e) {}
        }
        return { success: 1, errors: [] };
      } catch (copyNewErr) {
        // Fallback: pure batched API copy when Google's cross-spreadsheet sheet.copyTo() crashes
        copySheetViaApiFallback_(templateSheet, studentSs, originalName, null, options, targetPos);
        return { success: 1, errors: [] };
      }
    }

    return {
      success: 0,
      errors: [`Row ${rowNum}: Skipped. Target sheet missing, and 'Allow new sheet' was unchecked.`],
    };
  } catch (e) {
    return { success: 0, errors: [`Row ${rowNum}: Failed - ${e.message}`] };
  }
}

/**
 * Batched API sheet copy fallback that avoids `sheet.copyTo(destSpreadsheet)` completely.
 * Used automatically when Google's native cross-spreadsheet `copyTo()` throws
 * `Service Spreadsheets failed while accessing document` (e.g. on tabs with Sheets Tables,
 * cross-sheet dropdowns, or smart chips).
 */
function copySheetViaApiFallback_(srcSheet, destSs, originalName, existingSheet, options, targetPos) {
  let destSheet = existingSheet;
  if (destSheet) {
    destSheet.setName(originalName);
    try {
      const f = destSheet.getFilter();
      if (f) f.remove();
    } catch (e) {}
    try { destSheet.clearConditionalFormatRules(); } catch (e) {}
    try { destSheet.getBandings().forEach(b => b.remove()); } catch (e) {}
    try {
      const full = destSheet.getRange(1, 1, Math.max(1, destSheet.getMaxRows()), Math.max(1, destSheet.getMaxColumns()));
      if (typeof full.breakApart === 'function') full.breakApart();
      if (typeof full.clearDataValidations === 'function') full.clearDataValidations();
    } catch (e) {}
    destSheet.clear();
  } else {
    destSheet = destSs.insertSheet(originalName);
  }

  // Unfreeze panes before deleting rows/columns so Google Sheets never rejects the shrink
  try {
    if (typeof destSheet.setFrozenRows === 'function') destSheet.setFrozenRows(0);
    if (typeof destSheet.setFrozenColumns === 'function') destSheet.setFrozenColumns(0);
  } catch (e) {}

  const maxRows = Math.max(1, srcSheet.getMaxRows());
  const maxCols = Math.max(1, srcSheet.getMaxColumns());
  const curCols = destSheet.getMaxColumns();
  if (curCols < maxCols) destSheet.insertColumnsAfter(curCols, maxCols - curCols);
  else if (curCols > maxCols) destSheet.deleteColumns(maxCols + 1, curCols - maxCols);

  const curRows = destSheet.getMaxRows();
  if (curRows < maxRows) destSheet.insertRowsAfter(curRows, maxRows - curRows);
  else if (curRows > maxRows) destSheet.deleteRows(maxRows + 1, curRows - maxRows);

  const lastRow = Math.max(1, srcSheet.getLastRow());
  const lastCol = Math.max(1, srcSheet.getLastColumn());
  const srcRange = srcSheet.getRange(1, 1, lastRow, lastCol);
  const destRange = destSheet.getRange(1, 1, lastRow, lastCol);

  // Merge formulas + literal values so formulas stay dynamic
  const values = srcRange.getValues();
  const formulas = srcRange.getFormulas();
  const merged = values.map((row, r) =>
    row.map((val, c) => (formulas[r] && formulas[r][c] ? formulas[r][c] : val))
  );
  destRange.setValues(merged);

  // Batched visual formatting & notes
  try { destRange.setBackgrounds(srcRange.getBackgrounds()); } catch (e) {}
  try { destRange.setFontColors(srcRange.getFontColors()); } catch (e) {}
  try { destRange.setFontWeights(srcRange.getFontWeights()); } catch (e) {}
  try { destRange.setFontStyles(srcRange.getFontStyles()); } catch (e) {}
  try { destRange.setFontSizes(srcRange.getFontSizes()); } catch (e) {}
  try { destRange.setFontFamilies(srcRange.getFontFamilies()); } catch (e) {}
  try { destRange.setHorizontalAlignments(srcRange.getHorizontalAlignments()); } catch (e) {}
  try { destRange.setVerticalAlignments(srcRange.getVerticalAlignments()); } catch (e) {}
  try { destRange.setNumberFormats(srcRange.getNumberFormats()); } catch (e) {}
  try { destRange.setNotes(srcRange.getNotes()); } catch (e) {}
  try {
    if (typeof srcRange.getWrapStrategies === 'function' && typeof destRange.setWrapStrategies === 'function') {
      destRange.setWrapStrategies(srcRange.getWrapStrategies());
    }
  } catch (e) {}

  // Merged cells
  try {
    const mergedRanges = srcRange.getMergedRanges ? srcRange.getMergedRanges() : [];
    mergedRanges.forEach(mr => {
      try { destSheet.getRange(mr.getA1Notation()).merge(); } catch (e) {}
    });
  } catch (e) {}

  // Data validations (skip any cross-sheet rule Google rejects)
  try {
    if (typeof srcRange.getDataValidations === 'function' && typeof destRange.setDataValidations === 'function') {
      destRange.setDataValidations(srcRange.getDataValidations());
    }
  } catch (e) {}

  // View settings, widths, heights, conditional formatting, protections
  try { destSheet.setFrozenRows(srcSheet.getFrozenRows()); } catch (e) {}
  try { destSheet.setFrozenColumns(srcSheet.getFrozenColumns()); } catch (e) {}
  try { destSheet.setHiddenGridlines(srcSheet.hasHiddenGridlines()); } catch (e) {}
  syncTabColor_(srcSheet, destSheet);
  try { copyConditionalFormatting_(srcSheet, destSheet); } catch (e) {}

  for (let c = 1; c <= lastCol; c++) {
    try { destSheet.setColumnWidth(c, srcSheet.getColumnWidth(c)); } catch (e) {}
  }
  for (let r = 1; r <= lastRow; r++) {
    try {
      const h = srcSheet.getRowHeight(r);
      if (h !== 21) destSheet.setRowHeight(r, h);
    } catch (e) {}
  }

  try { copyProtections(srcSheet, destSheet); } catch (e) {}
  if (options && options.makeVisible && typeof destSheet.showSheet === 'function') {
    destSheet.showSheet();
  }
  if (targetPos > 0 && typeof destSs.setActiveSheet === 'function' && typeof destSs.moveActiveSheet === 'function') {
    try {
      destSs.setActiveSheet(destSheet);
      destSs.moveActiveSheet(targetPos);
    } catch (e) {}
  }
}

/**
 * Repairs formulas that Google Sheets' cross-spreadsheet `copyTo()` corrupted into `#REF!`
 * (common with cross-tab references like `'Student Info'!A:A` or custom/Named Functions)
 * by re-applying the exact original formula strings from `srcSheet` in a single batched pass.
 */
function restoreCorruptedFormulas_(srcSheet, destSheet) {
  try {
    if (!srcSheet || !destSheet) return 0;
    const lastRow = Math.min(srcSheet.getLastRow(), destSheet.getMaxRows());
    const lastCol = Math.min(srcSheet.getLastColumn(), destSheet.getMaxColumns());
    if (lastRow < 1 || lastCol < 1) return 0;

    const srcRange = srcSheet.getRange(1, 1, lastRow, lastCol);
    const destRange = destSheet.getRange(1, 1, lastRow, lastCol);
    if (typeof srcRange.getFormulas !== 'function' || typeof destRange.getFormulas !== 'function') {
      return 0;
    }

    const srcFormulas = srcRange.getFormulas();
    let hasAnySrcFormula = false;
    for (let r = 0; r < srcFormulas.length && !hasAnySrcFormula; r++) {
      for (let c = 0; c < srcFormulas[r].length; c++) {
        if (srcFormulas[r][c]) {
          hasAnySrcFormula = true;
          break;
        }
      }
    }
    if (!hasAnySrcFormula) return 0;

    const destFormulas = destRange.getFormulas();
    const destDisplay = typeof destRange.getDisplayValues === 'function' ? destRange.getDisplayValues() : [];

    let needsFix = false;
    let fixedCount = 0;
    for (let r = 0; r < srcFormulas.length; r++) {
      for (let c = 0; c < srcFormulas[r].length; c++) {
        const sf = srcFormulas[r][c];
        if (!sf) continue;
        const df = (destFormulas[r] && destFormulas[r][c]) || '';
        const dd = (destDisplay[r] && destDisplay[r][c]) || '';
        if (df !== sf || df.indexOf('#REF!') !== -1 || dd === '#REF!') {
          needsFix = true;
          fixedCount++;
        }
      }
    }

    if (!needsFix) return 0;

    const destVals = typeof destRange.getValues === 'function' ? destRange.getValues() : [];
    const merged = [];
    for (let r = 0; r < srcFormulas.length; r++) {
      const rowOut = [];
      for (let c = 0; c < srcFormulas[r].length; c++) {
        const sf = srcFormulas[r][c];
        if (sf) {
          rowOut.push(sf);
        } else {
          const df = (destFormulas[r] && destFormulas[r][c]) || '';
          const dv = destVals[r] && destVals[r][c] !== undefined ? destVals[r][c] : '';
          rowOut.push(df || dv);
        }
      }
      merged.push(rowOut);
    }
    if (typeof destRange.setValues === 'function') {
      destRange.setValues(merged);
    }
    return fixedCount;
  } catch (e) {
    return 0;
  }
}

/**
 * Applies a run of identical column widths using batched `setColumnWidths` when available.
 */
function applyColumnWidthRun_(sheet, startCol, count, width) {
  if (count <= 0) return;
  if (count > 1 && typeof sheet.setColumnWidths === 'function') {
    sheet.setColumnWidths(startCol, count, width);
  } else {
    for (let i = 0; i < count; i++) {
      sheet.setColumnWidth(startCol + i, width);
    }
  }
}

/**
 * Copies sheet tab color from sourceSheet to targetSheet.
 */
function syncTabColor_(sourceSheet, targetSheet) {
  try {
    const colorObj = sourceSheet.getTabColorObject();
    if (colorObj) {
      targetSheet.setTabColorObject(colorObj);
      return;
    }
  } catch (e) {}
  try {
    targetSheet.setTabColor(sourceSheet.getTabColor());
  } catch (e) {}
}

/**
 * Re-maps conditional formatting rules from sourceSheet onto targetSheet ranges.
 */
function copyConditionalFormatting_(sourceSheet, targetSheet) {
  try {
    const rules = sourceSheet.getConditionalFormatRules() || [];
    if (rules.length === 0) return;
    const remapped = rules.map(rule => {
      const targetRanges = rule.getRanges().map(r => targetSheet.getRange(r.getA1Notation()));
      return rule.copy().setRanges(targetRanges).build();
    });
    targetSheet.setConditionalFormatRules(remapped);
  } catch (e) {}
}

/**
 * Strictly clones sheet and range protections from sourceSheet to targetSheet.
 */
function copyProtections(sourceSheet, targetSheet) {
  targetSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  targetSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => p.remove());

  const sheetProts = sourceSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  if (sheetProts.length > 0) {
    const sp = sheetProts[0];
    const newP = targetSheet.protect();
    newP.setDescription(sp.getDescription());
    newP.setWarningOnly(sp.isWarningOnly());
    if (!sp.isWarningOnly()) {
      newP.removeEditors(newP.getEditors());
      const editors = sp.getEditors().map(e => e.getEmail());
      if (editors.length > 0) {
        try {
          newP.addEditors(editors);
        } catch (e) {}
      }
    }
    const unprotected = sp.getUnprotectedRanges().map(r => targetSheet.getRange(r.getA1Notation()));
    newP.setUnprotectedRanges(unprotected);
  }

  sourceSheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => {
    const newP = targetSheet.getRange(p.getRange().getA1Notation()).protect();
    newP.setDescription(p.getDescription());
    newP.setWarningOnly(p.isWarningOnly());
    if (!p.isWarningOnly()) {
      newP.removeEditors(newP.getEditors());
      const editors = p.getEditors().map(e => e.getEmail());
      if (editors.length > 0) {
        try {
          newP.addEditors(editors);
        } catch (e) {}
      }
    }
  });
}
