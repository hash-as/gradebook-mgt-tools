/**
 * Workbook-to-Workbook Sheet Sync Hub Manager
 *
 * Lets instructors link other course workbooks (remembered per workbook in DocumentProperties),
 * compare tabs side-by-side in `SheetSyncHubModal.html`, and Push or Pull individual or
 * multiple tabs in either:
 *   - "full":        Exact clone preserving target GID, formulas, formatting, conditional
 *                    formatting, filters, bandings, frozen panes, tab color, and protections.
 *   - "layout_only": Syncs header row(s), column widths, frozen panes, gridlines, tab color,
 *                    conditional formatting, and data validations while keeping target student
 *                    rows below `headerRows` intact.
 */

const LINKED_SYNC_WORKBOOKS_KEY_ = 'LINKED_SYNC_WORKBOOKS';

function loadLinkedSyncWorkbooks_() {
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty(LINKED_SYNC_WORKBOOKS_KEY_);
  let parsed = {};
  try {
    parsed = raw ? JSON.parse(raw) : {};
  } catch (e) {}
  return {
    activeId: String(parsed.activeId || '').trim(),
    workbooks: Array.isArray(parsed.workbooks) ? parsed.workbooks : [],
    ignoredSheets: Array.isArray(parsed.ignoredSheets) ? parsed.ignoredSheets : [],
  };
}

function saveLinkedSyncWorkbooks_(state) {
  PropertiesService.getDocumentProperties().setProperty(LINKED_SYNC_WORKBOOKS_KEY_, JSON.stringify(state));
}

function serializeWorkbookSheets_(ss) {
  const sheets = (ss.getSheets() || []).map(s => {
    let tabColor = '';
    try {
      tabColor = s.getTabColor() || '';
    } catch (e) {}
    return {
      id: s.getSheetId(),
      name: s.getName(),
      isHidden: typeof s.isSheetHidden === 'function' ? Boolean(s.isSheetHidden()) : false,
      rows: typeof s.getLastRow === 'function' ? s.getLastRow() : 0,
      cols: typeof s.getLastColumn === 'function' ? s.getLastColumn() : 0,
      tabColor: tabColor,
    };
  });
  return {
    id: typeof ss.getId === 'function' ? ss.getId() : '',
    name: typeof ss.getName === 'function' ? ss.getName() : 'Workbook',
    url: typeof ss.getUrl === 'function' ? ss.getUrl() : '',
    sheets: sheets,
  };
}

/**
 * Opens the interactive Sheet Sync Hub modal dialog inside Google Sheets.
 */
function showSheetSyncHubModal() {
  const html = HtmlService.createHtmlOutputFromFile('SheetSyncHubModal').setWidth(760).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'Sheet Sync Hub');
  return { opened: true };
}

/**
 * Returns complete side-by-side data for the Sheet Sync Hub modal.
 */
function getSheetSyncHubData(payload) {
  const opts = payload || {};
  const localSs = SpreadsheetApp.getActiveSpreadsheet();
  const localWorkbook = serializeWorkbookSheets_(localSs);

  const saved = loadLinkedSyncWorkbooks_();
  const requestedId = String(opts.targetWorkbookId !== undefined ? opts.targetWorkbookId : saved.activeId || '').trim();

  let targetWorkbook = null;
  let targetError = '';

  if (requestedId) {
    if (requestedId === localWorkbook.id) {
      targetError = 'That URL points to this same workbook. Link a different course workbook.';
    } else {
      try {
        const targetSs = SpreadsheetApp.openById(requestedId);
        targetWorkbook = serializeWorkbookSheets_(targetSs);

        // Keep saved name/url fresh and remember activeId
        const idx = saved.workbooks.findIndex(w => w.id === requestedId);
        const entry = { id: targetWorkbook.id, name: targetWorkbook.name, url: targetWorkbook.url };
        if (idx === -1) saved.workbooks.push(entry);
        else saved.workbooks[idx] = entry;
        saved.activeId = requestedId;
        saveLinkedSyncWorkbooks_(saved);
      } catch (e) {
        targetError = `Could not open linked workbook (${e.message}). Check sharing permissions.`;
      }
    }
  }

  return {
    localWorkbook: localWorkbook,
    linkedWorkbooks: saved.workbooks,
    ignoredSheets: saved.ignoredSheets || [],
    activeTargetId: targetWorkbook ? targetWorkbook.id : requestedId,
    targetWorkbook: targetWorkbook,
    targetError: targetError,
  };
}

/**
 * Toggles a sheet name in/out of this workbook's ignored sheets list for Sheet Sync Hub.
 */
function toggleIgnoreSyncSheet(payload) {
  const name = String((payload && payload.sheetName) || '').trim();
  if (!name) throw new Error('Sheet name is required.');
  const saved = loadLinkedSyncWorkbooks_();
  const list = Array.isArray(saved.ignoredSheets) ? saved.ignoredSheets.slice() : [];
  const idx = list.indexOf(name);
  if (idx === -1) list.push(name);
  else list.splice(idx, 1);
  list.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
  saved.ignoredSheets = list;
  saveLinkedSyncWorkbooks_(saved);
  return getSheetSyncHubData({ targetWorkbookId: payload && payload.targetWorkbookId });
}

/**
 * Links a Google Spreadsheet by URL or ID, saves it to the workbook's linked list,
 * selects it as active, and returns refreshed Hub data.
 */
function linkSyncWorkbook(payload) {
  const opts = payload || {};
  const raw = String(opts.urlOrId || opts.workbookId || '').trim();
  const id = extractId_(raw) || raw;
  if (!id) throw new Error('Enter a valid Google Spreadsheet URL or ID.');

  const localSs = SpreadsheetApp.getActiveSpreadsheet();
  const localId = typeof localSs.getId === 'function' ? localSs.getId() : '';
  if (localId && id === localId) {
    throw new Error('Cannot link this workbook to itself. Paste another course workbook URL or ID.');
  }

  let targetSs;
  try {
    targetSs = SpreadsheetApp.openById(id);
  } catch (e) {
    throw new Error('Could not open that Google Spreadsheet. Check the URL/ID and make sure you have edit access.');
  }

  const saved = loadLinkedSyncWorkbooks_();
  const entry = {
    id: typeof targetSs.getId === 'function' ? targetSs.getId() : id,
    name: typeof targetSs.getName === 'function' ? targetSs.getName() : 'Linked Workbook',
    url: typeof targetSs.getUrl === 'function' ? targetSs.getUrl() : `https://docs.google.com/spreadsheets/d/${id}/edit`,
  };
  const idx = saved.workbooks.findIndex(w => w.id === entry.id);
  if (idx === -1) saved.workbooks.push(entry);
  else saved.workbooks[idx] = entry;
  saved.workbooks.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
  saved.activeId = entry.id;
  saveLinkedSyncWorkbooks_(saved);

  return getSheetSyncHubData({ targetWorkbookId: entry.id });
}

/**
 * Removes a workbook from this workbook's saved linked list.
 */
function unlinkSyncWorkbook(payload) {
  const id = String((payload && payload.workbookId) || '').trim();
  const saved = loadLinkedSyncWorkbooks_();
  saved.workbooks = saved.workbooks.filter(w => w.id !== id);
  if (saved.activeId === id) {
    saved.activeId = saved.workbooks.length > 0 ? saved.workbooks[0].id : '';
  }
  saveLinkedSyncWorkbooks_(saved);
  return getSheetSyncHubData({ targetWorkbookId: saved.activeId });
}

/**
 * Compares header row(s) of a shared tab between This Workbook and a Linked Workbook
 * so the instructor can inspect added, missing, or changed columns before syncing.
 */
function getSheetHeaderDiff(payload) {
  const opts = payload || {};
  const targetId = String(opts.targetWorkbookId || '').trim();
  const sheetName = String(opts.sheetName || '').trim();
  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  if (!targetId || !sheetName) throw new Error('Target workbook and sheet name are required.');

  const localSs = SpreadsheetApp.getActiveSpreadsheet();
  const targetSs = SpreadsheetApp.openById(targetId);
  const localSheet = localSs.getSheetByName(sheetName);
  const targetSheet = targetSs.getSheetByName(sheetName);
  if (!localSheet || !targetSheet) {
    throw new Error(`Sheet "${sheetName}" must exist in both workbooks to compare headers.`);
  }

  const readHeaders = sh => {
    const lc = sh.getLastColumn();
    if (lc < 1 || headerRow > sh.getMaxRows()) return [];
    return sh.getRange(headerRow, 1, 1, lc).getDisplayValues()[0].map(v => String(v || '').trim());
  };

  const localHeaders = readHeaders(localSheet);
  const targetHeaders = readHeaders(targetSheet);
  const localSet = new Set(localHeaders.filter(Boolean).map(h => h.toLowerCase()));
  const targetSet = new Set(targetHeaders.filter(Boolean).map(h => h.toLowerCase()));

  const onlyInLocal = localHeaders
    .map((h, i) => ({ col: columnToLetter_(i + 1), header: h }))
    .filter(x => x.header && !targetSet.has(x.header.toLowerCase()));
  const onlyInTarget = targetHeaders
    .map((h, i) => ({ col: columnToLetter_(i + 1), header: h }))
    .filter(x => x.header && !localSet.has(x.header.toLowerCase()));

  const maxLen = Math.max(localHeaders.length, targetHeaders.length);
  const positionDiffs = [];
  let sameCount = 0;
  for (let i = 0; i < maxLen; i++) {
    const l = localHeaders[i] || '';
    const t = targetHeaders[i] || '';
    if (l === t) {
      if (l) sameCount++;
    } else {
      positionDiffs.push({ col: columnToLetter_(i + 1), local: l, target: t });
    }
  }

  return {
    sheetName: sheetName,
    headerRow: headerRow,
    localName: localSs.getName(),
    targetName: targetSs.getName(),
    sameCount: sameCount,
    onlyInLocal: onlyInLocal,
    onlyInTarget: onlyInTarget,
    positionDiffs: positionDiffs,
  };
}

/**
 * Reorders shared tabs (matching by name) and syncs their tab colors from source → destination.
 */
function syncTabOrderBetweenWorkbooks(payload) {
  const opts = payload || {};
  const direction = opts.direction === 'pull' ? 'pull' : 'push';
  const targetId = String(opts.targetWorkbookId || '').trim();
  if (!targetId) throw new Error('Select or link another workbook first.');

  const localSs = SpreadsheetApp.getActiveSpreadsheet();
  const targetSs = SpreadsheetApp.openById(targetId);
  const sourceSs = direction === 'push' ? localSs : targetSs;
  const destSs = direction === 'push' ? targetSs : localSs;

  const sourceSheets = sourceSs.getSheets() || [];
  let reorderedCount = 0;
  let pos = 1;

  sourceSheets.forEach(srcSheet => {
    const destSheet = destSs.getSheetByName(srcSheet.getName());
    if (!destSheet) return;
    syncTabColor_(srcSheet, destSheet);
    if (typeof destSs.setActiveSheet === 'function' && typeof destSs.moveActiveSheet === 'function') {
      try {
        destSs.setActiveSheet(destSheet);
        destSs.moveActiveSheet(pos);
      } catch (e) {}
    }
    pos++;
    reorderedCount++;
  });

  return {
    direction: direction,
    reorderedCount: reorderedCount,
    hubData: getSheetSyncHubData({ targetWorkbookId: targetId }),
  };
}

/**
 * Syncs one or more sheets between This Workbook and one or more Linked Workbooks.
 *
 * @param {{
 *   direction: 'push'|'pull',
 *   targetWorkbookId?: string,
 *   targetWorkbookIds?: string[],
 *   sheetIds: Array<number|string>,
 *   mode?: 'full'|'layout_only'|'layout_and_formulas',
 *   headerRows?: number,
 *   makeVisible?: boolean,
 *   tabPosition?: 'default'|'first'
 * }} payload
 */
function syncSheetsBetweenWorkbooks(payload) {
  const opts = payload || {};
  const direction = opts.direction === 'pull' ? 'pull' : 'push';
  const mode =
    opts.mode === 'layout_and_formulas'
      ? 'layout_and_formulas'
      : opts.mode === 'layout_only'
        ? 'layout_only'
        : 'full';
  const headerRows = Math.max(1, parseInt(opts.headerRows, 10) || 1);

  const targetIds =
    Array.isArray(opts.targetWorkbookIds) && opts.targetWorkbookIds.length > 0
      ? opts.targetWorkbookIds.map(id => String(id || '').trim()).filter(Boolean)
      : [String(opts.targetWorkbookId || '').trim()].filter(Boolean);

  if (targetIds.length === 0) throw new Error('Select or link another workbook first.');
  if (direction === 'pull' && targetIds.length > 1) {
    throw new Error('Pulling from multiple workbooks at once is not supported. Select one workbook.');
  }

  const gids = Array.isArray(opts.sheetIds)
    ? opts.sheetIds.map(v => parseInt(v, 10)).filter(n => !isNaN(n))
    : [];
  if (gids.length === 0) throw new Error('Select at least one sheet to sync.');

  const localSs = SpreadsheetApp.getActiveSpreadsheet();
  let createdCount = 0;
  let updatedCount = 0;
  let workbooksUpdated = 0;
  const errors = [];
  const moveFirst = opts.tabPosition === 'first';

  targetIds.forEach(targetId => {
    let targetSs;
    try {
      targetSs = SpreadsheetApp.openById(targetId);
    } catch (e) {
      errors.push(`Workbook (${targetId}): ${e.message}`);
      return;
    }

    const sourceSs = direction === 'push' ? localSs : targetSs;
    const destSs = direction === 'push' ? targetSs : localSs;
    const destLabel = targetIds.length > 1 ? `[${destSs.getName()}] ` : '';

    const sourceSheets = sourceSs.getSheets() || [];
    const selectedSheets = gids
      .map(gid => sourceSheets.find(s => s.getSheetId() === gid))
      .filter(Boolean);

    if (selectedSheets.length === 0) {
      errors.push(`${destLabel}Could not find the selected sheet(s) in the source workbook.`);
      return;
    }

    let wbHadSuccess = false;
    selectedSheets.forEach((srcSheet, idx) => {
      const srcName = srcSheet.getName();
      const srcGid = srcSheet.getSheetId();
      const existingDest = (destSs.getSheets() || []).find(s => s.getName() === srcName);
      const targetPos = moveFirst ? idx + 1 : 0;

      if ((mode === 'layout_only' || mode === 'layout_and_formulas') && existingDest) {
        try {
          syncSheetLayoutOnly_(srcSheet, existingDest, destSs, headerRows, opts, targetPos);
          if (mode === 'layout_and_formulas') {
            syncSheetFormulaColumns_(srcSheet, existingDest, headerRows);
          }
          updatedCount++;
          wbHadSuccess = true;
        } catch (e) {
          errors.push(`${destLabel}"${srcName}": ${e.message}`);
        }
        return;
      }

      // Full tab copy/overwrite (or creating a brand-new sheet in layout/formula mode)
      const res = copySingleSheetIntoOpenWorkbook_(
        srcSheet,
        destSs,
        srcName,
        existingDest ? existingDest.getSheetId() : srcGid,
        idx + 1,
        { allowNewSheet: true, makeVisible: Boolean(opts.makeVisible) },
        targetPos
      );
      if (res && res.success) {
        if (existingDest) updatedCount++;
        else createdCount++;
        wbHadSuccess = true;
      } else if (res && res.errors && res.errors.length) {
        errors.push.apply(
          errors,
          res.errors.map(msg => `${destLabel}"${srcName}": ${String(msg).replace(/^Row \d+:\s*/i, '')}`)
        );
      }
    });

    if (wbHadSuccess) workbooksUpdated++;
  });

  const refreshTargetId = String(opts.targetWorkbookId || targetIds[0] || '').trim();
  return {
    direction: direction,
    mode: mode,
    syncedCount: createdCount + updatedCount,
    createdCount: createdCount,
    updatedCount: updatedCount,
    workbooksUpdated: workbooksUpdated,
    errors: errors,
    hubData: getSheetSyncHubData({ targetWorkbookId: refreshTargetId }),
  };
}

/**
 * Copies formula cells below `headerRows` from `srcSheet` into `destSheet` while preserving
 * all manual (non-formula) student data in `destSheet`.
 */
function syncSheetFormulaColumns_(srcSheet, destSheet, headerRows) {
  const startRow = headerRows + 1;
  const srcLastRow = srcSheet.getLastRow();
  const srcLastCol = srcSheet.getLastColumn();
  if (srcLastRow < startRow || srcLastCol < 1) return;

  const numRows = srcLastRow - startRow + 1;
  const srcFormulas = srcSheet.getRange(startRow, 1, numRows, srcLastCol).getFormulas();

  // Identify columns that contain at least one formula in the data area
  const formulaCols = [];
  for (let c = 0; c < srcLastCol; c++) {
    let hasFormula = false;
    for (let r = 0; r < numRows; r++) {
      if (srcFormulas[r][c]) {
        hasFormula = true;
        break;
      }
    }
    if (hasFormula) formulaCols.push(c);
  }
  if (formulaCols.length === 0) return;

  const destMaxRows = destSheet.getMaxRows();
  if (destMaxRows < srcLastRow) {
    destSheet.insertRowsAfter(destMaxRows, srcLastRow - destMaxRows);
  }
  const destMaxCols = destSheet.getMaxColumns();
  if (destMaxCols < srcLastCol) {
    destSheet.insertColumnsAfter(destMaxCols, srcLastCol - destMaxCols);
  }

  // Write only formula cells per formula column, preserving existing non-formula values
  formulaCols.forEach(c => {
    const colRange = destSheet.getRange(startRow, c + 1, numRows, 1);
    const destVals = colRange.getValues();
    const destFms = colRange.getFormulas();
    const merged = [];
    for (let r = 0; r < numRows; r++) {
      if (srcFormulas[r][c]) {
        merged.push([srcFormulas[r][c]]);
      } else {
        merged.push([destFms[r][0] ? destFms[r][0] : destVals[r][0]]);
      }
    }
    colRange.setValues(merged);
  });
}

function syncColumnWidthsBatched_(srcSheet, destSheet, colCount) {
  if (!srcSheet || !destSheet || colCount < 1) return;
  if (typeof srcSheet.getColumnWidth !== 'function') return;
  const applyRun =
    typeof applyColumnWidthRun_ === 'function'
      ? applyColumnWidthRun_
      : (sh, startCol, count, w) => {
          if (count > 1 && typeof sh.setColumnWidths === 'function') sh.setColumnWidths(startCol, count, w);
          else for (let k = 0; k < count; k++) sh.setColumnWidth(startCol + k, w);
        };
  let runStart = 1;
  let runWidth = srcSheet.getColumnWidth(1);
  for (let c = 2; c <= colCount; c++) {
    const w = srcSheet.getColumnWidth(c);
    if (w !== runWidth) {
      try { applyRun(destSheet, runStart, c - runStart, runWidth); } catch (err) {}
      runStart = c;
      runWidth = w;
    }
  }
  try { applyRun(destSheet, runStart, colCount - runStart + 1, runWidth); } catch (err) {}
}

/**
 * Syncs header rows (1..headerRows), column widths, frozen panes, gridlines, tab color,
 * conditional formatting rules, and data validations from `srcSheet` into `destSheet`
 * while preserving all student data rows below `headerRows`.
 */
function syncSheetLayoutOnly_(srcSheet, destSheet, destSs, headerRows, opts, targetPos) {
  let tempSheet = null;
  try {
    tempSheet = srcSheet.copyTo(destSs);
  } catch (e) {
    // Fallback when cross-spreadsheet sheet.copyTo() crashes: sync header rows & view directly via batched API
    const srcMaxCols = Math.max(1, srcSheet.getLastColumn());
    const curCols = destSheet.getMaxColumns();
    if (curCols < srcMaxCols) destSheet.insertColumnsAfter(curCols, srcMaxCols - curCols);
    const effectiveHeaderRows = Math.min(headerRows, Math.max(1, srcSheet.getMaxRows()));
    if (destSheet.getMaxRows() < effectiveHeaderRows) {
      destSheet.insertRowsAfter(destSheet.getMaxRows(), effectiveHeaderRows - destSheet.getMaxRows());
    }
    const srcHdr = srcSheet.getRange(1, 1, effectiveHeaderRows, srcMaxCols);
    const dstHdr = destSheet.getRange(1, 1, effectiveHeaderRows, srcMaxCols);
    const vals = srcHdr.getValues();
    const fms = srcHdr.getFormulas();
    dstHdr.setValues(vals.map((row, r) => row.map((v, c) => (fms[r] && fms[r][c] ? fms[r][c] : v))));
    try { dstHdr.setBackgrounds(srcHdr.getBackgrounds()); } catch (err) {}
    try { dstHdr.setFontColors(srcHdr.getFontColors()); } catch (err) {}
    try { dstHdr.setFontWeights(srcHdr.getFontWeights()); } catch (err) {}
    try { dstHdr.setHorizontalAlignments(srcHdr.getHorizontalAlignments()); } catch (err) {}
    syncColumnWidthsBatched_(srcSheet, destSheet, srcMaxCols);
    try { destSheet.setFrozenRows(srcSheet.getFrozenRows()); } catch (err) {}
    try { destSheet.setFrozenColumns(srcSheet.getFrozenColumns()); } catch (err) {}
    syncTabColor_(srcSheet, destSheet);
    if (opts && opts.makeVisible && typeof destSheet.showSheet === 'function') destSheet.showSheet();
    if (targetPos > 0 && typeof destSs.setActiveSheet === 'function' && typeof destSs.moveActiveSheet === 'function') {
      try { destSs.setActiveSheet(destSheet); destSs.moveActiveSheet(targetPos); } catch (err) {}
    }
    return;
  }
  try {
    const srcMaxCols = tempSheet.getMaxColumns();
    const curCols = destSheet.getMaxColumns();
    if (curCols < srcMaxCols) {
      destSheet.insertColumnsAfter(curCols, srcMaxCols - curCols);
    }

    const effectiveHeaderRows = Math.min(headerRows, tempSheet.getMaxRows());
    if (destSheet.getMaxRows() < effectiveHeaderRows) {
      destSheet.insertRowsAfter(destSheet.getMaxRows(), effectiveHeaderRows - destSheet.getMaxRows());
    }

    // 1. Copy header rows (values, formulas, formatting, merges)
    if (effectiveHeaderRows > 0 && srcMaxCols > 0) {
      tempSheet.getRange(1, 1, effectiveHeaderRows, srcMaxCols).copyTo(destSheet.getRange(1, 1));
      for (let r = 1; r <= effectiveHeaderRows; r++) {
        if (typeof tempSheet.getRowHeight === 'function' && typeof destSheet.setRowHeight === 'function') {
          destSheet.setRowHeight(r, tempSheet.getRowHeight(r));
        }
      }
    }

    // 2. Sync column widths (run-length batched) & view settings
    syncColumnWidthsBatched_(tempSheet, destSheet, srcMaxCols);
    if (typeof destSheet.setFrozenRows === 'function') destSheet.setFrozenRows(tempSheet.getFrozenRows());
    if (typeof destSheet.setFrozenColumns === 'function') destSheet.setFrozenColumns(tempSheet.getFrozenColumns());
    if (typeof destSheet.setHiddenGridlines === 'function') {
      destSheet.setHiddenGridlines(tempSheet.hasHiddenGridlines());
    }
    syncTabColor_(srcSheet, destSheet);

    // 3. Copy conditional formatting rules
    if (typeof destSheet.clearConditionalFormatRules === 'function') {
      destSheet.clearConditionalFormatRules();
    }
    copyConditionalFormatting_(tempSheet, destSheet);

    // 4. Copy data validations & cell formatting on data rows (without touching cell values!)
    const dataStartRow = effectiveHeaderRows + 1;
    const sharedRows = Math.min(tempSheet.getMaxRows(), destSheet.getMaxRows()) - effectiveHeaderRows;
    if (sharedRows > 0 && srcMaxCols > 0) {
      const srcDataRange = tempSheet.getRange(dataStartRow, 1, sharedRows, srcMaxCols);
      const destDataRange = destSheet.getRange(dataStartRow, 1, sharedRows, srcMaxCols);
      if (typeof srcDataRange.copyTo === 'function' && typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.CopyPasteType) {
        srcDataRange.copyTo(destDataRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        srcDataRange.copyTo(destDataRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      }
    }

    if (opts && opts.makeVisible && typeof destSheet.showSheet === 'function') {
      destSheet.showSheet();
    }
    if (targetPos > 0 && typeof destSs.setActiveSheet === 'function' && typeof destSs.moveActiveSheet === 'function') {
      try {
        destSs.setActiveSheet(destSheet);
        destSs.moveActiveSheet(targetPos);
      } catch (e) {}
    }
  } finally {
    try {
      destSs.deleteSheet(tempSheet);
    } catch (e) {}
  }
}
