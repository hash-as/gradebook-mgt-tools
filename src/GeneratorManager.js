/**
 * Workbook Generator & Sharing Manager
 *
 * Supports batched scans, row-by-row generation/sharing with live progress bars,
 * full Google URL or bare ID inputs, workbook-parent folder scoping, `SheetName!A1`
 * cell mappings, clickable RichText workbook links, and configurable share roles.
 */

/**
 * Scans the configured range in a single batched read and returns students who do
 * NOT yet have a workbook ID recorded, plus resolves/prepares the target Drive folder.
 */
function scanGenerateTargets(settings) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(settings.sheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Sheet "${settings.sheetName}" not found.`);

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const startRow = Math.max(1, parseInt(settings.startRow, 10) || 2);
  const requestedEnd = parseInt(settings.endRow, 10);
  const endRow = requestedEnd ? Math.min(lastRow, requestedEnd) : lastRow;

  if (!startRow || !endRow || startRow > endRow) {
    return { total: 0, skippedCount: 0, students: [] };
  }

  const nameColIdx = letterToColumn(settings.nameCol);
  const idColIdx = letterToColumn(settings.idCol);
  if (!nameColIdx || !idColIdx) {
    throw new Error('Valid Name Column and Workbook ID Column letters are required.');
  }

  const numRows = endRow - startRow + 1;
  const rowsData = sheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const existingIds = readColumnIds_(sheet, startRow, numRows, idColIdx, rowsData);
  const selectedRowSet = getSelectedRowSet_(sheet, settings);

  const students = [];
  let skippedCount = 0;
  let skippedFilter = 0;

  for (let i = 0; i < rowsData.length; i++) {
    const rowNum = startRow + i;
    if (selectedRowSet && !selectedRowSet[rowNum]) continue;
    const rowValues = rowsData[i];
    const studentName = String(rowValues[nameColIdx - 1] || '').trim();
    const existingId = existingIds[i];

    if (!studentName) continue;
    if (!rowMatchesColumnFilter_(rowValues, settings)) {
      skippedFilter++;
      continue;
    }
    if (existingId) {
      skippedCount++;
      continue;
    }

    const fileName = formatPatternFromRow_(settings.namingPattern, rowValues) || `${studentName} Workbook`;
    students.push({
      row: rowNum,
      name: studentName,
      fileName: fileName,
    });
  }

  return {
    total: students.length,
    skippedCount: skippedCount,
    skippedFilter: skippedFilter,
    students: students,
  };
}

/**
 * Previews workbook generation without creating any files (returns HTML summary string
 * for backwards compatibility with both legacy and unified sidebars).
 */
function previewGenerate(settings) {
  const scan = scanGenerateTargets(settings);
  if (scan.total === 0) {
    return `No new workbooks to generate. (${scan.skippedCount} already generated)`;
  }
  const lines = scan.students.map(s => `Row ${s.row}: ${escapeHtml_(s.name)} → "${escapeHtml_(s.fileName)}"`);
  return (
    `<strong>${scan.total} new workbook(s) ready to generate:</strong> (Skipped ${scan.skippedCount} existing)<br>` +
    lines.join('<br>')
  );
}

/**
 * Resolves (or creates) the target Drive folder once before a row-by-row generation run
 * and returns its ID + name so per-row calls do not repeatedly search Drive.
 */
function prepareGenerateFolder(settings) {
  const templateId = extractId_(settings.templateId);
  if (!templateId) throw new Error('A valid Template Workbook URL or ID is required.');
  // Validate template file is accessible before starting batch
  DriveApp.getFileById(templateId);

  const folder = resolveTargetFolder_(settings.folderName, settings.createInWorkbookFolder !== false);
  return {
    templateId: templateId,
    folderId: folder.getId(),
    folderName: folder.getName(),
  };
}

/**
 * Generates a single student's workbook (called row-by-row from ToolsSidebar for live
 * progress bars and timeout safety).
 */
function generateSingleWorkbook(settings, preloadedCtx) {
  const rowNum = parseInt(settings.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const templateId = extractId_(settings.templateId);
  if (!templateId) {
    return { success: 0, errors: [`Row ${rowNum}: Template Workbook URL or ID is required.`] };
  }

  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ctx.sheet || ss.getSheetByName(settings.sheetName) || ss.getActiveSheet();
  if (!sheet) return { success: 0, errors: [`Sheet "${settings.sheetName}" not found.`] };

  const lastCol = ctx.lastCol || sheet.getLastColumn();
  const rowValues = sheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
  if (!rowMatchesColumnFilter_(rowValues, settings)) {
    return { success: 0, skipped: 1, errors: [] };
  }
  const nameColIdx = letterToColumn(settings.nameCol);
  const idColIdx = letterToColumn(settings.idCol);
  const emailColIdx = letterToColumn(settings.emailCol);
  const dateColIdx = letterToColumn(settings.dateCol);

  const studentName = nameColIdx ? String(rowValues[nameColIdx - 1] || '').trim() : '';
  const existingId = idColIdx ? readSingleCellId_(sheet, rowNum, idColIdx, rowValues[idColIdx - 1]) : '';

  if (!studentName || existingId) {
    return { success: 0, skipped: 1, errors: [] };
  }

  try {
    const templateFile = ctx.templateFile || DriveApp.getFileById(templateId);
    const folder =
      ctx.folder ||
      (settings.resolvedFolderId
        ? DriveApp.getFolderById(settings.resolvedFolderId)
        : resolveTargetFolder_(settings.folderName, settings.createInWorkbookFolder !== false));

    const newFileName = formatPatternFromRow_(settings.namingPattern, rowValues) || `${studentName} Workbook`;
    const newFile = templateFile.makeCopy(newFileName, folder);
    const newFileId = newFile.getId();

    applyMappingsToWorkbook_(newFileId, settings.mappings, rowValues);
    writeWorkbookIdCell_(sheet.getRange(rowNum, idColIdx), newFileId, settings.writeAsLink !== false);

    let shared = false;
    let copiedTabs = 0;
    const errors = [];
    if (settings.autoShareOnGenerate) {
      const email = emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim() : '';
      if (isValidEmail_(email)) {
        try {
          const role = normalizeShareRole_(settings.shareRole);
          applyFileShareRole_(newFile, email, role);
          if (dateColIdx) {
            sheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
          }
          shared = true;
        } catch (shareErr) {
          errors.push(`Row ${rowNum} (${studentName}): Created, but sharing failed — ${shareErr.message}`);
        }
      } else {
        errors.push(`Row ${rowNum} (${studentName}): Created, but skipped sharing (missing/invalid email).`);
      }
    }

    // Optional Late-Add Onboard: copy extra template tabs immediately into the new workbook
    if (
      settings.autoCopyTabsOnGenerate &&
      Array.isArray(settings.autoCopySheetIds) &&
      settings.autoCopySheetIds.length > 0 &&
      typeof copySingleSheetIntoOpenWorkbook_ === 'function'
    ) {
      const copyTplId = extractId_(settings.autoCopyTemplateId || settings.templateId);
      if (copyTplId) {
        try {
          const copyTplSs = ctx.autoCopyTplSs || SpreadsheetApp.openById(copyTplId);
          const allCopySheets = copyTplSs.getSheets();
          const selectedCopySheets = settings.autoCopySheetIds
            .map(gid => allCopySheets.find(s => s.getSheetId() === parseInt(gid, 10)))
            .filter(Boolean);
          if (selectedCopySheets.length > 0) {
            const newSs = SpreadsheetApp.openById(newFileId);
            const moveFirst = settings.autoCopyTabPosition === 'first';
            selectedCopySheets.forEach((tplSheet, idx) => {
              const copyRes = copySingleSheetIntoOpenWorkbook_(
                tplSheet,
                newSs,
                tplSheet.getName(),
                tplSheet.getSheetId(),
                rowNum,
                { allowNewSheet: true, makeVisible: Boolean(settings.autoCopyMakeVisible) },
                moveFirst ? idx + 1 : 0
              );
              if (copyRes && copyRes.success) copiedTabs++;
              if (copyRes && copyRes.errors && copyRes.errors.length) {
                errors.push.apply(errors, copyRes.errors);
              }
            });
          }
        } catch (copyErr) {
          errors.push(`Row ${rowNum} (${studentName}): Created, but copying tabs failed — ${copyErr.message}`);
        }
      }
    }

    return {
      success: 1,
      fileId: newFileId,
      fileName: newFileName,
      shared: shared,
      copiedTabs: copiedTabs,
      errors: errors,
    };
  } catch (e) {
    return {
      success: 0,
      errors: [`Row ${rowNum} (${studentName}): ${e.message}`],
    };
  }
}

/**
 * Chunked generator: opens the template file, folder, and roster sheet ONCE per 4-student batch.
 */
function generateWorkbookChunk(settings) {
  const opts = settings || {};
  const students = Array.isArray(opts.students) ? opts.students : [];
  if (students.length === 0) return { results: [] };

  const templateId = extractId_(opts.templateId);
  if (!templateId) {
    return {
      results: students.map(s => ({
        row: s.row,
        name: s.name,
        success: 0,
        errors: [`Row ${s.row}: Template Workbook URL or ID is required.`],
      })),
    };
  }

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

  const templateFile = DriveApp.getFileById(templateId);
  const folder = opts.resolvedFolderId
    ? DriveApp.getFolderById(opts.resolvedFolderId)
    : resolveTargetFolder_(opts.folderName, opts.createInWorkbookFolder !== false);
  let autoCopyTplSs = null;
  if (opts.autoCopyTabsOnGenerate && Array.isArray(opts.autoCopySheetIds) && opts.autoCopySheetIds.length > 0) {
    const copyTplId = extractId_(opts.autoCopyTemplateId || opts.templateId);
    if (copyTplId) {
      try {
        autoCopyTplSs = SpreadsheetApp.openById(copyTplId);
      } catch (_) {}
    }
  }
  const preloadedCtx = { ss, sheet, lastCol: sheet.getLastColumn(), templateFile, folder, autoCopyTplSs };

  const results = students.map(s => {
    const res = generateSingleWorkbook(Object.assign({}, opts, { currentRow: s.row }), preloadedCtx);
    return {
      row: s.row,
      name: s.name,
      success: res && res.success ? 1 : 0,
      skipped: res && res.skipped ? 1 : 0,
      fileId: (res && res.fileId) || '',
      shared: Boolean(res && res.shared),
      errors: (res && res.errors) || [],
    };
  });
  return { results: results };
}

/**
 * Legacy single-call generator (kept for backwards compatibility with older bound scripts).
 */
function generateWorkbooks(settings) {
  const prep = prepareGenerateFolder(settings);
  const scan = scanGenerateTargets(settings);
  let createdCount = 0;
  let errorCount = 0;

  for (let i = 0; i < scan.students.length; i++) {
    const s = scan.students[i];
    const res = generateSingleWorkbook(
      Object.assign({}, settings, {
        currentRow: s.row,
        resolvedFolderId: prep.folderId,
      })
    );
    if (res.success) createdCount++;
    else if (res.errors && res.errors.length) errorCount++;
  }

  const errNote = errorCount > 0 ? ` Errors: ${errorCount}.` : '';
  return `Successfully generated ${createdCount} workbook(s) in "${prep.folderName}". Skipped ${scan.skippedCount}.${errNote}`;
}

/**
 * Scans the configured range in a single batched read and returns students with a
 * valid workbook ID, valid email, and no Date Shared timestamp yet.
 */
function scanShareTargets(settings) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(settings.sheetName) || ss.getActiveSheet();
  if (!sheet) throw new Error(`Sheet "${settings.sheetName}" not found.`);

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  const startRow = Math.max(1, parseInt(settings.startRow, 10) || 2);
  const requestedEnd = parseInt(settings.endRow, 10);
  const endRow = requestedEnd ? Math.min(lastRow, requestedEnd) : lastRow;

  if (!startRow || !endRow || startRow > endRow) {
    return { total: 0, skippedCount: 0, students: [] };
  }

  const nameColIdx = letterToColumn(settings.nameCol);
  const emailColIdx = letterToColumn(settings.emailCol);
  const idColIdx = letterToColumn(settings.idCol);
  const dateColIdx = letterToColumn(settings.dateCol);

  if (!emailColIdx || !idColIdx) {
    throw new Error('Valid Email Column and Workbook ID Column letters are required.');
  }

  const shareMode = normalizeShareMode_(settings.shareMode);
  const numRows = endRow - startRow + 1;
  const rowsData = sheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const workbookIds = readColumnIds_(sheet, startRow, numRows, idColIdx, rowsData);
  const selectedRowSet = getSelectedRowSet_(sheet, settings);

  const students = [];
  let skippedCount = 0;
  let skippedFilter = 0;

  for (let i = 0; i < rowsData.length; i++) {
    const rowNum = startRow + i;
    if (selectedRowSet && !selectedRowSet[rowNum]) continue;
    const rowValues = rowsData[i];
    const name = nameColIdx ? String(rowValues[nameColIdx - 1] || '').trim() : `Row ${rowNum}`;
    const email = String(rowValues[emailColIdx - 1] || '').trim();
    const fileId = workbookIds[i];
    const dateShared = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

    if (!email && !fileId) continue;

    if (!rowMatchesColumnFilter_(rowValues, settings)) {
      skippedFilter++;
      continue;
    }

    const skipBecauseAlreadyShared = shareMode === 'grant' && Boolean(dateShared);
    if (!isValidEmail_(email) || !fileId || skipBecauseAlreadyShared) {
      skippedCount++;
      continue;
    }

    students.push({
      row: rowNum,
      name: name || email,
      email: email,
      fileId: fileId,
    });
  }

  return {
    total: students.length,
    shareMode: shareMode,
    skippedCount: skippedCount,
    skippedFilter: skippedFilter,
    students: students,
  };
}

/**
 * Previews sharing / permission changes without modifying Drive access.
 */
function previewShare(settings) {
  const scan = scanShareTargets(settings);
  const mode = scan.shareMode || normalizeShareMode_(settings.shareMode);
  const role = normalizeShareRole_(settings.shareRole);
  if (scan.total === 0) {
    if (mode === 'revoke') return 'No matching workbooks with student access found to revoke.';
    if (mode === 'change_role') return 'No matching workbooks found to update permissions.';
    return 'No unshared workbooks found in range.';
  }
  const actionLabel =
    mode === 'revoke'
      ? 'revoke access from'
      : mode === 'change_role'
        ? `update role to ${role} for`
        : `share as ${role} with`;
  const lines = scan.students.map(
    s => `Row ${s.row}: ${escapeHtml_(s.email)} (${mode === 'revoke' ? 'remove access' : role})`
  );
  return `<strong>${scan.total} workbook(s) ready to ${actionLabel}:</strong><br>` + lines.join('<br>');
}

/**
 * Grants, updates, or revokes a single student's workbook access and logs the timestamp
 * to Date Shared column.
 */
function shareSingleWorkbook(settings, preloadedCtx) {
  const rowNum = parseInt(settings.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ctx.sheet || ss.getSheetByName(settings.sheetName) || ss.getActiveSheet();
  if (!sheet) return { success: 0, errors: [`Sheet "${settings.sheetName}" not found.`] };

  const lastCol = ctx.lastCol || sheet.getLastColumn();
  const rowValues = sheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
  if (!rowMatchesColumnFilter_(rowValues, settings)) {
    return { success: 0, skipped: 1, errors: [] };
  }

  const emailColIdx = letterToColumn(settings.emailCol);
  const idColIdx = letterToColumn(settings.idCol);
  const dateColIdx = letterToColumn(settings.dateCol);

  const email = emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim() : '';
  const fileId = idColIdx ? readSingleCellId_(sheet, rowNum, idColIdx, rowValues[idColIdx - 1]) : '';
  const dateShared = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';
  const shareMode = normalizeShareMode_(settings.shareMode);

  if (!isValidEmail_(email) || !fileId || (shareMode === 'grant' && dateShared)) {
    return { success: 0, skipped: 1, errors: [] };
  }

  const role = normalizeShareRole_(settings.shareRole);

  try {
    const file = DriveApp.getFileById(fileId);
    if (shareMode === 'revoke') {
      revokeFileAccess_(file, email);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(`Revoked: ${formatTimestamp_()}`);
      }
    } else if (shareMode === 'change_role') {
      revokeFileAccess_(file, email);
      applyFileShareRole_(file, email, role);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(`Updated (${role}): ${formatTimestamp_()}`);
      }
    } else {
      applyFileShareRole_(file, email, role);
      if (dateColIdx) {
        sheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
      }
    }
    return { success: 1, errors: [] };
  } catch (e) {
    Logger.log(`Failed to update access Row ${rowNum} (${email}): ${e.message}`);
    return { success: 0, errors: [`Row ${rowNum} (${email}): ${e.message}`] };
  }
}

/**
 * Chunked sharer: resolves the roster sheet ONCE per 4-student batch.
 */
function shareWorkbookChunk(settings) {
  const opts = settings || {};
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

  const preloadedCtx = { ss, sheet, lastCol: sheet.getLastColumn() };
  const results = students.map(s => {
    const res = shareSingleWorkbook(Object.assign({}, opts, { currentRow: s.row }), preloadedCtx);
    return {
      row: s.row,
      name: s.name,
      success: res && res.success ? 1 : 0,
      skipped: res && res.skipped ? 1 : 0,
      errors: (res && res.errors) || [],
    };
  });
  return { results: results };
}

/**
 * Legacy single-call sharer (kept for backwards compatibility with older bound scripts).
 */
function shareWorkbooks(settings) {
  const scan = scanShareTargets(settings);
  let sharedCount = 0;
  let errorCount = 0;

  for (let i = 0; i < scan.students.length; i++) {
    const res = shareSingleWorkbook(Object.assign({}, settings, { currentRow: scan.students[i].row }));
    if (res.success) sharedCount++;
    else if (res.errors && res.errors.length) errorCount++;
  }

  const errNote = errorCount > 0 ? ` Errors: ${errorCount}.` : '';
  return `Shared ${sharedCount} workbook(s). Skipped ${scan.skippedCount}.${errNote}`;
}

/* ==================== INTERNAL HELPERS ==================== */

/**
 * Applies custom cell mappings to a newly copied student workbook.
 * Supports both simple cells ("A1") and sheet-qualified cells ("Overview!B2", "'My Sheet'!C3").
 */
function applyMappingsToWorkbook_(fileId, mappings, rowValues) {
  if (!mappings || mappings.length === 0) return;
  const validMappings = mappings.filter(m => m && m.col && m.cell);
  if (validMappings.length === 0) return;

  const targetSs = SpreadsheetApp.openById(fileId);
  const defaultSheet = targetSs.getSheets()[0];

  validMappings.forEach(map => {
    const colIdx = letterToColumn(map.col);
    if (!colIdx || colIdx > rowValues.length) return;

    const ref = parseSheetAndCell_(map.cell);
    const targetSheet = ref.sheetName ? targetSs.getSheetByName(ref.sheetName) || defaultSheet : defaultSheet;
    if (!targetSheet || !ref.cell) return;

    const rawVal = rowValues[colIdx - 1];
    const finalVal = `${map.prefix || ''}${rawVal}${map.suffix || ''}`;
    targetSheet.getRange(ref.cell).setValue(finalVal);
  });
}

/**
 * Writes the new workbook's File ID back to the course workbook.
 * When `writeAsLink` is true, attaches a RichText hyperlink so the cell is clickable
 * while its raw text value remains the exact File ID (compatible with all other tools).
 */
function writeWorkbookIdCell_(range, fileId, writeAsLink) {
  if (writeAsLink) {
    const url = `https://docs.google.com/spreadsheets/d/${fileId}/edit`;
    const richText = SpreadsheetApp.newRichTextValue().setText(fileId).setLinkUrl(url).build();
    range.setRichTextValue(richText);
  } else {
    range.setValue(fileId);
  }
}

/**
 * Resolves a target Drive folder from either a Drive Folder URL/ID or a folder name.
 * When given a folder name and `createInWorkbookFolder` is true, looks for / creates
 * the folder inside the active workbook's parent Drive folder to avoid cross-semester collisions.
 */
function resolveTargetFolder_(folderInput, createInWorkbookFolder) {
  const raw = String(folderInput || '').trim() || 'Student Workbooks';

  if (looksLikeDriveIdOrUrl_(raw)) {
    const folderId = extractId_(raw);
    if (folderId) {
      return DriveApp.getFolderById(folderId);
    }
  }

  if (createInWorkbookFolder) {
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const parents = DriveApp.getFileById(ss.getId()).getParents();
      if (parents.hasNext()) {
        const parentFolder = parents.next();
        const existing = parentFolder.getFoldersByName(raw);
        if (existing.hasNext()) return existing.next();
        return parentFolder.createFolder(raw);
      }
    } catch (e) {
      Logger.log(`Could not resolve active workbook parent folder, falling back to Drive root: ${e.message}`);
    }
  }

  const rootFolders = DriveApp.getFoldersByName(raw);
  if (rootFolders.hasNext()) return rootFolders.next();
  return DriveApp.createFolder(raw);
}

function normalizeShareRole_(role) {
  const r = String(role || 'editor').trim().toLowerCase();
  if (r === 'viewer' || r === 'commenter' || r === 'editor') return r;
  return 'editor';
}

function normalizeShareMode_(mode) {
  const m = String(mode || 'grant').trim().toLowerCase();
  if (m === 'change_role' || m === 'revoke') return m;
  return 'grant';
}

function applyFileShareRole_(file, email, role) {
  if (role === 'viewer') {
    file.addViewer(email);
  } else if (role === 'commenter') {
    file.addCommenter(email);
  } else {
    file.addEditor(email);
  }
}

function revokeFileAccess_(file, email) {
  try {
    if (typeof file.removeEditor === 'function') file.removeEditor(email);
  } catch (_) {}
  try {
    if (typeof file.removeCommenter === 'function') file.removeCommenter(email);
  } catch (_) {}
  try {
    if (typeof file.removeViewer === 'function') file.removeViewer(email);
  } catch (_) {}
}

/**
 * Legacy helper retained for backwards compatibility.
 */
function formatFileName(pattern, sheet, row) {
  const rowValues = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  return formatPatternFromRow_(pattern, rowValues);
}

/**
 * Legacy helper retained for backwards compatibility.
 */
function getOrCreateFolder(folderName) {
  return resolveTargetFolder_(folderName, false);
}

/**
 * Saves Generator Sidebar settings to DocumentProperties (per workbook).
 */
function saveSettings(settings) {
  const docProperties = PropertiesService.getDocumentProperties();
  docProperties.setProperty('GENERATOR_SETTINGS', JSON.stringify(settings));
  return 'Settings saved.';
}

/**
 * Retrieves saved Generator Sidebar settings from DocumentProperties,
 * falling back to legacy UserProperties for seamless migration.
 */
function getSettings() {
  const docSaved = PropertiesService.getDocumentProperties().getProperty('GENERATOR_SETTINGS');
  if (docSaved) {
    return JSON.parse(docSaved);
  }
  const legacySaved = PropertiesService.getUserProperties().getProperty('GENERATOR_SETTINGS');
  if (legacySaved) {
    return JSON.parse(legacySaved);
  }
  return null;
}
