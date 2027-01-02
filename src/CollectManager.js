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

  const useRosterId = isRosterSentinel_(options.studentIdCol);
  const idColIdx = useRosterId ? 0 : letterToColumn(options.studentIdCol);
  if (!useRosterId && !idColIdx) throw new Error('A valid Workbook ID Column is required.');

  const nameColIdx = letterToColumn(options.studentNameCol) || 1;
  const rosterMap = useRosterId ? loadCentralRosterMap_(ss) : null;
  if (useRosterId && !rosterMap) {
    throw new Error('Central Roster sheet is not configured. Set it in ⚙ Course Defaults, or choose a column on this sheet.');
  }
  const items = normalizeCollectItems_(options);
  const destColIndices = items.map(it => letterToColumn(it.destCol)).filter(Boolean);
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
  const workbookIds = idColIdx ? readColumnIds_(rosterSheet, startRow, numRows, idColIdx, rowsData) : [];
  const selectedRowSet = getSelectedRowSet_(rosterSheet, options);

  const students = [];
  let skippedExisting = 0;
  let skippedFilter = 0;

  for (let i = 0; i < rowsData.length; i++) {
    const rowNum = startRow + i;
    if (selectedRowSet && !selectedRowSet[rowNum]) continue;
    const rowValues = rowsData[i];
    const rawName = nameColIdx <= rowValues.length ? rowValues[nameColIdx - 1] : '';
    const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
    const wbId = useRosterId ? (rosterEntry ? rosterEntry.workbookId : '') : workbookIds[i];
    if (!wbId) continue;

    if (!rowMatchesColumnFilter_(rowValues, options)) {
      skippedFilter++;
      continue;
    }

    if (options.skipExistingDest && destColIndices.length > 0) {
      const allFilled = destColIndices.every(cIdx => String(rowValues[cIdx - 1] || '').trim() !== '');
      if (allFilled) {
        skippedExisting++;
        continue;
      }
    }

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
 * Pulls data (and/or Drive Last Modified timestamp or Health Check) from a SINGLE student's
 * workbook back into the course workbook.
 *
 * Modes (`options.extractMode`):
 *   - "cell":          Reads one or more fixed A1 cells (`collectItems` or `sourceCell`).
 *   - "match_row":     Finds label(s) in `sourceMatchCol` and reads corresponding `sourceValueCol`.
 *   - "last_modified": Only reads the student workbook's Drive Last Modified date (no sheet open).
 *   - "health_check":  Checks Drive link validity, student sharing access, and days since last edit.
 */
function collectFromSingleStudent(options, preloadedCtx) {
  const rowNum = parseInt(options.currentRow, 10);
  if (!rowNum || rowNum < 1) {
    return { success: 0, errors: ['Invalid row number.'] };
  }

  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ctx.rosterSheet || ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!rosterSheet) return { success: 0, errors: ['Roster sheet not found.'] };

  const useRosterId = isRosterSentinel_(options.studentIdCol);
  const useRosterEmail = isRosterSentinel_(options.studentEmailCol);
  const idColIdx = useRosterId ? 0 : letterToColumn(options.studentIdCol);
  const nameColIdx = letterToColumn(options.studentNameCol) || 1;
  const emailColIdx = !useRosterEmail && options.studentEmailCol ? letterToColumn(options.studentEmailCol) : 0;
  const items = normalizeCollectItems_(options);
  const destColIdx = options.destCol ? letterToColumn(options.destCol) : (items[0] ? letterToColumn(items[0].destCol) : 0);
  const lastModColIdx = options.lastModifiedCol ? letterToColumn(options.lastModifiedCol) : 0;
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const mode = normalizeCollectMode_(options.extractMode);

  const lastCol = ctx.lastCol || rosterSheet.getLastColumn();
  const rowValues = rosterSheet.getRange(rowNum, 1, 1, lastCol).getDisplayValues()[0];
  if (!rowMatchesColumnFilter_(rowValues, options)) {
    return { success: 0, skipped: 1, errors: [] };
  }
  const rawName = nameColIdx <= rowValues.length ? String(rowValues[nameColIdx - 1] || '').trim() : '';
  const rosterMap = Object.prototype.hasOwnProperty.call(ctx, 'rosterMap')
    ? ctx.rosterMap
    : useRosterId || useRosterEmail
      ? loadCentralRosterMap_(ss)
      : null;
  const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
  const studentId = useRosterId
    ? (rosterEntry ? rosterEntry.workbookId : '')
    : (idColIdx ? readSingleCellId_(rosterSheet, rowNum, idColIdx, rowValues[idColIdx - 1]) : '');

  if (!studentId) {
    return { success: 0, skipped: 1, errors: [] };
  }

  const destColIndices = items.map(it => letterToColumn(it.destCol)).filter(Boolean);
  if (options.skipExistingDest && destColIndices.length > 0) {
    const allFilled = destColIndices.every(cIdx => String(rowValues[cIdx - 1] || '').trim() !== '');
    if (allFilled) {
      return { success: 0, skipped: 1, errors: [] };
    }
  }

  try {
    if (mode === 'health_check') {
      const studentEmail = useRosterEmail
        ? String((rosterEntry && rosterEntry.email) || '').trim().toLowerCase()
        : (emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim().toLowerCase() : '');
      const staleDays = Math.max(1, parseInt(options.staleDays, 10) || 14);
      const audit = auditStudentWorkbookHealth_(studentId, studentEmail, staleDays);

      if (destColIdx) {
        rosterSheet.getRange(rowNum, destColIdx).setValue(audit.summary);
      }
      if (lastModColIdx && audit.lastUpdatedDate) {
        rosterSheet.getRange(rowNum, lastModColIdx).setValue(formatTimestamp_(audit.lastUpdatedDate));
      }
      if (dateColIdx) {
        rosterSheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
      }
      return { success: 1, warning: audit.hasWarning, healthStatus: audit.summary, errors: [] };
    }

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
      if (items.length === 0) {
        return { success: 0, errors: [`Row ${rowNum}: At least one Destination Column is required for "${mode}" mode.`] };
      }

      const studentSs = SpreadsheetApp.openById(studentId);
      const sourceSheet = findStudentTargetSheet_(studentSs, options.sourceGid, options.sourceSheetName);
      if (!sourceSheet) {
        const desc = options.sourceSheetName || `GID ${options.sourceGid}`;
        return { success: 0, errors: [`Row ${rowNum}: Source sheet (${desc}) not found.`] };
      }

      const onlyIfNonEmpty = options.onlyOverwriteNonEmpty !== false;
      const itemErrors = [];

      if (mode === 'cell') {
        items.forEach(item => {
          const dIdx = letterToColumn(item.destCol);
          if (!dIdx) return;
          if (options.skipExistingDest && String(rowValues[dIdx - 1] || '').trim()) return;
          const cellRef = String(item.sourceCell || '').trim().toUpperCase();
          if (!cellRef) {
            itemErrors.push(`Row ${rowNum}: Source Cell (e.g. B5) is required for column ${item.destCol}.`);
            return;
          }
          const pulledValue = String(sourceSheet.getRange(cellRef).getDisplayValue() || '').trim();
          if (pulledValue || !onlyIfNonEmpty) {
            rosterSheet.getRange(rowNum, dIdx).setValue(pulledValue);
          }
        });
      } else {
        // match_row mode: read match column once for all items
        const matchColIdx = letterToColumn(options.sourceMatchCol || 'A');
        if (!matchColIdx) {
          return { success: 0, errors: [`Row ${rowNum}: Valid Source Match Col is required.`] };
        }
        const lastSheetRow = Math.max(sourceSheet.getLastRow(), 1);
        const matchValues = sourceSheet.getRange(1, matchColIdx, lastSheetRow, 1).getDisplayValues();
        const headerValues = ctx.headerValues || rosterSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];

        items.forEach(item => {
          const dIdx = letterToColumn(item.destCol);
          if (!dIdx) return;
          if (options.skipExistingDest && String(rowValues[dIdx - 1] || '').trim()) return;

          const valueColIdx = letterToColumn(item.sourceValueCol || options.sourceValueCol || 'B');
          if (!valueColIdx) {
            itemErrors.push(`Row ${rowNum}: Valid Source Value Col is required for column ${item.destCol}.`);
            return;
          }
          const searchLabel =
            String(item.matchLabel || '').trim() ||
            String(headerValues[dIdx - 1] || '').trim();
          if (!searchLabel) {
            itemErrors.push(`Row ${rowNum}: Match Label (or Destination header for ${item.destCol}) is empty.`);
            return;
          }

          let foundRow = -1;
          for (let i = 0; i < matchValues.length; i++) {
            if (String(matchValues[i][0] || '').trim().toLowerCase() === searchLabel.toLowerCase()) {
              foundRow = i + 1;
              break;
            }
          }
          if (foundRow === -1) {
            itemErrors.push(
              `Row ${rowNum}: "${searchLabel}" not found in column ${options.sourceMatchCol || 'A'} of "${sourceSheet.getName()}".`
            );
            return;
          }

          const pulledValue = String(sourceSheet.getRange(foundRow, valueColIdx).getDisplayValue() || '').trim();
          if (pulledValue || !onlyIfNonEmpty) {
            rosterSheet.getRange(rowNum, dIdx).setValue(pulledValue);
          }
        });
      }

      if (itemErrors.length > 0 && itemErrors.length >= items.length) {
        return { success: 0, errors: itemErrors };
      }
      if (lastModColIdx && lastUpdatedDate) {
        rosterSheet.getRange(rowNum, lastModColIdx).setValue(formatTimestamp_(lastUpdatedDate));
      }
      if (dateColIdx) {
        rosterSheet.getRange(rowNum, dateColIdx).setValue(formatTimestamp_());
      }
      return { success: 1, errors: itemErrors };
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
  if (m === 'cell' || m === 'match_row' || m === 'last_modified' || m === 'health_check') return m;
  return 'cell';
}

function normalizeCollectItems_(options) {
  const opts = options || {};
  if (Array.isArray(opts.collectItems) && opts.collectItems.length > 0) {
    const valid = opts.collectItems
      .filter(it => it && String(it.destCol || '').trim())
      .map(it => ({
        destCol: String(it.destCol || '').trim().toUpperCase(),
        sourceCell: String(it.sourceCell || '').trim().toUpperCase(),
        sourceValueCol: String(it.sourceValueCol || opts.sourceValueCol || 'B').trim().toUpperCase(),
        matchLabel: String(it.matchLabel || '').trim(),
      }));
    if (valid.length > 0) return valid;
  }
  if (String(opts.destCol || '').trim()) {
    return [
      {
        destCol: String(opts.destCol || '').trim().toUpperCase(),
        sourceCell: String(opts.sourceCell || '').trim().toUpperCase(),
        sourceValueCol: String(opts.sourceValueCol || 'B').trim().toUpperCase(),
        matchLabel: String(opts.matchLabel || '').trim(),
      },
    ];
  }
  return [];
}

function auditStudentWorkbookHealth_(studentId, studentEmailLower, staleDays) {
  let file;
  try {
    file = DriveApp.getFileById(studentId);
  } catch (e) {
    return { hasWarning: true, lastUpdatedDate: null, summary: '⚠ Broken link / No file access' };
  }
  if (!file || (typeof file.isTrashed === 'function' && file.isTrashed())) {
    return { hasWarning: true, lastUpdatedDate: null, summary: '⚠ File in Trash' };
  }

  const warnings = [];
  const okParts = [];

  if (studentEmailLower && isValidEmail_(studentEmailLower)) {
    let role = '';
    try {
      const owner = typeof file.getOwner === 'function' ? file.getOwner() : null;
      if (owner && typeof owner.getEmail === 'function' && String(owner.getEmail() || '').toLowerCase() === studentEmailLower) {
        role = 'Owner';
      }
      if (!role && typeof file.getEditors === 'function') {
        const editors = file.getEditors() || [];
        if (editors.some(u => u && typeof u.getEmail === 'function' && String(u.getEmail() || '').toLowerCase() === studentEmailLower)) {
          role = 'Editor';
        }
      }
      if (!role && typeof file.getViewers === 'function') {
        const viewers = file.getViewers() || [];
        if (viewers.some(u => u && typeof u.getEmail === 'function' && String(u.getEmail() || '').toLowerCase() === studentEmailLower)) {
          role = 'Viewer';
        }
      }
      if (role) {
        okParts.push(role);
      } else {
        warnings.push('No student access');
      }
    } catch (e) {
      okParts.push('Access unchecked');
    }
  }

  let lastUpdatedDate = null;
  try {
    lastUpdatedDate = typeof file.getLastUpdated === 'function' ? file.getLastUpdated() : null;
  } catch (e) {}

  if (lastUpdatedDate && !isNaN(lastUpdatedDate.getTime())) {
    const daysAgo = Math.max(0, Math.floor((Date.now() - lastUpdatedDate.getTime()) / 86400000));
    const agoLabel = daysAgo === 0 ? 'today' : `${daysAgo}d ago`;
    if (daysAgo >= staleDays) {
      warnings.push(`Inactive (${daysAgo}d)`);
    } else {
      okParts.push(`Active (${agoLabel})`);
    }
  }

  if (warnings.length > 0) {
    const suffix = okParts.length > 0 ? ` (${okParts.join(', ')})` : '';
    return {
      hasWarning: true,
      lastUpdatedDate: lastUpdatedDate,
      summary: `⚠ ${warnings.join(' | ')}${suffix}`,
    };
  }
  return {
    hasWarning: false,
    lastUpdatedDate: lastUpdatedDate,
    summary: `OK — ${okParts.join(', ') || 'Accessible'}`,
  };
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

/**
 * Chunked Collect: loads roster sheet, headers, and Central Roster ONCE and processes
 * a small batch of 4–5 students in a single Apps Script call.
 */
function collectFromStudentChunk(options) {
  const opts = options || {};
  const students = Array.isArray(opts.students) ? opts.students : [];
  if (students.length === 0) return { results: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rosterSheet = ss.getSheetByName(opts.studentSheetName) || ss.getActiveSheet();
  if (!rosterSheet) {
    return {
      results: students.map(s => ({ row: s.row, name: s.name, success: 0, errors: ['Roster sheet not found.'] })),
    };
  }

  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  const lastCol = rosterSheet.getLastColumn();
  const headerValues = lastCol > 0 ? rosterSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0] : [];
  const needsRoster = isRosterSentinel_(opts.studentIdCol) || isRosterSentinel_(opts.studentEmailCol);
  const rosterMap = needsRoster ? loadCentralRosterMap_(ss) : null;
  const preloadedCtx = { ss, rosterSheet, lastCol, headerValues, rosterMap };

  const results = students.map(s => {
    const res = collectFromSingleStudent(Object.assign({}, opts, { currentRow: s.row }), preloadedCtx);
    return {
      row: s.row,
      name: s.name,
      success: res && res.success ? 1 : 0,
      skipped: res && res.skipped ? 1 : 0,
      unchanged: res && res.unchanged ? 1 : 0,
      warning: Boolean(res && res.warning),
      healthStatus: (res && res.healthStatus) || '',
      errors: (res && res.errors) || [],
    };
  });
  return { results: results };
}
