/**
 * Push Feedback Manager
 *
 * Features:
 * - Push one or multiple columns per student in a single workbook open
 * - Write modes: Overwrite, Append with date ([MM/dd]), or Skip if cell non-empty
 * - Optional "Push Only If" single-condition row filter (e.g., Ready? is Yes / checked)
 * - Match row by column header or custom Match Label override, or write to a fixed cell (e.g. B2)
 * - Preserves clickable RichText hyperlinks & enables text wrapping in student workbooks
 * - Optional timestamp written to a Date Updated column inside each student's workbook
 * - Richer preview showing student names, skipped counts, and resolved destination target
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

/**
 * Normalizes modern `options.pushItems` OR legacy single-column `feedbackCol` /
 * `targetColumn` / `targetCell` options into a uniform list of push items.
 */
function normalizeFeedbackItems_(options) {
  const opts = options || {};
  const fallbackDest = String(opts.targetCell || opts.targetColumn || 'B').trim().toUpperCase() || 'B';

  if (Array.isArray(opts.pushItems) && opts.pushItems.length > 0) {
    return opts.pushItems
      .map(item => {
        const sourceCol = String((item && item.sourceCol) || '').trim().toUpperCase();
        const destRaw = String((item && item.dest) || '').trim().toUpperCase() || fallbackDest;
        return {
          sourceCol: sourceCol,
          sourceColIdx: letterToColumn(sourceCol),
          destRaw: destRaw,
          dest: parseFeedbackDest_(destRaw, fallbackDest),
        };
      })
      .filter(it => it.sourceColIdx > 0);
  }

  const legacyCol = String(opts.feedbackCol || '').trim().toUpperCase();
  const legacyIdx = letterToColumn(legacyCol);
  if (!legacyIdx) return [];

  return [
    {
      sourceCol: legacyCol,
      sourceColIdx: legacyIdx,
      destRaw: fallbackDest,
      dest: parseFeedbackDest_(fallbackDest, 'B'),
    },
  ];
}

/**
 * Parses a destination spec into either a fixed cell ("B2") or a column letter ("B").
 */
function parseFeedbackDest_(rawDest, fallbackCol) {
  const cleaned = String(rawDest || fallbackCol || 'B').trim().toUpperCase();
  const cellMatch = cleaned.match(/^([A-Z]+)(\d+)$/);
  if (cellMatch) {
    return {
      type: 'cell',
      cell: cleaned,
      colLetter: cellMatch[1],
      row: parseInt(cellMatch[2], 10),
    };
  }
  if (/^[A-Z]+$/.test(cleaned)) {
    return {
      type: 'col',
      colLetter: cleaned,
      colIndex: letterToColumn(cleaned),
    };
  }
  return null;
}

/**
 * Builds a concise human-readable description of where feedback will be written.
 */
function buildFeedbackTargetSummary_(options, items, headers) {
  const targetSheet =
    String(options.targetSheetName || '').trim() ||
    (options.targetGid ? `GID ${options.targetGid}` : '(No target sheet)');
  const matchCol = String(options.matchCol || 'A').trim().toUpperCase() || 'A';
  const matchLabel = String(options.matchLabel || '').trim();

  const parts = items.map(it => {
    const header = String((headers && headers[it.sourceColIdx - 1]) || it.sourceCol).trim();
    if (it.dest && it.dest.type === 'cell') {
      return `${header} → ${it.dest.cell}`;
    }
    const colLetter = it.dest ? it.dest.colLetter : '?';
    const label = matchLabel || header;
    return `Match "${label}" in ${matchCol} → ${colLetter}`;
  });

  return `${targetSheet} · ${parts.join('; ')}`;
}

function previewFeedbackPush(options) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!sourceSheet) throw new Error('Sheet not found.');

  const useRosterId = isRosterSentinel_(options.studentIdCol);
  const idColIdx = useRosterId ? 0 : letterToColumn(options.studentIdCol);
  const nameColIdx = options.studentNameCol ? letterToColumn(options.studentNameCol) : 0;
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const items = normalizeFeedbackItems_(options);

  if ((!useRosterId && !idColIdx) || items.length === 0) {
    throw new Error('Valid Workbook ID Column and at least one Feedback Column are required.');
  }
  const rosterMap = useRosterId ? loadCentralRosterMap_(ss) : null;
  if (useRosterId && !rosterMap) {
    throw new Error('Central Roster sheet is not configured. Set it in ⚙ Course Defaults, or choose a column on this sheet.');
  }
  if (useRosterId && !nameColIdx) {
    throw new Error('Select a Name Col so students can be matched to the Central Roster.');
  }
  for (let i = 0; i < items.length; i++) {
    if (!items[i].dest) {
      throw new Error(`Invalid destination "${items[i].destRaw}". Use a column letter (e.g. B) or cell (e.g. B2).`);
    }
  }

  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const lastRow = sourceSheet.getLastRow();
  const lastCol = sourceSheet.getLastColumn();
  const startRow = Math.max(headerRow + 1, parseInt(options.startRow, 10) || headerRow + 1);
  const endRow = options.endRow ? Math.min(lastRow, parseInt(options.endRow, 10)) : lastRow;

  const headers = lastCol > 0 ? sourceSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0] : [];
  const targetSummary = buildFeedbackTargetSummary_(options, items, headers);

  if (startRow > endRow || endRow < 1) {
    return {
      total: 0,
      skippedPushed: 0,
      skippedFilter: 0,
      targetSummary: targetSummary,
      students: [],
    };
  }

  const numRows = endRow - startRow + 1;
  const rowsData = sourceSheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const workbookIds = idColIdx ? readColumnIds_(sourceSheet, startRow, numRows, idColIdx, rowsData) : [];
  const selectedRowSet = getSelectedRowSet_(sourceSheet, options);

  const students = [];
  let skippedPushed = 0;
  let skippedFilter = 0;

  for (let i = 0; i < rowsData.length; i++) {
    const rowNum = startRow + i;
    if (selectedRowSet && !selectedRowSet[rowNum]) continue;
    const rowValues = rowsData[i];
    const rawName = nameColIdx && nameColIdx <= rowValues.length ? String(rowValues[nameColIdx - 1] || '').trim() : '';
    const rosterEntry = rosterMap ? lookupCentralRosterEntry_(rosterMap, rawName) : null;
    const studentId = useRosterId ? (rosterEntry ? rosterEntry.workbookId : '') : workbookIds[i];
    const datePushed = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

    const nonEmptyTexts = items
      .map(it => (it.sourceColIdx <= rowValues.length ? String(rowValues[it.sourceColIdx - 1] || '').trim() : ''))
      .filter(Boolean);

    if (!studentId && nonEmptyTexts.length === 0) continue;

    if (!rowMatchesColumnFilter_(rowValues, options)) {
      skippedFilter++;
      continue;
    }

    if (!studentId || nonEmptyTexts.length === 0) continue;

    if (options.skipAlreadyPushed && datePushed) {
      skippedPushed++;
      continue;
    }

    const firstSnippet = nonEmptyTexts[0].substring(0, 35) + (nonEmptyTexts[0].length > 35 ? '...' : '');
    const extraSuffix = nonEmptyTexts.length > 1 ? ` (+${nonEmptyTexts.length - 1} more)` : '';

    students.push({
      row: rowNum,
      name: rawName || `Row ${rowNum}`,
      text: firstSnippet + extraSuffix,
      itemCount: nonEmptyTexts.length,
    });
  }

  return {
    total: students.length,
    skippedPushed: skippedPushed,
    skippedFilter: skippedFilter,
    targetSummary: targetSummary,
    students: students,
  };
}

function runFeedbackPush(options, preloadedCtx) {
  const ctx = preloadedCtx || {};
  const ss = ctx.ss || SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ctx.sourceSheet || ss.getSheetByName(options.studentSheetName) || ss.getActiveSheet();
  if (!sourceSheet) return { success: 0, errors: ['Sheet not found.'] };

  const useRosterId = isRosterSentinel_(options.studentIdCol);
  const idColIdx = useRosterId ? 0 : letterToColumn(options.studentIdCol);
  const nameColIdx = options.studentNameCol ? letterToColumn(options.studentNameCol) : 0;
  const dateColIdx = options.dateCol ? letterToColumn(options.dateCol) : 0;
  const headerRow = Math.max(1, parseInt(options.headerRow, 10) || 1);
  const items = normalizeFeedbackItems_(options);

  if ((!useRosterId && !idColIdx) || items.length === 0) {
    return { success: 0, errors: ['Valid Workbook ID Column and at least one Feedback Column are required.'] };
  }

  const targetGid =
    options.targetGid !== undefined && String(options.targetGid).trim() !== ''
      ? parseInt(options.targetGid, 10)
      : NaN;
  const targetSheetName = String(options.targetSheetName || '').trim();
  const matchCol = options.matchCol ? options.matchCol.toUpperCase().trim() : 'A';
  const matchColIdx = letterToColumn(matchCol);
  const matchLabelOverride = String(options.matchLabel || '').trim();
  const missingRowBehavior = options.missingRowBehavior === 'skip_error' ? 'skip_error' : 'append_with_label';
  const writeMode =
    options.writeMode === 'append_dated' || options.writeMode === 'skip_non_empty'
      ? options.writeMode
      : 'overwrite';
  const preserveLinks = options.preserveLinks !== false;
  const wrapText = options.wrapText !== false;
  const studentDateColIdx = options.studentDateCol ? letterToColumn(options.studentDateCol) : 0;

  const r = parseInt(options.currentRow, 10);
  if (!r || r < 1) return { success: 0, errors: ['Invalid row number.'] };

  const lastCol = ctx.lastCol || sourceSheet.getLastColumn();
  const headers = ctx.headers || sourceSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const rowValues = sourceSheet.getRange(r, 1, 1, lastCol).getDisplayValues()[0];

  if (!rowMatchesColumnFilter_(rowValues, options)) {
    return { success: 0, skipped: 1, errors: [] };
  }

  const studentName = nameColIdx && nameColIdx <= rowValues.length ? String(rowValues[nameColIdx - 1] || '').trim() : '';
  let studentId = '';
  if (useRosterId) {
    const rosterMap = Object.prototype.hasOwnProperty.call(ctx, 'rosterMap') ? ctx.rosterMap : loadCentralRosterMap_(ss);
    const entry = rosterMap ? lookupCentralRosterEntry_(rosterMap, studentName) : null;
    studentId = entry ? entry.workbookId : '';
  } else {
    studentId = idColIdx ? readSingleCellId_(sourceSheet, r, idColIdx, rowValues[idColIdx - 1]) : '';
  }
  const rowLabel = studentName ? `Row ${r} (${studentName})` : `Row ${r}`;
  const datePushed = dateColIdx ? String(rowValues[dateColIdx - 1] || '').trim() : '';

  if (!studentId) return { success: 0, errors: [] };
  if (options.skipAlreadyPushed && datePushed) return { success: 0, skipped: 1, errors: [] };

  // Filter down to items that have non-empty text in this student's row
  const activeItems = items
    .map(it => {
      const text = it.sourceColIdx <= rowValues.length ? String(rowValues[it.sourceColIdx - 1] || '').trim() : '';
      const header = String(headers[it.sourceColIdx - 1] || '').trim();
      return Object.assign({}, it, { text: text, header: header });
    })
    .filter(it => it.text !== '');

  if (activeItems.length === 0) return { success: 0, errors: [] };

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
      return { success: 0, errors: [`${rowLabel}: Target sheet (${targetDesc}) not found.`] };
    }

    // Lazy-load match column once if any item uses column-based row matching
    const needsRowMatch = activeItems.some(it => it.dest && it.dest.type === 'col');
    const rowLookup = {};
    let currentLastRow = Math.max(targetSheet.getLastRow(), 1);

    if (needsRowMatch) {
      if (!matchColIdx) {
        return { success: 0, errors: [`${rowLabel}: Invalid Match Column ("${matchCol}").`] };
      }
      const searchData = targetSheet.getRange(1, matchColIdx, currentLastRow, 1).getDisplayValues();
      for (let i = 0; i < searchData.length; i++) {
        const key = String(searchData[i][0] || '').trim().toLowerCase();
        if (key && !rowLookup[key]) {
          rowLookup[key] = i + 1;
        }
      }
    }

    let writtenCount = 0;
    let skippedNonEmpty = 0;
    const writtenRows = {};
    const errors = [];

    for (let i = 0; i < activeItems.length; i++) {
      const item = activeItems[i];
      if (!item.dest) {
        errors.push(`${rowLabel}: Invalid destination "${item.destRaw}".`);
        continue;
      }

      let destRange = null;
      let writtenRow = 0;

      if (item.dest.type === 'cell') {
        destRange = targetSheet.getRange(item.dest.cell);
        writtenRow = item.dest.row;
      } else {
        const lookupLabel = matchLabelOverride || item.header;
        const lookupKey = lookupLabel.toLowerCase();
        let foundRow = lookupKey && rowLookup[lookupKey] ? rowLookup[lookupKey] : -1;

        if (foundRow === -1) {
          if (missingRowBehavior === 'skip_error') {
            errors.push(
              `${rowLabel}: Assignment "${lookupLabel}" not found in column ${matchCol} of "${targetSheet.getName()}".`
            );
            continue;
          }
          currentLastRow += 1;
          foundRow = currentLastRow;
          if (lookupLabel && matchColIdx !== item.dest.colIndex) {
            targetSheet.getRange(foundRow, matchColIdx).setValue(lookupLabel);
          }
          if (lookupKey) {
            rowLookup[lookupKey] = foundRow;
          }
        }

        destRange = targetSheet.getRange(foundRow, item.dest.colIndex);
        writtenRow = foundRow;
      }

      // Apply Write Mode
      if (writeMode === 'skip_non_empty') {
        const existingVal = String(destRange.getDisplayValue() || '').trim();
        if (existingVal !== '') {
          skippedNonEmpty++;
          continue;
        }
        writeFeedbackCell_(sourceSheet, r, item.sourceColIdx, item.text, destRange, {
          preserveLinks: preserveLinks,
          wrapText: wrapText,
        });
      } else if (writeMode === 'append_dated') {
        const existingVal = String(destRange.getDisplayValue() || '').trim();
        const datedEntry = `[${formatShortDate_()}] ${item.text}`;
        const combined = existingVal ? `${existingVal}\n\n${datedEntry}` : datedEntry;
        destRange.setValue(combined);
        if (wrapText && typeof destRange.setWrap === 'function') {
          destRange.setWrap(true);
        }
      } else {
        writeFeedbackCell_(sourceSheet, r, item.sourceColIdx, item.text, destRange, {
          preserveLinks: preserveLinks,
          wrapText: wrapText,
        });
      }

      writtenCount++;
      if (writtenRow > 0) writtenRows[writtenRow] = true;
    }

    // Optional: stamp updated timestamp in the student's workbook
    if (studentDateColIdx && writtenCount > 0) {
      const stamp = formatTimestamp_();
      Object.keys(writtenRows).forEach(rowStr => {
        targetSheet.getRange(parseInt(rowStr, 10), studentDateColIdx).setValue(stamp);
      });
    }

    // Stamp Date Pushed in the instructor's workbook if at least one item was written
    if (dateColIdx && writtenCount > 0) {
      sourceSheet.getRange(r, dateColIdx).setValue(formatTimestamp_());
    }

    if (writtenCount === 0 && skippedNonEmpty > 0 && errors.length === 0) {
      return { success: 0, skipped: 1, skippedNonEmpty: skippedNonEmpty, errors: [] };
    }

    return {
      success: writtenCount > 0 ? 1 : 0,
      writtenItems: writtenCount,
      skippedNonEmpty: skippedNonEmpty,
      errors: errors,
    };
  } catch (e) {
    return { success: 0, errors: [`${rowLabel}: Failed - ${e.message}`] };
  }
}

/**
 * Writes a single feedback cell, preserving clickable RichText links when present
 * and optionally enabling text wrap in the destination cell.
 */
function writeFeedbackCell_(sourceSheet, sourceRow, sourceColIdx, plainText, destRange, opts) {
  let wroteRichText = false;
  if (opts.preserveLinks && typeof destRange.setRichTextValue === 'function') {
    try {
      const rtv = sourceSheet.getRange(sourceRow, sourceColIdx).getRichTextValue();
      if (hasRichTextLink_(rtv)) {
        destRange.setRichTextValue(rtv);
        wroteRichText = true;
      }
    } catch (e) {}
  }

  if (!wroteRichText) {
    destRange.setValue(plainText);
  }

  if (opts.wrapText && typeof destRange.setWrap === 'function') {
    destRange.setWrap(true);
  }
}

/**
 * Chunked Push Feedback: loads sheet headers and Central Roster ONCE and pushes
 * feedback for a small batch of 4–5 students in a single Apps Script call.
 */
function runFeedbackPushChunk(options) {
  const opts = options || {};
  const students = Array.isArray(opts.students) ? opts.students : [];
  if (students.length === 0) return { results: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sourceSheet = ss.getSheetByName(opts.studentSheetName) || ss.getActiveSheet();
  if (!sourceSheet) {
    return {
      results: students.map(s => ({ row: s.row, name: s.name, success: 0, errors: ['Sheet not found.'] })),
    };
  }

  const headerRow = Math.max(1, parseInt(opts.headerRow, 10) || 1);
  const lastCol = sourceSheet.getLastColumn();
  const headers = lastCol > 0 ? sourceSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0] : [];
  const rosterMap = isRosterSentinel_(opts.studentIdCol) ? loadCentralRosterMap_(ss) : null;
  const preloadedCtx = { ss, sourceSheet, lastCol, headers, rosterMap };

  const results = students.map(s => {
    const res = runFeedbackPush(Object.assign({}, opts, { currentRow: s.row }), preloadedCtx);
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
