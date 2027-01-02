/**
 * Shared utility functions for WorkbookLib.
 *
 * Kept pure (no Sheets/Drive calls except `formatTimestamp_`) so helpers can be
 * shared cleanly across all managers and unit-tested locally via `npm test`.
 */

/**
 * Converts column letters (e.g. "A", "F", "AA") to 1-based column indices.
 *
 * @param {string} letter
 * @returns {number}
 */
function letterToColumn(letter) {
  const normalized = String(letter || '').trim().toUpperCase();
  if (!/^[A-Z]+$/.test(normalized)) return 0;
  let column = 0;
  for (let i = 0; i < normalized.length; i++) {
    column += (normalized.charCodeAt(i) - 64) * Math.pow(26, normalized.length - i - 1);
  }
  return column;
}

/**
 * Converts a 1-based column index to column letters (e.g. 1 -> "A", 27 -> "AA").
 *
 * @param {number} column
 * @returns {string}
 */
function columnToLetter_(column) {
  let col = Math.floor(Number(column) || 0);
  if (col < 1) return '';
  let letter = '';
  while (col > 0) {
    const temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = (col - temp - 1) / 26;
  }
  return letter;
}

/**
 * Extracts a Google Drive file, spreadsheet, or folder ID from a full URL or bare ID.
 * Returns an empty string for blank or spreadsheet error values (e.g. #N/A).
 *
 * @param {string} urlOrId
 * @returns {string}
 */
function extractId_(urlOrId) {
  const raw = String(urlOrId || '').trim();
  if (!raw || raw.startsWith('#')) return '';

  // Spreadsheets / Docs / Slides / Drive file URLs: .../d/<ID>/...
  const dMatch = raw.match(/\/d\/([a-zA-Z0-9_-]{10,})/);
  if (dMatch) return dMatch[1];

  // Drive folder URLs: .../folders/<ID>
  const folderMatch = raw.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
  if (folderMatch) return folderMatch[1];

  // Query parameter URLs: ?id=<ID> or &id=<ID>
  const queryMatch = raw.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (queryMatch) return queryMatch[1];

  // Bare Drive ID
  if (/^[a-zA-Z0-9_-]{15,}$/.test(raw)) return raw;

  return '';
}

/**
 * Extracts a Google Drive/Sheets ID from a RichTextValue object (covering both
 * whole-cell links, partial-run links, and Google Sheets smart chips).
 *
 * @param {GoogleAppsScript.Spreadsheet.RichTextValue|null} richText
 * @returns {string}
 */
function extractIdFromRichText_(richText) {
  if (!richText) return '';
  try {
    if (typeof richText.getLinkUrl === 'function') {
      const wholeUrl = richText.getLinkUrl();
      const wholeId = extractId_(wholeUrl);
      if (wholeId) return wholeId;
    }
    if (typeof richText.getRuns === 'function') {
      const runs = richText.getRuns() || [];
      for (let i = 0; i < runs.length; i++) {
        const runUrl = runs[i] && typeof runs[i].getLinkUrl === 'function' ? runs[i].getLinkUrl() : '';
        const runId = extractId_(runUrl);
        if (runId) return runId;
      }
    }
  } catch (e) {}
  return '';
}

/**
 * Resolves a Drive/Sheets ID from a single cell's display text, RichText link/smart chip,
 * or formula (e.g. =HYPERLINK("https://...", "Student Workbook")).
 *
 * @param {string} displayVal
 * @param {GoogleAppsScript.Spreadsheet.RichTextValue|null} [richTextVal]
 * @param {string} [formulaVal]
 * @returns {string}
 */
function resolveCellId_(displayVal, richTextVal, formulaVal) {
  const fromText = extractId_(displayVal);
  if (fromText) return fromText;

  const fromRich = extractIdFromRichText_(richTextVal);
  if (fromRich) return fromRich;

  if (formulaVal) {
    const fromFormula = extractId_(formulaVal);
    if (fromFormula) return fromFormula;
  }

  return '';
}

/**
 * Batch-reads Drive/Sheets IDs for a single column range, supporting raw IDs,
 * pasted URLs, RichText hyperlinks, Google Sheets smart chips, and =HYPERLINK() formulas.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow
 * @param {number} numRows
 * @param {number} colIdx
 * @param {Array<Array<string>>} [preloadedDisplayRows] - Optional full-row display values array
 * @returns {Array<string>}
 */
function readColumnIds_(sheet, startRow, numRows, colIdx, preloadedDisplayRows) {
  if (!sheet || !colIdx || numRows < 1) return [];
  const colRange = sheet.getRange(startRow, colIdx, numRows, 1);
  const displayCol = preloadedDisplayRows
    ? preloadedDisplayRows.map(r => r[colIdx - 1])
    : colRange.getDisplayValues().map(r => r[0]);

  const ids = displayCol.map(val => extractId_(val));
  const needsFallback = ids.some((id, idx) => !id && String(displayCol[idx] || '').trim() !== '');
  if (!needsFallback) return ids;

  const richTexts = colRange.getRichTextValues();
  let stillMissing = false;
  for (let i = 0; i < ids.length; i++) {
    if (!ids[i] && String(displayCol[i] || '').trim() !== '') {
      ids[i] = extractIdFromRichText_(richTexts[i][0]);
      if (!ids[i]) stillMissing = true;
    }
  }

  if (stillMissing) {
    const formulas = colRange.getFormulas();
    for (let i = 0; i < ids.length; i++) {
      if (!ids[i] && formulas[i][0]) {
        ids[i] = extractId_(formulas[i][0]);
      }
    }
  }

  return ids;
}

/**
 * Reads a Drive/Sheets ID from a single cell with full hyperlink/smart-chip/=HYPERLINK() support.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowNum
 * @param {number} colIdx
 * @param {string} [preloadedDisplayVal]
 * @returns {string}
 */
function readSingleCellId_(sheet, rowNum, colIdx, preloadedDisplayVal) {
  if (!sheet || !rowNum || !colIdx) return '';
  const cell = sheet.getRange(rowNum, colIdx);
  const displayVal = preloadedDisplayVal !== undefined ? preloadedDisplayVal : cell.getDisplayValue();
  const fromText = extractId_(displayVal);
  if (fromText) return fromText;

  const fromRich = extractIdFromRichText_(cell.getRichTextValue());
  if (fromRich) return fromRich;

  return extractId_(cell.getFormula());
}

/**
 * Extracts a direct http(s):// or mailto: URL from plain text or a =HYPERLINK("...", ...) formula,
 * preserving query parameters and fragments such as `#gid=...` and `#range=...`.
 *
 * @param {string} raw
 * @returns {string}
 */
function extractDirectUrl_(raw) {
  const s = String(raw || '').trim();
  if (!s || s.startsWith('#')) return '';
  if (/^(?:https?:\/\/|mailto:)\S+$/i.test(s)) return s;
  const quoted = s.match(/["']((?:https?:\/\/|mailto:)[^"'\s]+)["']/i);
  if (quoted) return quoted[1];
  return '';
}

/**
 * Extracts a full URL from a RichTextValue (whole-cell link, smart chip, or partial run)
 * without stripping query strings or `#gid=` fragments.
 *
 * @param {GoogleAppsScript.Spreadsheet.RichTextValue|null} richText
 * @returns {string}
 */
function extractUrlFromRichText_(richText) {
  if (!richText) return '';
  try {
    if (typeof richText.getLinkUrl === 'function') {
      const whole = extractDirectUrl_(richText.getLinkUrl());
      if (whole) return whole;
    }
    if (typeof richText.getRuns === 'function') {
      const runs = richText.getRuns() || [];
      for (let i = 0; i < runs.length; i++) {
        const runUrl = runs[i] && typeof runs[i].getLinkUrl === 'function' ? runs[i].getLinkUrl() : '';
        const clean = extractDirectUrl_(runUrl);
        if (clean) return clean;
      }
    }
  } catch (e) {}
  return '';
}

/**
 * Batch-reads full clickable URLs for a single column range, preserving exact URLs
 * (including `#gid=` sheet tabs and external links) from display text, RichText links,
 * and `=HYPERLINK()` formulas, and only constructing a spreadsheet URL for bare Drive IDs.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow
 * @param {number} numRows
 * @param {number} colIdx
 * @param {Array<Array<string>>} [preloadedDisplayRows]
 * @returns {Array<string>}
 */
function readColumnUrls_(sheet, startRow, numRows, colIdx, preloadedDisplayRows) {
  if (!sheet || !colIdx || numRows < 1) return [];
  const colRange = sheet.getRange(startRow, colIdx, numRows, 1);
  const displayCol = preloadedDisplayRows
    ? preloadedDisplayRows.map(r => r[colIdx - 1])
    : colRange.getDisplayValues().map(r => r[0]);

  const urls = displayCol.map(val => extractDirectUrl_(val));
  const needsFallback = urls.some((u, idx) => !u && String(displayCol[idx] || '').trim() !== '');
  if (!needsFallback) return urls;

  const richTexts = colRange.getRichTextValues();
  let stillMissing = false;
  for (let i = 0; i < urls.length; i++) {
    if (!urls[i] && String(displayCol[i] || '').trim() !== '') {
      urls[i] = extractUrlFromRichText_(richTexts[i][0]);
      if (!urls[i]) stillMissing = true;
    }
  }

  if (stillMissing) {
    const formulas = colRange.getFormulas();
    for (let i = 0; i < urls.length; i++) {
      if (!urls[i] && formulas[i][0]) {
        urls[i] = extractDirectUrl_(formulas[i][0]);
      }
    }
  }

  // Final fallback: bare Drive/Sheets ID -> standard spreadsheet URL
  for (let i = 0; i < urls.length; i++) {
    if (!urls[i] && String(displayCol[i] || '').trim() !== '') {
      const bareId = extractId_(displayCol[i]);
      if (bareId) urls[i] = `https://docs.google.com/spreadsheets/d/${bareId}/edit`;
    }
  }

  return urls;
}

/**
 * Reads a full clickable URL from a single cell, preserving exact URLs (`#gid=`, etc.)
 * from display text, RichText links, or `=HYPERLINK()`, falling back to bare Drive IDs.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} rowNum
 * @param {number} colIdx
 * @param {string} [preloadedDisplayVal]
 * @returns {string}
 */
function readSingleCellUrl_(sheet, rowNum, colIdx, preloadedDisplayVal) {
  if (!sheet || !rowNum || !colIdx) return '';
  const cell = sheet.getRange(rowNum, colIdx);
  const displayVal = preloadedDisplayVal !== undefined ? preloadedDisplayVal : cell.getDisplayValue();

  const fromText = extractDirectUrl_(displayVal);
  if (fromText) return fromText;

  const fromRich = extractUrlFromRichText_(cell.getRichTextValue());
  if (fromRich) return fromRich;

  const fromFormula = extractDirectUrl_(cell.getFormula());
  if (fromFormula) return fromFormula;

  const bareId = extractId_(displayVal);
  return bareId ? `https://docs.google.com/spreadsheets/d/${bareId}/edit` : '';
}

/**
 * Returns true if the input looks like a Google Drive folder URL or bare Drive ID
 * (as opposed to a human-readable folder name like "Student Workbooks").
 *
 * @param {string} input
 * @returns {boolean}
 */
function looksLikeDriveIdOrUrl_(input) {
  const raw = String(input || '').trim();
  if (!raw) return false;
  if (/^https?:\/\//i.test(raw)) return Boolean(extractId_(raw));
  // Bare Google Drive IDs are typically 25+ URL-safe chars with no spaces
  return /^[a-zA-Z0-9_-]{25,}$/.test(raw);
}

/**
 * Parses a cell reference that optionally includes a sheet name, e.g.:
 *   "A1"             -> { sheetName: null, cell: "A1" }
 *   "Overview!B2"    -> { sheetName: "Overview", cell: "B2" }
 *   "'My Sheet'!C3"  -> { sheetName: "My Sheet", cell: "C3" }
 *
 * @param {string} ref
 * @returns {{ sheetName: string|null, cell: string }}
 */
function parseSheetAndCell_(ref) {
  const raw = String(ref || '').trim();
  const bangIdx = raw.lastIndexOf('!');
  if (bangIdx === -1) {
    return { sheetName: null, cell: raw };
  }
  let sheetName = raw.slice(0, bangIdx).trim();
  if (sheetName.startsWith("'") && sheetName.endsWith("'")) {
    sheetName = sheetName.slice(1, -1).replace(/''/g, "'");
  }
  const cell = raw.slice(bangIdx + 1).trim();
  return { sheetName: sheetName || null, cell: cell };
}

/**
 * Replaces column placeholders like <A> or <AA> in a pattern string using
 * an already-fetched row values array (avoids extra getRange() API calls).
 *
 * @param {string} pattern
 * @param {Array<*>} rowValues
 * @returns {string}
 */
function formatPatternFromRow_(pattern, rowValues) {
  return String(pattern || '').replace(/<([A-Za-z]+)>/g, (match, colLetter) => {
    const idx = letterToColumn(colLetter);
    if (!idx || idx > rowValues.length) return '';
    const val = rowValues[idx - 1];
    return val === null || val === undefined ? '' : String(val).trim();
  });
}

/**
 * Escapes HTML special characters for safe rendering in sidebars and emails.
 *
 * @param {string} str
 * @returns {string}
 */
function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Basic email validation check.
 *
 * @param {string} email
 * @returns {boolean}
 */
function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

/**
 * Formats an RFC 5322 recipient header ("Display Name" <email@domain>) so Gmail
 * displays the student's name cleanly in the To field (even if the name has commas).
 *
 * @param {string} displayName
 * @param {string} email
 * @returns {string}
 */
function formatRecipientAddress_(displayName, email) {
  const cleanEmail = String(email || '').trim();
  const cleanName = String(displayName || '')
    .replace(/[\r\n<>]/g, ' ')
    .replace(/"/g, "'")
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleanName || cleanName === 'Student') {
    return cleanEmail;
  }
  return `"${cleanName}" <${cleanEmail}>`;
}

/**
 * Returns true if text looks like a pronoun annotation (e.g. "she/her", "they/them",
 * "any pronouns") so pronouns are not mistaken for a preferred name.
 *
 * @param {string} text
 * @returns {boolean}
 */
function isPronounText_(text) {
  const t = String(text || '').trim().toLowerCase();
  if (!t) return false;
  if (/\bpronouns?\b/.test(t)) return true;
  const pronounTokens = {
    he: true, him: true, his: true,
    she: true, her: true, hers: true,
    they: true, them: true, their: true, theirs: true,
    ze: true, zir: true, zirs: true, hir: true,
    xe: true, xem: true, xyr: true,
    ey: true, em: true, eir: true,
    fae: true, faer: true,
    any: true, all: true,
  };
  const parts = t.split(/[\s/,;]+/).filter(Boolean);
  return parts.length >= 2 && parts.every(p => Boolean(pronounTokens[p]));
}

/**
 * Splits a plain name ("First Last" or "Last, First") into first, last, and full display name.
 *
 * @param {string} nameStr
 * @returns {{ first: string, last: string, full: string }}
 */
function splitNameParts_(nameStr) {
  const s = String(nameStr || '').replace(/\s+/g, ' ').trim();
  if (!s) return { first: '', last: '', full: '' };
  if (s.includes(',')) {
    const commaIdx = s.indexOf(',');
    const last = s.slice(0, commaIdx).trim();
    const given = s.slice(commaIdx + 1).trim();
    const first = given ? given.split(/\s+/)[0] : last;
    const full = given ? `${given} ${last}` : last;
    return { first: first, last: last, full: full };
  }
  const words = s.split(/\s+/);
  return {
    first: words[0],
    last: words.length > 1 ? words.slice(1).join(' ') : '',
    full: s,
  };
}

/**
 * Parses a student's name cell, optionally extracting a preferred name written
 * inside parentheses `(...)` or after a slash `/`, while ignoring pronoun tags
 * like `(she/her)` or `(they/them)`.
 *
 * @param {string} rawName
 * @param {boolean} [usePreferredName=true]
 * @returns {{ raw: string, displayName: string, firstName: string, preferredUsed: boolean }}
 */
function parseStudentName_(rawName, usePreferredName) {
  const raw = String(rawName || '').replace(/\s+/g, ' ').trim();
  if (!raw) {
    return { raw: '', displayName: 'Student', firstName: 'Student', preferredUsed: false };
  }

  // Strip pronoun parentheticals such as "(she/her)" or "(they/them)"
  const cleaned = raw
    .replace(/\(([^)]+)\)/g, (match, inner) => (isPronounText_(inner) ? '' : match))
    .replace(/\s+/g, ' ')
    .trim();

  if (usePreferredName === false) {
    const plain = splitNameParts_(cleaned);
    return {
      raw: raw,
      displayName: plain.full || 'Student',
      firstName: plain.first || 'Student',
      preferredUsed: false,
    };
  }

  // 1. Preferred name inside parentheses: (...)
  const parenMatch = cleaned.match(/^([^(]*)\(([^)]+)\)(.*)$/);
  if (parenMatch) {
    const before = parenMatch[1].trim();
    const inside = parenMatch[2]
      .replace(/^(?:prefers?|preferred|goes\s+by|nickname)\s*:?\s*/i, '')
      .replace(/^["']+|["']+$/g, '')
      .trim();
    const after = parenMatch[3].trim();

    if (inside) {
      const insideWords = inside.split(/\s+/);
      let displayName;
      let firstName;

      if (insideWords.length >= 2) {
        const insideParts = splitNameParts_(inside);
        displayName = insideParts.full;
        firstName = insideParts.first;
      } else {
        firstName = inside;
        if (after) {
          displayName = `${inside} ${after}`;
        } else {
          const beforeParts = splitNameParts_(before);
          displayName = beforeParts.last ? `${inside} ${beforeParts.last}` : inside;
        }
      }

      return { raw: raw, displayName: displayName, firstName: firstName, preferredUsed: true };
    }
  }

  // 2. Preferred name after a slash: /
  const slashIdx = cleaned.indexOf('/');
  if (slashIdx > 0 && slashIdx < cleaned.length - 1 && !isPronounText_(cleaned)) {
    const left = cleaned.slice(0, slashIdx).trim();
    const right = cleaned
      .slice(slashIdx + 1)
      .replace(/^(?:prefers?|preferred|goes\s+by|nickname)\s*:?\s*/i, '')
      .replace(/^["']+|["']+$/g, '')
      .trim();

    if (left && right) {
      const rightWords = right.split(/\s+/);
      let displayName;
      let firstName;

      if (rightWords.length >= 2) {
        const rightParts = splitNameParts_(right);
        displayName = rightParts.full;
        firstName = rightParts.first;
      } else {
        firstName = right;
        const leftParts = splitNameParts_(left);
        displayName = leftParts.last ? `${right} ${leftParts.last}` : right;
      }

      return { raw: raw, displayName: displayName, firstName: firstName, preferredUsed: true };
    }
  }

  // 3. Standard name ("First Last" or "Last, First")
  const parts = splitNameParts_(cleaned);
  return {
    raw: raw,
    displayName: parts.full || 'Student',
    firstName: parts.first || 'Student',
    preferredUsed: false,
  };
}

/**
 * Returns the active spreadsheet's configured IANA timezone when available,
 * falling back to `Session.getScriptTimeZone()` (and `'UTC'`).
 * Ensures instructors copying the template in another timezone get accurate
 * timestamps and calendar date bounds instead of the library manifest's timezone.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ssOverride]
 * @returns {string}
 */
function getWorkbookTimeZone_(ssOverride) {
  try {
    const ss =
      ssOverride ||
      (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.getActiveSpreadsheet === 'function'
        ? SpreadsheetApp.getActiveSpreadsheet()
        : null);
    if (ss && typeof ss.getSpreadsheetTimeZone === 'function') {
      const tz = String(ss.getSpreadsheetTimeZone() || '').trim();
      if (tz) return tz;
    }
  } catch (e) {}
  try {
    if (typeof Session !== 'undefined' && typeof Session.getScriptTimeZone === 'function') {
      const tz = String(Session.getScriptTimeZone() || '').trim();
      if (tz) return tz;
    }
  } catch (e) {}
  return 'UTC';
}

/**
 * Formats a timestamp string using the active workbook's timezone.
 *
 * @param {Date} [date]
 * @returns {string}
 */
function formatTimestamp_(date) {
  return Utilities.formatDate(date || new Date(), getWorkbookTimeZone_(), 'MM/dd/yyyy HH:mm');
}

/**
 * Formats a compact timestamp (e.g. "1/1 9:12 AM") for email Date Sent & reminder logs.
 *
 * @param {Date} [date]
 * @returns {string}
 */
function formatShortTimestamp_(date) {
  return Utilities.formatDate(date || new Date(), getWorkbookTimeZone_(), 'M/d h:mm a');
}

/**
 * Formats a short date tag (e.g. "12/31") for dated feedback appends.
 *
 * @param {Date} [date]
 * @returns {string}
 */
function formatShortDate_(date) {
  return Utilities.formatDate(date || new Date(), getWorkbookTimeZone_(), 'MM/dd');
}

/**
 * Normalizes a cell display value for case- and whitespace-insensitive filter matching.
 *
 * @param {*} val
 * @returns {string}
 */
function normalizeFilterText_(val) {
  return String(val === undefined || val === null ? '' : val)
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/**
 * Evaluates a single column filter condition against a sheet row.
 */
function rowMatchesSingleFilter_(rowValues, filterCol, filterOp, filterValue) {
  const colIdx = filterCol ? letterToColumn(filterCol) : 0;
  if (!colIdx) return true;

  const cell = normalizeFilterText_(rowValues[colIdx - 1]);
  const target = normalizeFilterText_(filterValue);

  switch (filterOp || 'is') {
    case 'is_not':
      return cell !== target;
    case 'contains':
      return target === '' ? true : cell.indexOf(target) !== -1;
    case 'is_blank':
      return cell === '';
    case 'is_not_blank':
      return cell !== '';
    case 'is_checked':
      return ['true', 'yes', 'y', 'x', '1', 'checked', '✓', '✔', '☑'].indexOf(cell) !== -1;
    case 'is':
    default:
      return cell === target;
  }
}

/**
 * Returns true if a sheet row passes optional column filter condition(s) (Condition 1 AND Condition 2).
 * Shared across Email, Push Feedback, Collect, Calendar Bookings, Copy Sheet, and Generate.
 *
 * @param {Array<*>} rowValues
 * @param {{ filterCol?: string, filterOp?: string, filterValue?: string, filter2Col?: string, filter2Op?: string, filter2Value?: string }} options
 * @returns {boolean}
 */
function rowMatchesColumnFilter_(rowValues, options) {
  const opts = options || {};
  if (!rowMatchesSingleFilter_(rowValues, opts.filterCol, opts.filterOp, opts.filterValue)) {
    return false;
  }
  if (!rowMatchesSingleFilter_(rowValues, opts.filter2Col, opts.filter2Op, opts.filter2Value)) {
    return false;
  }
  return true;
}

/**
 * Returns a lookup map (`{ [rowNum]: true }`) of highlighted rows when `options.selectedRowsOnly`
 * is enabled, or `null` when operating on the full row range.
 *
 * Supports multi-area selections (Ctrl/Cmd+Click via `getActiveRangeList()`) as well as
 * explicit `options.selectedRows` arrays (used by tests or pinned batch runs).
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {{ selectedRowsOnly?: boolean, selectedRows?: number[] }} [options]
 * @returns {Object<number, boolean>|null}
 */
function getSelectedRowSet_(sheet, options) {
  const opts = options || {};
  if (!opts.selectedRowsOnly) return null;

  const map = {};
  let count = 0;

  if (Array.isArray(opts.selectedRows) && opts.selectedRows.length > 0) {
    opts.selectedRows.forEach(r => {
      const n = parseInt(r, 10);
      if (n > 0 && !map[n]) {
        map[n] = true;
        count++;
      }
    });
    if (count > 0) return map;
  }

  if (sheet) {
    let activeSheet = null;
    try {
      const ss =
        typeof sheet.getParent === 'function'
          ? sheet.getParent()
          : typeof SpreadsheetApp !== 'undefined'
            ? SpreadsheetApp.getActiveSpreadsheet()
            : null;
      if (ss && typeof ss.getActiveSheet === 'function') {
        activeSheet = ss.getActiveSheet();
      }
    } catch (e) {}

    if (
      activeSheet &&
      typeof activeSheet.getName === 'function' &&
      typeof sheet.getName === 'function' &&
      activeSheet.getName() !== sheet.getName()
    ) {
      throw new Error(
        `Switch to the "${sheet.getName()}" tab and highlight the student row(s) you want to process, or uncheck "Selected rows only".`
      );
    }

    let ranges = [];
    try {
      if (typeof sheet.getActiveRangeList === 'function') {
        const list = sheet.getActiveRangeList();
        if (list && typeof list.getRanges === 'function') {
          ranges = list.getRanges() || [];
        }
      }
    } catch (e) {}

    if (ranges.length === 0 && typeof sheet.getActiveRange === 'function') {
      try {
        const single = sheet.getActiveRange();
        if (single) ranges = [single];
      } catch (e) {}
    }

    ranges.forEach(range => {
      if (!range || typeof range.getRow !== 'function' || typeof range.getNumRows !== 'function') return;
      const rStart = range.getRow();
      const rCount = range.getNumRows();
      for (let r = rStart; r < rStart + rCount; r++) {
        if (r > 0 && !map[r]) {
          map[r] = true;
          count++;
        }
      }
    });
  }

  if (count === 0) {
    const sheetLabel = sheet && typeof sheet.getName === 'function' ? sheet.getName() : 'this sheet';
    throw new Error(
      `No rows are highlighted on "${sheetLabel}". Highlight one or more student rows, or uncheck "Selected rows only".`
    );
  }

  return map;
}

/**
 * Sentinel value used in Email Col / Workbook (ID/URL) dropdowns to indicate that
 * the value should be looked up from the Central Roster Sheet configured in Course Defaults.
 */
const ROSTER_COL_SENTINEL_ = '__ROSTER__';

function isRosterSentinel_(val) {
  return String(val || '').trim().toUpperCase() === ROSTER_COL_SENTINEL_;
}

function normalizeRosterKey_(name) {
  return String(name || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

/**
 * Loads the Central Roster Sheet configured in Course Defaults (`COURSE_DEFAULTS`) into
 * a fast name-keyed lookup map in a single batched read.
 * Returns `null` if no Central Roster Sheet is configured.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} [ssOverride]
 * @returns {{ sheetName: string, headers: string[], byName: Object<string, { row: number, name: string, email: string, workbookId: string, workbookUrl: string, rowValues: string[] }> } | null}
 */
function loadCentralRosterMap_(ssOverride) {
  if (typeof PropertiesService === 'undefined') return null;
  let defaults = {};
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty('COURSE_DEFAULTS');
    defaults = raw ? JSON.parse(raw) : {};
  } catch (e) {}

  const rosterSheetName = String(defaults.rosterSheetName || '').trim();
  if (!rosterSheetName) return null;

  const ss = ssOverride || SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return null;
  const rosterSheet = ss.getSheetByName(rosterSheetName);
  if (!rosterSheet) {
    throw new Error(`Central Roster sheet "${rosterSheetName}" was not found. Check ⚙ Course Defaults.`);
  }

  const headerRow = Math.max(1, parseInt(defaults.rosterHeaderRow, 10) || 1);
  const lastRow = rosterSheet.getLastRow();
  const lastCol = rosterSheet.getLastColumn();
  if (lastCol < 1 || lastRow <= headerRow) {
    return { sheetName: rosterSheetName, headers: [], byName: {} };
  }

  const headers = rosterSheet.getRange(headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const nameColIdx = letterToColumn(defaults.rosterNameCol || 'A');
  const emailColIdx = defaults.rosterEmailCol ? letterToColumn(defaults.rosterEmailCol) : 0;
  const wbColIdx = defaults.rosterWorkbookCol ? letterToColumn(defaults.rosterWorkbookCol) : 0;
  if (!nameColIdx) {
    throw new Error('Central Roster Name Key Column is invalid. Check ⚙ Course Defaults.');
  }

  const startRow = headerRow + 1;
  const numRows = lastRow - startRow + 1;
  const rowsData = rosterSheet.getRange(startRow, 1, numRows, lastCol).getDisplayValues();
  const wbIds = wbColIdx ? readColumnIds_(rosterSheet, startRow, numRows, wbColIdx, rowsData) : [];
  const wbUrls = wbColIdx ? readColumnUrls_(rosterSheet, startRow, numRows, wbColIdx, rowsData) : [];

  const byName = {};
  for (let i = 0; i < rowsData.length; i++) {
    const rowValues = rowsData[i];
    const rawName = String(rowValues[nameColIdx - 1] || '').trim();
    const key = normalizeRosterKey_(rawName);
    if (!key) continue;
    byName[key] = {
      row: startRow + i,
      name: rawName,
      email: emailColIdx ? String(rowValues[emailColIdx - 1] || '').trim() : '',
      workbookId: wbColIdx ? (wbIds[i] || '') : '',
      workbookUrl: wbColIdx ? (wbUrls[i] || '') : '',
      rowValues: rowValues,
    };
  }

  return { sheetName: rosterSheetName, headers: headers, byName: byName };
}

/**
 * Looks up a student's Central Roster entry by name (case- and whitespace-insensitive).
 */
function lookupCentralRosterEntry_(rosterMap, rawName) {
  if (!rosterMap || !rosterMap.byName) return null;
  const key = normalizeRosterKey_(rawName);
  if (!key) return null;
  return rosterMap.byName[key] || null;
}

/**
 * Returns true if a RichTextValue contains any clickable hyperlink (whole-cell or partial run).
 *
 * @param {GoogleAppsScript.Spreadsheet.RichTextValue|null} richTextValue
 * @returns {boolean}
 */
function hasRichTextLink_(richTextValue) {
  if (!richTextValue) return false;
  try {
    if (typeof richTextValue.getLinkUrl === 'function' && richTextValue.getLinkUrl()) {
      return true;
    }
    if (typeof richTextValue.getRuns === 'function') {
      const runs = richTextValue.getRuns() || [];
      for (let i = 0; i < runs.length; i++) {
        if (runs[i] && typeof runs[i].getLinkUrl === 'function' && runs[i].getLinkUrl()) {
          return true;
        }
      }
    }
  } catch (e) {}
  return false;
}
