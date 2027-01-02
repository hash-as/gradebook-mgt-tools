import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SRC_DIR = path.resolve(__dirname, '..', 'src');

const plain = v => JSON.parse(JSON.stringify(v));

/**
 * Lightweight mock Google Sheet for testing batched reads, RichText/formula fallbacks,
 * and Feedback / CopySheet / Email manager behaviors without external Apps Script APIs.
 */
function createMockSheet(name, rows, { richTextCols = {}, formulaCols = {}, sheetId = 101 } = {}) {
  const data = rows.map(r => r.slice());
  const written = [];
  const richTextWritten = [];
  const wrapped = [];
  const notes = {};

  const getCell = (r, c) => (data[r - 1] && data[r - 1][c - 1] !== undefined ? data[r - 1][c - 1] : '');
  const setCell = (r, c, val) => {
    while (data.length < r) data.push([]);
    while (data[r - 1].length < c) data[r - 1].push('');
    data[r - 1][c - 1] = val;
    written.push({ row: r, col: c, value: val });
  };

  return {
    getName: () => name,
    getSheetId: () => sheetId,
    getLastRow: () => data.length,
    getMaxRows: () => Math.max(data.length, 100),
    getLastColumn: () => Math.max(0, ...data.map(r => r.length)),
    getMaxColumns: () => Math.max(10, ...data.map(r => r.length)),
    _data: data,
    _written: written,
    _richTextWritten: richTextWritten,
    _wrapped: wrapped,
    _notes: notes,
    getRange(a, b, numRows = 1, numCols = 1) {
      if (typeof a === 'string') {
        const m = a.match(/^([A-Z]+)(\d+)$/i);
        if (!m) throw new Error(`Unsupported A1 in mock: ${a}`);
        const col = m[1].toUpperCase().charCodeAt(0) - 64;
        const row = parseInt(m[2], 10);
        return this.getRange(row, col, 1, 1);
      }
      const startRow = a;
      const startCol = b;
      return {
        getDisplayValue: () => String(getCell(startRow, startCol)),
        getDisplayValues: () => {
          const out = [];
          for (let r = startRow; r < startRow + numRows; r++) {
            const rowArr = [];
            for (let c = startCol; c < startCol + numCols; c++) {
              rowArr.push(String(getCell(r, c)));
            }
            out.push(rowArr);
          }
          return out;
        },
        getRichTextValue: () => (richTextCols[`${startRow},${startCol}`] || null),
        getRichTextValues: () => {
          const out = [];
          for (let r = startRow; r < startRow + numRows; r++) {
            const rowArr = [];
            for (let c = startCol; c < startCol + numCols; c++) {
              rowArr.push(richTextCols[`${r},${c}`] || null);
            }
            out.push(rowArr);
          }
          return out;
        },
        getFormula: () => formulaCols[`${startRow},${startCol}`] || '',
        getFormulas: () => {
          const out = [];
          for (let r = startRow; r < startRow + numRows; r++) {
            const rowArr = [];
            for (let c = startCol; c < startCol + numCols; c++) {
              rowArr.push(formulaCols[`${r},${c}`] || '');
            }
            out.push(rowArr);
          }
          return out;
        },
        setValue: val => setCell(startRow, startCol, val),
        getValues: () => {
          const out = [];
          for (let r = startRow; r < startRow + numRows; r++) {
            const rowArr = [];
            for (let c = startCol; c < startCol + numCols; c++) {
              rowArr.push(getCell(r, c));
            }
            out.push(rowArr);
          }
          return out;
        },
        setValues: matrix => {
          for (let r = 0; r < matrix.length; r++) {
            for (let c = 0; c < matrix[r].length; c++) {
              setCell(startRow + r, startCol + c, matrix[r][c]);
            }
          }
        },
        setRichTextValue: rtv => {
          richTextWritten.push({ row: startRow, col: startCol, rtv });
          setCell(startRow, startCol, typeof rtv.getText === 'function' ? rtv.getText() : '[RichText]');
        },
        setWrap: flag => wrapped.push({ row: startRow, col: startCol, wrap: Boolean(flag) }),
        setNote: txt => {
          if (txt) notes[`${startRow},${startCol}`] = txt;
          else delete notes[`${startRow},${startCol}`];
        },
        clearNote: () => {
          delete notes[`${startRow},${startCol}`];
        },
      };
    },
  };
}

function loadContext(files, globals = {}) {
  const ctx = vm.createContext(Object.assign({}, globals));
  for (const f of files) {
    vm.runInContext(fs.readFileSync(path.join(SRC_DIR, f), 'utf8'), ctx, { filename: f });
  }
  return ctx;
}

test('readColumnIds_ resolves raw IDs, full URLs, RichText links, and HYPERLINK formulas in one column', () => {
  const id1 = '1AAAAAAAAAAAAAAAAAAAAAAAAAA1';
  const id2 = '1BBBBBBBBBBBBBBBBBBBBBBBBBB2';
  const id3 = '1CCCCCCCCCCCCCCCCCCCCCCCCCC3';
  const id4 = '1DDDDDDDDDDDDDDDDDDDDDDDDDD4';

  const sheet = createMockSheet(
    'Roster',
    [
      ['Name', 'Workbook'],
      ['Alice', id1],
      ['Bob', "Bob's Workbook"],
      ['Cara', 'Open Sheet'],
      ['Dan', `https://docs.google.com/spreadsheets/d/${id4}/edit#gid=0`],
      ['Eve', ''],
    ],
    {
      richTextCols: {
        '3,2': { getLinkUrl: () => `https://docs.google.com/spreadsheets/d/${id2}/edit`, getRuns: () => [] },
      },
      formulaCols: {
        '4,2': `=HYPERLINK("https://docs.google.com/spreadsheets/d/${id3}/edit", "Open Sheet")`,
      },
    }
  );

  const ctx = loadContext(['Utils.js']);
  const ids = plain(ctx.readColumnIds_(sheet, 2, 5, 2));
  assert.deepEqual(ids, [id1, id2, id3, id4, '']);
});

test('readColumnUrls_ and readSingleCellUrl_ preserve full sheet URLs with #gid= fragments while supporting bare IDs', () => {
  const id1 = '1AAAAAAAAAAAAAAAAAAAAAAAAAA1';
  const id2 = '1BBBBBBBBBBBBBBBBBBBBBBBBBB2';
  const id3 = '1CCCCCCCCCCCCCCCCCCCCCCCCCC3';
  const urlWithGid = `https://docs.google.com/spreadsheets/d/${id2}/edit?gid=367716014#gid=367716014`;
  const richUrlWithGid = `https://docs.google.com/spreadsheets/d/${id3}/edit#gid=999888`;
  const formulaUrlWithGid = `https://docs.google.com/spreadsheets/d/${id1}/edit#gid=555`;

  const sheet = createMockSheet(
    'Progress',
    [
      ['Name', 'Link'],
      ['Alice', id1],
      ['Bob', urlWithGid],
      ['Cara', 'Weekly Plan'],
      ['Dan', 'Open Tab'],
      ['Eve', 'https://calendly.com/prof/office-hours'],
    ],
    {
      richTextCols: {
        '4,2': { getLinkUrl: () => richUrlWithGid, getRuns: () => [] },
      },
      formulaCols: {
        '5,2': `=HYPERLINK("${formulaUrlWithGid}", "Open Tab")`,
      },
    }
  );

  const ctx = loadContext(['Utils.js']);
  const urls = plain(ctx.readColumnUrls_(sheet, 2, 5, 2));
  assert.deepEqual(urls, [
    `https://docs.google.com/spreadsheets/d/${id1}/edit`,
    urlWithGid,
    richUrlWithGid,
    formulaUrlWithGid,
    'https://calendly.com/prof/office-hours',
  ]);
  assert.equal(ctx.readSingleCellUrl_(sheet, 3, 2), urlWithGid);
  assert.equal(ctx.readSingleCellUrl_(sheet, 4, 2), richUrlWithGid);
  assert.equal(ctx.readSingleCellUrl_(sheet, 5, 2), formulaUrlWithGid);
});

test('FeedbackManager uses configurable matchCol and prevents unlabeled orphan rows', () => {
  const studentWbId = '1STUDENTWORKBOOKID1234567890';
  const rosterSheet = createMockSheet('Roster', [
    ['Name', 'WB', 'HW2', 'Date'],
    ['Alice', studentWbId, 'Great revision!', ''],
  ]);

  const studentFeedbackSheet = createMockSheet(
    'Feedback',
    [
      ['#', 'Assignment', 'Comments'],
      ['1', 'HW1', 'Nice start'],
    ],
    { sheetId: 555 }
  );

  const makeCtx = () =>
    loadContext(['Utils.js', 'FeedbackManager.js'], {
      SpreadsheetApp: {
        getActiveSpreadsheet: () => ({
          getSheetByName: () => rosterSheet,
          getActiveSheet: () => rosterSheet,
        }),
        openById: () => ({
          getSheets: () => [studentFeedbackSheet],
        }),
      },
      Utilities: { formatDate: () => '12/30/2026 15:00' },
      Session: { getScriptTimeZone: () => 'America/Chicago' },
    });

  // 1. skip_error mode reports error and does NOT modify student sheet
  const ctxSkip = makeCtx();
  const skipRes = plain(
    ctxSkip.runFeedbackPush({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      feedbackCol: 'C',
      dateCol: 'D',
      targetSheetName: 'Feedback',
      matchCol: 'B',
      targetColumn: 'C',
      missingRowBehavior: 'skip_error',
      currentRow: 2,
    })
  );
  assert.equal(skipRes.success, 0);
  assert.ok(skipRes.errors[0].includes('not found in column B'));
  assert.equal(studentFeedbackSheet._written.length, 0);

  // 2. append_with_label writes BOTH assignment title in matchCol (B3) AND feedback in targetColumn (C3)
  const ctxAppend = makeCtx();
  const appendRes = plain(
    ctxAppend.runFeedbackPush({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      feedbackCol: 'C',
      dateCol: 'D',
      targetSheetName: 'Feedback',
      matchCol: 'B',
      targetColumn: 'C',
      missingRowBehavior: 'append_with_label',
      currentRow: 2,
    })
  );
  assert.equal(appendRes.success, 1);
  assert.equal(studentFeedbackSheet._data[2][1], 'HW2');
  assert.equal(studentFeedbackSheet._data[2][2], 'Great revision!');

  // 3. Re-running updates row 3 in place instead of appending a duplicate row 4
  const rerunRes = plain(
    ctxAppend.runFeedbackPush({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      feedbackCol: 'C',
      targetSheetName: 'Feedback',
      matchCol: 'B',
      targetColumn: 'C',
      missingRowBehavior: 'append_with_label',
      currentRow: 2,
    })
  );
  assert.equal(rerunRes.success, 1);
  assert.equal(studentFeedbackSheet.getLastRow(), 3);
});

test('SheetCopyManager previewStudentsToAffect respects studentNameCol and RichText IDs', () => {
  const wbId = '1STUDENTWORKBOOKID9876543210';
  const roster = createMockSheet(
    'Roster',
    [
      ['ID#', 'Student Name', 'Workbook'],
      ['1001', 'Maya Lin', 'Maya Workbook'],
    ],
    {
      richTextCols: {
        '2,3': { getLinkUrl: () => `https://docs.google.com/spreadsheets/d/${wbId}/edit`, getRuns: () => [] },
      },
    }
  );

  const ctx = loadContext(['Utils.js', 'SheetCopyManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => roster,
        getActiveSheet: () => roster,
      }),
    },
  });

  const res = plain(
    ctx.previewStudentsToAffect({
      studentSheetName: 'Roster',
      studentNameCol: 'B',
      studentIdCol: 'C',
      startRow: 2,
    })
  );
  assert.equal(res.total, 1);
  assert.equal(res.students[0].name, 'Maya Lin');
  assert.equal(res.students[0].id, wbId);
});

test('EmailManager distinguishes skippedSent vs skippedDrafts and exposes getEmailQuota', () => {
  const sheet = createMockSheet('Progress', [
    ['Name', 'Email', 'HW1', 'Date Sent'],
    ['Alice', 'alice@school.edu', '100%', '12/08/2026 10:00'],
    ['Bob', 'bob@school.edu', '80%', 'Draft: 12/08/2026 10:05'],
    ['Cara', 'cara@school.edu', '90%', ''],
    ['Dan', 'not-an-email', '50%', ''],
  ]);

  const ctx = loadContext(['Utils.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    MailApp: { getRemainingDailyQuota: () => 1480 },
  });

  const preview = plain(
    ctx.previewProgressEmails({
      sheetName: 'Progress',
      headerRow: 1,
      nameCol: 'A',
      emailCol: 'B',
      dateCol: 'D',
      selectedCols: ['C'],
      skipAlreadySent: true,
    })
  );

  assert.equal(preview.total, 1);
  assert.equal(preview.recipients[0].name, 'Cara');
  assert.equal(preview.skippedSent, 1);
  assert.equal(preview.skippedDrafts, 1);
  assert.equal(preview.skippedInvalid, 1);
  assert.deepEqual(plain(ctx.getEmailQuota()), { remainingQuota: 1480 });

  // sendTestProgressEmail also respects skipAlreadySent (only samples Cara, Row 4)
  const sent = [];
  const ctxTest = loadContext(['Utils.js', 'CourseConfigManager.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    GmailApp: { sendEmail: (to, subject) => sent.push({ to, subject }) },
    MailApp: { getRemainingDailyQuota: () => 1480 },
  });
  const testRes = plain(
    ctxTest.sendTestProgressEmail({
      sheetName: 'Progress',
      headerRow: 1,
      nameCol: 'A',
      emailCol: 'B',
      dateCol: 'D',
      selectedCols: ['C'],
      skipAlreadySent: true,
      testEmail: 'prof@school.edu',
    })
  );
  assert.equal(testRes.studentRow, 4);
  assert.equal(testRes.studentName, 'Cara');
});

test('EmailManager sendTestProgressEmail supports targeted student row from Email Preview modal', () => {
  const sheet = createMockSheet('Progress', [
    ['Name', 'Email', 'HW1 - % Complete', 'HW1 - Notes'],
    ['Alice Smith', 'alice@school.edu', '100%', 'Excellent'],
    ['Jonathan (Jon) Doe', 'jon@school.edu', '75%', 'Needs minor revision'],
  ]);

  const sentCalls = [];
  const ctx = loadContext(['Utils.js', 'CourseConfigManager.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    GmailApp: {
      sendEmail: (to, subject, textBody, opts) => sentCalls.push({ to, subject, textBody, opts }),
    },
    MailApp: { getRemainingDailyQuota: () => 1499 },
    Session: { getActiveUser: () => ({ getEmail: () => 'prof@school.edu' }) },
  });

  const res = plain(
    ctx.sendTestProgressEmail({
      sheetName: 'Progress',
      headerRow: 1,
      nameCol: 'A',
      emailCol: 'B',
      selectedCols: ['C', 'D'],
      separator: ' - ',
      testEmail: 'prof@school.edu',
      targetRow: 3,
      enableStatusBadges: true,
    })
  );

  assert.equal(res.studentRow, 3);
  assert.equal(res.studentName, 'Jon Doe');
  assert.equal(res.isRandomSample, false);
  assert.equal(sentCalls.length, 1);
  assert.equal(sentCalls[0].to, 'prof@school.edu');
  assert.ok(sentCalls[0].subject.includes('[TEST - Jon Doe]'));
  assert.ok(sentCalls[0].opts.htmlBody.includes('Sampled Row 3.'));
  assert.ok(sentCalls[0].opts.htmlBody.includes('#fef7e0')); // 75% amber status badge
});

test('CourseConfigManager saves/loads shared defaults and returns sheet headers', () => {
  const store = {};
  const sheet = createMockSheet('Roster', [
    ['Student Name', 'Email', '', 'Workbook ID'],
    ['Alice', 'alice@school.edu', '', '1ID'],
  ]);

  const ctx = loadContext(['Utils.js', 'CourseConfigManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => store[k] || null,
        setProperty: (k, v) => (store[k] = v),
      }),
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheets: () => [sheet],
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
  });

  ctx.saveCourseDefaults({ rosterSheet: 'Roster', nameCol: 'A', emailCol: 'B', workbookIdCol: 'D' });
  const loaded = plain(ctx.getCourseDefaults());
  assert.equal(loaded.rosterSheet, 'Roster');
  assert.equal(loaded.workbookIdCol, 'D');
  assert.deepEqual(loaded.sheets, ['Roster']);

  const headers = plain(ctx.getSheetHeaders({ sheetName: 'Roster', headerRow: 1 }));
  assert.deepEqual(headers.columns, [
    { colIndex: 1, colLetter: 'A', header: 'Student Name' },
    { colIndex: 2, colLetter: 'B', header: 'Email' },
    { colIndex: 4, colLetter: 'D', header: 'Workbook ID' },
  ]);
});

test('CollectManager supports cell mode, match_row mode, last_modified mode, and unchanged-skip', () => {
  const wbId = '1STUDENTCOLLECTWBID123456789';
  const roster = createMockSheet('Roster', [
    ['Name', 'WB', 'Week 5 Reflection', 'Last Mod', 'Date Collected'],
    ['Alice', wbId, 'Prior note', '', ''],
  ]);

  const studentReflectionSheet = createMockSheet(
    'Self-Assessment',
    [
      ['Item', 'Response'],
      ['Week 5 Reflection', 'I revised Lab 2 after office hours.'],
      ['Summary', 'Feeling confident'],
    ],
    { sheetId: 777 }
  );

  let openCount = 0;
  let lastUpdated = new Date('2026-12-30T14:00:00Z');

  const ctx = loadContext(['Utils.js', 'CollectManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => roster,
        getActiveSheet: () => roster,
      }),
      openById: () => {
        openCount += 1;
        return { getSheets: () => [studentReflectionSheet] };
      },
    },
    DriveApp: {
      getFileById: () => ({ getLastUpdated: () => lastUpdated }),
    },
    Utilities: { formatDate: d => d.toISOString().slice(0, 16).replace('T', ' ') },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  // 1. match_row mode pulls value matching destination header ("Week 5 Reflection")
  const matchRes = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      destCol: 'C',
      lastModifiedCol: 'D',
      dateCol: 'E',
      extractMode: 'match_row',
      sourceSheetName: 'Self-Assessment',
      sourceMatchCol: 'A',
      sourceValueCol: 'B',
      currentRow: 2,
    })
  );
  assert.equal(matchRes.success, 1);
  assert.equal(roster._data[1][2], 'I revised Lab 2 after office hours.');
  assert.equal(roster._data[1][3], '2026-12-30 14:00');
  assert.equal(openCount, 1);

  // 2. cell mode pulls fixed cell B3
  const cellRes = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      destCol: 'C',
      extractMode: 'cell',
      sourceGid: 777,
      sourceCell: 'B3',
      currentRow: 2,
    })
  );
  assert.equal(cellRes.success, 1);
  assert.equal(roster._data[1][2], 'Feeling confident');
  assert.equal(openCount, 2);

  // 3. onlyIfModified skips opening spreadsheet when lastUpdated <= Date Collected
  roster._data[1][4] = '2026-12-30T15:00:00Z';
  const unchangedRes = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      destCol: 'C',
      lastModifiedCol: 'D',
      dateCol: 'E',
      extractMode: 'cell',
      sourceGid: 777,
      sourceCell: 'B2',
      onlyIfModified: true,
      currentRow: 2,
    })
  );
  assert.equal(unchangedRes.success, 1);
  assert.equal(unchangedRes.unchanged, 1);
  assert.equal(openCount, 2); // Did NOT call SpreadsheetApp.openById!

  // 4. last_modified mode updates timestamp without opening spreadsheet
  lastUpdated = new Date('2026-12-30T18:30:00Z');
  const modRes = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      lastModifiedCol: 'D',
      extractMode: 'last_modified',
      currentRow: 2,
    })
  );
  assert.equal(modRes.success, 1);
  assert.equal(roster._data[1][3], '2026-12-30 18:30');
  assert.equal(openCount, 2);
});

test('EmailManager skips students with blank {{Column}} content in no-table mode when skipIfPlaceholdersBlank is true', () => {
  const sheet = createMockSheet('Notes', [
    ['Name', 'Email', 'Midterm Note'],
    ['Alice', 'alice@school.edu', 'Great progress on project 1!'],
    ['Bob', 'bob@school.edu', ''],
  ]);

  const ctx = loadContext(['Utils.js', 'CourseConfigManager.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    MailApp: { getRemainingDailyQuota: () => 1500 },
  });

  const preview = plain(
    ctx.previewProgressEmails({
      sheetName: 'Notes',
      headerRow: 1,
      nameCol: 'A',
      emailCol: 'B',
      tableSections: [],
      introText: 'Hi <FirstName>,\n\n{{Midterm Note}}',
      skipIfPlaceholdersBlank: true,
    })
  );

  assert.equal(preview.total, 1);
  assert.equal(preview.recipients[0].name, 'Alice');
  assert.equal(preview.skippedBlankContent, 1);
});

test('EmailManager "Send only if" filter supports is, is_not, contains, blank, and checked, and re-checks at send time', () => {
  const sheet = createMockSheet('Progress', [
    ['Name', 'Email', 'HW1', 'Extension', 'Flag'],
    ['Alice', 'alice@school.edu', '100%', 'Yes', 'TRUE'],
    ['Bob', 'bob@school.edu', '80%', ' yes ', 'FALSE'],
    ['Cara', 'cara@school.edu', '90%', 'No', ''],
    ['Dan', 'dan@school.edu', '50%', '', 'TRUE'],
    ['Eve', 'eve@school.edu', '70%', 'Yes - pending', 'FALSE'],
  ]);

  const sent = [];
  const ctx = loadContext(['Utils.js', 'CourseConfigManager.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    GmailApp: { sendEmail: (to, subject) => sent.push({ to, subject }) },
    MailApp: { getRemainingDailyQuota: () => 1500 },
  });

  const base = {
    sheetName: 'Progress',
    headerRow: 1,
    nameCol: 'A',
    emailCol: 'B',
    tableSections: [{ title: 'HW', itemHeaderLabel: 'HW', selectedCols: ['C'] }],
    subject: 'Update',
  };
  const names = opts => plain(ctx.previewProgressEmails(Object.assign({}, base, opts))).recipients.map(r => r.name);

  // No filter column => everyone
  assert.deepEqual(names({}), ['Alice', 'Bob', 'Cara', 'Dan', 'Eve']);

  // "is Yes" is case- and whitespace-insensitive, exact otherwise
  const isYes = plain(ctx.previewProgressEmails(Object.assign({}, base, { filterCol: 'D', filterOp: 'is', filterValue: 'Yes' })));
  assert.deepEqual(isYes.recipients.map(r => r.name), ['Alice', 'Bob']);
  assert.equal(isYes.skippedFilter, 3);

  assert.deepEqual(names({ filterCol: 'D', filterOp: 'is_not', filterValue: 'yes' }), ['Cara', 'Dan', 'Eve']);
  assert.deepEqual(names({ filterCol: 'D', filterOp: 'contains', filterValue: 'YES' }), ['Alice', 'Bob', 'Eve']);
  assert.deepEqual(names({ filterCol: 'D', filterOp: 'is_blank' }), ['Dan']);
  assert.deepEqual(names({ filterCol: 'D', filterOp: 'is_not_blank' }), ['Alice', 'Bob', 'Cara', 'Eve']);
  assert.deepEqual(names({ filterCol: 'E', filterOp: 'is_checked' }), ['Alice', 'Dan']);

  // Send-time re-check: Cara no longer matches => skipped without sending; Alice matches => sent
  const filterOpts = { filterCol: 'D', filterOp: 'is', filterValue: 'Yes' };
  const caraRes = plain(ctx.sendSingleProgressEmail(Object.assign({}, base, filterOpts, { currentRow: 4 })));
  assert.equal(caraRes.success, 0);
  assert.equal(caraRes.skipped, 1);
  assert.equal(sent.length, 0);

  const aliceRes = plain(ctx.sendSingleProgressEmail(Object.assign({}, base, filterOpts, { currentRow: 2 })));
  assert.equal(aliceRes.success, 1);
  assert.equal(sent.length, 1);
  assert.ok(sent[0].to.includes('alice@school.edu'));
});

test('FeedbackManager supports multi-column push, matchLabel, write modes, filter, RichText links, wrap, and student date col', () => {
  const wbAlice = '1STUDENTWORKBOOKALICE1234567';
  const wbBob = '1STUDENTWORKBOOKBOB123456789';
  const rtvLink = {
    getText: () => 'See rubric video',
    getLinkUrl: () => 'https://example.com/rubric',
    getRuns: () => [],
  };

  const masterSheet = createMockSheet(
    'Weekly Planning',
    [
      ['Student', 'WB', 'Status', 'Comments', 'Ready?', 'Date Pushed'],
      ['Alice Chen', wbAlice, 'On Track', 'See rubric video', 'Yes', ''],
      ['Bob Patel', wbBob, 'Needs Revision', 'Please add milestones', 'No', ''],
    ],
    { richTextCols: { '2,4': rtvLink } }
  );

  const studentSheet = createMockSheet(
    'Weekly Plan',
    [
      ['Week', 'Status', 'Feedback', 'Updated'],
      ['Week 1', 'Complete', 'Nice start', ''],
    ],
    { sheetId: 888 }
  );

  let openCalls = 0;
  const ctx = loadContext(['Utils.js', 'FeedbackManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => masterSheet,
        getActiveSheet: () => masterSheet,
      }),
      openById: () => {
        openCalls++;
        return { getSheets: () => [studentSheet] };
      },
    },
    Utilities: {
      formatDate: (_d, _tz, fmt) => (fmt === 'MM/dd' ? '12/31' : '12/31/2026 01:30'),
    },
    Session: { getScriptTimeZone: () => 'America/Chicago' },
  });

  const baseOpts = {
    studentSheetName: 'Weekly Planning',
    headerRow: 1,
    studentNameCol: 'A',
    studentIdCol: 'B',
    dateCol: 'F',
    targetSheetName: 'Weekly Plan',
    matchCol: 'A',
    matchLabel: 'Week 2',
    pushItems: [
      { sourceCol: 'C', dest: 'B' },
      { sourceCol: 'D', dest: 'C' },
    ],
    studentDateCol: 'D',
    filterCol: 'E',
    filterOp: 'is',
    filterValue: 'Yes',
    preserveLinks: true,
    wrapText: true,
  };

  // 1. Preview respects filter, includes student name, and builds targetSummary
  const prev = plain(ctx.previewFeedbackPush(baseOpts));
  assert.equal(prev.total, 1);
  assert.equal(prev.skippedFilter, 1);
  assert.equal(prev.students[0].name, 'Alice Chen');
  assert.ok(prev.targetSummary.includes('Weekly Plan'));
  assert.ok(prev.targetSummary.includes('Match "Week 2" in A → B'));

  // 2. Send-time filter re-check skips Bob (Ready? = No) without opening his workbook
  const bobSkip = plain(ctx.runFeedbackPush(Object.assign({}, baseOpts, { currentRow: 3 })));
  assert.equal(bobSkip.success, 0);
  assert.equal(bobSkip.skipped, 1);
  assert.equal(openCalls, 0);

  // 3. Multi-column push for Alice opens workbook ONCE, appends single Week 2 row, preserves RichText link, wraps, and stamps both sheets
  const aliceRes = plain(ctx.runFeedbackPush(Object.assign({}, baseOpts, { currentRow: 2 })));
  assert.equal(aliceRes.success, 1);
  assert.equal(aliceRes.writtenItems, 2);
  assert.equal(openCalls, 1);
  assert.equal(studentSheet._data[2][0], 'Week 2');
  assert.equal(studentSheet._data[2][1], 'On Track');
  assert.equal(studentSheet._data[2][2], 'See rubric video');
  assert.equal(studentSheet._data[2][3], '12/31/2026 01:30');
  assert.equal(masterSheet._data[1][5], '12/31/2026 01:30');
  assert.equal(studentSheet._richTextWritten.length, 1);
  assert.equal(studentSheet._richTextWritten[0].col, 3);
  assert.equal(studentSheet._wrapped.length, 2);

  // 4. Write Mode: skip_non_empty skips already-filled Week 2 cells
  masterSheet._data[1][5] = '';
  const skipFilled = plain(
    ctx.runFeedbackPush(Object.assign({}, baseOpts, { writeMode: 'skip_non_empty', currentRow: 2 }))
  );
  assert.equal(skipFilled.success, 0);
  assert.equal(skipFilled.skipped, 1);
  assert.equal(skipFilled.skippedNonEmpty, 2);
  assert.equal(masterSheet._data[1][5], '');

  // 5. Write Mode: append_dated keeps existing text and appends [12/31] entry underneath
  const appendRes = plain(
    ctx.runFeedbackPush(
      Object.assign({}, baseOpts, {
        writeMode: 'append_dated',
        pushItems: [{ sourceCol: 'D', dest: 'C' }],
        currentRow: 2,
      })
    )
  );
  assert.equal(appendRes.success, 1);
  assert.equal(studentSheet._data[2][2], 'See rubric video\n\n[12/31] See rubric video');
});

test('PresetManager saves, lists, switches, deletes, exports, and imports presets across all 5 tools', () => {
  const store = {};
  const mockProps = {
    getProperties: () => Object.assign({}, store),
    getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
    setProperty: (k, v) => {
      store[k] = String(v);
    },
    deleteProperty: k => {
      delete store[k];
    },
  };

  const ctx = loadContext(['PresetManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => mockProps,
    },
  });

  // 1. Save two Feedback presets and one Email preset
  ctx.saveToolPreset({
    tool: 'feedback',
    name: 'Weekly Planning',
    config: { studentSheetName: 'Weekly Planning', feedbackCol: 'F', targetSheetName: 'Weekly Plan' },
  });
  ctx.saveToolPreset({
    tool: 'feedback',
    name: 'Project Feedback',
    config: { studentSheetName: 'Projects', feedbackCol: 'E', targetSheetName: 'Project Rubric' },
  });
  ctx.saveToolPreset({
    tool: 'email',
    name: 'HW + Checkpoints',
    config: { sheetName: 'Progress', subject: 'Progress Update', tableSections: [{ title: 'HW', selectedCols: ['C'] }] },
  });

  const all = plain(ctx.getAllToolPresets());
  assert.deepEqual(Object.keys(all.feedback.presets), ['Project Feedback', 'Weekly Planning']); // alphabetical
  assert.equal(all.feedback.activePreset, 'Project Feedback');
  assert.equal(all.email.activePreset, 'HW + Checkpoints');
  assert.deepEqual(Object.keys(all.collect.presets), []);

  // 2. Switch active preset and rename it while preserving config & active pointer
  ctx.setActiveToolPreset({ tool: 'feedback', name: 'Weekly Planning' });
  assert.equal(plain(ctx.getAllToolPresets()).feedback.activePreset, 'Weekly Planning');

  const renamed = plain(
    ctx.renameToolPreset({ tool: 'feedback', oldName: 'Weekly Planning', newName: 'Weekly Plan Feedback' })
  );
  assert.equal(renamed.activePreset, 'Weekly Plan Feedback');
  assert.equal(renamed.presets['Weekly Planning'], undefined);
  assert.equal(renamed.presets['Weekly Plan Feedback'].config.feedbackCol, 'F');
  // Rename back so downstream export/delete assertions stay intact
  ctx.renameToolPreset({ tool: 'feedback', oldName: 'Weekly Plan Feedback', newName: 'Weekly Planning' });

  // 3. Export bundle
  const exported = plain(ctx.exportAllToolPresets());
  assert.equal(exported.totalCount, 3);
  assert.equal(exported.toolsCount, 2);
  const parsedExport = JSON.parse(exported.json);
  assert.equal(parsedExport.format, 'workbook-tools-presets');
  assert.equal(parsedExport.presets.feedback['Weekly Planning'].feedbackCol, 'F');

  // 4. Delete active preset clears active pointer
  const afterDel = plain(ctx.deleteToolPreset({ tool: 'feedback', name: 'Weekly Planning' }));
  assert.equal(afterDel.activePreset, '');
  assert.deepEqual(Object.keys(afterDel.presets), ['Project Feedback']);

  // 5. Import into a fresh workbook (merge & replace modes)
  ctx.saveToolPreset({
    tool: 'collect',
    name: 'Existing Collect',
    config: { studentSheetName: 'Reflections', sourceCell: 'B5' },
  });
  const merged = plain(ctx.importAllToolPresets({ jsonText: exported.json, replaceExisting: false }));
  assert.equal(merged.importedCount, 3);
  assert.ok(merged.allPresets.collect.presets['Existing Collect']);
  assert.ok(merged.allPresets.feedback.presets['Weekly Planning']);

  const replaced = plain(ctx.importAllToolPresets({ jsonText: exported.json, replaceExisting: true }));
  assert.equal(replaced.importedCount, 3);
  assert.equal(replaced.allPresets.collect.presets['Existing Collect'], undefined);
  assert.ok(replaced.allPresets.email.presets['HW + Checkpoints']);
});

test('PresetManager transfers presets across workbooks via Google Drive (_Institution-Mac > Scripts > Workbook Tools)', () => {
  const iterOf = arr => {
    let idx = 0;
    return { hasNext: () => idx < arr.length, next: () => arr[idx++] };
  };

  let createdFolderParent = '';
  let createdFolderName = '';
  let driveFileContent = null;

  const makeMockFile = () => ({
    isTrashed: () => false,
    getBlob: () => ({ getDataAsString: () => driveFileContent || '' }),
    setContent: txt => {
      driveFileContent = txt;
    },
  });

  const scriptsFolder = {
    isTrashed: () => false,
    getFoldersByName: () => iterOf([]),
    createFolder: name => {
      createdFolderParent = 'Scripts';
      createdFolderName = name;
      return {
        createFile: (_fn, content) => {
          driveFileContent = content;
          return makeMockFile();
        },
      };
    },
  };

  const instFolder = {
    isTrashed: () => false,
    getFoldersByName: name => iterOf(name === 'Scripts' ? [scriptsFolder] : []),
  };

  const mockDrive = {
    getFilesByName: () => iterOf(driveFileContent !== null ? [makeMockFile()] : []),
    getRootFolder: () => ({
      getFoldersByName: name => iterOf(name === '_Institution-Mac' ? [instFolder] : []),
      createFolder: name => {
        createdFolderParent = 'ROOT';
        createdFolderName = name;
        return { createFile: (_fn, content) => ((driveFileContent = content), makeMockFile()) };
      },
    }),
  };

  const makeWorkbookCtx = () => {
    const store = {};
    return loadContext(['PresetManager.js'], {
      PropertiesService: {
        getDocumentProperties: () => ({
          getProperties: () => Object.assign({}, store),
          getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
          setProperty: (k, v) => (store[k] = String(v)),
          deleteProperty: k => delete store[k],
        }),
      },
      DriveApp: mockDrive,
    });
  };

  // Workbook A saves two local presets — both auto-sync to Drive immediately!
  const wbA = makeWorkbookCtx();
  const resA1 = plain(
    wbA.saveToolPreset({
      tool: 'email',
      name: 'EoS Reminder',
      config: { subject: 'Book your EoS Check-In', emailStyle: 'minimal', courseLabel: 'COMP 123', endRow: '35' },
    })
  );
  assert.equal(resA1.driveSynced, true);
  wbA.saveToolPreset({
    tool: 'email',
    name: 'Course-Only Draft',
    config: { subject: 'Local Only' },
  });
  assert.equal(createdFolderParent, 'Scripts');
  assert.equal(createdFolderName, 'Workbook Tools');
  assert.equal(plain(wbA.getDrivePresetsSummary()).totalCount, 2);

  // Selective replaceExisting can still narrow Drive down to just selected presets
  const savedA = plain(
    wbA.savePresetsToDrive({ replaceExisting: true, selected: [{ tool: 'email', name: 'EoS Reminder' }] })
  );
  assert.equal(savedA.savedCount, 1);
  assert.equal(savedA.totalInDrive, 1);
  assert.deepEqual(savedA.driveSummary.presets.email, ['EoS Reminder']);

  // Workbook B saves a different preset — auto-sync merges it into Drive without losing Course A's preset
  const wbB = makeWorkbookCtx();
  wbB.saveToolPreset({
    tool: 'feedback',
    name: 'Weekly Planning',
    config: { targetSheetName: 'Weekly Plan', templateId: '1OLD_TPL' },
  });
  const savedB = plain(wbB.getDrivePresetsSummary());
  assert.equal(savedB.totalCount, 2);

  // Auto-sync toggle can be paused cleanly
  wbB.setPresetAutoSyncSetting({ enabled: false });
  assert.equal(plain(wbB.getPresetAutoSyncSetting()).enabled, false);
  const pausedRes = plain(wbB.saveToolPreset({ tool: 'email', name: 'Temp Only', config: { subject: 'Temp' } }));
  assert.equal(pausedRes.driveSynced, false);
  assert.equal(plain(wbB.getDrivePresetsSummary()).totalCount, 2);
  wbB.setPresetAutoSyncSetting({ enabled: true });

  // Quick comments auto-sync to Drive and can be read in another workbook
  wbA.autoSyncQuickCommentsToDrive_('Reflections', ['Great reflection!', 'Add timeline']);
  assert.deepEqual(plain(wbB.readQuickCommentsFromDrive_('Reflections')), ['Great reflection!', 'Add timeline']);

  // Workbook C selectively loads only EoS Reminder with resetCourseFields = true
  const wbC = makeWorkbookCtx();
  const loadedC = plain(
    wbC.loadPresetsFromDrive({
      replaceExisting: false,
      selected: [{ tool: 'email', name: 'EoS Reminder' }],
      resetCourseFields: true,
    })
  );
  assert.equal(loadedC.importedCount, 1);
  assert.equal(loadedC.allPresets.email.presets['EoS Reminder'].config.subject, 'Book your EoS Check-In');
  assert.equal(loadedC.allPresets.email.presets['EoS Reminder'].config.courseLabel, '');
  assert.equal(loadedC.allPresets.email.presets['EoS Reminder'].config.endRow, '');
  assert.equal(loadedC.allPresets.feedback.presets['Weekly Planning'], undefined);

  // Delete one stale preset from Drive cleanly
  const afterDel = plain(wbC.deleteDrivePreset({ tool: 'feedback', name: 'Weekly Planning' }));
  assert.equal(afterDel.driveSummary.totalCount, 1);
  assert.deepEqual(afterDel.driveSummary.presets.feedback, []);

  // Editing in Workbook C does NOT affect Workbook A
  wbC.saveToolPreset({
    tool: 'email',
    name: 'EoS Reminder',
    config: { subject: 'COMP 225 Check-In', emailStyle: 'card' },
  });
  assert.equal(plain(wbA.getAllToolPresets()).email.presets['EoS Reminder'].config.subject, 'Book your EoS Check-In');
});

test('PresetManager Hub lists/creates/selects Drive files and edits local and Drive presets individually', () => {
  const iterOf = arr => {
    let idx = 0;
    return { hasNext: () => idx < arr.length, next: () => arr[idx++] };
  };

  const filesById = {};
  let nextId = 1;
  const makeFile = (name, content) => {
    const id = `1MOCK_DRIVE_FILE_ID_00000${nextId++}`;
    const file = {
      _id: id,
      _name: name,
      _content: content,
      isTrashed: () => false,
      getId: () => file._id,
      getName: () => file._name,
      getUrl: () => `https://drive.google.com/file/d/${file._id}/view`,
      getLastUpdated: () => new Date('2026-12-31T18:00:00Z'),
      getBlob: () => ({ getDataAsString: () => file._content }),
      setContent: txt => {
        file._content = txt;
      },
    };
    filesById[id] = file;
    return file;
  };

  const defaultFile = makeFile(
    'Workbook Tools Presets.json',
    JSON.stringify({
      format: 'workbook-tools-presets',
      version: 1,
      presets: {
        email: { 'Weekly Digest': { subject: 'Old Subject', courseLabel: 'COMP 123' } },
      },
    })
  );

  const wtFolder = {
    isTrashed: () => false,
    getFiles: () => iterOf(Object.values(filesById)),
    getFilesByName: name => iterOf(Object.values(filesById).filter(f => f._name === name)),
    createFile: (name, content) => makeFile(name, content),
  };

  const mockDrive = {
    getFileById: id => {
      if (!filesById[id]) throw new Error('Not found');
      return filesById[id];
    },
    getFilesByName: name => iterOf(Object.values(filesById).filter(f => f._name === name)),
    getRootFolder: () => ({
      getFoldersByName: name => iterOf(name === 'Workbook Tools' ? [wtFolder] : []),
      createFolder: () => wtFolder,
    }),
  };

  const store = {};
  const ctx = loadContext(['Utils.js', 'PresetManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperties: () => Object.assign({}, store),
        getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
        setProperty: (k, v) => (store[k] = String(v)),
        deleteProperty: k => delete store[k],
      }),
    },
    DriveApp: mockDrive,
  });

  // 1. Seed a local preset and load Hub data
  ctx.saveToolPreset({
    tool: 'feedback',
    name: 'Weekly Plan',
    config: { targetSheetName: 'Weekly', feedbackCol: 'F' },
  });
  const hub1 = plain(ctx.getPresetHubData());
  assert.equal(hub1.driveFiles.files.length, 1);
  assert.equal(hub1.driveSummary.fileName, 'Workbook Tools Presets.json');
  assert.equal(hub1.drivePresets.email['Weekly Digest'].config.subject, 'Old Subject');

  // 2. Edit a local preset (rename + update config)
  const afterLocalEdit = plain(
    ctx.updatePresetConfig({
      scope: 'local',
      tool: 'feedback',
      name: 'Weekly Plan',
      newName: 'Weekly Plan v2',
      config: { targetSheetName: 'Weekly', feedbackCol: 'G' },
    })
  );
  assert.equal(afterLocalEdit.localPresets.feedback.presets['Weekly Plan'], undefined);
  assert.equal(afterLocalEdit.localPresets.feedback.presets['Weekly Plan v2'].config.feedbackCol, 'G');
  assert.equal(afterLocalEdit.localPresets.feedback.activePreset, 'Weekly Plan v2');

  // 3. Edit a Drive preset (rename + update config)
  const afterDriveEdit = plain(
    ctx.updatePresetConfig({
      scope: 'drive',
      tool: 'email',
      name: 'Weekly Digest',
      newName: 'Weekly Check-In',
      config: { subject: 'New Subject', courseLabel: 'COMP 225' },
    })
  );
  assert.equal(afterDriveEdit.drivePresets.email['Weekly Digest'], undefined);
  assert.equal(afterDriveEdit.drivePresets.email['Weekly Check-In'].config.subject, 'New Subject');

  // 4. Create a second Drive presets file and verify it becomes active
  const afterCreate = plain(ctx.createDrivePresetFile({ fileName: 'COMP 225 Presets' }));
  assert.equal(afterCreate.driveSummary.fileName, 'COMP 225 Presets.json');
  assert.equal(afterCreate.driveFiles.files.length, 2);
  assert.equal(afterCreate.driveSummary.totalCount, 0);

  // 5. Switch back to the original file by Drive URL
  const afterSelect = plain(
    ctx.selectDrivePresetFile({ fileIdOrUrl: `https://drive.google.com/file/d/${defaultFile._id}/view` })
  );
  assert.equal(afterSelect.driveSummary.fileId, defaultFile._id);
  assert.equal(afterSelect.driveSummary.fileName, 'Workbook Tools Presets.json');
  assert.equal(afterSelect.drivePresets.email['Weekly Check-In'].config.subject, 'New Subject');
});

test('CalendarManager matches primary calendar bookings, notes multiples, and clears canceled/unbooked rows', () => {
  const sheet = createMockSheet('Roster', [
    ['Name', 'Email', 'EoS Check-In'],
    ['Alice Chen', 'alice@school.edu', 'Old slot'],
    ['Bob Patel', 'bob@school.edu', ''],
    ['Cara Diaz', 'cara@school.edu', 'Mon 12/14 1:00 PM'],
  ]);
  // Pre-seed stale notes on Alice & Cara to verify cleanup
  sheet._notes['2,3'] = 'Stale note';
  sheet._notes['4,3'] = 'Stale note';

  const makeEvent = (title, isoStart, guests) => ({
    getTitle: () => title,
    getStartTime: () => new Date(isoStart),
    getGuestList: () =>
      guests.map(g => ({
        getEmail: () => g.email,
        getGuestStatus: () => g.status || 'YES',
      })),
  });

  const mockEvents = [
    // Single booking for Alice
    makeEvent('EoS Check In (Alice Chen)', '2026-12-15T14:30:00Z', [{ email: 'alice@school.edu', status: 'YES' }]),
    // Two bookings for Bob (out of order to test chronological sorting)
    makeEvent('EoS Check In (Bob Patel)', '2026-12-18T16:00:00Z', [{ email: 'bob@school.edu', status: 'YES' }]),
    makeEvent('EoS Check In (Bob Patel)', '2026-12-14T10:00:00Z', [{ email: 'bob@school.edu', status: 'INVITED' }]),
    // Declined booking for Cara -> should be treated as unbooked and clear previous value
    makeEvent('EoS Check In (Cara Diaz)', '2026-12-16T11:00:00Z', [{ email: 'cara@school.edu', status: 'NO' }]),
    // Unrelated event -> ignored
    makeEvent('Department Meeting', '2026-12-15T12:00:00Z', [{ email: 'cara@school.edu', status: 'YES' }]),
  ];

  const ctx = loadContext(['Utils.js', 'CalendarManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    CalendarApp: {
      GuestStatus: { YES: 'YES', NO: 'NO', INVITED: 'INVITED', MAYBE: 'MAYBE' },
      getDefaultCalendar: () => ({ getEvents: () => mockEvents }),
    },
    Utilities: {
      formatDate: d => d.toISOString().slice(5, 16).replace('T', ' '),
    },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  const opts = {
    sheetName: 'Roster',
    headerRow: 1,
    nameCol: 'A',
    emailCol: 'B',
    destCol: 'C',
    titleFilter: 'EoS Check In',
    titleMatchMode: 'starts_with',
    startDate: '2026-12-01',
    endDate: '2026-12-20',
  };

  const prev = plain(ctx.previewCalendarBookings(opts));
  assert.equal(prev.bookedCount, 2);
  assert.equal(prev.multipleCount, 1);
  assert.equal(prev.unbookedCount, 1);
  assert.equal(prev.changesCount, 3);
  assert.equal(prev.newCount, 1); // Bob
  assert.equal(prev.changedCount, 1); // Alice ("Old slot" -> "12-15 14:30")
  assert.equal(prev.clearedCount, 1); // Cara ("Mon 12/14 1:00 PM" -> "")
  assert.equal(prev.unbooked[0].name, 'Cara Diaz');
  assert.equal(prev.unbooked[0].syncState, 'cleared');
  assert.equal(prev.multiple[0].name, 'Bob Patel');
  assert.deepEqual(prev.multiple[0].allSlots, ['12-14 10:00', '12-18 16:00']);

  const synced = plain(ctx.syncCalendarBookings(opts));
  assert.equal(synced.bookedCount, 2);
  assert.equal(synced.unbookedCount, 1);

  // Re-previewing after sync reports 0 pending changes (already up to date)
  const postPrev = plain(ctx.previewCalendarBookings(opts));
  assert.equal(postPrev.changesCount, 0);
  assert.equal(postPrev.booked[0].syncState, 'synced');

  // Alice: single booking written, stale note cleared
  assert.equal(sheet._data[1][2], '12-15 14:30');
  assert.equal(sheet._notes['2,3'], undefined);

  // Bob: latest booking + (+1) written, note lists both chronologically
  assert.equal(sheet._data[2][2], '12-18 16:00 (+1)');
  assert.ok(sheet._notes['3,3'].includes('All matching bookings (2):'));
  assert.ok(sheet._notes['3,3'].includes('12-14 10:00'));
  assert.ok(sheet._notes['3,3'].includes('12-18 16:00 (latest)'));

  // Cara: declined -> cleared to blank and stale note cleared
  assert.equal(sheet._data[3][2], '');
  assert.equal(sheet._notes['4,3'], undefined);

  // Filter: "Check Only If" excludes non-matching students and leaves their cells untouched
  const filteredSheet = createMockSheet('Roster', [
    ['Name', 'Email', 'EoS Check-In', 'Required?'],
    ['Alice Chen', 'alice@school.edu', '', 'Yes'],
    ['Cara Diaz', 'cara@school.edu', 'Keep untouched', 'No'],
  ]);
  const ctxFiltered = loadContext(['Utils.js', 'CalendarManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => filteredSheet,
        getActiveSheet: () => filteredSheet,
      }),
    },
    CalendarApp: {
      GuestStatus: { YES: 'YES', NO: 'NO', INVITED: 'INVITED', MAYBE: 'MAYBE' },
      getDefaultCalendar: () => ({ getEvents: () => mockEvents }),
    },
    Utilities: { formatDate: d => d.toISOString().slice(5, 16).replace('T', ' ') },
    Session: { getScriptTimeZone: () => 'UTC' },
  });
  const fSync = plain(
    ctxFiltered.syncCalendarBookings(
      Object.assign({}, opts, { filterCol: 'D', filterOp: 'is', filterValue: 'Yes' })
    )
  );
  assert.equal(fSync.bookedCount, 1);
  assert.equal(fSync.unbookedCount, 0);
  assert.equal(fSync.skippedFilter, 1);
  assert.equal(filteredSheet._data[1][2], '12-15 14:30');
  assert.equal(filteredSheet._data[2][2], 'Keep untouched');
});

test('CalendarManager falls back to unambiguous preferred/legal name matching for personal emails and surfaces unmatched events', () => {
  const sheet = createMockSheet('Roster', [
    ['Name', 'Email', 'EoS Check-In'],
    ['Jonathan (Jon) Doe', 'jdoe@macalester.edu', ''],
    ['Maya Lin', 'mlin@macalester.edu', ''],
  ]);

  const makeEvent = (title, isoStart, email) => ({
    getTitle: () => title,
    getStartTime: () => new Date(isoStart),
    getGuestList: () => [{ getEmail: () => email, getGuestStatus: () => 'YES' }],
  });

  const mockEvents = [
    // Jon booked using his personal Gmail + preferred name in title
    makeEvent('EoS Check In (Jon Doe)', '2026-12-16T15:00:00Z', 'jondoe99@gmail.com'),
    // Someone booked with initials only and a personal email -> cannot auto-match safely
    makeEvent('EoS Check In (ML)', '2026-12-17T11:00:00Z', 'mystery@gmail.com'),
  ];

  const ctx = loadContext(['Utils.js', 'CalendarManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    CalendarApp: {
      GuestStatus: { YES: 'YES', NO: 'NO' },
      getDefaultCalendar: () => ({ getEvents: () => mockEvents }),
    },
    Utilities: { formatDate: d => d.toISOString().slice(5, 16).replace('T', ' ') },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  const res = plain(
    ctx.syncCalendarBookings({
      sheetName: 'Roster',
      headerRow: 1,
      nameCol: 'A',
      emailCol: 'B',
      destCol: 'C',
      titleFilter: 'EoS Check In',
      startDate: '2026-12-01',
      endDate: '2026-12-20',
      enableNameFallback: true,
    })
  );

  assert.equal(res.bookedCount, 1);
  assert.equal(res.nameMatchedCount, 1);
  assert.equal(res.nameMatched[0].name, 'Jonathan (Jon) Doe');
  assert.deepEqual(res.nameMatched[0].bookedEmails, ['jondoe99@gmail.com']);
  assert.equal(sheet._data[1][2], '12-16 15:00');
  assert.equal(sheet._notes['2,3'], 'Matched by name (booked via jondoe99@gmail.com)');

  // Unmatched event surfaced safely instead of silently dropped
  assert.equal(res.unmatchedEventsCount, 1);
  assert.equal(res.unmatchedEvents[0].title, 'EoS Check In (ML)');
  assert.deepEqual(res.unmatchedEvents[0].guestEmails, ['mystery@gmail.com']);
  assert.equal(res.unbookedCount, 1);
  assert.equal(res.unbooked[0].name, 'Maya Lin');
});

test('getSelectedRowSet_ supports multi-area active selections and rejects mismatched active sheet', () => {
  const sheet = createMockSheet('Roster', [['Name'], ['Alice'], ['Bob'], ['Cara']]);
  sheet.getActiveRangeList = () => ({
    getRanges: () => [
      { getRow: () => 2, getNumRows: () => 1 },
      { getRow: () => 4, getNumRows: () => 2 },
    ],
  });
  sheet.getParent = () => ({ getActiveSheet: () => sheet });

  const ctx = loadContext(['Utils.js']);
  assert.equal(ctx.getSelectedRowSet_(sheet, { selectedRowsOnly: false }), null);

  const selected = plain(ctx.getSelectedRowSet_(sheet, { selectedRowsOnly: true }));
  assert.deepEqual(selected, { 2: true, 4: true, 5: true });

  // Active sheet mismatch throws clear guidance
  const otherSheet = createMockSheet('Other', [['X']]);
  sheet.getParent = () => ({ getActiveSheet: () => otherSheet });
  assert.throws(
    () => ctx.getSelectedRowSet_(sheet, { selectedRowsOnly: true }),
    /Switch to the "Roster" tab/
  );
});

test('CollectManager supports multi-item cell collect and Workbook Health Check mode', () => {
  const rosterSheet = createMockSheet('Roster', [
    ['Name', 'Email', 'Workbook', 'Self-Assess', 'Reflection', 'Health', 'Last Mod', 'Date'],
    ['Alice', 'alice@school.edu', '1WB_ALICE_00000000001', '', '', '', '', ''],
    ['Bob', 'bob@school.edu', '1WB_BOB_0000000000002', '', '', '', '', ''],
  ]);

  const studentSheet = createMockSheet('Check-In', [
    ['Prompt', 'Response'],
    ['Self', 'Meeting goals'],
    ['Reflect', 'Need help with recursion'],
  ]);

  let openCount = 0;
  const now = Date.now();
  const mockFiles = {
    '1WB_ALICE_00000000001': {
      isTrashed: () => false,
      getOwner: () => ({ getEmail: () => 'prof@school.edu' }),
      getEditors: () => [{ getEmail: () => 'alice@school.edu' }],
      getViewers: () => [],
      getLastUpdated: () => new Date(now - 2 * 86400000),
    },
    '1WB_BOB_0000000000002': {
      isTrashed: () => false,
      getOwner: () => ({ getEmail: () => 'prof@school.edu' }),
      getEditors: () => [],
      getViewers: () => [],
      getLastUpdated: () => new Date(now - 20 * 86400000),
    },
  };

  const ctx = loadContext(['Utils.js', 'CollectManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => rosterSheet,
        getActiveSheet: () => rosterSheet,
      }),
      openById: () => {
        openCount++;
        return { getSheets: () => [studentSheet] };
      },
    },
    DriveApp: { getFileById: id => mockFiles[id] },
    Utilities: { formatDate: () => '12/31/2026 07:00' },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  // 1. Multi-item cell collect pulls B2 and B3 in a single workbook open
  const multiRes = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      headerRow: 1,
      studentIdCol: 'C',
      extractMode: 'cell',
      sourceSheetName: 'Check-In',
      collectItems: [
        { destCol: 'D', sourceCell: 'B2' },
        { destCol: 'E', sourceCell: 'B3' },
      ],
      currentRow: 2,
    })
  );
  assert.equal(multiRes.success, 1);
  assert.equal(openCount, 1);
  assert.equal(rosterSheet._data[1][3], 'Meeting goals');
  assert.equal(rosterSheet._data[1][4], 'Need help with recursion');

  // 2. Health Check mode: Alice is OK (Editor + Active), Bob is warned (No student access + Inactive)
  const hAlice = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      studentIdCol: 'C',
      studentEmailCol: 'B',
      destCol: 'F',
      lastModifiedCol: 'G',
      dateCol: 'H',
      extractMode: 'health_check',
      staleDays: 14,
      currentRow: 2,
    })
  );
  assert.equal(hAlice.success, 1);
  assert.equal(hAlice.warning, false);
  assert.ok(rosterSheet._data[1][5].startsWith('OK — Editor, Active'));

  const hBob = plain(
    ctx.collectFromSingleStudent({
      studentSheetName: 'Roster',
      studentIdCol: 'C',
      studentEmailCol: 'B',
      destCol: 'F',
      extractMode: 'health_check',
      staleDays: 14,
      currentRow: 3,
    })
  );
  assert.equal(hBob.success, 1);
  assert.equal(hBob.warning, true);
  assert.ok(rosterSheet._data[2][5].includes('No student access'));
  assert.ok(rosterSheet._data[2][5].includes('Inactive (20d)'));
});

test('SheetCopyManager supports Only-If filter, Selected Rows, Date Copied skip, multi-sheet push, and Move to First Tab', () => {
  const roster = createMockSheet('Roster', [
    ['Name', 'Workbook', 'Status', 'Date Copied'],
    ['Alice', '1WB_ALICE_00000000001', 'Active', ''],
    ['Bob', '1WB_BOB_0000000000002', 'Dropped', ''],
    ['Cara', '1WB_CARA_000000000003', 'Active', '12/30/2026'],
  ]);

  const movedOrder = [];
  const makeTplSheet = (id, name) => ({
    getSheetId: () => id,
    getName: () => name,
    getProtections: () => [],
    copyTo: () => {
      const copied = {
        _name: name,
        setName: n => (copied._name = n),
        getName: () => copied._name,
        getProtections: () => [],
        showSheet: () => {},
      };
      return copied;
    },
  });
  const tpl1 = makeTplSheet(101, 'Week 5');
  const tpl2 = makeTplSheet(102, 'Rubric');

  const studentSs = {
    _active: null,
    getSheets: () => [],
    setActiveSheet: s => (studentSs._active = s),
    moveActiveSheet: pos => movedOrder.push({ name: studentSs._active.getName(), pos }),
  };

  const ctx = loadContext(['Utils.js', 'SheetCopyManager.js'], {
    SpreadsheetApp: {
      ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' },
      getActiveSpreadsheet: () => ({
        getSheetByName: () => roster,
        getActiveSheet: () => roster,
      }),
      openById: id => (id === '1TPL_ID_0000000000000' ? { getSheets: () => [tpl1, tpl2] } : studentSs),
    },
    Utilities: { formatDate: () => '12/31/2026 07:30' },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  // Preview skips Bob (Dropped) and Cara (already copied)
  const prev = plain(
    ctx.previewStudentsToAffect({
      studentSheetName: 'Roster',
      studentNameCol: 'A',
      studentIdCol: 'B',
      filterCol: 'C',
      filterOp: 'is',
      filterValue: 'Active',
      dateCol: 'D',
      skipAlreadyCopied: true,
    })
  );
  assert.equal(prev.total, 1);
  assert.equal(prev.skippedFilter, 1);
  assert.equal(prev.skippedCopied, 1);
  assert.equal(prev.students[0].name, 'Alice');

  // Multi-sheet copy moves Week 5 to pos 1, Rubric to pos 2, and stamps Date Copied
  const res = plain(
    ctx.copyTemplateSheetToSingleStudent({
      templateId: '1TPL_ID_0000000000000',
      sheetIds: ['101', '102'],
      studentSheetName: 'Roster',
      studentIdCol: 'B',
      dateCol: 'D',
      allowNewSheet: true,
      tabPosition: 'first',
      currentRow: 2,
    })
  );
  assert.equal(res.success, 1);
  assert.deepEqual(movedOrder, [
    { name: 'Week 5', pos: 1 },
    { name: 'Rubric', pos: 2 },
  ]);
  assert.equal(roster._data[1][3], '12/31/2026 07:30');
});

test('GeneratorManager supports Only-If filter, Selected Rows, and Auto-Share on Generate', () => {
  const roster = createMockSheet('Roster', [
    ['Name', 'Email', 'Workbook', 'Date Shared', 'Status'],
    ['Alice', 'alice@school.edu', '', '', 'Active'],
    ['Bob', 'bob@school.edu', '', '', 'Dropped'],
  ]);

  const sharedWith = [];
  const createdFile = {
    getId: () => '1NEW_WB_ID_0000000001',
    addEditor: email => sharedWith.push({ role: 'editor', email }),
    addCommenter: email => sharedWith.push({ role: 'commenter', email }),
    addViewer: email => sharedWith.push({ role: 'viewer', email }),
  };

  const ctx = loadContext(['Utils.js', 'GeneratorManager.js'], {
    SpreadsheetApp: {
      newRichTextValue: () => {
        let text = '';
        return {
          setText: t => ((text = t), this),
          setLinkUrl: () => this,
          build: () => ({ getText: () => text }),
        };
      },
      getActiveSpreadsheet: () => ({
        getSheetByName: () => roster,
        getActiveSheet: () => roster,
      }),
    },
    DriveApp: {
      getFileById: () => ({ makeCopy: () => createdFile }),
      getFolderById: () => ({ getName: () => 'Student Workbooks' }),
    },
    Utilities: { formatDate: () => '12/31/2026 07:45' },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  // Only-If filter excludes Bob (Dropped)
  const scan = plain(
    ctx.scanGenerateTargets({
      sheetName: 'Roster',
      nameCol: 'A',
      idCol: 'C',
      filterCol: 'E',
      filterOp: 'is',
      filterValue: 'Active',
    })
  );
  assert.equal(scan.total, 1);
  assert.equal(scan.skippedFilter, 1);
  assert.equal(scan.students[0].name, 'Alice');

  // Auto-Share immediately grants editor access and stamps Date Shared
  const genRes = plain(
    ctx.generateSingleWorkbook({
      sheetName: 'Roster',
      templateId: '1TPL_ID_0000000000000',
      resolvedFolderId: '1FOLDER_ID_0000000001',
      nameCol: 'A',
      emailCol: 'B',
      idCol: 'C',
      dateCol: 'D',
      writeAsLink: false,
      autoShareOnGenerate: true,
      shareRole: 'editor',
      currentRow: 2,
    })
  );
  assert.equal(genRes.success, 1);
  assert.equal(genRes.shared, true);
  assert.deepEqual(sharedWith, [{ role: 'editor', email: 'alice@school.edu' }]);
  assert.equal(roster._data[1][2], '1NEW_WB_ID_0000000001');
  assert.equal(roster._data[1][3], '12/31/2026 07:45');
});

test('EmailManager Follow-up Reply stacks numbered compact reminders, skips reminded-today, and supports 2-condition AND filter', () => {
  const sheet = createMockSheet('Roster', [
    ['Name', 'Email', 'Date Sent', 'Need Meet', 'Booking'],
    ['Alice Chen', 'alice@school.edu', '12/20 9:00 AM\nReminder 1: 12/28 10:15 AM', 'Yes', ''],
    ['Bob Patel', 'bob@school.edu', '12/20 9:00 AM', 'Yes', ''],
    ['Cara Diaz', 'cara@school.edu', '12/20 9:00 AM\nReminder 1: 1/1 8:00 AM', 'Yes', ''],
    ['Dan Lee', 'dan@school.edu', '12/20 9:00 AM', 'Yes', 'Fri 1/3 2:00 PM'],
    ['Eva Kim', 'eva@school.edu', '12/20 9:00 AM', 'No', ''],
  ]);

  const repliesSent = [];
  const gmailApiSent = [];
  const makeThread = (id, subj, lastFrom) => {
    const lastMsg = {
      getFrom: () => lastFrom,
      getHeader: name => (name.toLowerCase() === 'message-id' ? '<orig-msg-123@mail.gmail.com>' : ''),
      reply: (body, opts) => repliesSent.push({ id, body, opts }),
      createDraftReply: () => {},
    };
    return {
      getId: () => id,
      getFirstMessageSubject: () => subj,
      getLastMessageDate: () => new Date('2026-12-20T15:00:00Z'),
      getMessages: () => [lastMsg],
      reply: () => {
        throw new Error('Should not call thread.reply() when instructor sent the last message!');
      },
      createDraftReply: () => {},
    };
  };
  // Instructor sent the last message to Alice -> must use Gmail API with threadId + In-Reply-To + To: Alice
  const aliceThread = makeThread('thr_alice_1', 'Book your EoS Check-In', 'Prof <prof@school.edu>');

  const ctx = loadContext(['Utils.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    GmailApp: {
      search: query => (query.includes('to:alice@school.edu') ? [aliceThread] : []),
      getThreadById: id => (id === 'thr_alice_1' ? aliceThread : null),
      sendEmail: () => {},
      createDraft: () => {},
    },
    Gmail: {
      Users: {
        Messages: { send: (res, userId) => gmailApiSent.push({ res, userId }) },
        Drafts: { create: () => {} },
      },
    },
    MailApp: { getRemainingDailyQuota: () => 100 },
    Utilities: {
      Charset: { UTF_8: 'UTF_8' },
      base64Encode: str => Buffer.from(String(str), 'utf8').toString('base64'),
      base64EncodeWebSafe: str =>
        Buffer.from(String(str), 'utf8').toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      formatDate: (_d, _tz, fmt) => {
        if (fmt === 'M/d') return '1/1';
        if (fmt === 'MM/dd/yyyy') return '01/01/2027';
        return '1/1 9:15 AM';
      },
    },
    Session: { getScriptTimeZone: () => 'UTC' },
  });

  const baseOpts = {
    emailMode: 'reply',
    replySubject: 'EoS Check-In',
    replyLookbackDays: '30',
    noThreadBehavior: 'skip',
    sheetName: 'Roster',
    headerRow: 1,
    nameCol: 'A',
    emailCol: 'B',
    dateCol: 'C',
    filterCol: 'D',
    filterOp: 'is',
    filterValue: 'Yes',
    filter2Col: 'E',
    filter2Op: 'is_blank',
    skipAlreadySent: true,
    introText: 'Hi <FirstName>, just a quick reminder to book your slot!',
    closingText: 'Best,',
  };

  // 1. Preview:
  //    - Dan (booked) & Eva (Need Meet = No) skipped by 2-condition AND filter (2)
  //    - Cara skipped (already reminded today: 1/1)
  //    - Bob skipped (no prior thread)
  //    - Alice eligible (prior reminder was on 12/28, NOT today!)
  const prev = plain(ctx.previewProgressEmails(baseOpts));
  assert.equal(prev.total, 1);
  assert.equal(prev.skippedFilter, 2);
  assert.equal(prev.skippedSent, 1);
  assert.equal(prev.skippedNoThread, 1);
  assert.equal(prev.missingThreads[0].name, 'Bob Patel');
  assert.equal(prev.recipients[0].name, 'Alice Chen');

  // 2. Send Reminder 2 to Alice: stacks with newline and auto-numbers as "Reminder 2: 1/1 9:15 AM"
  const sendRes = plain(
    ctx.sendSingleProgressEmail(
      Object.assign({}, baseOpts, { currentRow: 2, matchedThreadId: 'thr_alice_1' })
    )
  );
  assert.equal(sendRes.success, 1);
  assert.equal(sendRes.replied, true);
  assert.equal(repliesSent.length, 0);
  assert.equal(gmailApiSent.length, 1);
  assert.equal(gmailApiSent[0].userId, 'me');
  assert.equal(gmailApiSent[0].res.threadId, 'thr_alice_1');
  const decodedMime = Buffer.from(
    gmailApiSent[0].res.raw.replace(/-/g, '+').replace(/_/g, '/'),
    'base64'
  ).toString('utf8');
  assert.ok(decodedMime.includes('To: "Alice Chen" <alice@school.edu>'));
  assert.ok(decodedMime.includes('In-Reply-To: <orig-msg-123@mail.gmail.com>'));
  assert.ok(decodedMime.includes('References: <orig-msg-123@mail.gmail.com>'));
  assert.equal(
    sheet._data[1][2],
    '12/20 9:00 AM\nReminder 1: 12/28 10:15 AM\nReminder 2: 1/1 9:15 AM'
  );

  // 3. Re-running for Bob reports missing thread cleanly
  const bobRes = plain(ctx.sendSingleProgressEmail(Object.assign({}, baseOpts, { currentRow: 3 })));
  assert.equal(bobRes.success, 0);
  assert.ok(bobRes.errors[0].includes('No prior sent email found'));
});

test('ScheduleManager saves/triggers daily schedule, respects maxReminders & stopDate, runs dry-run, and sends Daily Summary Email', () => {
  const sheet = createMockSheet('Roster', [
    ['Name', 'Email', 'Date Sent', 'Booking'],
    ['Alice Chen', 'alice@school.edu', '12/20 9:00 AM', ''],
    ['Bob Patel', 'bob@school.edu', '12/20 9:00 AM\nReminder 1: 12/25 9:00 AM\nReminder 2: 12/28 9:00 AM', ''],
  ]);

  const store = {};
  const triggers = [];
  const summaryEmails = [];
  const studentEmails = [];

  const ctx = loadContext(['Utils.js', 'PresetManager.js', 'EmailManager.js', 'ScheduleManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperties: () => Object.assign({}, store),
        getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
        setProperty: (k, v) => (store[k] = String(v)),
        deleteProperty: k => delete store[k],
      }),
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: t => {
        const i = triggers.indexOf(t);
        if (i !== -1) triggers.splice(i, 1);
      },
      newTrigger: fn => ({
        timeBased: () => ({
          everyDays: () => ({
            atHour: hour => ({
              create: () => {
                const trig = { getHandlerFunction: () => fn, hour };
                triggers.push(trig);
                return trig;
              },
            }),
          }),
        }),
      }),
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getName: () => 'COMP 123 Spring 2027',
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
    },
    GmailApp: {
      search: () => [],
      sendEmail: (to, subject, body, opts) => {
        if (String(to).includes('prof@school.edu')) summaryEmails.push({ to, subject, body, opts });
        else studentEmails.push({ to, subject, body, opts });
      },
    },
    MailApp: { getRemainingDailyQuota: () => 100 },
    Utilities: {
      formatDate: (_d, _tz, fmt) => {
        if (fmt === 'yyyy-MM-dd') return '2027-01-01';
        if (fmt === 'u') return '5'; // Friday
        if (fmt === 'M/d') return '1/1';
        if (fmt === 'MM/dd/yyyy') return '01/01/2027';
        return '1/1 9:00 AM';
      },
    },
    Session: {
      getScriptTimeZone: () => 'UTC',
      getActiveUser: () => ({ getEmail: () => 'prof@school.edu' }),
    },
  });

  // Save an Email preset (new email mode with Booking is blank filter)
  ctx.saveToolPreset({
    tool: 'email',
    name: 'Booking Reminder',
    config: {
      emailMode: 'new',
      sheetName: 'Roster',
      headerRow: 1,
      nameCol: 'A',
      emailCol: 'B',
      dateCol: 'C',
      filterCol: 'D',
      filterOp: 'is_blank',
      subject: 'Book your Check-In',
      introText: 'Hi <FirstName>, please book your check-in!',
    },
  });

  // 1. Save & enable daily schedule with maxReminders = 2 and stopDate = 2027-01-10
  const saved = plain(
    ctx.saveScheduledRemindersConfig({
      enabled: true,
      runHour: 9,
      summaryEmail: 'prof@school.edu',
      jobs: [
        {
          id: 'job_1',
          emailPresetName: 'Booking Reminder',
          maxReminders: 2,
          stopDate: '2027-01-10',
          weekdaysOnly: true,
          autoStopWhenEmpty: true,
          active: true,
        },
        {
          id: 'job_expired',
          emailPresetName: 'Booking Reminder',
          maxReminders: 2,
          stopDate: '2026-12-31',
          active: true,
        },
      ],
    })
  );
  assert.equal(saved.triggerActive, true);
  assert.equal(triggers.length, 1);

  // 2. Dry Run sends [DRY RUN] summary email to prof, sends 0 emails to students, skips Bob (maxReminders = 2)
  //    Wait: in new-email mode Alice has Date Sent='12/20 9:00 AM' so let's clear Alice's Date Sent to test eligibility
  sheet._data[1][2] = '';
  const dry = plain(ctx.runScheduledReminders({ dryRun: true }));
  assert.equal(dry.dryRun, true);
  assert.equal(studentEmails.length, 0);
  assert.equal(summaryEmails.length, 1);
  assert.ok(summaryEmails[0].subject.startsWith('[DRY RUN] Daily Reminder Summary'));
  assert.equal(dry.results[0].wouldSendCount, 1);
  assert.deepEqual(dry.results[0].recipientNames, ['Alice Chen']);
  assert.equal(dry.results[0].skippedMaxReminders, 1); // Bob hit 2 reminders
  assert.equal(dry.results[1].status, 'stopped_date'); // job_expired past stopDate

  // 3. Live Run sends email to Alice, auto-pauses job_expired, and sends live Daily Summary Email
  const live = plain(ctx.runScheduledReminders({ dryRun: false }));
  assert.equal(studentEmails.length, 1);
  assert.equal(live.results[0].sentCount, 1);
  assert.equal(summaryEmails.length, 2);
  assert.ok(summaryEmails[1].subject.startsWith('Daily Reminder Summary'));
  const postState = plain(ctx.getScheduledRemindersState());
  assert.equal(postState.config.jobs[1].active, false); // expired job auto-paused
});

test('Central Roster Lookup resolves Email, Workbook ID/URL, and Roster placeholders across Email, Feedback, Copy, Collect, and Calendar', () => {
  const rosterInfoSheet = createMockSheet('Student Info', [
    ['Name', 'Email', 'Workbook', 'Section', 'GitHub'],
    ['Alice Chen', 'alice@school.edu', 'https://docs.google.com/spreadsheets/d/1WB_ALICE_00000000001/edit#gid=99', 'Sec 1', 'alice-gh'],
    ['Bob Patel', 'bob@school.edu', '1WB_BOB_0000000000002', 'Sec 2', 'bob-gh'],
  ]);

  // Clean activity sheet with ONLY Name + task columns (no Email or Workbook columns!)
  const activitySheet = createMockSheet('HW Progress', [
    ['Name', 'HW1', 'Feedback', 'Booking'],
    ['Alice Chen', '100%', 'Great work!', ''],
    ['Bob Patel', '80%', 'Revise Q2', ''],
    ['Unknown Student', '50%', 'Hello', ''],
  ]);

  const propsStore = {
    COURSE_DEFAULTS: JSON.stringify({
      rosterSheetName: 'Student Info',
      rosterHeaderRow: '1',
      rosterNameCol: 'A',
      rosterEmailCol: 'B',
      rosterWorkbookCol: 'C',
    }),
  };

  const sentEmails = [];
  const ctx = loadContext(
    ['Utils.js', 'EmailManager.js', 'FeedbackManager.js', 'SheetCopyManager.js', 'CollectManager.js', 'CalendarManager.js'],
    {
      PropertiesService: {
        getDocumentProperties: () => ({
          getProperty: k => (Object.prototype.hasOwnProperty.call(propsStore, k) ? propsStore[k] : null),
          setProperty: (k, v) => (propsStore[k] = String(v)),
        }),
      },
      SpreadsheetApp: {
        getActiveSpreadsheet: () => ({
          getSheetByName: name => (name === 'Student Info' ? rosterInfoSheet : activitySheet),
          getActiveSheet: () => activitySheet,
        }),
      },
      GmailApp: {
        sendEmail: (to, subject, body, opts) => sentEmails.push({ to, subject, body, opts }),
      },
      CalendarApp: {
        GuestStatus: { YES: 'YES', NO: 'NO' },
        getDefaultCalendar: () => ({
          getEvents: () => [
            {
              getTitle: () => 'EoS Check In (Alice Chen)',
              getStartTime: () => new Date('2027-01-05T15:00:00Z'),
              getGuestList: () => [{ getEmail: () => 'alice@school.edu', getGuestStatus: () => 'YES' }],
            },
          ],
        }),
      },
      MailApp: { getRemainingDailyQuota: () => 100 },
      Utilities: { formatDate: () => '1/5 3:00 PM' },
      Session: { getScriptTimeZone: () => 'UTC' },
    }
  );

  // 1. Email: resolves Email + Workbook URL (#gid=99 preserved!) + {{GitHub}} & {{Roster:Section}} from Student Info, and flags Unknown Student
  const emPrev = plain(
    ctx.previewProgressEmails({
      sheetName: 'HW Progress',
      headerRow: 1,
      nameCol: 'A',
      emailCol: '__ROSTER__',
      ctaMode: 'column',
      workbookCol: '__ROSTER__',
      introText: 'Hi <FirstName> ({{Roster:Section}}, @{{GitHub}}), HW1: {{HW1}}',
    })
  );
  assert.equal(emPrev.total, 2);
  assert.equal(emPrev.skippedMissingRoster, 1);
  assert.equal(emPrev.missingRosterNames[0].name, 'Unknown Student');
  assert.equal(emPrev.recipients[0].email, 'alice@school.edu');
  assert.equal(emPrev.recipients[0].workbookUrl, 'https://docs.google.com/spreadsheets/d/1WB_ALICE_00000000001/edit#gid=99');

  const emSend = plain(
    ctx.sendSingleProgressEmail({
      sheetName: 'HW Progress',
      headerRow: 1,
      nameCol: 'A',
      emailCol: '__ROSTER__',
      ctaMode: 'column',
      workbookCol: '__ROSTER__',
      subject: 'Update ({{Section}})',
      introText: 'Hi <FirstName> ({{Roster:Section}}, @{{GitHub}}), HW1: {{HW1}}',
      currentRow: 2,
    })
  );
  assert.equal(emSend.success, 1);
  assert.equal(sentEmails[0].to, '"Alice Chen" <alice@school.edu>');
  assert.equal(sentEmails[0].subject, 'Update (Sec 1)');
  assert.ok(sentEmails[0].body.includes('Hi Alice (Sec 1, @alice-gh), HW1: 100%'));

  // 2. Push Feedback: resolves Workbook IDs from Student Info
  const fbPrev = plain(
    ctx.previewFeedbackPush({
      studentSheetName: 'HW Progress',
      headerRow: 1,
      studentNameCol: 'A',
      studentIdCol: '__ROSTER__',
      pushItems: [{ sourceCol: 'C', dest: 'B' }],
      targetSheetName: 'Feedback',
    })
  );
  assert.equal(fbPrev.total, 2);
  assert.equal(fbPrev.students[0].name, 'Alice Chen');

  // 3. Copy Sheet: resolves Workbook IDs from Student Info
  const csPrev = plain(
    ctx.previewStudentsToAffect({
      studentSheetName: 'HW Progress',
      studentNameCol: 'A',
      studentIdCol: '__ROSTER__',
    })
  );
  assert.equal(csPrev.total, 2);
  assert.equal(csPrev.students[0].id, '1WB_ALICE_00000000001');

  // 4. Collect: resolves Workbook IDs from Student Info
  const colPrev = plain(
    ctx.previewCollectTargets({
      studentSheetName: 'HW Progress',
      studentNameCol: 'A',
      studentIdCol: '__ROSTER__',
    })
  );
  assert.equal(colPrev.total, 2);
  assert.equal(colPrev.students[1].id, '1WB_BOB_0000000000002');

  // 5. Calendar Bookings: resolves Emails from Student Info
  const calPrev = plain(
    ctx.previewCalendarBookings({
      sheetName: 'HW Progress',
      headerRow: 1,
      nameCol: 'A',
      emailCol: '__ROSTER__',
      destCol: 'D',
      titleFilter: 'EoS Check In',
      startDate: '2027-01-01',
      endDate: '2027-01-10',
    })
  );
  assert.equal(calPrev.bookedCount, 1);
  assert.equal(calPrev.unbookedCount, 1);
  assert.equal(calPrev.booked[0].name, 'Alice Chen');
  assert.equal(calPrev.unbooked[0].name, 'Bob Patel');
});

test('SheetSyncManager links/unlinks workbooks and syncs tabs in Full and Layout-Only modes', () => {
  const store = {};
  let layoutHeaderCopied = false;
  let formatPasted = false;
  let validationPasted = false;
  let deletedTemp = false;

  const makeSheet = (id, name) => ({
    _id: id,
    _name: name,
    getSheetId: () => id,
    getName: () => name,
    setName: n => (name = n),
    isSheetHidden: () => false,
    getLastRow: () => 5,
    getLastColumn: () => 3,
    getMaxRows: () => 10,
    getMaxColumns: () => 4,
    getFrozenRows: () => 1,
    getFrozenColumns: () => 0,
    setFrozenRows: () => {},
    setFrozenColumns: () => {},
    hasHiddenGridlines: () => false,
    setHiddenGridlines: () => {},
    getTabColor: () => '#1a73e8',
    getTabColorObject: () => null,
    setTabColor: () => {},
    getRowHeight: () => 21,
    setRowHeight: () => {},
    getColumnWidth: () => 100,
    setColumnWidth: () => {},
    clearConditionalFormatRules: () => {},
    getConditionalFormatRules: () => [],
    setConditionalFormatRules: () => {},
    getProtections: () => [],
    getRange: (r, _c, nr) => ({
      copyTo: (_dest, pasteType) => {
        if (r === 1 && nr === 1) layoutHeaderCopied = true;
        if (pasteType === 'PASTE_FORMAT') formatPasted = true;
        if (pasteType === 'PASTE_DATA_VALIDATION') validationPasted = true;
      },
    }),
    copyTo: () => makeSheet(999, 'Temp Copy'),
  });

  const localSheetA = makeSheet(10, 'HW Progress');
  const localSheetNew = makeSheet(20, 'New Rubric');
  const targetSheetA = makeSheet(30, 'HW Progress');

  const localSs = {
    getId: () => '1LOCAL_WB_ID_000000001',
    getName: () => 'COMP 123 Sec 1',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/1LOCAL_WB_ID_000000001/edit',
    getSheets: () => [localSheetA, localSheetNew],
  };

  const targetSheets = [targetSheetA];
  const targetSs = {
    getId: () => '1TARGET_WB_ID_00000002',
    getName: () => 'COMP 123 Sec 2',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/1TARGET_WB_ID_00000002/edit',
    getSheets: () => targetSheets,
    deleteSheet: () => {
      deletedTemp = true;
    },
  };

  const ctx = loadContext(['Utils.js', 'SheetCopyManager.js', 'SheetSyncManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
        setProperty: (k, v) => (store[k] = String(v)),
      }),
    },
    SpreadsheetApp: {
      ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' },
      CopyPasteType: { PASTE_FORMAT: 'PASTE_FORMAT', PASTE_DATA_VALIDATION: 'PASTE_DATA_VALIDATION' },
      getActiveSpreadsheet: () => localSs,
      openById: id => {
        if (id === '1TARGET_WB_ID_00000002') return targetSs;
        throw new Error('Not found');
      },
    },
  });

  // 1. Link target workbook by URL
  const linked = plain(
    ctx.linkSyncWorkbook({ urlOrId: 'https://docs.google.com/spreadsheets/d/1TARGET_WB_ID_00000002/edit' })
  );
  assert.equal(linked.linkedWorkbooks.length, 1);
  assert.equal(linked.targetWorkbook.name, 'COMP 123 Sec 2');

  // 2. Push HW Progress in layout_only mode (preserves target student rows while syncing header + formats + validations)
  const layoutRes = plain(
    ctx.syncSheetsBetweenWorkbooks({
      direction: 'push',
      targetWorkbookId: '1TARGET_WB_ID_00000002',
      sheetIds: [10],
      mode: 'layout_only',
      headerRows: 1,
    })
  );
  assert.equal(layoutRes.updatedCount, 1);
  assert.equal(layoutRes.createdCount, 0);
  assert.equal(layoutHeaderCopied, true);
  assert.equal(formatPasted, true);
  assert.equal(validationPasted, true);
  assert.equal(deletedTemp, true);

  // 3. Push brand-new tab ("New Rubric") creates it cleanly
  const newRes = plain(
    ctx.syncSheetsBetweenWorkbooks({
      direction: 'push',
      targetWorkbookId: '1TARGET_WB_ID_00000002',
      sheetIds: [20],
      mode: 'full',
    })
  );
  assert.equal(newRes.createdCount, 1);

  // 4. Ignore / un-ignore a sheet persists cleanly
  const afterIgn = plain(ctx.toggleIgnoreSyncSheet({ sheetName: 'HW Progress', targetWorkbookId: '1TARGET_WB_ID_00000002' }));
  assert.deepEqual(afterIgn.ignoredSheets, ['HW Progress']);
  const afterRestore = plain(ctx.toggleIgnoreSyncSheet({ sheetName: 'HW Progress', targetWorkbookId: '1TARGET_WB_ID_00000002' }));
  assert.deepEqual(afterRestore.ignoredSheets, []);

  // 5. Unlink removes it cleanly from saved list
  const unlinked = plain(ctx.unlinkSyncWorkbook({ workbookId: '1TARGET_WB_ID_00000002' }));
  assert.equal(unlinked.linkedWorkbooks.length, 0);
  assert.equal(unlinked.targetWorkbook, null);
});

test('SheetSyncManager supports Header Diff, Formula-Columns Sync, Tab Order Sync, and Multi-Workbook Push', () => {
  const store = {};
  const localSheet = createMockSheet(
    'Progress',
    [
      ['Name', 'HW1', 'Total', 'Notes'],
      ['Alice', '100', '=B2/100', 'Local note'],
      ['Bob', '80', '=B3/100', 'Local note 2'],
    ],
    { formulaCols: { '2,3': '=B2/100', '3,3': '=B3/100' }, sheetId: 101 }
  );
  localSheet.getSheetId = () => 101;
  localSheet.getTabColor = () => '#1a73e8';
  localSheet.getTabColorObject = () => null;
  localSheet.getFrozenRows = () => 1;
  localSheet.getFrozenColumns = () => 0;
  localSheet.hasHiddenGridlines = () => false;
  localSheet.getColumnWidth = () => 100;
  localSheet.getRowHeight = () => 21;
  localSheet.getConditionalFormatRules = () => [];
  localSheet.getProtections = () => [];
  localSheet.copyTo = () => {
    throw new Error('force api fallback');
  };

  const targetSheet = createMockSheet('Progress', [
    ['Name', 'HW1', 'Total', 'OldCol'],
    ['Cara', '90', '', 'Keep Cara manual note'],
    ['Dan', '70', '', 'Keep Dan manual note'],
  ]);
  targetSheet.getSheetId = () => 201;
  targetSheet.setTabColor = () => {};
  targetSheet.setFrozenRows = () => {};
  targetSheet.setFrozenColumns = () => {};
  targetSheet.setColumnWidth = () => {};
  targetSheet.getConditionalFormatRules = () => [];
  targetSheet.setConditionalFormatRules = () => {};
  targetSheet.clearConditionalFormatRules = () => {};

  const movedTabs = [];
  const targetSs = {
    getId: () => '1TARGET_WB_ID_00000002',
    getName: () => 'Class B',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/1TARGET_WB_ID_00000002/edit',
    getSheets: () => [targetSheet],
    getSheetByName: name => (name === 'Progress' ? targetSheet : null),
    setActiveSheet: s => (targetSs._active = s),
    moveActiveSheet: pos => movedTabs.push({ name: targetSs._active.getName(), pos }),
  };

  const localSs = {
    getId: () => '1LOCAL_WB_ID_000000001',
    getName: () => 'Class A',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/1LOCAL_WB_ID_000000001/edit',
    getSheets: () => [localSheet],
    getSheetByName: name => (name === 'Progress' ? localSheet : null),
  };

  const ctx = loadContext(['Utils.js', 'SheetCopyManager.js', 'SheetSyncManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
        setProperty: (k, v) => (store[k] = String(v)),
      }),
    },
    SpreadsheetApp: {
      ProtectionType: { RANGE: 'RANGE', SHEET: 'SHEET' },
      getActiveSpreadsheet: () => localSs,
      openById: id => (id === '1TARGET_WB_ID_00000002' ? targetSs : null),
    },
  });

  // 1. Header Diff detects Notes vs OldCol in column D
  const diff = plain(
    ctx.getSheetHeaderDiff({ targetWorkbookId: '1TARGET_WB_ID_00000002', sheetName: 'Progress', headerRow: 1 })
  );
  assert.equal(diff.sameCount, 3);
  assert.equal(diff.onlyInLocal[0].header, 'Notes');
  assert.equal(diff.onlyInTarget[0].header, 'OldCol');
  assert.equal(diff.positionDiffs[0].col, 'D');

  // 2. layout_and_formulas copies header + formula column (C: =B2/100, =B3/100) while preserving Cara/Dan manual data!
  const syncRes = plain(
    ctx.syncSheetsBetweenWorkbooks({
      direction: 'push',
      targetWorkbookIds: ['1TARGET_WB_ID_00000002'],
      sheetIds: [101],
      mode: 'layout_and_formulas',
      headerRows: 1,
    })
  );
  assert.equal(syncRes.updatedCount, 1);
  assert.equal(syncRes.workbooksUpdated, 1);
  assert.equal(targetSheet._data[0][3], 'Notes'); // header updated
  assert.equal(targetSheet._data[1][0], 'Cara'); // manual name preserved
  assert.equal(targetSheet._data[1][3], 'Keep Cara manual note'); // manual notes preserved
  assert.equal(targetSheet._data[1][2], '=B2/100'); // formula column synced!
  assert.equal(targetSheet._data[2][2], '=B3/100');

  // 3. Match Tab Order reorders shared tabs
  const orderRes = plain(
    ctx.syncTabOrderBetweenWorkbooks({ direction: 'push', targetWorkbookId: '1TARGET_WB_ID_00000002' })
  );
  assert.equal(orderRes.reorderedCount, 1);
  assert.deepEqual(movedTabs, [{ name: 'Progress', pos: 1 }]);

  // 4. restoreCorruptedFormulas_ repairs #REF! formulas back to exact source formula strings
  const brokenDest = createMockSheet(
    'EoS',
    [
      ['Name', 'Lookup'],
      ['Alice', '#REF!'],
    ],
    { formulaCols: { '2,2': '=XLOOKUP(A2, #REF!, #REF!)' } }
  );
  const cleanSrc = createMockSheet(
    'EoS',
    [
      ['Name', 'Lookup'],
      ['Alice', 'alice@school.edu'],
    ],
    { formulaCols: { '2,2': "=XLOOKUP(A2, 'Student Info'!A:A, 'Student Info'!B:B)" } }
  );
  const fixedCount = ctx.restoreCorruptedFormulas_(cleanSrc, brokenDest);
  assert.equal(fixedCount, 1);
  assert.equal(brokenDest._data[1][1], "=XLOOKUP(A2, 'Student Info'!A:A, 'Student Info'!B:B)");
  assert.equal(brokenDest._data[1][0], 'Alice'); // non-formula cell preserved
});

test('ReviewManager resolves/creates weekly columns, pulls multi-cell answers, saves via Review Deck, and pushes feedback back', () => {
  const masterSheet = createMockSheet('Weekly Reflections', [
    ['Name', 'Workbook'],
    ['Alice Chen', '1ALICE_WB_ID_000000001'],
    ['Bob Patel', '1BOB_WB_ID_00000000002'],
    ['Cara Diaz', '1CARA_WB_ID_000000003'],
  ]);

  const aliceTab = createMockSheet('Reflections', [
    ['Week', 'Plan', 'Reflection', 'Feedback', 'Date'],
    ['Week 6', 'Old plan', 'Old ref', 'Old fb', ''],
    ['Week 7', 'Finish lab 3 early', 'Loops clicked this week!', '', ''],
  ]);
  const bobTab = createMockSheet('Reflections', [
    ['Week', 'Plan', 'Reflection', 'Feedback', 'Date'],
    ['Week 7', '', '', '', ''],
  ]);

  const docProps = {};
  const userProps = {};
  let openedDialogTitle = '';

  const ctx = loadContext(['Utils.js', 'ReviewManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: name => (name === 'Weekly Reflections' ? masterSheet : null),
        getActiveSheet: () => masterSheet,
      }),
      openById: id => ({
        getSheetByName: name => {
          if (name !== 'Reflections') return null;
          return id === '1ALICE_WB_ID_000000001' ? aliceTab : bobTab;
        },
        getSheets: () => [id === '1ALICE_WB_ID_000000001' ? aliceTab : bobTab],
      }),
      getUi: () => ({
        showModalDialog: (_html, title) => {
          openedDialogTitle = title;
        },
      }),
    },
    HtmlService: {
      createHtmlOutputFromFile: () => ({
        setWidth() { return this; },
        setHeight() { return this; },
      }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => docProps[k] || null,
        setProperty: (k, v) => { docProps[k] = v; },
      }),
      getUserProperties: () => ({
        getProperty: k => userProps[k] || null,
        setProperty: (k, v) => { userProps[k] = v; },
      }),
    },
    Session: { getScriptTimeZone: () => 'America/Chicago' },
    Utilities: {
      formatDate: (_d, _tz, fmt) => (fmt === 'MM/dd' ? '01/01' : '1/1 4:55 PM'),
    },
  });

  const cfg = {
    masterSheetName: 'Weekly Reflections',
    headerRow: 1,
    startRow: 2,
    nameCol: 'A',
    workbookCol: 'B',
    weekLabel: 'Week 7',
    studentSheetName: 'Reflections',
    matchCol: 'A',
    pullItems: [
      { studentCol: 'B', label: 'Plan', masterHeaderPattern: '{{Week}} Plan' },
      { studentCol: 'C', label: 'Reflection', masterHeaderPattern: '{{Week}} Reflection' },
    ],
    feedbackHeaderPattern: '{{Week}} Feedback',
    studentFeedbackCol: 'D',
    studentDateCol: 'E',
    datePushedHeaderPattern: '{{Week}} Pushed',
    writeMode: 'overwrite',
  };

  // 1. Preview & auto-create weekly columns (3 students != col 2 verifies readColumnIds_ arg order)
  const preview = plain(ctx.previewReviewTargets({ ...cfg, createMissing: true }));
  assert.equal(preview.totalStudents, 3);
  assert.equal(preview.columns.createdCount, 4);
  assert.equal(masterSheet._data[0][2], 'Week 7 Plan');
  assert.equal(masterSheet._data[0][3], 'Week 7 Reflection');
  assert.equal(masterSheet._data[0][4], 'Week 7 Feedback');
  assert.equal(masterSheet._data[0][5], 'Week 7 Pushed');

  // 2. Pull multi-cell answers for Alice (has answers) and Bob (blank)
  const pullAlice = plain(
    ctx.pullReviewSingleStudent({
      row: 2,
      name: 'Alice Chen',
      workbookId: '1ALICE_WB_ID_000000001',
      masterSheetName: 'Weekly Reflections',
      studentSheetName: 'Reflections',
      matchCol: 'A',
      weekLabel: 'Week 7',
      pullCols: preview.columns.pullCols,
    })
  );
  assert.equal(pullAlice.status, 'pulled');
  assert.equal(masterSheet._data[1][2], 'Finish lab 3 early');
  assert.equal(masterSheet._data[1][3], 'Loops clicked this week!');

  const pullBob = plain(
    ctx.pullReviewSingleStudent({
      row: 3,
      name: 'Bob Patel',
      workbookId: '1BOB_WB_ID_00000000002',
      masterSheetName: 'Weekly Reflections',
      studentSheetName: 'Reflections',
      matchCol: 'A',
      weekLabel: 'Week 7',
      pullCols: preview.columns.pullCols,
    })
  );
  assert.equal(pullBob.status, 'blank');

  // 3. Open Review Deck & load data
  ctx.openReviewDeckDialog(cfg);
  assert.equal(openedDialogTitle, 'Review Deck — Week 7');
  const deckData = plain(ctx.getReviewDeckData());
  assert.equal(deckData.students.length, 3);
  assert.equal(deckData.students[0].hasAnswer, true);
  assert.equal(deckData.students[1].hasAnswer, false);

  // 4. Save feedback from Review Deck with immediate push to student workbook
  const saveRes = plain(
    ctx.saveReviewDeckFeedback({
      row: 2,
      name: 'Alice Chen',
      workbookId: '1ALICE_WB_ID_000000001',
      feedbackText: 'Awesome progress on loops!',
      pushNow: true,
    })
  );
  assert.equal(saveRes.saved, true);
  assert.equal(saveRes.pushed, true);
  assert.equal(masterSheet._data[1][4], 'Awesome progress on loops!');
  assert.equal(masterSheet._data[1][5], '1/1 4:55 PM');
  assert.equal(aliceTab._data[2][3], 'Awesome progress on loops!');
  assert.equal(aliceTab._data[2][4], '1/1 4:55 PM');

  // 5. Quick comments persist per activity (Reflections vs Lab Reports stay independent!)
  const qcRef = plain(ctx.saveQuickComments({ activityKey: 'Reflections', comments: ['Great reflection!', 'Add timeline'] }));
  assert.deepEqual(qcRef.comments, ['Great reflection!', 'Add timeline']);
  ctx.saveQuickComments({ activityKey: 'Lab Reports', comments: ['Include error bars'] });
  assert.deepEqual(plain(ctx.getQuickComments_('Reflections')), ['Great reflection!', 'Add timeline']);
  assert.deepEqual(plain(ctx.getQuickComments_('Lab Reports')), ['Include error bars']);

  // 5b. Bulk fill feedback for students with no answers skips Alice (already reviewed) and fills Bob & Cara
  const bulkRes = plain(
    ctx.bulkSaveReviewDeckFeedback({
      rows: [2, 3, 4],
      feedbackText: 'Please submit your Week 7 reflection when you can.',
      overwriteExisting: false,
    })
  );
  assert.deepEqual(bulkRes.updatedRows, [3, 4]);
  assert.equal(masterSheet._data[1][4], 'Awesome progress on loops!'); // Alice untouched
  assert.equal(masterSheet._data[2][4], 'Please submit your Week 7 reflection when you can.');
  assert.equal(masterSheet._data[3][4], 'Please submit your Week 7 reflection when you can.');

  // 6. Template metadata loader + safe prefix matching ("Week 1" must NOT match "Week 10: ...")
  const tplTab = createMockSheet('Reflections', [
    ['Week', 'Look Back: Reflection', 'Look Forward: Plan', 'Note (for Instructor Use)'],
    ['[Example]', 'ex1', 'ex2', ''],
    ['Week 10: 11/9-11/15', 'w10 ref', 'w10 plan', ''],
    ['Week 1: 9/7-9/13', 'w1 ref', 'w1 plan', ''],
  ]);
  const tplCtx = loadContext(['Utils.js', 'ReviewManager.js'], {
    SpreadsheetApp: {
      openById: () => ({
        getName: () => 'Student Template',
        getSheets: () => [tplTab],
        getSheetByName: () => tplTab,
      }),
    },
  });
  const meta = plain(tplCtx.getReviewTemplateTabMetadata({ templateId: '1TPL_WB_ID_0000000001' }));
  assert.equal(meta.hasTemplate, true);
  assert.equal(meta.columns.length, 4);
  assert.equal(meta.columns[1].header, 'Look Back: Reflection');
  assert.deepEqual(meta.rowLabels, ['[Example]', 'Week 10: 11/9-11/15', 'Week 1: 9/7-9/13']);

  const matchedW1 = tplCtx.findStudentMatchedRow_(
    { getSheetByName: () => tplTab, getSheets: () => [tplTab] },
    'Reflections',
    'A',
    'Week 1'
  );
  assert.equal(matchedW1.matchedRow, 4); // Matched Week 1: 9/7-9/13, NOT Week 10!

  // 7. Review & Push mode (no pull) extracts clickable link URLs from Reference Columns
  const videoSheet = createMockSheet('Video Reviews', [
    ['Name', 'Video Link', 'Feedback'],
    ['Alice Chen', 'https://youtu.be/demo123', ''],
    ['Bob Patel', 'https://drive.google.com/file/d/abc/view', ''],
  ]);
  const vUserProps = {};
  const vDocProps = {};
  const vCtx = loadContext(['Utils.js', 'ReviewManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => videoSheet,
        getActiveSheet: () => videoSheet,
      }),
      getUi: () => ({ showModalDialog: () => {} }),
    },
    HtmlService: {
      createHtmlOutputFromFile: () => ({ setWidth() { return this; }, setHeight() { return this; } }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({ getProperty: k => vDocProps[k] || null, setProperty: (k, v) => { vDocProps[k] = v; } }),
      getUserProperties: () => ({ getProperty: k => vUserProps[k] || null, setProperty: (k, v) => { vUserProps[k] = v; } }),
    },
  });
  vCtx.openReviewDeckDialog({
    reviewMode: 'review_push',
    masterSheetName: 'Video Reviews',
    headerRow: 1,
    startRow: 2,
    nameCol: 'A',
    refCols: ['B'],
    feedbackMasterCol: 'C',
  });
  const vDeck = plain(vCtx.getReviewDeckData());
  assert.equal(vDeck.students.length, 2);
  assert.equal(vDeck.students[0].answers[0].linkUrl, 'https://youtu.be/demo123');
  assert.equal(vDeck.activityName, 'Video Reviews');

  // 8. Fixed-cell push (e.g. A2) writes directly to StudentTab!A2 without needing a weekLabel
  const fixedStudentTab = createMockSheet('Presentation', [
    ['Instructor Feedback'],
    [''],
  ]);
  masterSheet._data[1][4] = 'Clear delivery and strong visuals!';
  const fixedCtx = loadContext(['Utils.js', 'ReviewManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => masterSheet,
        getActiveSheet: () => masterSheet,
      }),
      openById: () => ({
        getSheetByName: name => (name === 'Presentation' ? fixedStudentTab : null),
        getSheets: () => [fixedStudentTab],
      }),
    },
    Session: { getScriptTimeZone: () => 'America/Chicago' },
    Utilities: { formatDate: () => '1/1 6:35 PM' },
  });
  const fixedRes = plain(
    fixedCtx.pushReviewSingleStudent({
      row: 2,
      name: 'Alice Chen',
      workbookId: '1ALICE_WB_ID_000000001',
      masterSheetName: 'Weekly Reflections',
      feedbackColIndex: 5,
      studentSheetName: 'Presentation',
      studentFeedbackCell: 'A2',
      writeMode: 'overwrite',
    })
  );
  assert.equal(fixedRes.status, 'pushed');
  assert.equal(fixedStudentTab._data[1][0], 'Clear delivery and strong visuals!');

  // 9. getSidebarBootstrapData returns sheetInfo, activeSheetHeaders, courseDefaults, presets, and saved settings in 1 call
  const bootCtx = loadContext(['Utils.js', 'PresetManager.js', 'CourseConfigManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheets: () => [masterSheet],
        getActiveSheet: () => masterSheet,
        getSheetByName: () => masterSheet,
      }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperties: () => ({
          COURSE_DEFAULTS: JSON.stringify({ templateId: '1TPL_0000000000001' }),
          GENERATOR_SETTINGS: JSON.stringify({ folderName: 'CS101 Workbooks', namingPattern: '<A> Workbook' }),
          REVIEW_SETTINGS: JSON.stringify({ weekLabel: 'Week 7' }),
        }),
        getProperty: () => null,
      }),
      getUserProperties: () => ({
        getProperty: () => null,
      }),
    },
  });
  const boot = plain(bootCtx.getSidebarBootstrapData());
  assert.equal(boot.sheetInfo.activeSheet, 'Weekly Reflections');
  assert.equal(boot.courseDefaults.templateId, '1TPL_0000000000001');
  assert.equal(boot.saved.generator.folderName, 'CS101 Workbooks');
  assert.equal(boot.saved.review.weekLabel, 'Week 7');
  assert.ok(boot.activeSheetHeaders.columns.length >= 2);
});

test('Phase 1 regressions: Review selectedOnly + DocumentProperties isolation, Drive Quick Comments preservation, MIME safety, and fallback unfreeze', () => {
  // 1. ReviewManager selectedOnly filters strictly to highlighted rows and stores Deck context in DocumentProperties
  const sheet = createMockSheet('Reflections', [
    ['Name', 'Workbook', 'Week 7 Feedback'],
    ['Alice', '1ALICE_ID_0000000001', ''],
    ['Bob', '1BOB_ID_000000000002', ''],
    ['Cara', '1CARA_ID_00000000003', ''],
  ]);
  sheet.getActiveRangeList = () => ({
    getRanges: () => [{ getRow: () => 3, getNumRows: () => 1 }],
  });
  const docPropsA = {};
  const sharedUserProps = {};
  const rvCtx = loadContext(['Utils.js', 'ReviewManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: () => sheet,
        getActiveSheet: () => sheet,
      }),
      getUi: () => ({ showModalDialog: () => {} }),
    },
    HtmlService: {
      createHtmlOutputFromFile: () => ({ setWidth() { return this; }, setHeight() { return this; } }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => docPropsA[k] || null,
        setProperty: (k, v) => { docPropsA[k] = v; },
      }),
      getUserProperties: () => ({
        getProperty: k => sharedUserProps[k] || null,
        setProperty: (k, v) => { sharedUserProps[k] = v; },
      }),
    },
  });

  const selPreview = plain(
    rvCtx.previewReviewTargets({
      masterSheetName: 'Reflections',
      headerRow: 1,
      startRow: 2,
      nameCol: 'A',
      workbookCol: 'B',
      feedbackMasterCol: 'C',
      selectedOnly: true,
    })
  );
  assert.equal(selPreview.totalStudents, 1);
  assert.equal(selPreview.targets[0].name, 'Bob');

  rvCtx.openReviewDeckDialog({
    reviewMode: 'review_push',
    masterSheetName: 'Reflections',
    headerRow: 1,
    startRow: 2,
    nameCol: 'A',
    workbookCol: 'B',
    feedbackMasterCol: 'C',
    selectedOnly: true,
  });
  assert.ok(docPropsA.ACTIVE_REVIEW_DECK_CTX, 'Deck context should live in DocumentProperties');
  assert.equal(sharedUserProps.ACTIVE_REVIEW_DECK_CTX, undefined, 'Deck context must not leak into UserProperties');

  // 2. PresetManager savePresetsToDrive preserves quickComments & presetMeta
  const driveDocProps = {
    'PRESET::review::Weekly Plan': JSON.stringify({
      name: 'Weekly Plan',
      updatedAt: '2026-12-30T10:00:00.000Z',
      config: { reviewMode: 'pull_review', studentSheetName: 'Reflections' },
    }),
    REVIEW_QUICK_COMMENTS_BY_ACTIVITY: JSON.stringify({ reflections: ['Great start! '] }),
  };
  let driveContent = JSON.stringify({
    format: 'workbook-tools-presets',
    version: 1,
    presets: { email: { Existing: { emailMode: 'new' } } },
    presetMeta: { email: { Existing: { updatedAt: '2026-12-01T00:00:00.000Z', sourceWorkbook: 'Course A' } } },
    quickComments: { 'lab reports': ['Check units'] },
  });
  const fakeDriveFile = {
    getId: () => '1DRIVE_FILE_00000001',
    getName: () => 'Workbook Tools Presets.json',
    getUrl: () => 'https://drive.google.com/file/d/1DRIVE_FILE_00000001/view',
    isTrashed: () => false,
    getLastUpdated: () => new Date('2026-12-30T12:00:00Z'),
    getBlob: () => ({ getDataAsString: () => driveContent }),
    setContent: str => { driveContent = str; },
  };
  const pmCtx = loadContext(['Utils.js', 'PresetManager.js'], {
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getName: () => 'Course B' }) },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperties: () => Object.assign({}, driveDocProps),
        getProperty: k => driveDocProps[k] || null,
        setProperty: (k, v) => { driveDocProps[k] = String(v); },
        deleteProperty: k => { delete driveDocProps[k]; },
      }),
    },
    DriveApp: {
      getFileById: () => fakeDriveFile,
      getFilesByName: () => {
        let done = false;
        return { hasNext: () => !done, next: () => ((done = true), fakeDriveFile) };
      },
      getRootFolder: () => ({ getFoldersByName: () => ({ hasNext: () => false }) }),
    },
  });
  pmCtx.savePresetsToDrive({ replaceExisting: false });
  const parsedDrive = JSON.parse(driveContent);
  assert.deepEqual(parsedDrive.quickComments['lab reports'], ['Check units']);
  assert.deepEqual(parsedDrive.quickComments.reflections, ['Great start! ']);
  assert.equal(parsedDrive.presetMeta.review['Weekly Plan'].sourceWorkbook, 'Course B');
  assert.equal(parsedDrive.presetMeta.email.Existing.sourceWorkbook, 'Course A');

  // 3. EmailManager MIME encoding for non-ASCII names, CRLF sanitization, and Draft Reminder maxReminders exclusion
  const emCtx = loadContext(['Utils.js', 'EmailManager.js'], {
    Session: { getActiveUser: () => ({ getEmail: () => 'prof@school.edu' }), getScriptTimeZone: () => 'UTC' },
    Utilities: {
      Charset: { UTF_8: 'UTF_8' },
      base64Encode: str => Buffer.from(String(str), 'utf8').toString('base64'),
    },
  });
  const mime = emCtx.buildThreadedReplyMime_({
    recipientTo: '"José García" <jose@school.edu>',
    subject: 'Follow-up: Café',
    textBody: 'Hello',
    htmlBody: '<p>Hello</p>',
    mailOptions: { name: 'Prof. Renée', cc: 'ta@school.edu\r\nBcc: evil@attacker.test', replyTo: 'reply@school.edu\nX-Injected: 1' },
    inReplyTo: '<msg1@example.com>',
    references: '<msg1@example.com>',
  });
  assert.ok(/To: =\?UTF-8\?B\?[A-Za-z0-9+/=]+\?= <jose@school\.edu>/.test(mime));
  assert.ok(/From: =\?UTF-8\?B\?[A-Za-z0-9+/=]+\?= <prof@school\.edu>/.test(mime));
  assert.ok(!mime.includes('\r\nBcc:'), 'CRLF injection in Cc must be stripped');
  assert.ok(!mime.includes('\nX-Injected:'), 'Newline injection in Reply-To must be stripped');

  assert.equal(emCtx.countRemindersSent_('12/20 9:00 AM\nDraft Reminder 1: 12/28 10:00 AM'), 0);
  assert.equal(emCtx.countRemindersSent_('12/20 9:00 AM\nDraft Reminder 1: 12/28 10:00 AM', { includeDrafts: true }), 1);
  assert.equal(emCtx.countRemindersSent_('12/20 9:00 AM\nReminder 1: 12/28 10:00 AM'), 1);

  // 4. SheetCopyManager copySheetViaApiFallback_ unfreezes before deleting rows/columns
  const opLog = [];
  const srcTab = createMockSheet('Small', [['A', 'B']]);
  srcTab.getMaxRows = () => 5;
  srcTab.getMaxColumns = () => 2;
  srcTab.getFrozenRows = () => 1;
  srcTab.getFrozenColumns = () => 0;
  srcTab.hasHiddenGridlines = () => false;
  srcTab.getColumnWidth = () => 100;
  srcTab.getRowHeight = () => 21;
  srcTab.getConditionalFormatRules = () => [];
  srcTab.getProtections = () => [];

  const dstTab = createMockSheet('Small', [['A', 'B', 'C', 'D']]);
  dstTab.getMaxRows = () => 10;
  dstTab.getMaxColumns = () => 4;
  dstTab.setName = () => {};
  dstTab.getFilter = () => null;
  dstTab.clearConditionalFormatRules = () => {};
  dstTab.getBandings = () => [];
  dstTab.clear = () => {};
  dstTab.setFrozenRows = n => opLog.push(`freezeRows:${n}`);
  dstTab.setFrozenColumns = n => opLog.push(`freezeCols:${n}`);
  dstTab.deleteColumns = () => opLog.push('deleteCols');
  dstTab.deleteRows = () => opLog.push('deleteRows');
  dstTab.setHiddenGridlines = () => {};
  dstTab.setColumnWidth = () => {};
  dstTab.setRowHeight = () => {};
  dstTab.getProtections = () => [];

  const scCtx = loadContext(['Utils.js', 'SheetCopyManager.js'], {
    SpreadsheetApp: { ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' } },
  });
  scCtx.copySheetViaApiFallback_(srcTab, {}, 'Small', dstTab, {}, 0);
  assert.ok(opLog.indexOf('freezeRows:0') !== -1 && opLog.indexOf('freezeRows:0') < opLog.indexOf('deleteRows'));
  assert.ok(opLog.indexOf('freezeCols:0') !== -1 && opLog.indexOf('freezeCols:0') < opLog.indexOf('deleteCols'));
});

test('Phase 2 performance & scale: chunked Email/Feedback/Generator/Collect hoist Central Roster, Calendar batches writes, Schedule locks & caps runtime', () => {
  // 1. sendProgressEmailChunk loads Central Roster ONCE across 3 students (not 3 times!)
  let rosterReads = 0;
  const rosterSheet = createMockSheet('Student Info', [
    ['Name', 'Email', 'Workbook'],
    ['Alice', 'alice@school.edu', '1ALICE_WB_000000001'],
    ['Bob', 'bob@school.edu', '1BOB_WB_00000000002'],
    ['Cara', 'cara@school.edu', '1CARA_WB_0000000003'],
  ]);
  const origGetRange = rosterSheet.getRange.bind(rosterSheet);
  rosterSheet.getRange = (...args) => {
    if (args[0] === 2 && args[1] === 1 && args[2] === 3) rosterReads++;
    return origGetRange(...args);
  };
  const activitySheet = createMockSheet('CheckIn', [
    ['Name', 'Date Sent', 'Note'],
    ['Alice', '', 'Hi Alice'],
    ['Bob', '', 'Hi Bob'],
    ['Cara', '', 'Hi Cara'],
  ]);
  const sentEmails = [];
  const emCtx = loadContext(['Utils.js', 'EmailManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: n => (n === 'Student Info' ? rosterSheet : activitySheet),
        getActiveSheet: () => activitySheet,
      }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k =>
          k === 'COURSE_DEFAULTS'
            ? JSON.stringify({ rosterSheetName: 'Student Info', rosterHeaderRow: 1, rosterNameCol: 'A', rosterEmailCol: 'B', rosterWorkbookCol: 'C' })
            : null,
      }),
    },
    GmailApp: {
      sendEmail: (to, subj) => sentEmails.push({ to, subj }),
      createDraft: () => {},
    },
    MailApp: { getRemainingDailyQuota: () => 97 },
    Session: { getScriptTimeZone: () => 'UTC', getActiveUser: () => ({ getEmail: () => 'prof@school.edu' }) },
    Utilities: { formatDate: () => '1/2 9:00 AM' },
  });

  const chunkRes = plain(
    emCtx.sendProgressEmailChunk({
      sheetName: 'CheckIn',
      headerRow: 1,
      nameCol: 'A',
      emailCol: '__ROSTER__',
      dateCol: 'B',
      subject: 'Hello <FirstName>',
      introText: 'Note: {{Note}}',
      students: [
        { row: 2, name: 'Alice' },
        { row: 3, name: 'Bob' },
        { row: 4, name: 'Cara' },
      ],
    })
  );
  assert.equal(chunkRes.results.length, 3);
  assert.equal(chunkRes.results.filter(r => r.success === 1).length, 3);
  assert.equal(sentEmails.length, 3);
  assert.equal(rosterReads, 1, 'Central Roster should be read ONCE per email chunk, not once per student');
  assert.equal(chunkRes.remainingQuota, 97);

  // 2. runFeedbackPushChunk & generateWorkbookChunk / shareWorkbookChunk process multi-student chunks cleanly
  const stuWbs = {
    '1ALICE_WB_000000001': createMockSheet('Feedback', [['Item', 'Note'], ['Lab 1', '']]),
    '1BOB_WB_00000000002': createMockSheet('Feedback', [['Item', 'Note'], ['Lab 1', '']]),
  };
  const fbMaster = createMockSheet('Master', [
    ['Name', 'Lab 1', 'Date Pushed'],
    ['Alice', 'Great lab!', ''],
    ['Bob', 'Revise Q2', ''],
  ]);
  const fbCtx = loadContext(['Utils.js', 'FeedbackManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: n => (n === 'Student Info' ? rosterSheet : fbMaster),
        getActiveSheet: () => fbMaster,
      }),
      openById: id => ({ getSheets: () => [stuWbs[id]] }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k =>
          k === 'COURSE_DEFAULTS'
            ? JSON.stringify({ rosterSheetName: 'Student Info', rosterHeaderRow: 1, rosterNameCol: 'A', rosterWorkbookCol: 'C' })
            : null,
      }),
    },
    Session: { getScriptTimeZone: () => 'UTC' },
    Utilities: { formatDate: () => '01/02/2027 09:00' },
  });
  const fbChunkRes = plain(
    fbCtx.runFeedbackPushChunk({
      studentSheetName: 'Master',
      studentNameCol: 'A',
      studentIdCol: '__ROSTER__',
      dateCol: 'C',
      targetSheetName: 'Feedback',
      matchCol: 'A',
      pushItems: [{ sourceCol: 'B', dest: 'B' }],
      students: [{ row: 2, name: 'Alice' }, { row: 3, name: 'Bob' }],
    })
  );
  assert.equal(fbChunkRes.results.filter(r => r.success === 1).length, 2);
  assert.equal(stuWbs['1ALICE_WB_000000001']._data[1][1], 'Great lab!');
  assert.equal(stuWbs['1BOB_WB_00000000002']._data[1][1], 'Revise Q2');

  // 3. ScheduleManager respects LockService when another run holds the document lock
  const schCtx = loadContext(['Utils.js', 'PresetManager.js', 'EmailManager.js', 'CalendarManager.js', 'ScheduleManager.js'], {
    LockService: {
      getDocumentLock: () => ({
        tryLock: () => false,
        releaseLock: () => {},
      }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({ getProperty: () => null, getProperties: () => ({}) }),
    },
  });
  const lockedRes = plain(schCtx.runScheduledReminders());
  assert.equal(lockedRes.skippedLocked, true);
  assert.deepEqual(lockedRes.results, []);

  // 4. CalendarManager syncCalendarBookings batches writes and preserves filtered-out rows untouched
  let setValuesCalls = 0;
  let setNotesCalls = 0;
  const calSheet = createMockSheet('CheckIns', [
    ['Name', 'Email', 'Need Meet', 'Booking'],
    ['Alice', 'alice@school.edu', 'Yes', ''],
    ['Bob', 'bob@school.edu', 'No', 'Keep Manual Note'],
    ['Cara', 'cara@school.edu', 'Yes', ''],
  ]);
  const origCalRange = calSheet.getRange.bind(calSheet);
  calSheet.getRange = (a, b, nr = 1, nc = 1) => {
    const r = origCalRange(a, b, nr, nc);
    r.getNotes = () => {
      const out = [];
      for (let rr = a; rr < a + nr; rr++) {
        const rowN = [];
        for (let cc = b; cc < b + nc; cc++) rowN.push(calSheet._notes[`${rr},${cc}`] || '');
        out.push(rowN);
      }
      return out;
    };
    const origSetValues = r.setValues.bind(r);
    r.setValues = m => {
      setValuesCalls++;
      return origSetValues(m);
    };
    r.setNotes = m => {
      setNotesCalls++;
      for (let ri = 0; ri < m.length; ri++) {
        for (let ci = 0; ci < m[ri].length; ci++) {
          if (m[ri][ci]) calSheet._notes[`${a + ri},${b + ci}`] = m[ri][ci];
          else delete calSheet._notes[`${a + ri},${b + ci}`];
        }
      }
    };
    return r;
  };
  const calCtx = loadContext(['Utils.js', 'CalendarManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getSheetByName: () => calSheet, getActiveSheet: () => calSheet }),
    },
    CalendarApp: {
      GuestStatus: { NO: 'NO' },
      getDefaultCalendar: () => ({
        getEvents: () => [
          {
            getTitle: () => 'EoS Check In (Alice)',
            getStartTime: () => new Date('2027-01-05T15:00:00Z'),
            getGuestList: () => [{ getEmail: () => 'alice@school.edu', getGuestStatus: () => 'YES' }],
          },
        ],
      }),
    },
    Session: { getScriptTimeZone: () => 'UTC' },
    Utilities: { formatDate: () => 'Tue 1/5 3:00 PM' },
  });
  calCtx.syncCalendarBookings({
    sheetName: 'CheckIns',
    nameCol: 'A',
    emailCol: 'B',
    destCol: 'D',
    filterCol: 'C',
    filterOp: 'is',
    filterValue: 'Yes',
    titleFilter: 'EoS Check In',
    startDate: '2027-01-01',
    endDate: '2027-01-10',
  });
  assert.equal(setValuesCalls, 1, 'Calendar sync should batch all updates into 1 setValues() call');
  assert.equal(setNotesCalls, 0, 'Calendar sync should skip setNotes() when no notes changed');
  assert.equal(calSheet._data[1][3], 'Tue 1/5 3:00 PM');
  assert.equal(calSheet._data[2][3], 'Keep Manual Note', 'Filtered-out row must remain untouched');
});

test('Phase 3 portability & storage guards: workbook timezone, custom Drive presets folder, and 9 KB property size limit', () => {
  // 1. getWorkbookTimeZone_ prefers active spreadsheet timezone over script timezone
  const tzCtx = loadContext(['Utils.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getSpreadsheetTimeZone: () => 'America/Los_Angeles' }),
    },
    Session: { getScriptTimeZone: () => 'America/Chicago' },
  });
  assert.equal(tzCtx.getWorkbookTimeZone_(), 'America/Los_Angeles');

  // 2. PresetManager enforces 9 KB per-property limit with friendly error and reports storage usage
  const propsStore = {
    COURSE_DEFAULTS: JSON.stringify({ drivePresetsFolder: 'Teaching/Shared Presets' }),
  };
  const createdFolders = [];
  const makeFolder = (name, children = {}) => ({
    getName: () => name,
    isTrashed: () => false,
    getFoldersByName: seg => {
      const f = children[seg];
      let used = false;
      return { hasNext: () => Boolean(f) && !used, next: () => ((used = true), f) };
    },
    createFolder: seg => {
      createdFolders.push(seg);
      children[seg] = makeFolder(seg, {});
      return children[seg];
    },
  });
  const rootFolder = makeFolder('My Drive', {});

  const pmCtx = loadContext(['Utils.js', 'PresetManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperties: () => Object.assign({}, propsStore),
        getProperty: k => (Object.prototype.hasOwnProperty.call(propsStore, k) ? propsStore[k] : null),
        setProperty: (k, v) => { propsStore[k] = String(v); },
        deleteProperty: k => { delete propsStore[k]; },
      }),
    },
    DriveApp: {
      getRootFolder: () => rootFolder,
    },
  });

  // Oversized preset (> 9 KB) throws actionable message instead of opaque Apps Script error
  assert.throws(
    () => pmCtx.saveToolPreset({ tool: 'email', name: 'Huge', config: { introText: 'A'.repeat(10000) } }),
    /exceeding Google Sheets' ~9 KB/
  );

  // Storage usage helper reports accurate totals
  const usage = plain(pmCtx.getPropertiesStorageUsage());
  assert.ok(usage.totalBytes > 0 && usage.maxBytes === 500000);
  assert.equal(usage.nearLimit, false);

  // Custom Drive presets folder path creates nested folders cleanly
  const resolved = pmCtx.resolveDrivePresetsFolder_();
  assert.equal(resolved.getName(), 'Shared Presets');
  assert.deepEqual(createdFolders, ['Teaching', 'Shared Presets']);
});

test('Phase 4 Review Deck UX: getReviewDeckData auto-detects Previous Week Feedback column', () => {
  const sheet = createMockSheet('Reflections', [
    ['Name', 'Workbook', 'Week 6 Feedback', 'Week 7 Plan', 'Week 7 Feedback'],
    ['Alice', '1ALICE_ID_0000000001', 'Great work on Week 6!', 'Finish lab 4', ''],
    ['Bob', '1BOB_ID_000000000002', '', 'Catch up on reading', ''],
  ]);
  const docProps = {};
  const ctx = loadContext(['Utils.js', 'ReviewManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getSheetByName: () => sheet, getActiveSheet: () => sheet }),
      getUi: () => ({ showModalDialog: () => {} }),
    },
    HtmlService: {
      createHtmlOutputFromFile: () => ({ setWidth() { return this; }, setHeight() { return this; } }),
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => docProps[k] || null,
        setProperty: (k, v) => { docProps[k] = v; },
      }),
    },
  });
  ctx.openReviewDeckDialog({
    masterSheetName: 'Reflections',
    headerRow: 1,
    startRow: 2,
    nameCol: 'A',
    workbookCol: 'B',
    weekLabel: 'Week 7',
    studentSheetName: 'Reflections',
    pullItems: [{ studentCol: 'B', label: 'Plan', masterCol: 'D' }],
    feedbackMasterCol: 'E',
    studentFeedbackCol: 'D',
  });
  const data = plain(ctx.getReviewDeckData());
  assert.equal(data.prevFeedbackHeader, 'Week 6 Feedback');
  assert.equal(data.students[0].prevFeedback, 'Great work on Week 6!');
  assert.equal(data.students[1].prevFeedback, '');
});

test('Phase 5 Run History & Student Access Lifecycle: ring buffer cap, change_role, revoke, and late-add onboard', () => {
  // 1. Run History ring buffer caps at 25 entries, orders newest-first, and clears cleanly
  const histProps = {};
  const histCtx = loadContext(['Utils.js', 'CourseConfigManager.js'], {
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => histProps[k] || null,
        setProperty: (k, v) => { histProps[k] = String(v); },
        deleteProperty: k => { delete histProps[k]; },
      }),
    },
    Session: { getScriptTimeZone: () => 'UTC' },
    Utilities: { formatDate: () => '1/2 10:00 AM' },
  });
  for (let i = 1; i <= 28; i++) {
    histCtx.logRunHistoryEntry({
      tool: 'Email',
      action: `Run #${i}`,
      total: 10,
      succeeded: 10,
      failed: 0,
      errors: i === 28 ? ['e1', 'e2', 'e3', 'e4', 'e5', 'e6'] : [],
    });
  }
  const hist = plain(histCtx.getRunHistory());
  assert.equal(hist.entries.length, 25, 'Run history should cap at 25 entries');
  assert.equal(hist.entries[0].action, 'Run #28');
  assert.equal(hist.entries[0].errorCount, 6);
  assert.equal(hist.entries[0].errors.length, 5, 'Stored error preview should cap at 5 items');
  histCtx.clearRunHistory();
  assert.deepEqual(plain(histCtx.getRunHistory()).entries, []);

  // 2. GeneratorManager change_role & revoke access work on already-shared students
  const roster = createMockSheet('Roster', [
    ['Name', 'Email', 'Workbook', 'Date Shared', 'Status'],
    ['Alice', 'alice@school.edu', '1ALICE_WB_000000001', '09/01/2026 09:00', 'Active'],
    ['Bob', 'bob@school.edu', '1BOB_WB_00000000002', '09/01/2026 09:00', 'Dropped'],
  ]);
  const driveOps = [];
  const makeMockFile = id => ({
    getId: () => id,
    addEditor: e => driveOps.push(`addEditor:${id}:${e}`),
    addCommenter: e => driveOps.push(`addCommenter:${id}:${e}`),
    addViewer: e => driveOps.push(`addViewer:${id}:${e}`),
    removeEditor: e => driveOps.push(`removeEditor:${id}:${e}`),
    removeCommenter: e => driveOps.push(`removeCommenter:${id}:${e}`),
    removeViewer: e => driveOps.push(`removeViewer:${id}:${e}`),
  });
  const genCtx = loadContext(['Utils.js', 'GeneratorManager.js'], {
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getSheetByName: () => roster, getActiveSheet: () => roster }),
    },
    DriveApp: { getFileById: id => makeMockFile(id) },
    Session: { getScriptTimeZone: () => 'UTC' },
    Utilities: { formatDate: () => '01/02/2027 11:00' },
  });

  // Grant mode skips both already-shared rows
  assert.equal(
    plain(genCtx.scanShareTargets({ sheetName: 'Roster', nameCol: 'A', emailCol: 'B', idCol: 'C', dateCol: 'D', shareMode: 'grant' })).total,
    0
  );

  // Change role (Editor -> Viewer) includes already-shared Active students
  const downgradeScan = plain(
    genCtx.scanShareTargets({
      sheetName: 'Roster',
      nameCol: 'A',
      emailCol: 'B',
      idCol: 'C',
      dateCol: 'D',
      filterCol: 'E',
      filterOp: 'is',
      filterValue: 'Active',
      shareMode: 'change_role',
      shareRole: 'viewer',
    })
  );
  assert.equal(downgradeScan.total, 1);
  genCtx.shareWorkbookChunk({
    sheetName: 'Roster',
    nameCol: 'A',
    emailCol: 'B',
    idCol: 'C',
    dateCol: 'D',
    shareMode: 'change_role',
    shareRole: 'viewer',
    students: downgradeScan.students,
  });
  assert.ok(driveOps.includes('removeEditor:1ALICE_WB_000000001:alice@school.edu'));
  assert.ok(driveOps.includes('addViewer:1ALICE_WB_000000001:alice@school.edu'));
  assert.equal(roster._data[1][3], 'Updated (viewer): 01/02/2027 11:00');

  // Revoke mode removes Dropped student's access and logs Revoked timestamp
  const revokeScan = plain(
    genCtx.scanShareTargets({
      sheetName: 'Roster',
      nameCol: 'A',
      emailCol: 'B',
      idCol: 'C',
      dateCol: 'D',
      filterCol: 'E',
      filterOp: 'is',
      filterValue: 'Dropped',
      shareMode: 'revoke',
    })
  );
  assert.equal(revokeScan.total, 1);
  genCtx.shareWorkbookChunk({
    sheetName: 'Roster',
    nameCol: 'A',
    emailCol: 'B',
    idCol: 'C',
    dateCol: 'D',
    shareMode: 'revoke',
    students: revokeScan.students,
  });
  assert.ok(driveOps.includes('removeEditor:1BOB_WB_00000000002:bob@school.edu'));
  assert.ok(driveOps.includes('removeViewer:1BOB_WB_00000000002:bob@school.edu'));
  assert.equal(roster._data[2][3], 'Revoked: 01/02/2027 11:00');
});
