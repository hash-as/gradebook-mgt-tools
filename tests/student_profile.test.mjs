import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SRC_DIR = path.resolve(__dirname, '..', 'src');

function createMockSheet(name, rows, { sheetId = 1, hidden = false, tabColor = '', richText = {}, activeRow = null } = {}) {
  const data = rows.map(r => r.slice());
  let selectedRange = null;

  const getCell = (r, c) => (data[r - 1] && data[r - 1][c - 1] !== undefined ? data[r - 1][c - 1] : '');

  return {
    getName: () => name,
    getSheetId: () => sheetId,
    isSheetHidden: () => hidden,
    getTabColor: () => tabColor,
    getLastRow: () => data.length,
    getMaxRows: () => Math.max(data.length, 100),
    getLastColumn: () => Math.max(0, ...data.map(r => r.length)),
    getActiveRange: () => (activeRow ? { getRow: () => activeRow, getNumRows: () => 1 } : null),
    setActiveRange: range => {
      selectedRange = range;
    },
    _getSelectedRange: () => selectedRange,
    getRange(startRow, startCol, numRows = 1, numCols = 1) {
      return {
        _startRow: startRow,
        _startCol: startCol,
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
        getRichTextValues: () => {
          const out = [];
          for (let r = startRow; r < startRow + numRows; r++) {
            const rowArr = [];
            for (let c = startCol; c < startCol + numCols; c++) {
              rowArr.push(richText[`${r},${c}`] || null);
            }
            out.push(rowArr);
          }
          return out;
        },
        getFormulas: () => {
          const out = [];
          for (let r = startRow; r < startRow + numRows; r++) {
            const rowArr = [];
            for (let c = startCol; c < startCol + numCols; c++) {
              rowArr.push('');
            }
            out.push(rowArr);
          }
          return out;
        },
      };
    },
  };
}

function loadProfileContext(sheets, { activeSheetName, docProps = {} } = {}) {
  const propStore = Object.assign({}, docProps);
  let activeSheet = sheets.find(s => s.getName() === activeSheetName) || sheets[0];

  const ss = {
    getName: () => 'COMP 123 Master Workbook',
    getUrl: () => 'https://docs.google.com/spreadsheets/d/MASTER_ID/edit',
    getSheets: () => sheets,
    getSheetByName: name => sheets.find(s => s.getName() === name) || null,
    getActiveSheet: () => activeSheet,
    setActiveSheet: sh => {
      activeSheet = sh;
    },
  };

  const ctx = vm.createContext({
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
    },
    PropertiesService: {
      getDocumentProperties: () => ({
        getProperty: k => (Object.prototype.hasOwnProperty.call(propStore, k) ? propStore[k] : null),
        setProperty: (k, v) => {
          propStore[k] = String(v);
        },
      }),
    },
  });

  for (const file of ['Utils.js', 'StudentProfileManager.js']) {
    vm.runInContext(fs.readFileSync(path.join(SRC_DIR, file), 'utf8'), ctx, { filename: file });
  }

  return { ctx, propStore, ss };
}

test('getStudentProfileBootstrap loads Central Roster, hides hidden tabs by default, and detects active row student', () => {
  const roster = createMockSheet(
    'Student Info',
    [
      ['Name', 'Email', 'Workbook Link'],
      ['Alice (Ali) Chen', 'alice@school.edu', 'https://docs.google.com/spreadsheets/d/1ALICE_WB_ID12345/edit'],
      ['Bob Patel', 'bob@school.edu', 'https://docs.google.com/spreadsheets/d/1BOB_WB_ID1234567/edit'],
      ['Carla Diaz', 'carla@school.edu', 'https://docs.google.com/spreadsheets/d/1CARLA_WB_ID12345/edit'],
    ],
    { sheetId: 10, tabColor: '#1a73e8' }
  );
  const hw = createMockSheet(
    'Homework',
    [
      ['Student Name', 'HW1', 'HW2'],
      ['Alice Chen', 'Complete', 'Revise'],
      ['Bob Patel', 'Complete', 'Complete'],
      ['Carla Diaz', 'Missing', ''],
    ],
    { sheetId: 20, activeRow: 3 }
  );
  const archive = createMockSheet('Old Archive', [['Name', 'Note'], ['Bob Patel', 'old']], {
    sheetId: 30,
    hidden: true,
  });

  const { ctx } = loadProfileContext([roster, hw, archive], {
    activeSheetName: 'Homework',
    docProps: {
      COURSE_DEFAULTS: JSON.stringify({
        rosterSheetName: 'Student Info',
        rosterHeaderRow: 1,
        rosterNameCol: 'A',
        rosterEmailCol: 'B',
        rosterWorkbookCol: 'C',
      }),
    },
  });

  const boot = ctx.getStudentProfileBootstrap();
  assert.equal(boot.students.length, 3);
  assert.equal(boot.initialStudentName, 'Bob Patel');
  assert.deepEqual(boot.selectedTabs, ['Student Info', 'Homework']);
  assert.equal(boot.tabs.length, 3);
  assert.equal(boot.tabs[2].hidden, true);
});

test('getStudentProfileData aggregates across selected tabs, handles parenthetical names, email matches, multiple rows, and saves prefs', () => {
  const roster = createMockSheet(
    'Student Info',
    [
      ['Name', 'Email', 'Workbook Link'],
      ['Alice (Ali) Chen', 'alice@school.edu', 'https://docs.google.com/spreadsheets/d/1ALICE_WB_ID12345/edit'],
      ['Bob Patel', 'bob@school.edu', 'https://docs.google.com/spreadsheets/d/1BOB_WB_ID1234567/edit'],
      ['Carla Diaz', 'carla@school.edu', 'https://docs.google.com/spreadsheets/d/1CARLA_WB_ID12345/edit'],
    ],
    { sheetId: 10 }
  );
  const hw = createMockSheet(
    'Homework',
    [
      ['Student Name', 'HW1', 'Portfolio'],
      ['Alice Chen', 'Complete', 'Alice Portfolio'],
      ['Bob Patel', 'Complete', ''],
      ['Carla Diaz', 'Missing', ''],
    ],
    {
      sheetId: 20,
      richText: {
        '2,3': { getLinkUrl: () => 'https://example.com/alice-portfolio' },
      },
    }
  );
  const checkins = createMockSheet(
    'Check-Ins',
    [
      ['Email', 'Date', 'Notes'],
      ['alice@school.edu', '2/10', 'Doing great'],
      ['bob@school.edu', '2/11', 'Needs help on recursion'],
      ['alice@school.edu', '3/05', 'Ready for final project'],
    ],
    { sheetId: 30 }
  );
  const unused = createMockSheet(
    'Extra Credit',
    [
      ['Name', 'Points'],
      ['Bob Patel', '5'],
      ['Carla Diaz', '3'],
      ['Dan Kim', '2'],
    ],
    { sheetId: 40 }
  );

  const { ctx, propStore } = loadProfileContext([roster, hw, checkins, unused], {
    activeSheetName: 'Student Info',
    docProps: {
      COURSE_DEFAULTS: JSON.stringify({
        rosterSheetName: 'Student Info',
        rosterHeaderRow: 1,
        rosterNameCol: 'A',
        rosterEmailCol: 'B',
        rosterWorkbookCol: 'C',
      }),
    },
  });

  const data = ctx.getStudentProfileData({
    studentName: 'Alice (Ali) Chen',
    selectedTabs: ['Homework', 'Check-Ins', 'Extra Credit'],
    hideBlankFields: true,
    savePrefs: true,
  });

  assert.equal(data.student.email, 'alice@school.edu');
  assert.equal(data.student.workbookId, '1ALICE_WB_ID12345');
  assert.equal(data.totalSelectedTabs, 3);
  assert.equal(data.matchedTabCount, 2);

  // Homework matched via stripped parenthetical name and preserved RichText link
  const hwTab = data.tabs.find(t => t.sheetName === 'Homework');
  assert.equal(hwTab.matched, true);
  assert.equal(hwTab.matchCount, 1);
  const portfolioField = hwTab.rows[0].fields.find(f => f.header === 'Portfolio');
  assert.equal(portfolioField.linkUrl, 'https://example.com/alice-portfolio');

  // Check-Ins matched both rows via email
  const ciTab = data.tabs.find(t => t.sheetName === 'Check-Ins');
  assert.equal(ciTab.matched, true);
  assert.equal(ciTab.matchCount, 2);
  assert.equal(ciTab.rows[0].rowNum, 2);
  assert.equal(ciTab.rows[1].rowNum, 4);

  // Extra Credit was selected but Alice had no row
  const ecTab = data.tabs.find(t => t.sheetName === 'Extra Credit');
  assert.equal(ecTab.matched, false);

  // Preferences persisted
  const saved = JSON.parse(propStore.STUDENT_PROFILE_SETTINGS);
  assert.deepEqual(saved.selectedTabs, ['Homework', 'Check-Ins', 'Extra Credit']);
});

test('getStudentProfileBootstrap falls back to active sheet when Central Roster is not configured', () => {
  const grades = createMockSheet(
    'Overview',
    [
      ['Student Name', 'Email', 'Status'],
      ['Maya Lin', 'maya@school.edu', 'On Track'],
      ['Noah Park', 'noah@school.edu', 'Check In'],
      ['Priya Shah', 'priya@school.edu', 'On Track'],
    ],
    { sheetId: 11, activeRow: 4 }
  );

  const { ctx } = loadProfileContext([grades], { activeSheetName: 'Overview' });
  const boot = ctx.getStudentProfileBootstrap();
  assert.equal(boot.rosterSourceSheet, 'Overview');
  assert.equal(boot.students.length, 3);
  assert.equal(boot.initialStudentName, 'Priya Shah');
});

test('jumpToStudentRow activates the requested sheet and row', () => {
  const s1 = createMockSheet('Roster', [['Name'], ['Alice'], ['Bob'], ['Carla']], { sheetId: 1 });
  const s2 = createMockSheet('Reflections', [['Name', 'W1'], ['Alice', 'Hi'], ['Bob', 'Yo'], ['Carla', 'Ok']], { sheetId: 2 });
  const { ctx, ss } = loadProfileContext([s1, s2], { activeSheetName: 'Roster' });

  const res = ctx.jumpToStudentRow({ sheetName: 'Reflections', rowNum: 3 });
  assert.equal(res.ok, true);
  assert.equal(ss.getActiveSheet().getName(), 'Reflections');
  assert.equal(s2._getSelectedRange()._startRow, 3);
});

test('buildStudentProfilePdfHtml_ formats 2-col short fields, full-width long fields, links, filters, and escaping', () => {
  const s1 = createMockSheet('Roster', [['Name'], ['Alice'], ['Bob'], ['Carla']], { sheetId: 1 });
  const { ctx } = loadProfileContext([s1]);

  const html = ctx.buildStudentProfilePdfHtml_(
    {
      student: {
        name: 'Alice <Chen>',
        email: 'alice@school.edu',
        workbookUrl: 'https://docs.google.com/spreadsheets/d/1ALICE_WB/edit',
      },
      tabs: [
        {
          sheetName: 'Homework',
          gid: 20,
          tabColor: '#137333',
          matched: true,
          matchCount: 1,
          rows: [
            {
              rowNum: 2,
              fields: [
                { colLetter: 'B', header: 'HW1', value: 'Complete', linkUrl: '' },
                { colLetter: 'C', header: 'Portfolio', value: 'View Site', linkUrl: 'https://example.com/alice' },
                { colLetter: 'D', header: 'Empty Col', value: '', linkUrl: '' },
                {
                  colLetter: 'E',
                  header: 'Weekly Reflection',
                  value: 'Line 1 of a detailed reflection about what worked well.\nLine 2 with concrete next steps for next week.',
                  linkUrl: '',
                },
              ],
            },
          ],
        },
        {
          sheetName: 'Extra Credit',
          gid: 40,
          tabColor: '',
          matched: false,
          matchCount: 0,
          rows: [],
        },
      ],
    },
    {
      spreadsheetName: 'COMP 123 Spring',
      exportedAt: '2027-01-02 09:57',
      hideBlankFields: true,
      fieldFilter: '',
    }
  );

  assert.ok(html.includes('Alice &lt;Chen&gt;'), 'Escapes student name HTML');
  assert.ok(html.includes('COMP 123 Spring'), 'Includes course workbook name');
  assert.ok(html.includes('border-left: 4px solid #137333;'), 'Applies sanitized tab accent color');
  assert.ok(html.includes('https://example.com/alice'), 'Preserves clickable field links');
  assert.ok(html.includes('colspan="2"'), 'Renders long/multiline fields full-width');
  assert.ok(html.includes('<br />'), 'Preserves line breaks in multiline values');
  assert.ok(!html.includes('Empty Col'), 'Omits blank fields when hideBlankFields is true');
  assert.ok(html.includes('Not found on 1 selected tab'), 'Lists unmatched selected tabs');
});

test('exportStudentProfilePdf converts rendered HTML into a base64 PDF payload with sanitized filename', () => {
  const s1 = createMockSheet('Roster', [['Name'], ['Alice'], ['Bob'], ['Carla']], { sheetId: 1 });
  const { ctx } = loadProfileContext([s1]);

  let capturedHtml = '';
  let convertedMime = '';
  let finalName = '';

  ctx.Session = { getScriptTimeZone: () => 'America/Chicago' };
  ctx.Utilities = {
    formatDate: () => '2027-01-02',
    base64Encode: bytes => Buffer.from(bytes).toString('base64'),
    newBlob: (content, mimeType) => {
      capturedHtml = content;
      assert.equal(mimeType, 'text/html');
      return {
        getAs: targetMime => {
          convertedMime = targetMime;
          return {
            setName: name => {
              finalName = name;
              return { getBytes: () => Buffer.from('%PDF-1.4 mock') };
            },
          };
        },
      };
    },
  };

  const res = ctx.exportStudentProfilePdf({
    profileData: {
      student: { name: 'Alice (Ali) Chen', email: 'alice@school.edu', workbookUrl: '' },
      tabs: [
        {
          sheetName: 'Homework',
          gid: 20,
          tabColor: '#1a73e8',
          matched: true,
          matchCount: 1,
          rows: [{ rowNum: 2, fields: [{ colLetter: 'B', header: 'HW1', value: 'Complete', linkUrl: '' }] }],
        },
      ],
    },
    hideBlankFields: true,
  });

  assert.equal(convertedMime, 'application/pdf');
  assert.equal(finalName, 'Student_360_Alice_Ali_Chen_2027-01-02.pdf');
  assert.equal(res.fileName, 'Student_360_Alice_Ali_Chen_2027-01-02.pdf');
  assert.equal(res.mimeType, 'application/pdf');
  assert.equal(Buffer.from(res.base64, 'base64').toString('utf8'), '%PDF-1.4 mock');
  assert.ok(capturedHtml.includes('Alice (Ali) Chen'));
});
