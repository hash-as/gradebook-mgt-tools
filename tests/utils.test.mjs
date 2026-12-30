import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SRC_DIR = path.resolve(__dirname, '..', 'src');

function loadUtils() {
  const ctx = vm.createContext({});
  vm.runInContext(fs.readFileSync(path.join(SRC_DIR, 'Utils.js'), 'utf8'), ctx, { filename: 'Utils.js' });
  return ctx;
}

const plain = v => JSON.parse(JSON.stringify(v));

test('letterToColumn and columnToLetter_ roundtrip accurately', () => {
  const ctx = loadUtils();
  assert.equal(ctx.letterToColumn('A'), 1);
  assert.equal(ctx.letterToColumn(' a '), 1);
  assert.equal(ctx.letterToColumn('Z'), 26);
  assert.equal(ctx.letterToColumn('AA'), 27);
  assert.equal(ctx.letterToColumn(''), 0);
  assert.equal(ctx.letterToColumn('123'), 0);

  for (const n of [1, 2, 26, 27, 52, 53, 702, 703]) {
    assert.equal(ctx.letterToColumn(ctx.columnToLetter_(n)), n);
  }
});

test('extractId_ handles URLs, bare IDs, and invalid spreadsheet errors', () => {
  const ctx = loadUtils();
  const id = '17xH7DCrltTtZC3YE-DAEuXcFscsbwulg1I1cmg4uFX0';
  assert.equal(ctx.extractId_(`https://docs.google.com/spreadsheets/d/${id}/edit#gid=0`), id);
  assert.equal(ctx.extractId_(`https://docs.google.com/spreadsheets/u/1/d/${id}/edit`), id);
  assert.equal(ctx.extractId_(`https://drive.google.com/drive/folders/${id}`), id);
  assert.equal(ctx.extractId_(`https://drive.google.com/drive/u/0/folders/${id}?usp=sharing`), id);
  assert.equal(ctx.extractId_(`https://drive.google.com/open?id=${id}`), id);
  assert.equal(ctx.extractId_(id), id);
  assert.equal(ctx.extractId_('#N/A'), '');
  assert.equal(ctx.extractId_('#REF!'), '');
  assert.equal(ctx.extractId_(''), '');
});

test('extractIdFromRichText_ and resolveCellId_ handle smart chips, partial runs, and HYPERLINK formulas', () => {
  const ctx = loadUtils();
  const id = '17xH7DCrltTtZC3YE-DAEuXcFscsbwulg1I1cmg4uFX0';
  const url = `https://docs.google.com/spreadsheets/d/${id}/edit`;

  // Whole-cell RichText link (label is human text, URL holds the ID)
  const wholeLinkRich = { getLinkUrl: () => url, getRuns: () => [] };
  assert.equal(ctx.resolveCellId_("Jane's Workbook", wholeLinkRich, ''), id);

  // Partial-run link / smart chip
  const chipRich = {
    getLinkUrl: () => null,
    getRuns: () => [{ getLinkUrl: () => null }, { getLinkUrl: () => url }],
  };
  assert.equal(ctx.resolveCellId_('Workbook Chip', chipRich, ''), id);

  // =HYPERLINK(...) formula fallback
  assert.equal(ctx.resolveCellId_('Open Workbook', null, `=HYPERLINK("${url}", "Open Workbook")`), id);

  // Invalid / plain text with no link returns empty
  assert.equal(ctx.resolveCellId_('Not a link', { getLinkUrl: () => null, getRuns: () => [] }, ''), '');
});

test('looksLikeDriveIdOrUrl_ distinguishes folder names from URLs/IDs', () => {
  const ctx = loadUtils();
  assert.equal(ctx.looksLikeDriveIdOrUrl_('Student Workbooks'), false);
  assert.equal(ctx.looksLikeDriveIdOrUrl_('Fall2026'), false);
  assert.equal(
    ctx.looksLikeDriveIdOrUrl_('https://drive.google.com/drive/folders/17xH7DCrltTtZC3YE-DAEuXcFscsbwulg'),
    true
  );
  assert.equal(ctx.looksLikeDriveIdOrUrl_('17xH7DCrltTtZC3YE-DAEuXcFscsbwulg'), true);
});

test('parseSheetAndCell_ handles simple cells and sheet-qualified references', () => {
  const ctx = loadUtils();
  assert.deepEqual(plain(ctx.parseSheetAndCell_('A1')), { sheetName: null, cell: 'A1' });
  assert.deepEqual(plain(ctx.parseSheetAndCell_('Overview!B2')), { sheetName: 'Overview', cell: 'B2' });
  assert.deepEqual(plain(ctx.parseSheetAndCell_("'Student Info'!C3")), { sheetName: 'Student Info', cell: 'C3' });
  assert.deepEqual(plain(ctx.parseSheetAndCell_("'Bob''s Tab'!D4")), { sheetName: "Bob's Tab", cell: 'D4' });
});

test('formatPatternFromRow_ substitutes column placeholders from row arrays', () => {
  const ctx = loadUtils();
  const row = ['Jane Doe', 'jane@school.edu', 'CS101'];
  assert.equal(ctx.formatPatternFromRow_('<C>-<A> Workbook', row), 'CS101-Jane Doe Workbook');
  assert.equal(ctx.formatPatternFromRow_('<c> (<B>)', row), 'CS101 (jane@school.edu)');
  assert.equal(ctx.formatPatternFromRow_('<Z>-<A>', row), '-Jane Doe');
});

test('parseStudentName_ handles preferred names in () and /, Last First, and pronouns', () => {
  const ctx = loadUtils();
  const cases = [
    ['Jane Doe', true, { displayName: 'Jane Doe', firstName: 'Jane', preferredUsed: false }],
    ['Doe, Jane', true, { displayName: 'Jane Doe', firstName: 'Jane', preferredUsed: false }],
    ['Jonathan (Jon) Smith', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan Smith (Jon)', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Smith, Jonathan (Jon)', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Smith, Jonathan Michael (Jon)', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Mary Ann (Annie) Van Der Berg', true, { displayName: 'Annie Van Der Berg', firstName: 'Annie', preferredUsed: true }],
    ['Wei Chen (Alex Wang)', true, { displayName: 'Alex Wang', firstName: 'Alex', preferredUsed: true }],
    ['Jonathan (prefers: Jon) Smith', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan ("Jon") Smith', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan (Jon)', true, { displayName: 'Jon', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan Smith / Jon', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Smith, Jonathan / Jon', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan / Jon Smith', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan/Jon Smith', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Jonathan Smith/Jon', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Wei Chen / Alex Chen', true, { displayName: 'Alex Chen', firstName: 'Alex', preferredUsed: true }],
    ['Jonathan / Jon', true, { displayName: 'Jon', firstName: 'Jon', preferredUsed: true }],
    ['Jane Doe (she/her)', true, { displayName: 'Jane Doe', firstName: 'Jane', preferredUsed: false }],
    ['Alex Rivera (they/them)', true, { displayName: 'Alex Rivera', firstName: 'Alex', preferredUsed: false }],
    ['Jonathan (Jon) Smith (he/him)', true, { displayName: 'Jon Smith', firstName: 'Jon', preferredUsed: true }],
    ['Wei (Alex) He', true, { displayName: 'Alex He', firstName: 'Alex', preferredUsed: true }],
    ['Ming He (she/they)', true, { displayName: 'Ming He', firstName: 'Ming', preferredUsed: false }],
    ['Jonathan (Jon) Smith', false, { displayName: 'Jonathan (Jon) Smith', firstName: 'Jonathan', preferredUsed: false }],
  ];

  for (const [input, usePref, expected] of cases) {
    const actual = plain(ctx.parseStudentName_(input, usePref));
    assert.equal(actual.displayName, expected.displayName, `displayName for "${input}"`);
    assert.equal(actual.firstName, expected.firstName, `firstName for "${input}"`);
    assert.equal(actual.preferredUsed, expected.preferredUsed, `preferredUsed for "${input}"`);
  }
});

test('formatRecipientAddress_ produces RFC 5322 quoted display names safely', () => {
  const ctx = loadUtils();
  assert.equal(ctx.formatRecipientAddress_('Jon Smith', 'jon@school.edu'), '"Jon Smith" <jon@school.edu>');
  assert.equal(ctx.formatRecipientAddress_('Doe, Jane', 'jane@school.edu'), '"Doe, Jane" <jane@school.edu>');
  assert.equal(ctx.formatRecipientAddress_('Alex "Al" Smith', 'al@school.edu'), '"Alex \'Al\' Smith" <al@school.edu>');
  assert.equal(ctx.formatRecipientAddress_('Student', 's@school.edu'), 's@school.edu');
  assert.equal(ctx.formatRecipientAddress_('', 's@school.edu'), 's@school.edu');
});
