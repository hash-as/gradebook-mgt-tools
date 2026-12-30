import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const SRC_DIR = path.resolve(__dirname, '..', 'src');

function loadEmailContext() {
  const ctx = vm.createContext({});
  vm.runInContext(fs.readFileSync(path.join(SRC_DIR, 'Utils.js'), 'utf8'), ctx, { filename: 'Utils.js' });
  vm.runInContext(fs.readFileSync(path.join(SRC_DIR, 'EmailManager.js'), 'utf8'), ctx, { filename: 'EmailManager.js' });
  return ctx;
}

const plain = v => JSON.parse(JSON.stringify(v));

test('parseEmailTableStructure_ groups multi-column headers and preserves order', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'HW1 - % Complete', 'HW1 - Notes', 'HW2 - % Complete', 'HW2 - Notes'];
  const struct = ctx.parseEmailTableStructure_(headers, ['C', 'D', 'E', 'F'], ' - ', 'HW', '% Complete');

  assert.equal(struct.itemHeaderLabel, 'HW');
  assert.deepEqual(plain(struct.valueColumns), ['% Complete', 'Notes']);
  assert.deepEqual(plain(struct.items.map(i => i.name)), ['HW1', 'HW2']);
});

test('parseEmailTableStructure_ groups multi-hyphen item names using last separator', () => {
  const ctx = loadEmailContext();
  const headers = ['Lab 1 - Part A - Status', 'Lab 1 - Part A - Notes'];
  const struct = ctx.parseEmailTableStructure_(headers, ['A', 'B'], ' - ', 'Lab', 'Status');

  assert.deepEqual(plain(struct.items.map(i => i.name)), ['Lab 1 - Part A']);
  assert.deepEqual(plain(struct.valueColumns), ['Status', 'Notes']);
});

test('parseEmailTableStructure_ supports simple 2-column ungrouped headers', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'HW1', 'HW2'];
  const struct = ctx.parseEmailTableStructure_(headers, ['C', 'D'], ' - ', 'HW', '% Complete');

  assert.deepEqual(plain(struct.valueColumns), ['% Complete']);
  assert.deepEqual(plain(struct.items.map(i => i.name)), ['HW1', 'HW2']);
});

test('buildStudentTableRows_ respects skipBlankItems toggle', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'HW1 - % Complete', 'HW1 - Notes', 'HW2 - % Complete', 'HW2 - Notes'];
  const struct = ctx.parseEmailTableStructure_(headers, ['C', 'D', 'E', 'F'], ' - ', 'HW', '% Complete');
  const row = ['Jane Doe', 'jane@school.edu', '100%', 'Great!', '', ''];

  assert.equal(ctx.buildStudentTableRows_(row, struct, false).length, 2);
  const filtered = plain(ctx.buildStudentTableRows_(row, struct, true));
  assert.equal(filtered.length, 1);
  assert.equal(filtered[0].item, 'HW1');
});

test('buildEmailPayloads_ renders workbook link button, escaping, and test preview banner', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'HW1 - % Complete', 'HW1 - Notes'];
  const struct = ctx.parseEmailTableStructure_(headers, ['C', 'D'], ' - ', 'HW', '% Complete');
  const rows = ctx.buildStudentTableRows_(['Jonathan (Jon) Smith', 'jon@school.edu', '100%', 'Nice <work>!\nLine 2'], struct, false);

  const student = {
    row: 4,
    name: 'Jon Smith',
    firstName: 'Jon',
    email: 'jon@school.edu',
    workbookUrl: 'https://docs.google.com/spreadsheets/d/1234567890abcdef/edit',
  };

  const testPayload = ctx.buildEmailPayloads_(
    student,
    rows,
    struct,
    {
      subject: 'Progress for <FirstName>',
      introText: 'Hi <FirstName>,',
      closingText: 'Best,',
    },
    { isTest: true, toHeader: '"Jon Smith" <jon@school.edu>' }
  );

  assert.equal(testPayload.subject, '[TEST - Jon Smith] Progress for Jon');
  assert.ok(testPayload.htmlBody.includes('Test Preview'));
  assert.ok(testPayload.htmlBody.includes('&quot;Jon Smith&quot; &lt;jon@school.edu&gt;'));
  assert.ok(testPayload.htmlBody.includes('Nice &lt;work&gt;!<br>Line 2'));
  assert.ok(testPayload.htmlBody.includes('Open Your Course Workbook'));
  assert.ok(testPayload.htmlBody.includes(student.workbookUrl));
  assert.ok(testPayload.textBody.includes(`Course Workbook: ${student.workbookUrl}`));

  const realPayload = ctx.buildEmailPayloads_(
    Object.assign({}, student, { workbookUrl: '' }),
    rows,
    struct,
    { subject: 'Summary', introText: 'Hi <FirstName>,', closingText: 'Best,' },
    { isTest: false }
  );
  assert.equal(realPayload.subject, 'Summary');
  assert.ok(!realPayload.htmlBody.includes('Test Preview'));
  assert.ok(!realPayload.htmlBody.includes('Open Your Course Workbook'));
});

test('classifyStatusBadge_ and formatStatusCellHtml_ classify percentages and ungrading statuses cleanly', () => {
  const ctx = loadEmailContext();
  assert.equal(ctx.classifyStatusBadge_('100%'), 'positive');
  assert.equal(ctx.classifyStatusBadge_('92.5%'), 'positive');
  assert.equal(ctx.classifyStatusBadge_('Meets Expectations'), 'positive');
  assert.equal(ctx.classifyStatusBadge_('Complete'), 'positive');
  assert.equal(ctx.classifyStatusBadge_('75%'), 'partial');
  assert.equal(ctx.classifyStatusBadge_('Needs Revision'), 'partial');
  assert.equal(ctx.classifyStatusBadge_('In Progress'), 'partial');
  assert.equal(ctx.classifyStatusBadge_('0%'), 'attention');
  assert.equal(ctx.classifyStatusBadge_('25%'), 'attention');
  assert.equal(ctx.classifyStatusBadge_('Missing'), 'attention');
  assert.equal(ctx.classifyStatusBadge_('Great reflection on chapter 3!'), null);
  assert.equal(ctx.classifyStatusBadge_('Line 1\nLine 2'), null);

  const badgeHtml = ctx.formatStatusCellHtml_('100%', true);
  assert.ok(badgeHtml.includes('#e6f4ea') && badgeHtml.includes('100%'));

  const plainHtml = ctx.formatStatusCellHtml_('100%', false);
  assert.equal(plainHtml, '100%');
});
