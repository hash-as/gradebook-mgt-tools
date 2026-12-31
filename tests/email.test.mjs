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

  const customBtnPayload = ctx.buildEmailPayloads_(
    student,
    rows,
    struct,
    {
      subject: 'Summary',
      introText: 'Hi <FirstName>,',
      closingText: 'Best,',
      workbookButtonLabel: "View <FirstName>'s Weekly Plan & Notes",
    },
    { isTest: false }
  );
  assert.ok(customBtnPayload.htmlBody.includes("View Jon's Weekly Plan &amp; Notes &rarr;"));
  assert.ok(customBtnPayload.textBody.includes(`View Jon's Weekly Plan & Notes: ${student.workbookUrl}`));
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

test('multi-section emails render separate titled tables by default and unified sectioned table when requested', () => {
  const ctx = loadEmailContext();
  const headers = [
    'Name',
    'Email',
    'HW1 - % Complete',
    'HW1 - Notes',
    'CP1 - Status',
    'CP2 - Status',
  ];
  const row = ['Jane Doe', 'jane@school.edu', '100%', 'Solid proofs', 'Meets Expectations', 'Needs Revision'];
  const options = {
    tableSections: [
      { title: 'Homework', itemHeaderLabel: 'HW', selectedCols: ['C', 'D'] },
      { title: 'Checkpoints', itemHeaderLabel: 'Checkpoint', selectedCols: ['E', 'F'] },
    ],
    tableLayout: 'separate',
    separator: ' - ',
    defaultValueHeader: 'Status',
    subject: 'Course Progress',
    introText: 'Hi <FirstName>,',
    closingText: 'Best,',
  };

  const sections = ctx.parseEmailSections_(headers, options);
  const built = ctx.buildStudentSections_(row, sections, false);
  const student = { row: 2, name: 'Jane Doe', firstName: 'Jane', email: 'jane@school.edu', rowValues: row };

  // Separate titled tables (default)
  const sepPayload = ctx.buildEmailPayloads_(student, built, headers, options, { isTest: false });
  assert.equal((sepPayload.htmlBody.match(/<table /g) || []).length, 2);
  assert.ok(sepPayload.htmlBody.includes('>Homework</h3>'));
  assert.ok(sepPayload.htmlBody.includes('>Checkpoints</h3>'));
  assert.ok(sepPayload.htmlBody.includes('Solid proofs'));
  assert.ok(sepPayload.htmlBody.includes('Needs Revision'));
  assert.ok(sepPayload.textBody.includes('=== Homework ==='));
  assert.ok(sepPayload.textBody.includes('=== Checkpoints ==='));

  // Unified sectioned table
  const secPayload = ctx.buildEmailPayloads_(
    student,
    built,
    headers,
    Object.assign({}, options, { tableLayout: 'sectioned' }),
    { isTest: false }
  );
  assert.equal((secPayload.htmlBody.match(/<table /g) || []).length, 1);
  assert.ok(secPayload.htmlBody.includes('background:#e8f0fe;') && secPayload.htmlBody.includes('Checkpoints'));
});

test('no-table emails resolve {{Column}} placeholders and style standalone blocks as shaded callout boxes', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'Topic', 'Midterm Feedback', 'Optional Extra'];
  const row = [
    'Jon Smith',
    'jon@school.edu',
    'Recursion',
    'Strong explanation of base cases.\n\nConsider testing edge inputs.',
    '',
  ];
  const student = { row: 2, name: 'Jon Smith', firstName: 'Jon', email: 'jon@school.edu', rowValues: row };
  const baseOpts = {
    tableSections: [],
    subject: 'Feedback on {{Topic}}',
    introText: 'Hi <FirstName>,\n\nHere are my notes on {{Topic}}:\n\n{{Midterm Feedback}}\n\n{{Optional Extra}}',
    closingText: 'Best,',
  };

  // Callout style ON: standalone {{Midterm Feedback}} renders in shaded box, empty {{Optional Extra}} omitted, no <table>
  const calloutRes = ctx.buildEmailPayloads_(
    student,
    [],
    headers,
    Object.assign({}, baseOpts, { calloutStyle: true }),
    { isTest: false }
  );
  assert.equal(calloutRes.subject, 'Feedback on Recursion');
  assert.equal((calloutRes.htmlBody.match(/<table /g) || []).length, 0);
  assert.ok(calloutRes.htmlBody.includes('Here are my notes on Recursion:'));
  assert.ok(calloutRes.htmlBody.includes('border-left:4px solid #1f3a5f'));
  assert.ok(calloutRes.htmlBody.includes('Strong explanation of base cases.'));
  assert.ok(calloutRes.htmlBody.includes('Consider testing edge inputs.'));
  assert.equal((calloutRes.htmlBody.match(/border-left:4px solid #1f3a5f/g) || []).length, 1);

  // Callout style OFF: renders as normal paragraph without callout border
  const plainRes = ctx.buildEmailPayloads_(
    student,
    [],
    headers,
    Object.assign({}, baseOpts, { calloutStyle: false }),
    { isTest: false }
  );
  assert.ok(!plainRes.htmlBody.includes('border-left:4px solid #1f3a5f'));
  assert.ok(plainRes.htmlBody.includes('Strong explanation of base cases.'));
});

test('Email body renders Markdown (bold, italic, links, headings, lists, quotes, code) safely', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'Notes'];
  const student = {
    row: 2,
    name: 'Maya Lin',
    firstName: 'Maya',
    email: 'maya@school.edu',
    rowValues: ['Maya Lin', 'maya@school.edu', '**Great progress** on `lab_2`!'],
  };

  const payload = ctx.buildEmailPayloads_(
    student,
    [],
    headers,
    {
      subject: 'Check-in',
      introText: [
        'Hi **<FirstName>**,',
        '',
        '## Next Steps',
        '- Review [the rubric](https://example.com/rubric?a=1&b=2)',
        '- Revise *Checkpoint 2* and `my_func`',
        '',
        '1. First item',
        '2. Second item',
        '',
        '> Office hours are Tue/Thu 2–4pm',
        '',
        '{{Notes}}',
      ].join('\n'),
      closingText: 'Best,\n*Prof. Smith*',
      calloutStyle: true,
    },
    { isTest: false }
  );

  assert.ok(payload.htmlBody.includes('Hi <strong>Maya</strong>,'));
  assert.ok(payload.htmlBody.includes('<h3 ') && payload.htmlBody.includes('Next Steps</h3>'));
  assert.ok(payload.htmlBody.includes('<ul '));
  assert.ok(
    payload.htmlBody.includes(
      '<a href="https://example.com/rubric?a=1&amp;b=2" target="_blank" style="color:#1a73e8;text-decoration:underline;">the rubric</a>'
    )
  );
  assert.ok(payload.htmlBody.includes('<em>Checkpoint 2</em>'));
  assert.ok(payload.htmlBody.includes('>my_func</code>'));
  assert.ok(payload.htmlBody.includes('<ol ') && payload.htmlBody.includes('First item</li>'));
  assert.ok(payload.htmlBody.includes('<blockquote ') && payload.htmlBody.includes('Office hours are Tue/Thu 2–4pm'));
  // Markdown inside standalone {{Notes}} callout box
  assert.ok(payload.htmlBody.includes('<strong>Great progress</strong>'));
  assert.ok(payload.htmlBody.includes('>lab_2</code>'));
  // Markdown in closing text
  assert.ok(payload.htmlBody.includes('<em>Prof. Smith</em>'));
});

test('Email supports Card vs Minimal styles, accent color themes, course label, footer, and preheader', () => {
  const ctx = loadEmailContext();
  const student = {
    row: 2,
    name: 'Maya Lin',
    firstName: 'Maya',
    email: 'maya@school.edu',
    workbookUrl: 'https://docs.google.com/spreadsheets/d/1234567890abcdef/edit',
    rowValues: ['Maya Lin', 'maya@school.edu'],
  };

  const card = ctx.buildEmailPayloads_(
    student,
    [],
    ['Name', 'Email'],
    {
      subject: 'Midterm Check-in',
      introText: 'Hi **<FirstName>**, here is your update.',
      closingText: 'Best,',
      emailStyle: 'card',
      accentColor: 'forest',
      courseLabel: 'COMP 123 · Spring 2026',
      footerText: 'Reply anytime to schedule office hours.',
    },
    { isTest: false }
  );
  assert.ok(card.htmlBody.includes('#166534')); // forest accent
  assert.ok(card.htmlBody.includes('COMP 123 · Spring 2026'));
  assert.ok(card.htmlBody.includes('Reply anytime to schedule office hours.'));
  assert.ok(card.htmlBody.includes('Hi Maya, here is your update.')); // preheader stripped markdown

  const minimal = ctx.buildEmailPayloads_(
    Object.assign({}, student, { workbookUrl: '' }),
    [],
    ['Name', 'Email'],
    {
      subject: 'Quick Note',
      introText: 'Hi <FirstName>,',
      closingText: 'Best,',
      emailStyle: 'minimal',
      accentColor: 'burgundy',
      ctaMode: 'fixed',
      ctaFixedUrl: 'https://calendar.app.google/book-meeting',
      workbookButtonLabel: 'Book a Meeting',
      secondaryLinkLabel: 'View Syllabus',
      secondaryLinkUrl: 'https://example.com/syllabus',
      footerText: '',
    },
    { isTest: false }
  );
  assert.ok(!minimal.htmlBody.includes('border-top:'));
  assert.ok(minimal.htmlBody.includes('name="color-scheme" content="light only"'));
  assert.ok(minimal.htmlBody.includes('border:1px solid #e2e8f0;border-radius:10px'));
  assert.ok(minimal.htmlBody.includes('https://calendar.app.google/book-meeting'));
  assert.ok(minimal.htmlBody.includes('Book a Meeting &rarr;'));
  assert.ok(minimal.htmlBody.includes('https://example.com/syllabus'));
  assert.ok(minimal.htmlBody.includes('View Syllabus &rarr;'));
  assert.ok(minimal.textBody.includes('Book a Meeting: https://calendar.app.google/book-meeting'));
  assert.ok(minimal.textBody.includes('View Syllabus: https://example.com/syllabus'));
  assert.ok(!minimal.htmlBody.includes('Just reply directly'));
});

test('Email supports custom badge rules with keywords, percentage ranges, and numeric thresholds', () => {
  const ctx = loadEmailContext();
  const headers = ['Name', 'Email', 'HW1', 'HW2', 'HW3', 'HW4', 'HW5'];
  const row = ['Maya Lin', 'maya@school.edu', 'E', 'R', 'N', '85%', 'See comments'];
  const options = {
    tableSections: [{ title: 'Work', itemHeaderLabel: 'HW', selectedCols: ['C', 'D', 'E', 'F', 'G'] }],
    badgeMode: 'custom',
    badgeGreen: 'E, M, >=90%',
    badgeAmber: 'R, 70-89%',
    badgeRed: 'N, <70%',
    subject: 'Update',
    introText: 'Hi <FirstName>,',
    closingText: 'Best,',
  };

  const sections = ctx.parseEmailSections_(headers, options);
  const built = ctx.buildStudentSections_(row, sections, false);
  const student = { row: 2, name: 'Maya Lin', firstName: 'Maya', email: 'maya@school.edu', rowValues: row };

  const res = ctx.buildEmailPayloads_(student, built, headers, options, { isTest: false });
  assert.ok(res.htmlBody.includes('#e6f4ea') && res.htmlBody.includes('>E</span>')); // Green
  assert.ok(res.htmlBody.includes('#fef7e0') && res.htmlBody.includes('>R</span>')); // Amber
  assert.ok(res.htmlBody.includes('#fef7e0') && res.htmlBody.includes('>85%</span>')); // Amber range 70-89%
  assert.ok(res.htmlBody.includes('#fce8e6') && res.htmlBody.includes('>N</span>')); // Red
  assert.ok(!res.htmlBody.includes('>See comments</span>')); // Non-matching stays plain text
});
