import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import vm from 'node:vm';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, '..');
const SRC_DIR = path.join(REPO_ROOT, 'src');

test('all src/*.js and wrapper/*.js files have valid JavaScript syntax', () => {
  const jsFiles = [
    ...fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.js')).map(f => path.join(SRC_DIR, f)),
    path.join(REPO_ROOT, 'wrapper', 'Code.js'),
  ];

  for (const filePath of jsFiles) {
    const code = fs.readFileSync(filePath, 'utf8');
    assert.doesNotThrow(() => new vm.Script(code, { filename: path.basename(filePath) }), filePath);
  }
});

function assembleToolsSidebarHtml() {
  const shell = fs.readFileSync(path.join(SRC_DIR, 'ToolsSidebar.html'), 'utf8');
  return shell.replace(/<\?!=\s*includeSidebarPartial_\(\s*['"]([^'"]+)['"]\s*\)\s*\?>/g, (_m, name) => {
    const partialPath = path.join(SRC_DIR, `${name}.html`);
    assert.ok(fs.existsSync(partialPath), `Missing sidebar partial referenced by ToolsSidebar.html: ${name}.html`);
    return fs.readFileSync(partialPath, 'utf8');
  });
}

test('all embedded <script> blocks in src/*.html have valid JavaScript syntax', () => {
  const htmlFiles = fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.html'));
  assert.ok(htmlFiles.length > 0);
  const noScriptPartials = new Set([
    'ToolsSidebar.html',
    'SidebarStyles.html',
    'SidebarMarkupSettingsSetup.html',
    'SidebarMarkupReviewPush.html',
    'SidebarMarkupEmailCollect.html',
  ]);

  let totalScriptsChecked = 0;
  for (const file of htmlFiles) {
    const html = fs.readFileSync(path.join(SRC_DIR, file), 'utf8');
    const matches = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
    if (!noScriptPartials.has(file)) {
      assert.ok(matches.length > 0, `${file} should contain a <script> block`);
    }

    matches.forEach((m, idx) => {
      totalScriptsChecked++;
      // Replace Apps Script HTML template expressions (<?!= ... ?>, <?= ... ?>) with valid literals
      const sanitized = m[1].replace(/<\?(?:!=|=)\s*[^?]+\?>/g, 'null');
      assert.doesNotThrow(
        () => new vm.Script(sanitized, { filename: `${file}#script${idx}` }),
        `Syntax error in ${file}`
      );
    });
  }
  assert.ok(totalScriptsChecked >= 10, 'Expected embedded <script> blocks across sidebar partials and modals');

  // Verify all Sidebar*Js partials combine into one valid shared lexical scope (no duplicate top-level let/const)
  const assembled = assembleToolsSidebarHtml();
  const combinedJs = [...assembled.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]).join('\n;\n');
  assert.doesNotThrow(() => new vm.Script(combinedJs, { filename: 'ToolsSidebar.assembled.js' }));
});

test('every action in Router ACTION_REGISTRY maps to a real function in src/', () => {
  const ctx = vm.createContext({});
  const jsFiles = fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.js'));
  for (const file of jsFiles) {
    vm.runInContext(fs.readFileSync(path.join(SRC_DIR, file), 'utf8'), ctx, { filename: file });
  }

  const registry = vm.runInContext('ACTION_REGISTRY', ctx);
  const actionNames = Object.keys(registry);
  assert.ok(actionNames.length >= 15, 'Expected registered actions in ACTION_REGISTRY');

  for (const action of actionNames) {
    assert.equal(typeof registry[action], 'function', `ACTION_REGISTRY.${action} must be a function`);
    assert.equal(typeof ctx[action], 'function', `Backend function ${action}() must be defined in src/`);
  }
});

test('ToolsSidebar.html DOM IDs are unique and every getElementById and callBackend reference is valid', () => {
  const html = assembleToolsSidebarHtml();
  const scriptMatches = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
  assert.ok(scriptMatches.length > 0, 'Assembled ToolsSidebar should include script partials');
  const markup = html.replace(/<script>[\s\S]*?<\/script>/g, '');
  const script = scriptMatches.map(m => m[1]).join('\n');

  // Check unique HTML IDs
  const declaredIds = new Set();
  const duplicateIds = [];
  for (const m of markup.matchAll(/\bid="([^"]+)"/g)) {
    const id = m[1];
    if (declaredIds.has(id)) duplicateIds.push(id);
    declaredIds.add(id);
  }
  assert.deepEqual(duplicateIds, [], `Duplicate HTML IDs found: ${duplicateIds.join(', ')}`);

  // Check every literal getElementById('...') exists in markup
  const missingIds = [];
  for (const m of script.matchAll(/getElementById\(\s*['"]([^'"]+)['"]\s*\)/g)) {
    if (!declaredIds.has(m[1])) missingIds.push(m[1]);
  }
  // Check dynamic preset bar & 2-condition filter IDs across all 6 tools
  const presetSuffixes = [
    'presetSelect',
    'presetSaveBtn',
    'presetNewBtn',
    'presetRenameBtn',
    'presetDelBtn',
    'presetNewRow',
    'presetNewName',
    'presetConfirmNewBtn',
    'presetCancelNewBtn',
  ];
  const filterSuffixes = [
    'filterCol',
    'filterOp',
    'filterValue',
    'filterRuleRow',
    'filterValueWrap',
    'addFilter2Btn',
    'filter2Wrap',
    'filter2Col',
    'filter2Op',
    'filter2Value',
    'filter2RuleRow',
    'filter2ValueWrap',
  ];
  for (const prefix of ['gen', 'rv', 'fb', 'cs', 'em', 'col']) {
    for (const suffix of presetSuffixes) {
      const id = `${prefix}-${suffix}`;
      if (!declaredIds.has(id)) missingIds.push(id);
    }
    for (const suffix of filterSuffixes) {
      const id = `${prefix}-${suffix}`;
      if (!declaredIds.has(id)) missingIds.push(id);
    }
  }
  assert.deepEqual(missingIds, [], `Missing HTML IDs referenced by script: ${missingIds.join(', ')}`);

  // Check every literal callBackend('...') exists in Router ACTION_REGISTRY
  const ctx = vm.createContext({});
  for (const file of fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.js'))) {
    vm.runInContext(fs.readFileSync(path.join(SRC_DIR, file), 'utf8'), ctx, { filename: file });
  }
  const registry = vm.runInContext('ACTION_REGISTRY', ctx);
  const unknownActions = [];
  for (const m of script.matchAll(/callBackend\(\s*['"]([^'"]+)['"]/g)) {
    if (!registry[m[1]]) unknownActions.push(m[1]);
  }
  assert.deepEqual(unknownActions, [], `Unknown backend actions called by ToolsSidebar: ${unknownActions.join(', ')}`);

  // Verify CourseConfigManager getSidebarBootstrapData() reads the exact storage keys each manager writes
  const bootCode = fs.readFileSync(path.join(SRC_DIR, 'CourseConfigManager.js'), 'utf8');
  const expectedKeys = [
    'COURSE_DEFAULTS',
    'GENERATOR_SETTINGS',
    'REVIEW_SETTINGS',
    'feedbackSettings',
    'copySheetSettings',
    'emailProgressSettings',
    'collectSettings',
  ];
  for (const key of expectedKeys) {
    assert.ok(bootCode.includes(`'${key}'`), `CourseConfigManager.js bootstrap must reference storage key '${key}'`);
  }
});

test('all modal HTML files have unique DOM IDs and valid getElementById / runAction references', () => {
  const ctx = vm.createContext({});
  for (const file of fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.js'))) {
    vm.runInContext(fs.readFileSync(path.join(SRC_DIR, file), 'utf8'), ctx, { filename: file });
  }
  const registry = vm.runInContext('ACTION_REGISTRY', ctx);
  const modalFiles = [
    'ReviewDeckModal.html',
    'PresetHubModal.html',
    'SheetSyncHubModal.html',
    'EmailPreviewModal.html',
    'StudentProfileModal.html',
    'ToolGuideModal.html',
  ];

  for (const file of modalFiles) {
    const html = fs.readFileSync(path.join(SRC_DIR, file), 'utf8');
    const scriptStart = html.indexOf('<script>');
    assert.ok(scriptStart > 0, `${file} must have a <script> block`);
    const markup = html.slice(0, scriptStart);
    const script = html.slice(scriptStart);

    const declaredIds = new Set();
    const duplicateIds = [];
    for (const m of markup.matchAll(/\bid="([^"]+)"/g)) {
      if (declaredIds.has(m[1])) duplicateIds.push(m[1]);
      declaredIds.add(m[1]);
    }
    // Also collect dynamically created element IDs in script (e.g., el.id = 'deck-emptyBox')
    for (const m of script.matchAll(/\.id\s*=\s*['"]([^'"]+)['"]/g)) {
      declaredIds.add(m[1]);
    }
    assert.deepEqual(duplicateIds, [], `${file} has duplicate IDs: ${duplicateIds.join(', ')}`);

    const missingIds = [];
    for (const m of script.matchAll(/getElementById\(\s*['"]([^'"]+)['"]\s*\)/g)) {
      if (!declaredIds.has(m[1])) missingIds.push(m[1]);
    }
    assert.deepEqual(missingIds, [], `${file} references missing DOM IDs: ${missingIds.join(', ')}`);

    const unknownActions = [];
    for (const m of script.matchAll(/(?:callBackend|runAction)\(\s*['"]([^'"]+)['"]/g)) {
      if (!registry[m[1]]) unknownActions.push(m[1]);
    }
    assert.deepEqual(unknownActions, [], `${file} calls unknown actions: ${unknownActions.join(', ')}`);
  }
});

test('appsscript.json and templates are valid JSON', () => {
  JSON.parse(fs.readFileSync(path.join(SRC_DIR, 'appsscript.json'), 'utf8'));
  JSON.parse(fs.readFileSync(path.join(REPO_ROOT, '.clasp.json.example'), 'utf8'));
  JSON.parse(fs.readFileSync(path.join(REPO_ROOT, '.workbooks.local.json.example'), 'utf8'));
  JSON.parse(fs.readFileSync(path.join(REPO_ROOT, 'jsconfig.json'), 'utf8'));
});

test('attach.mjs --all-from supports batch manifest dry-run with mixed dev and versioned entries', () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'attach-test-'));
  const manifestPath = path.join(tmpDir, 'manifest.json');
  try {
    fs.writeFileSync(
      manifestPath,
      JSON.stringify({
        workbooks: [
          { name: 'Course A', boundScriptId: '1BOUND_SCRIPT_AAA12345', mode: 'dev' },
          { name: 'Template', boundScriptId: '1BOUND_SCRIPT_BBB67890', version: 3 },
        ],
      }),
      'utf8'
    );

    const res = spawnSync(
      process.execPath,
      [
        path.join(REPO_ROOT, 'scripts', 'attach.mjs'),
        '--all-from',
        manifestPath,
        '--library-id',
        '1MOCK_LIBRARY_ID_1234567890',
        '--dry-run',
      ],
      { encoding: 'utf8' }
    );

    assert.equal(res.status, 0, res.stderr);
    assert.ok(res.stdout.includes('DRY RUN: Course A'));
    assert.ok(res.stdout.includes('"developmentMode": true'));
    assert.ok(res.stdout.includes('DRY RUN: Template'));
    assert.ok(res.stdout.includes('"version": "3"'));
    assert.ok(res.stdout.includes('"developmentMode": false'));
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
