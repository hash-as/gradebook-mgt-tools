import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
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

test('all embedded <script> blocks in src/*.html have valid JavaScript syntax', () => {
  const htmlFiles = fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.html'));
  assert.ok(htmlFiles.length > 0);

  for (const file of htmlFiles) {
    const html = fs.readFileSync(path.join(SRC_DIR, file), 'utf8');
    const matches = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
    assert.ok(matches.length > 0, `${file} should contain a <script> block`);

    matches.forEach((m, idx) => {
      // Replace Apps Script HTML template expressions (<?!= ... ?>, <?= ... ?>) with valid literals
      const sanitized = m[1].replace(/<\?(?:!=|=)\s*[^?]+\?>/g, 'null');
      assert.doesNotThrow(
        () => new vm.Script(sanitized, { filename: `${file}#script${idx}` }),
        `Syntax error in ${file}`
      );
    });
  }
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

test('appsscript.json and templates are valid JSON', () => {
  JSON.parse(fs.readFileSync(path.join(SRC_DIR, 'appsscript.json'), 'utf8'));
  JSON.parse(fs.readFileSync(path.join(REPO_ROOT, '.clasp.json.example'), 'utf8'));
  JSON.parse(fs.readFileSync(path.join(REPO_ROOT, 'jsconfig.json'), 'utf8'));
});
