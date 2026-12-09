#!/usr/bin/env node
/**
 * Attaches the thin Workbook Tools wrapper script + library manifest to:
 *   1. An existing Google Spreadsheet (`npm run attach -- <SHEET_URL_OR_ID>`)
 *   2. A brand-new Google Spreadsheet (`npm run create-sheet -- --title "Workbook Template"`)
 *   3. An existing bound Apps Script (`npm run attach -- --update <BOUND_SCRIPT_ID>`)
 */

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const REPO_ROOT = path.resolve(__dirname, '..');
const CLASP_ENTRY = path.join(REPO_ROOT, 'node_modules', '@google', 'clasp', 'build', 'src', 'index.js');
const WRAPPER_DIR = path.join(REPO_ROOT, 'wrapper');
const WRAPPER_CODE_PATH = path.join(WRAPPER_DIR, 'Code.js');
const WRAPPER_MANIFEST_TEMPLATE = path.join(WRAPPER_DIR, 'appsscript.json.template');
const REPO_CLASP_JSON = path.join(REPO_ROOT, '.clasp.json');

function printHelp() {
  console.log(`
Workbook Management Tools — Spreadsheet Attach CLI

Usage:
  npm run attach -- <SPREADSHEET_URL_OR_ID> [options]
  npm run create-sheet -- [--title "Workbook Template"] [options]
  npm run attach -- --update <BOUND_SCRIPT_ID> [options]

Options:
  --new                      Create a new Google Sheet pre-wired with the wrapper & library
  --update <scriptId>        Overwrite an existing bound Apps Script project
  --library-id <scriptId>    Standalone library Script ID (default: scriptId in .clasp.json)
  --version <number>         Pin to a specific library version (sets developmentMode: false)
  --dev                      Use library HEAD in development mode (default if --version omitted)
  --title <name>             Title for the bound script or newly created spreadsheet
  --timezone <iana-tz>       Manifest timezone (default: local timezone)
  --dry-run                  Print generated manifest and planned commands without calling clasp
  -h, --help                 Show this help message
`.trim());
}

function parseArgs(argv) {
  const opts = {
    target: null,
    createNew: false,
    updateScriptId: null,
    libraryId: null,
    version: null,
    devMode: true,
    title: null,
    timezone: Intl.DateTimeFormat().resolvedOptions().timeZone || 'America/Chicago',
    dryRun: false,
    help: false,
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '-h' || arg === '--help') {
      opts.help = true;
    } else if (arg === '--new') {
      opts.createNew = true;
    } else if (arg === '--dev') {
      opts.devMode = true;
      opts.version = null;
    } else if (arg === '--dry-run') {
      opts.dryRun = true;
    } else if (arg === '--update') {
      opts.updateScriptId = requireValue(argv, ++i, '--update');
    } else if (arg === '--library-id') {
      opts.libraryId = requireValue(argv, ++i, '--library-id');
    } else if (arg === '--version') {
      opts.version = requireValue(argv, ++i, '--version');
      opts.devMode = false;
    } else if (arg === '--title') {
      opts.title = requireValue(argv, ++i, '--title');
    } else if (arg === '--timezone') {
      opts.timezone = requireValue(argv, ++i, '--timezone');
    } else if (arg.startsWith('-')) {
      fail(`Unknown option: ${arg}`);
    } else if (!opts.target) {
      opts.target = arg;
    } else {
      fail(`Unexpected extra argument: ${arg}`);
    }
  }

  return opts;
}

function requireValue(argv, index, flag) {
  if (index >= argv.length || argv[index].startsWith('-')) {
    fail(`Missing value for ${flag}`);
  }
  return argv[index];
}

function fail(message) {
  console.error(`Error: ${message}`);
  process.exit(1);
}

function extractDriveId(input) {
  const trimmed = input.trim();
  const sheetMatch = trimmed.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9_-]+)/);
  if (sheetMatch) return sheetMatch[1];

  const scriptMatch = trimmed.match(/\/(?:projects|d)\/([a-zA-Z0-9_-]+)/);
  if (scriptMatch) return scriptMatch[1];

  const queryMatch = trimmed.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (queryMatch) return queryMatch[1];

  if (/^[a-zA-Z0-9_-]{15,}$/.test(trimmed)) {
    return trimmed;
  }

  fail(`Could not extract a valid Google Spreadsheet/Script ID from: "${input}"`);
}

function resolveLibraryId(explicitId) {
  if (explicitId) {
    return extractDriveId(explicitId);
  }
  if (!fs.existsSync(REPO_CLASP_JSON)) {
    fail(
      'No .clasp.json found in repository root and no --library-id provided.\n' +
        'Copy .clasp.json.example to .clasp.json and add your standalone library Script ID, or pass --library-id <ID>.'
    );
  }
  const parsed = JSON.parse(fs.readFileSync(REPO_CLASP_JSON, 'utf8'));
  if (!parsed.scriptId || parsed.scriptId === 'YOUR_STANDALONE_LIBRARY_SCRIPT_ID') {
    fail('.clasp.json does not contain a valid standalone library scriptId.');
  }
  return parsed.scriptId;
}

function renderManifest({ libraryId, version, devMode, timezone }) {
  const template = fs.readFileSync(WRAPPER_MANIFEST_TEMPLATE, 'utf8');
  const rendered = template
    .replace('{{TIMEZONE}}', timezone)
    .replace('{{LIBRARY_ID}}', libraryId)
    .replace('{{LIBRARY_VERSION}}', devMode ? '0' : String(version))
    .replace('{{DEV_MODE}}', devMode ? 'true' : 'false');

  // Validate JSON before pushing
  JSON.parse(rendered);
  return rendered;
}

function runClasp(args, cwd, { captureJson = false } = {}) {
  if (!fs.existsSync(CLASP_ENTRY)) {
    fail('clasp is not installed. Run `npm install` first.');
  }
  const result = spawnSync(process.execPath, [CLASP_ENTRY, ...args], {
    cwd,
    encoding: 'utf8',
    stdio: captureJson ? ['inherit', 'pipe', 'pipe'] : 'inherit',
  });

  if (result.error) {
    fail(`Failed to run clasp: ${result.error.message}`);
  }
  if (result.status !== 0) {
    if (captureJson) {
      if (result.stdout) console.error(result.stdout);
      if (result.stderr) console.error(result.stderr);
    }
    fail(`clasp exited with status ${result.status}`);
  }

  if (captureJson) {
    const raw = (result.stdout || '').trim();
    const jsonStart = raw.indexOf('{');
    if (jsonStart === -1) {
      fail(`Expected JSON output from clasp, got:\n${raw}`);
    }
    return JSON.parse(raw.slice(jsonStart));
  }
  return null;
}

function writeWrapperFiles(dir, manifestContent) {
  // Remove any default starter .js / .gs files created by Apps Script
  for (const entry of fs.readdirSync(dir)) {
    if (entry.endsWith('.js') || entry.endsWith('.gs')) {
      fs.unlinkSync(path.join(dir, entry));
    }
  }
  fs.copyFileSync(WRAPPER_CODE_PATH, path.join(dir, 'Code.js'));
  fs.writeFileSync(path.join(dir, 'appsscript.json'), manifestContent, 'utf8');
}

function main() {
  const opts = parseArgs(process.argv.slice(2));

  if (opts.help) {
    printHelp();
    return;
  }

  const modeCount =
    Number(opts.createNew) + Number(Boolean(opts.updateScriptId)) + Number(Boolean(opts.target));

  if (modeCount === 0) {
    printHelp();
    process.exit(1);
  }
  if (modeCount > 1) {
    fail('Specify only one of: <SPREADSHEET_URL_OR_ID>, --new, or --update <BOUND_SCRIPT_ID>.');
  }

  if (!opts.devMode && (!opts.version || !/^\d+$/.test(String(opts.version)))) {
    fail('--version must be a positive integer (e.g. --version 1).');
  }

  const libraryId = resolveLibraryId(opts.libraryId);
  const manifestContent = renderManifest({
    libraryId,
    version: opts.version,
    devMode: opts.devMode,
    timezone: opts.timezone,
  });

  const modeLabel = opts.devMode ? 'Development (HEAD)' : `Version ${opts.version}`;

  if (opts.dryRun) {
    console.log('--- DRY RUN ---');
    if (opts.createNew) {
      console.log(`Mode:      Create new Google Sheet ("${opts.title || 'Workbook Template'}")`);
    } else if (opts.updateScriptId) {
      console.log(`Mode:      Update bound script (${extractDriveId(opts.updateScriptId)})`);
    } else {
      console.log(`Mode:      Attach to existing spreadsheet (${extractDriveId(opts.target)})`);
    }
    console.log(`Library:   ${libraryId} (${modeLabel})`);
    console.log('\nGenerated appsscript.json:');
    console.log(manifestContent.trim());
    return;
  }

  // Resolve realpath (handles Windows 8.3 short paths like USER~1 and macOS /var -> /private/var)
  const tempDir = fs.realpathSync.native(
    fs.mkdtempSync(path.join(os.tmpdir(), 'workbook-attach-'))
  );
  const claspConfigPath = path.join(tempDir, '.clasp.json');

  try {
    let boundScriptId;
    let spreadsheetId;

    if (opts.createNew) {
      const title = opts.title || 'Workbook Template';
      console.log(`Creating new Google Sheet "${title}" with bound wrapper script...`);
      const created = runClasp(
        ['-P', tempDir, '--json', 'create', '--type', 'sheets', '--title', title],
        tempDir,
        { captureJson: true }
      );
      boundScriptId = created.scriptId;
      spreadsheetId = created.parentId;
    } else if (opts.updateScriptId) {
      boundScriptId = extractDriveId(opts.updateScriptId);
      console.log(`Updating existing bound Apps Script (${boundScriptId})...`);
      fs.writeFileSync(claspConfigPath, JSON.stringify({ scriptId: boundScriptId }, null, 2), 'utf8');
    } else {
      spreadsheetId = extractDriveId(opts.target);
      const title = opts.title || 'Workbook Tools Wrapper';
      console.log(`Creating bound Apps Script "${title}" inside spreadsheet ${spreadsheetId}...`);
      const created = runClasp(
        ['-P', tempDir, '--json', 'create', '--parentId', spreadsheetId, '--title', title],
        tempDir,
        { captureJson: true }
      );
      boundScriptId = created.scriptId;
    }

    writeWrapperFiles(tempDir, manifestContent);
    console.log(`Pushing wrapper Code.js and manifest (${modeLabel})...`);
    runClasp(['-P', claspConfigPath, 'push', '--force'], tempDir);

    console.log('\nSuccess!');
    if (spreadsheetId) {
      console.log(`  Spreadsheet:   https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`);
      if (opts.createNew) {
        console.log(`  Template URL:  https://docs.google.com/spreadsheets/d/${spreadsheetId}/copy`);
      }
    }
    console.log(`  Bound Script:  https://script.google.com/d/${boundScriptId}/edit`);
    console.log(`  Library Link:  ${libraryId} (${modeLabel})`);
    console.log('\nReload the Google Sheet to see the "Workbook Tools" menu.');
  } finally {
    fs.rmSync(tempDir, { recursive: true, force: true });
  }
}

main();
