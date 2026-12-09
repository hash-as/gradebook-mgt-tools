# Workbook Management Tools

Google Apps Script tools for managing course workbooks in Google Sheets (designed for ungrading and portfolio/workbook-based courses):

- **Workbook Generator & Sharing** — Generate individual student Google Spreadsheets from a template into a target Drive folder (scoped to your course workbook's folder by default), apply custom cell mappings (`A1` or `SheetName!A1`), log clickable workbook links back to your roster, and share workbooks as Editor, Commenter, or Viewer with live progress & Stop controls.
- **Push Feedback** — Push per-student feedback into each student's workbook (matching by Sheet GID or Sheet Name, auto-detecting assignment rows or targeting an explicit cell) with configurable header rows, skip-already-pushed safety, and live progress.
- **Copy Sheet to Student Workbooks** — Copy or cleanly overwrite an entire template tab (preserving dimensions, layout, frozen panes, hidden rows/columns, and range/sheet protections) across student workbooks row-by-row with live progress & Stop controls.
- **Email Progress Summary** — Email formatted HTML progress summary tables to students via Gmail (saved in your Sent folder, or optionally saved as Gmail Drafts) with:
  - Interactive header-row column checkboxes and separator-based multi-column grouping (e.g. `HW1 - % Complete` + `HW1 - Notes` → one row for `HW1`)
  - Preferred-name extraction from `(...)` or `/` (pronoun-safe) and formatted Gmail `To` display names
  - Optional direct *"Open Your Course Workbook"* button inside each email
  - Interactive in-Sheets HTML Email Preview modal + random-student test copy + Date Sent logging
- **Extensible Unified Sidebar** — All tools live in one tabbed **Workbook Tools** sidebar backed by a single `runAction()` dispatcher, so adding new features only requires pushing the library.

---

## Architecture

This repository uses a **Standalone Apps Script Library + Set-and-Forget Thin Wrapper** pattern:

- **`src/`** — Core standalone Apps Script library (`Utils.js`, `Router.js`, `*Manager.js`, `ToolsSidebar.html`, `EmailPreviewModal.html`), developed locally and pushed directly via [`clasp`](https://github.com/google/clasp).
- **`wrapper/`** — A permanent ~15-line bound script (`Code.js`) and manifest template attached once to each course workbook. It creates the **Workbook Tools → Open Tools Panel** menu and delegates all actions through `WorkbookLib.runAction()`.
- **`scripts/attach.mjs`** — One-command CLI to attach the wrapper to any existing spreadsheet, update an existing bound script, or generate a brand-new pre-wired template sheet.
- **`tests/`** — Automated Node (`node:test`) unit & syntax tests verifying utilities, name parsing, email table grouping, HTML rendering, and router action bindings.

---

## Adding to a Course Workbook Spreadsheet

### Option A: One-Click Template Copy (Easiest for New Semesters)
Start a new course workbook pre-wired with **Workbook Tools** (pinned to Library v2):

- **Make a copy:** https://docs.google.com/spreadsheets/d/1xqCC0nzxvQ7SKAVyfAV7H_vDeJsnpzDYNPuQup0LQYA/copy

*(Note for sharing publicly: make sure both the template spreadsheet and the standalone Apps Script library project have Google Drive sharing set to **"Anyone with the link can View"**, or self-host your own library copy using the steps below.)*

To generate your own pre-wired template spreadsheet from this repo:

```bash
npm run create-sheet -- --title "Workbook Template" --version 2
```

### Option B: One-Command Attach to Any Existing Spreadsheet
Once local development is set up (`npm install` and `npm run login`), attach the wrapper + library to any spreadsheet in one command:

```bash
npm run attach -- "https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit"
```

Useful options:
- `--dev` (default): Links the library in development mode (`HEAD`) so every `npm run push` takes effect immediately in your own workbooks.
- `--version <N>`: Pins the spreadsheet to an immutable library version (required for other users who have View-only access to the library).
- `--update <BOUND_SCRIPT_ID>`: Upgrades an existing bound script instead of creating a new one.
- `--library-id <SCRIPT_ID>`: Overrides the `scriptId` from `.clasp.json`.
- `--title "<NAME>"`: Customizes the bound Apps Script project name (default: `Workbook Tools Wrapper`).
- `--timezone "<IANA_TZ>"`: Sets the bound script timezone (default: local timezone).
- `--dry-run`: Previews the generated manifest without calling `clasp`.

### Option C: Manual Setup in Google Sheets
1. Open your spreadsheet and go to **Extensions → Apps Script**.
2. Click **Libraries (+)**, enter your Library Script ID, set the Identifier to **`WorkbookLib`**, choose a version (or Development mode), and click **Add**.
3. Replace `Code.gs` with the contents of [wrapper/Code.js](wrapper/Code.js) and save.
4. Reload the spreadsheet to see the **Workbook Tools** menu.

---

## Local Development Setup

### Prerequisites
1. [Node.js](https://nodejs.org/) (v20+)
2. Enable the **Google Apps Script API** once at https://script.google.com/home/usersettings

### First-Time Setup
```bash
# 1. Install dependencies (clasp + Apps Script type definitions)
npm install

# 2. Authenticate clasp with your Google account
npm run login

# 3. Create your personal .clasp.json (gitignored) from the example
cp .clasp.json.example .clasp.json
# Edit .clasp.json and paste your standalone library's Script ID

# 4. Pull the library code into src/
npm run pull
```

### Day-to-Day Workflow
```bash
# Run unit & syntax tests locally before pushing
npm test

# Pull latest changes from Apps Script (if edited in the web UI)
npm run pull

# Push local changes in src/ directly to your standalone Apps Script library
npm run push

# Create a numbered library release snapshot
npm run version -- "v2.1 - Describe release changes"
```

## Privacy & Security
- `.clasp.json` (your personal Script ID) and `.clasprc.json` (OAuth credentials) are listed in `.gitignore` and never committed to GitHub.
- All workbook-specific settings (template IDs, column mappings, email templates) are stored per spreadsheet in `PropertiesService.getDocumentProperties()` rather than hardcoded in `src/`.
