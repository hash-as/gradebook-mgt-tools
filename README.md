# Workbook Management Tools

Google Apps Script tools for managing course workbooks in Google Sheets (designed for ungrading and portfolio/workbook-based courses):

- **Weekly Review Round-Trip & SpeedGrader Review Deck (`Review` tab)** — Built for recurring weekly plans & reflections stored on one tab (one row per week) in each student workbook. Configure your `{{Week}}` column patterns once, change just the **Week / Match Label** each week (e.g. `Week 7` → `Week 8`) to auto-match or create separate weekly columns on your master sheet (preserving missed-week formulas), **Pull** multiple cells in one pass, read & write feedback one-by-one in the spacious **Review Deck** modal (with reusable quick-comment chips & optional instant push), and **Push** feedback straight back to the same matched row.
- **Named Task Presets, Preset Manager Hub & Sheet Sync Hub (⚙ Settings)** — Save multiple reusable configurations per tool across all 6 tools, switch tasks in one click, manage/edit/transfer presets across Google Drive `.json` files in the **Preset Manager Hub** modal, and open the **Sheet Sync Hub** modal from **⚙ Settings** to link other course workbooks, filter tabs (`In Both`, `Only Here`, `Only There`, `Ignored`), inspect **Header Diffs**, match **Tab Order & Colors** in either direction (`← Pull Order` / `Push Order →`), and push or pull tabs (including **Push to Multiple Linked Workbooks**) in **Full Tab**, **Headers & Layout Only**, or **Headers, Layout & Formulas (Keep Manual Data)** mode.
- **Shared Template Default, Central Roster Lookup & Header Dropdowns** — Set your Student Template Workbook and an optional **Central Roster Sheet** (e.g. `Student Info` holding Name, Email, Workbook ID/URL, Section, GitHub) once in **⚙ Course Defaults**. Activity sheets then only need a single validated **Name** column — Email, Feedback, Copy, Collect, and Calendar Bookings automatically resolve emails, workbook IDs/URLs, and `{{Roster:Column}}` placeholders from your Central Roster, while still supporting per-sheet columns everywhere.
- **Workbook Generator & Sharing** — Generate individual student Google Spreadsheets from a template into a target Drive folder (scoped to your course workbook's folder by default), apply custom cell mappings (`A1` or `SheetName!A1`), log clickable workbook links back to your roster, filter with **"Only If"** or **Selected rows only**, and optionally **auto-share immediately after generating** (or share separately as Editor, Commenter, or Viewer) with live progress, Stop, and one-click **Retry Failed** controls.
- **Push Feedback** — Push one or multiple columns per student in a single workbook open (matching by Sheet GID or Sheet Name, Match Col + optional Match Label override, or fixed cells like `B2`) with **Overwrite / Append with date (`[MM/dd]`) / Skip if non-empty** modes, **"Push Only If"** row filter, **Selected rows only**, clickable RichText link preservation + text wrapping, optional student-sheet Date Updated stamp, richer student-name preview, live progress, and Retry Failed.
- **Copy Sheet to Student Workbooks** — Copy or cleanly overwrite one or **multiple template tabs in a single workbook open** (clearing stale rules/filters/bandings and syncing dimensions, layout, frozen panes, tab color, conditional formatting, filters, hidden rows/columns, and protections), optionally **move copied tabs to the front (`Position 1`)**, filter with **"Copy Only If"** or **Selected rows only**, and track **Date Copied** to skip already-copied students on late-add re-runs.
- **Email Progress Summary** — Email formatted HTML summaries or personalized cell-based notes to students via Gmail (saved in your Sent folder, or optionally saved as Gmail Drafts, with optional **CC** and **Reply-To**) with:
  - **Zero, one, or multiple collapsible Table Sections** (e.g., separate titled *Homework* and *Checkpoints* tables, or one combined sectioned table) with separator-based multi-column grouping (`HW1 - % Complete` + `HW1 - Notes` → one row for `HW1`)
  - **No-table / cell-content emails & Markdown** via the `+ Insert column...` picker (`{{Column Name}}` in Subject & Message), Markdown formatting (`**bold**`, `*italic*`, `[links](https://...)`, headings, lists, quotes, `` `code` ``), optional shaded callout boxes for standalone cell blocks, and blank-cell skip safety
  - **"Send Only If" 2-condition `AND` filter & Selected rows only** — filter on one or two conditions (e.g. `Need to Meet is Yes` **AND** `Booking Col is blank`), or run on highlighted rows only
  - Preferred-name extraction from `(...)` or `/` (pronoun-safe) and formatted RFC 5322 Gmail `To` display names
  - Optional status/percentage highlight badges (built-in or custom rules) and direct Action Button (from student column URL/ID or fixed URL)
  - **Follow-up Reply mode & Daily Auto-Reminders** — Find each student's most recent prior sent email matching a subject/keyword within a search window and reply directly inside the same Gmail thread (using Gmail Advanced Service with `threadId`, `In-Reply-To`, and `References`) with your full Minimal/Card email styling, stacking auto-numbered compact timestamps (`Reminder 1: 1/1 9:12 AM`, `Reminder 2: ...`) in **Date Sent Col**; optionally schedule saved Email presets (with optional **Calendar Bookings** pre-sync) to run once per day automatically with **Max Reminders**, **Stop Date**, **Weekdays only**, **Auto-stop when 0 remain**, **`Test Run (Dry Run)`**, and a consolidated **Daily Summary Email** to you
  - Interactive in-Sheets HTML Email Preview modal (showing To, CC, Reply-To, Subject) with **"Send Test for This Student"**, random-student test copy, Draft vs. Sent tracking, and live quota refresh
- **Collect (Student Workbooks, Health Check & Calendar Bookings)** — Two modes in one tab (both supporting **"Check Only If"** and **Selected rows only**):
  - **Workbooks**: Pull **one or multiple cells/rows in a single workbook open** (reflections, self-assessments, revision requests), pull Drive **Last Modified** timestamps, or run a **Workbook Health Check** (verifying link validity, student Drive access, and flagging workbooks inactive for *N* days).
  - **Calendar Bookings**: Scan your primary Google Calendar for Bookable Schedule appointments matching a title prefix/keyword (e.g. `EoS Check In`) in a date range, write each student's latest slot (with `(+N)` + cell note listing all slots for multiple bookings, unambiguous name fallback for personal emails, and clearing canceled/unbooked rows), and jump straight to the **Email** tab pre-filtered to unbooked students in 1 click.
- **Student 360° Profile Modal** — Click the person icon in the sidebar top bar to pull everything recorded about a single student across selected tabs of your master course workbook (auto-detecting the active row's student), with tab checkboxes, blank-field and text filters, multi-row log support, RichText link preservation, one-click **Go to row ↗**, **Open Workbook ↗**, **Copy Summary**, and **Export PDF**.
- **Quick Start Launcher, `?` Tool Cheat Sheet & Self-Documenting Tabs** — Click the **Home** icon in the top bar for a task-first launcher (*"What do you want to do?"* + 1-click launch for all saved presets across tools), click **`?`** for a 1-page visual cheat sheet comparing every tool and common semester recipes, and use in-tab *"When to use this"* step guides, **Compact Ready-to-Run** preset mode, and live plain-English preflight summaries above every action button.
- **Extensible Unified Sidebar** — All tools live in one tabbed **Workbook Tools** sidebar backed by a single `runAction()` dispatcher, so adding new features only requires pushing the library.

---

## Architecture

This repository uses a **Standalone Apps Script Library + Set-and-Forget Thin Wrapper** pattern:

- **`src/`** — Core standalone Apps Script library (`Utils.js`, `CourseConfigManager.js`, `PresetManager.js`, `CalendarManager.js`, `ScheduleManager.js`, `SheetSyncManager.js`, `Router.js`, `*Manager.js`, `ToolsSidebar.html`, `EmailPreviewModal.html`, `PresetHubModal.html`, `SheetSyncHubModal.html`), developed locally and pushed directly via [`clasp`](https://github.com/google/clasp).
- **`wrapper/`** — A permanent ~15-line bound script (`Code.js`) and manifest template attached once to each course workbook. It creates the **Workbook Tools → Open Tools Panel** menu and delegates all actions through `WorkbookLib.runAction()`.
- **`scripts/attach.mjs`** — One-command CLI to attach the wrapper to any existing spreadsheet, update an existing bound script, batch-update multiple workbooks from a local manifest, or generate a brand-new pre-wired template sheet.
- **`tests/`** — Automated Node (`node:test`) unit & syntax tests (also run automatically via GitHub Actions CI).

---

## Adding to a Course Workbook Spreadsheet

### Option A: One-Click Template Copy (Easiest for New Semesters)
Start a new course workbook pre-wired with **Workbook Tools** (pinned to Library v79):

- **Make a copy:** https://docs.google.com/spreadsheets/d/1xqCC0nzxvQ7SKAVyfAV7H_vDeJsnpzDYNPuQup0LQYA/copy

*(Note for sharing publicly: make sure both the template spreadsheet and the standalone Apps Script library project have Google Drive sharing set to **"Anyone with the link can View"**, or self-host your own library copy using the steps below.)*

To generate your own pre-wired template spreadsheet from this repo:

```bash
npm run create-sheet -- --title "Workbook Template" --version 79
```

### Option B: One-Command Attach (or Batch Upgrade Multiple Workbooks)
Once local development is set up (`npm install` and `npm run login`), attach the wrapper + library to any spreadsheet in one command:

```bash
npm run attach -- "https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit"
```

Or batch-update multiple course workbooks at once using a local gitignored manifest:

```bash
cp .workbooks.local.json.example .workbooks.local.json
# Add your workbook script/spreadsheet IDs to .workbooks.local.json
npm run attach:all -- --dry-run
npm run attach:all
```

Useful options:
- `--dev` (default): Links the library in development mode (`HEAD`) so every `npm run push` takes effect immediately in your own workbooks.
- `--version <N>`: Pins the spreadsheet to an immutable library version (required for other users who have View-only access to the library).
- `--update <BOUND_SCRIPT_ID>`: Upgrades an existing bound script instead of creating a new one.
- `--all-from <MANIFEST_JSON>`: Batch-attaches or updates every entry listed in a JSON manifest.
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
npm run version -- "v3.1 - Describe release changes"
```

## Privacy & Security
- `.clasp.json` (your personal Script ID), `.clasprc.json` (OAuth credentials), and `.workbooks.local.json` (your personal workbook manifest) are listed in `.gitignore` and never committed to GitHub.
- All workbook-specific settings (Course Defaults, template IDs, column mappings, email templates) are stored per spreadsheet in `PropertiesService.getDocumentProperties()` rather than hardcoded in `src/`.

## License
MIT — see [LICENSE](LICENSE).
