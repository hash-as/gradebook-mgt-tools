# Workbook Management Tools — Project Rules

## Terminology & Privacy
- Always use **"workbook"** (never "gradebook") in user-facing UI, comments, docs, and responses (keep the GitHub repo URL `hash-as/gradebook-mgt-tools`).
- Never commit `.clasp.json`, `.clasprc.json`, or `.workbooks.local.json`.

## UI & Architecture Invariants
- Keep **Sheet Sync Hub** exclusively inside **⚙ Settings** (never as a top-level tab).
- Keep the 3 legacy sidebar files (`GeneratorSidebar.html`, `FeedbackSidebar.html`, `CopySheetSidebar.html`) intact for backwards compatibility.
- Keep **Central Roster Lookup** (`ROSTER_COL_SENTINEL_` / `'__ROSTER__'`) optional so per-sheet Email and Workbook columns continue working untouched.
- Tools with 2-mode toggles (**Review**, **Pull**, **Email**) must place the preset bar **under** the sub-mode toggle and isolate active preset state, dirty checks, and name-collision checks per sub-mode.
- Keep Quick Comments preserving leading and trailing spaces verbatim.

## Apps Script & Codebase Guardrails
- `fetchSheetColumnsCached()` returns `{ colIndex, colLetter, header }`: always read **`colLetter`** (never `letter`), and validate explicit column letters with `/^[A-Z]{1,3}$/`.
- `readColumnIds_(sheet, startRow, numRows, colIdx, preloadedDisplayRows)` and `readColumnUrls_` take **`numRows` BEFORE `colIdx`**. Always test with ≥ 3 rows so `numRows !== colIdx`.
- Any new tool added to `ToolsSidebar.html` must include all 9 standard preset-bar IDs (`presetNewName`, `presetConfirmNewBtn`, `presetCancelNewBtn`, etc.) and all 12 standard 2-condition filter IDs (`filterRuleRow`, `filterValueWrap`, etc.), and register its prefix in `tests/syntax.test.mjs`.
- True in-thread Gmail follow-ups when the instructor sent the last message require **Gmail Advanced Service (`Gmail` v1)** with `threadId`, `In-Reply-To`, `References`, and `To: Student` — never `thread.reply()` (which replies to the instructor).
- Avoid per-row Apps Script RPC loops across `1..maxRows` (1,000 empty rows): bound scans to used rows, batch `setColumnWidths`/`setRowHeights`, unfreeze rows/cols before `deleteRows`/`deleteColumns`, and chunk multi-student operations (4 students/call).
