---
name: deploy-workbook-tools
description: >-
  Run tests, push the standalone Apps Script library via clasp, publish a new
  version, upgrade the Master Workbook Template, and push to GitHub. Use when
  deploying changes in the gradebook-mgt-tools repository.
---

# Deploy Workbook Tools

Follow these steps in order after code changes are complete:

1. **Bump version references in `README.md`** to the next library version `<N>`.
2. **Run the full test suite**:
   ```bash
   npm test
   ```
   Fix all syntax, DOM-ID, Router, and unit test failures before pushing.
3. **Push to the standalone Apps Script library**:
   - Normal code/HTML edits: `npm run push`
   - If `src/appsscript.json` was modified: use **`npx clasp push --force`** (standard `clasp push` silently prints `Skipping push.` in non-interactive shells when the manifest changes).
4. **Publish a numbered library version**:
   ```bash
   npm run version -- "vX.Y - <concise description>"
   ```
5. **Upgrade the Master Workbook Template** to the new version `<N>`:
   ```bash
   npm run attach -- --update 1YDG1trb28YDd-FQzqpY-J8P5JDyeSc7G6uma71FQvyFb7cGPpd6wu-k6 --version <N>
   ```
6. **Commit & push to GitHub `main`** (never stage `.clasp.json`, `.clasprc.json`, or `.workbooks.local.json`).
7. **Tell the user how to test in their dev-mode Test Workbook**:
   - Modal HTML changed → close & reopen that modal.
   - `ToolsSidebar.html` changed → close & reopen the sidebar (`×` → **Workbook Tools → Open Tools Panel**).
   - Backend `.js` only → takes effect immediately on the next click.
