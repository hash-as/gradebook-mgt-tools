/**
 * Thin bound wrapper ("shell code") for Workbook Management Tools.
 *
 * Attach this once to any course workbook spreadsheet (automatically via `npm run attach`
 * or by copying the Workbook Template spreadsheet).
 *
 * Because all UI and actions live inside the standalone `WorkbookLib` library
 * and are dispatched through `runAction()`, you never need to edit this file
 * when new tools or features are added to the library.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Workbook Tools')
    .addItem('Open Tools Panel', 'openToolsPanel')
    .addToUi();
}

function openToolsPanel() {
  WorkbookLib.showSidebar();
}

/**
 * Universal dispatcher called from the sidebar UI via `google.script.run.runAction(...)`.
 *
 * @param {string} action - Action identifier registered in WorkbookLib.
 * @param {Object} [payload] - Optional arguments passed from the sidebar UI.
 * @returns {*} Result returned to the sidebar success handler.
 */
function runAction(action, payload) {
  return WorkbookLib.runAction(action, payload);
}

/**
 * Time-driven trigger entry point for scheduled daily auto-reminders.
 */
function runScheduledReminders() {
  return WorkbookLib.runAction('runScheduledReminders');
}
