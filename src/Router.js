/**
 * Unified sidebar entrypoint and universal action router for WorkbookLib.
 *
 * Pair this with the thin bound wrapper (`wrapper/Code.js`):
 *   - `WorkbookLib.showSidebar()` opens the tabbed ToolsSidebar panel.
 *   - `WorkbookLib.runAction(action, payload)` dispatches all client requests.
 *
 * To add a new tool in the future:
 *   1. Add the backend functions in a new `src/*Manager.js` file.
 *   2. Register the action names in `ACTION_REGISTRY` below.
 *   3. Add a tab section in `src/ToolsSidebar.html`.
 *   4. Run `npm run push` — no bound spreadsheet scripts need to be edited.
 */

/**
 * Registry of all actions callable from `ToolsSidebar.html` via `runAction()`.
 * Each handler receives the optional `payload` argument from the sidebar.
 */
const ACTION_REGISTRY = {
  // Shared
  getSheetInfo: () => getSheetInfo(),
  getCourseDefaults: () => getCourseDefaults(),
  saveCourseDefaults: (payload) => saveCourseDefaults(payload),
  getSheetHeaders: (payload) => getSheetHeaders(payload),
  getSidebarBootstrapData: () => getSidebarBootstrapData(),
  getRunHistory: () => getRunHistory(),
  logRunHistoryEntry: (payload) => logRunHistoryEntry(payload),
  clearRunHistory: () => clearRunHistory(),
  showToolGuideModal: () => showToolGuideModal(),

  // Named Presets (PresetManager.js)
  getAllToolPresets: () => getAllToolPresets(),
  getPresetAutoSyncSetting: () => getPresetAutoSyncSetting(),
  setPresetAutoSyncSetting: (payload) => setPresetAutoSyncSetting(payload),
  saveToolPreset: (payload) => saveToolPreset(payload),
  renameToolPreset: (payload) => renameToolPreset(payload),
  setActiveToolPreset: (payload) => setActiveToolPreset(payload),
  deleteToolPreset: (payload) => deleteToolPreset(payload),
  listDrivePresetFiles: () => listDrivePresetFiles(),
  selectDrivePresetFile: (payload) => selectDrivePresetFile(payload),
  createDrivePresetFile: (payload) => createDrivePresetFile(payload),
  getPresetHubData: () => getPresetHubData(),
  updatePresetConfig: (payload) => updatePresetConfig(payload),
  showPresetHubModal: () => showPresetHubModal(),
  getDrivePresetsSummary: () => getDrivePresetsSummary(),
  deleteDrivePreset: (payload) => deleteDrivePreset(payload),
  savePresetsToDrive: (payload) => savePresetsToDrive(payload),
  loadPresetsFromDrive: (payload) => loadPresetsFromDrive(payload),
  exportAllToolPresets: () => exportAllToolPresets(),
  importAllToolPresets: (payload) => importAllToolPresets(payload),
  getPropertiesStorageUsage: () => getPropertiesStorageUsage(),

  // Workbook Generator & Sharing (GeneratorManager.js)
  getSettings: () => getSettings(),
  saveSettings: (payload) => saveSettings(payload),
  scanGenerateTargets: (payload) => scanGenerateTargets(payload),
  prepareGenerateFolder: (payload) => prepareGenerateFolder(payload),
  previewGenerate: (payload) => previewGenerate(payload),
  generateSingleWorkbook: (payload) => generateSingleWorkbook(payload),
  generateWorkbookChunk: (payload) => generateWorkbookChunk(payload),
  generateWorkbooks: (payload) => generateWorkbooks(payload),
  scanShareTargets: (payload) => scanShareTargets(payload),
  previewShare: (payload) => previewShare(payload),
  shareSingleWorkbook: (payload) => shareSingleWorkbook(payload),
  shareWorkbookChunk: (payload) => shareWorkbookChunk(payload),
  shareWorkbooks: (payload) => shareWorkbooks(payload),

  // Push Feedback (FeedbackManager.js)
  getSavedFeedbackSettings: () => getSavedFeedbackSettings(),
  saveFeedbackSettings: (payload) => saveFeedbackSettings(payload),
  previewFeedbackPush: (payload) => previewFeedbackPush(payload),
  runFeedbackPush: (payload) => runFeedbackPush(payload),
  runFeedbackPushChunk: (payload) => runFeedbackPushChunk(payload),

  // Copy Sheet to Student Workbooks (SheetCopyManager.js)
  getSavedCopySheetSettings: () => getSavedCopySheetSettings(),
  saveCopySheetSettings: (payload) => saveCopySheetSettings(payload),
  getTemplateSheetDetails: (payload) => getTemplateSheetDetails(payload),
  previewStudentsToAffect: (payload) => previewStudentsToAffect(payload),
  copyTemplateSheetToSingleStudent: (payload) => copyTemplateSheetToSingleStudent(payload),
  copyTemplateSheetToStudentChunk: (payload) => copyTemplateSheetToStudentChunk(payload),
  copyTemplateSheetToStudents: (payload) => copyTemplateSheetToStudents(payload),

  // Email Progress Summary (EmailManager.js)
  getSavedEmailSettings: () => getSavedEmailSettings(),
  saveEmailSettings: (payload) => saveEmailSettings(payload),
  getEmailSheetColumns: (payload) => getEmailSheetColumns(payload),
  getEmailQuota: () => getEmailQuota(),
  previewProgressEmails: (payload) => previewProgressEmails(payload),
  showEmailPreviewModal: (payload) => showEmailPreviewModal(payload),
  sendTestProgressEmail: (payload) => sendTestProgressEmail(payload),
  sendSingleProgressEmail: (payload) => sendSingleProgressEmail(payload),
  sendProgressEmailChunk: (payload) => sendProgressEmailChunk(payload),

  // Collect / Reverse-Sync from Student Workbooks (CollectManager.js)
  getSavedCollectSettings: () => getSavedCollectSettings(),
  saveCollectSettings: (payload) => saveCollectSettings(payload),
  previewCollectTargets: (payload) => previewCollectTargets(payload),
  collectFromSingleStudent: (payload) => collectFromSingleStudent(payload),
  collectFromStudentChunk: (payload) => collectFromStudentChunk(payload),

  // Calendar Bookings Sync (CalendarManager.js)
  getSavedCalendarSettings: () => getSavedCalendarSettings(),
  saveCalendarSettings: (payload) => saveCalendarSettings(payload),
  previewCalendarBookings: (payload) => previewCalendarBookings(payload),
  syncCalendarBookings: (payload) => syncCalendarBookings(payload),

  // Scheduled Daily Auto-Reminders (ScheduleManager.js)
  getScheduledRemindersState: () => getScheduledRemindersState(),
  saveScheduledRemindersConfig: (payload) => saveScheduledRemindersConfig(payload),
  runScheduledReminders: (payload) => runScheduledReminders(payload),
  syncCalendarByPresetName: (payload) => syncCalendarByPresetName(payload),

  // Workbook-to-Workbook Sheet Sync Hub (SheetSyncManager.js)
  showSheetSyncHubModal: () => showSheetSyncHubModal(),
  getSheetSyncHubData: (payload) => getSheetSyncHubData(payload),
  linkSyncWorkbook: (payload) => linkSyncWorkbook(payload),
  unlinkSyncWorkbook: (payload) => unlinkSyncWorkbook(payload),
  toggleIgnoreSyncSheet: (payload) => toggleIgnoreSyncSheet(payload),
  getSheetHeaderDiff: (payload) => getSheetHeaderDiff(payload),
  syncTabOrderBetweenWorkbooks: (payload) => syncTabOrderBetweenWorkbooks(payload),
  syncSheetsBetweenWorkbooks: (payload) => syncSheetsBetweenWorkbooks(payload),

  // Weekly Review Round-Trip & Review Deck (ReviewManager.js)
  getSavedReviewSettings: () => getSavedReviewSettings(),
  saveReviewSettings: (payload) => saveReviewSettings(payload),
  saveQuickComments: (payload) => saveQuickComments(payload),
  getReviewTemplateTabMetadata: (payload) => getReviewTemplateTabMetadata(payload),
  ensureReviewColumns: (payload) => ensureReviewColumns(payload),
  previewReviewTargets: (payload) => previewReviewTargets(payload),
  pullReviewSingleStudent: (payload) => pullReviewSingleStudent(payload),
  pullReviewStudentChunk: (payload) => pullReviewStudentChunk(payload),
  openReviewDeckDialog: (payload) => openReviewDeckDialog(payload),
  getReviewDeckData: () => getReviewDeckData(),
  saveReviewDeckFeedback: (payload) => saveReviewDeckFeedback(payload),
  bulkSaveReviewDeckFeedback: (payload) => bulkSaveReviewDeckFeedback(payload),
  pushReviewSingleStudent: (payload) => pushReviewSingleStudent(payload),
  pushReviewStudentChunk: (payload) => pushReviewStudentChunk(payload),

  // Student 360° Profile Modal (StudentProfileManager.js)
  showStudentProfileModal: () => showStudentProfileModal(),
  getStudentProfileBootstrap: () => getStudentProfileBootstrap(),
  getStudentProfileData: (payload) => getStudentProfileData(payload),
  jumpToStudentRow: (payload) => jumpToStudentRow(payload),
  exportStudentProfilePdf: (payload) => exportStudentProfilePdf(payload),
};

/**
 * Renders an HTML/CSS/JS partial verbatim for `ToolsSidebar.html` template includes.
 * Uses `createHtmlOutputFromFile().getContent()` so partial files never undergo
 * nested Apps Script scriptlet parsing.
 *
 * @param {string} filename - Partial base name inside `src/` (without `.html`).
 * @returns {string}
 */
function includeSidebarPartial_(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Opens the unified Workbook Tools sidebar inside the active spreadsheet.
 */
function showSidebar() {
  const html = HtmlService.createTemplateFromFile('ToolsSidebar')
    .evaluate()
    .setTitle('Workbook Tools')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Universal dispatcher called by the bound wrapper's `runAction(action, payload)`.
 *
 * @param {string} action - Registered action name in `ACTION_REGISTRY`.
 * @param {*} [payload] - Optional arguments passed from the sidebar UI.
 * @returns {*} Action return value serialized back to `google.script.run`.
 */
function runAction(action, payload) {
  const handler = ACTION_REGISTRY[action];
  if (typeof handler !== 'function') {
    throw new Error(`Unknown WorkbookLib action: "${action}"`);
  }
  return handler(payload);
}
