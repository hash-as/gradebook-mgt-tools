/**
 * Opens the Workbook Generator sidebar.
 */
function showWorkbookGeneratorSidebar() {
  return HtmlService.createHtmlOutputFromFile('GeneratorSidebar')
    .setTitle('Open Workbook Tools Sidebar')
    .setWidth(300);
}

/**
 * Opens the Feedback sidebar.
 */
function showWorkbookFeedbackSidebar() {
  return HtmlService.createHtmlOutputFromFile('FeedbackSidebar')
    .setTitle('Open Feedback Tools Sidebar')
    .setWidth(300);
}

/**
 * Displays the Copy Template Sheet sidebar.
 */
function showCopySheetSidebar() {
  return HtmlService.createHtmlOutputFromFile('CopySheetSidebar')
      .setTitle('Copy Sheet to Student Workbooks')
      .setWidth(300);
}

function getSheetInfo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return { sheets: [], activeSheet: "" };
    }
    return {
      sheets: ss.getSheets().map(s => s.getName()),
      activeSheet: ss.getActiveSheet().getName()
    };
  } catch (e) {
    throw new Error("Failed to get sheet info: " + e.message);
  }
}

/**
 * Opens the 1-page Workbook Tools Quick Cheat Sheet modal.
 */
function showToolGuideModal() {
  const html = HtmlService.createHtmlOutputFromFile('ToolGuideModal')
    .setWidth(860)
    .setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, 'Workbook Tools — Quick Guide');
  return { opened: true };
}