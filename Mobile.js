// ============================================================================
//  Mobile-friendly design to handle Sheet's checkbox for approval
// ============================================================================

/**
 * Installable trigger handler — replaces the reserved 'onEdit' simple trigger name
 * so it can run with authorized permissions (required for CalendarApp access).
 *
 * Triggers automatically whenever a cell is edited in Google Sheets (mobile or desktop).
 * Tapping a checkbox triggers event creation without needing mobile buttons.
 */
function onApproveEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();

  // Only trigger on 'Calendar Events Data' sheet when a checkbox is checked (TRUE)
  if (sheet.getName() !== 'Calendar Events Data') return;
  if (range.getValue() !== true) return;

  const head = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const approveColIndex = head.indexOf('Approve') + 1;

  // Only fire if the edit happened in the 'Approve' column (and not the header row)
  if (approveColIndex === 0) return;
  if (range.getColumn() !== approveColIndex) return;
  if (range.getRow() === 1) return;

  createEventsFromSheet(range.getRow());
}

/**
 * Run this ONCE manually from the Apps Script editor (select this function
 * in the dropdown, click Run). It will prompt for Calendar authorization —
 * accept it. After that, onApproveEdit runs with full permissions on every
 * future checkbox tap, including from mobile.
 */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onApproveEdit') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('onApproveEdit')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();

  console.log('Installable onEdit trigger created for onApproveEdit.');
}