// ============================================================================
//  Custom Action button for Google Spreadsheet
// ============================================================================

const onOpen = () => {
  SpreadsheetApp.getUi()
    .createMenu('Calendar Actions')
    .addItem('Create Calendar Events', 'createEventsFromSheet')
    .addToUi();
};

