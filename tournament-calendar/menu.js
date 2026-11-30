function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Custom Menu')
    .addItem('Show tournaments for the week', 'filterTournaments')
    .addSeparator()
    .addSubMenu(ui.createMenu('Data')
      .addItem('Refresh tournaments from online data', 'refreshTournaments_menu'))
    .addSeparator()
    .addItem('Sync Calendar', 'syncCalendar_menu') 
    .addToUi();
}

function refreshTournaments_menu() {
  refreshTournaments();
  SpreadsheetApp.getUi().alert('Tournaments info refreshed!');
}

function syncCalendar_menu() {
  SyncCalendar();
  SpreadsheetApp.getUi().alert('Calendar Synced!');
}

function filterTournaments() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  if (sheet.getName() != "Aiwei") {
    SpreadsheetApp.getUi().alert('This function only works in sheet Aiwei!')
    return;
  }

  const range = SpreadsheetApp.getActive().getActiveRange();
  var row = range.getRow();
  var col = range.getColumn();
  if (row >= 3 && col <= 10) {
    var val1 = sheet.getRange("A" + row).getValue();
    var targetRange = sheet.getRange("P2");
    var val2 = targetRange.getValue();
    if (val1 != "" && val1 != val2) {
      targetRange.setValue(val1);
    }
  } else {
    SpreadsheetApp.getUi().alert('This function only works when a valid week is selected!')
  }
}