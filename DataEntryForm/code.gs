function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Data Entry')
    .addItem('Open Form', 'showForm')
    .addToUi();
}

function showForm() {
  const html = HtmlService.createHtmlOutputFromFile('DataEntryForm')
    .setWidth(400)
    .setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, 'Data Entry Form');
}

function getNextID() {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data');
  const lastRow = ws.getLastRow();
  return String(lastRow).padStart(3, '0');
}

function submitEntry(data) {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data');
  const nextRow = ws.getLastRow() + 1;
  ws.getRange(nextRow, 1, 1, 7).setValues([[
    data.id,
    data.date,
    data.operator,
    data.product,
    Number(data.quantity),
    data.notes,
    data.status
  ]]);
  return 'Success';
}