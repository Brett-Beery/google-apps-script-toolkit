function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Report Tools')
    .addItem('Consolidate Reports', 'consolidateReports')
    .addToUi();
}

function consolidateReports() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  // Sheets to skip
  const excludeSheets = ['Summary'];
  
  // Get all data sheets
  const dataSheets = ss.getSheets().filter(s => 
    !excludeSheets.includes(s.getName())
  );

  if (dataSheets.length === 0) {
    ui.alert('No data sheets found.');
    return;
  }

  // Clear and set up Summary sheet
  const summary = ss.getSheetByName('Summary');
  summary.clearContents();

  // Write headers
  const headers = ['Source Sheet', 'Date', 'Rep', 'Product', 'Quantity', 'Revenue'];
  summary.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // Style header row
  const headerRange = summary.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4285F4');
  headerRange.setFontColor('#ffffff');

  // Collect all data
  let allData = [];
  
  dataSheets.forEach(sheet => {
    const sheetName = sheet.getName();
    const lastRow = sheet.getLastRow();
    
    if (lastRow < 2) return; // Skip empty sheets
    
    const data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    
    data.forEach(row => {
      if (row[0] === '') return; // Skip empty rows
      allData.push([sheetName, ...row]);
    });
  });

  if (allData.length === 0) {
    ui.alert('No data found in any sheets.');
    return;
  }

  // Write all data to Summary
  summary.getRange(2, 1, allData.length, headers.length).setValues(allData);

  // Auto-resize columns
  summary.autoResizeColumns(1, headers.length);

  // Add totals row
  const totalsRow = allData.length + 2;
  summary.getRange(totalsRow, 1).setValue('TOTALS');
  summary.getRange(totalsRow, 1).setFontWeight('bold');
  
  // Sum Quantity and Revenue columns
  const quantityCol = 'E';
  const revenueCol = 'F';
  const dataEnd = allData.length + 1;
  
  summary.getRange(totalsRow, 5).setFormula(
    `=SUM(${quantityCol}2:${quantityCol}${dataEnd})`
  );
  summary.getRange(totalsRow, 6).setFormula(
    `=SUM(${revenueCol}2:${revenueCol}${dataEnd})`
  );
  summary.getRange(totalsRow, 5, 1, 2).setFontWeight('bold');
  summary.getRange(totalsRow, 6).setNumberFormat('$#,##0.00');

  // Format Revenue column
  summary.getRange(2, 6, allData.length, 1).setNumberFormat('$#,##0.00');

  // Freeze header row
  summary.setFrozenRows(1);

  ui.alert(`Done! Consolidated ${allData.length} rows from ${dataSheets.length} sheets.`);
}