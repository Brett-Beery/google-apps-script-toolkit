function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Invoice Tools')
    .addItem('Generate Invoice', 'generateInvoice')
    .addToUi();
}

function generateInvoice() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Invoices');
  const ui = SpreadsheetApp.getUi();
  
  // Get active row
  const row = sheet.getActiveCell().getRow();
  if (row === 1) {
    ui.alert('Please select a data row, not the header.');
    return;
  }

  // Pull row data
  const data = sheet.getRange(row, 1, 1, 8).getValues()[0];
  const [invoiceNum, date, clientName, clientEmail, 
         itemDesc, quantity, unitPrice, notes] = data;

  if (!clientName || !itemDesc) {
    ui.alert('Client Name and Item Description are required.');
    return;
  }

  const total = quantity * unitPrice;

  // Create Google Doc
  const docName = `Invoice_${invoiceNum}_${clientName}`;
  const doc = DocumentApp.create(docName);
  const body = doc.getBody();

  // Style helpers
  const titleStyle = {};
  titleStyle[DocumentApp.Attribute.FONT_SIZE] = 20;
  titleStyle[DocumentApp.Attribute.BOLD] = true;

  const headerStyle = {};
  headerStyle[DocumentApp.Attribute.FONT_SIZE] = 11;
  headerStyle[DocumentApp.Attribute.BOLD] = true;

  const normalStyle = {};
  normalStyle[DocumentApp.Attribute.FONT_SIZE] = 11;
  normalStyle[DocumentApp.Attribute.BOLD] = false;

  // Header
  body.appendParagraph('INVOICE')
    .setAttributes(titleStyle)
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER);

  body.appendParagraph('').setAttributes(normalStyle);

  // Invoice details
  body.appendParagraph(`Invoice #: ${invoiceNum}`).setAttributes(normalStyle);
  body.appendParagraph(`Date: ${new Date(date).toLocaleDateString('en-US')}`).setAttributes(normalStyle);
  body.appendParagraph(`Bill To: ${clientName}`).setAttributes(normalStyle);
  if (clientEmail) {
    body.appendParagraph(`Email: ${clientEmail}`).setAttributes(normalStyle);
  }

  body.appendParagraph('').setAttributes(normalStyle);
  body.appendParagraph('─'.repeat(50)).setAttributes(normalStyle);
  body.appendParagraph('').setAttributes(normalStyle);

  // Line items table
  const table = body.appendTable();
  
  // Table header row
  const headerRow = table.appendTableRow();
  ['Description', 'Quantity', 'Unit Price', 'Total'].forEach(text => {
    headerRow.appendTableCell(text).setAttributes(headerStyle);
  });

  // Data row
  const dataRow = table.appendTableRow();
  [
    itemDesc,
    quantity.toString(),
    `$${unitPrice.toFixed(2)}`,
    `$${total.toFixed(2)}`
  ].forEach(text => {
    dataRow.appendTableCell(text).setAttributes(normalStyle);
  });

  body.appendParagraph('').setAttributes(normalStyle);
  body.appendParagraph('─'.repeat(50)).setAttributes(normalStyle);
  body.appendParagraph('').setAttributes(normalStyle);

  // Total
  const totalPara = body.appendParagraph(`TOTAL DUE: $${total.toFixed(2)}`);
  totalPara.setAttributes(headerStyle);
  totalPara.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);

  // Notes
  if (notes) {
    body.appendParagraph('').setAttributes(normalStyle);
    body.appendParagraph('Notes:').setAttributes(headerStyle);
    body.appendParagraph(notes.toString()).setAttributes(normalStyle);
  }

  // Footer
  body.appendParagraph('').setAttributes(normalStyle);
  body.appendParagraph('Thank you for your business!')
    .setAlignment(DocumentApp.HorizontalAlignment.CENTER)
    .setAttributes(normalStyle);

  doc.saveAndClose();

  // Confirm with link
  const docUrl = doc.getUrl();
  ui.alert(`Invoice created!\n\nOpen it here:\n${docUrl}`);
}