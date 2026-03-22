# Invoice Generator

A Google Apps Script tool that generates formatted Google Doc invoices directly from Google Sheets data.

## Features
- Select any data row and generate a professional invoice with one click
- Auto-calculates line item totals
- Creates a named Google Doc saved directly to Drive
- Includes client details, itemized table, total due, and notes

## Setup
1. Create a Google Sheet with a tab named `Invoices`
2. Add headers in row 1: Invoice#, Date, Client Name, Client Email, Item Description, Quantity, Unit Price, Notes
3. Open Extensions → Apps Script
4. Paste Code.gs into the script editor
5. Run `onOpen` once to authorize, then reload the spreadsheet
6. Click a data row, then Invoice Tools → Generate Invoice

## Output
A formatted Google Doc named `Invoice_[#]_[ClientName]` saved to your Google Drive.