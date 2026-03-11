# Data Entry Form

A Google Apps Script tool that adds a custom Data Entry menu to Google Sheets. Opens a modal form for structured data input with validation, auto-incrementing ID, and automatic date population.

## Features
- Required field validation (Operator, Product, Quantity)
- Auto-populated date and ID
- Status dropdown (Pending, In Progress, Complete, On Hold)
- Writes validated entries to a structured Data sheet

## Setup
1. Create a Google Sheet with a tab named `Data`
2. Add headers in row 1: ID, Date, Operator, Product, Quantity, Notes, Status
3. Open Extensions → Apps Script
4. Paste Code.gs into the script editor
5. Create an HTML file named `DataEntryForm` and paste the HTML content
6. Run `onOpen` once to authorize, then reload the spreadsheet