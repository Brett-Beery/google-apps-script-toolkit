# Report Consolidator

A Google Apps Script tool that consolidates data from multiple Google Sheets tabs into a single formatted Summary sheet.

## Features
- Automatically detects all data sheets (excludes Summary)
- Pulls and labels data by source sheet
- Formats header row with color styling
- Calculates totals for quantity and revenue columns
- Auto-resizes columns and freezes header row

## Setup
1. Create a Google Sheet with data tabs (e.g. January, February, March)
2. Each tab should share the same column structure
3. Add a Summary tab for consolidated output
4. Open Extensions → Apps Script
5. Paste Code.gs into the script editor
6. Run `onOpen` once to authorize, then reload the spreadsheet
7. Click Report Tools → Consolidate Reports

## Output
A formatted Summary sheet with all data consolidated, labeled by source, and totaled.