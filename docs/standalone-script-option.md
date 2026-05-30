# Standalone Apps Script Option

The current MVP uses a Google Sheets container-bound Apps Script. That is the easiest setup because the script can add the `Job Tracker` menu and work directly with the active spreadsheet.

Tradeoff: people with edit access to the spreadsheet can usually open and inspect the bound script.

## Future Privacy-Oriented Setup

If this tracker needs to be shared with other people while keeping the automation code private, move the logic into a standalone Apps Script project.

High-level approach:

1. Create a standalone project at <https://script.google.com>.
2. Move the tracker code into that standalone project.
3. Replace `SpreadsheetApp.getActive()` with `SpreadsheetApp.openById(SPREADSHEET_ID)`.
4. Store target spreadsheet IDs in script properties or a config sheet.
5. Replace selected-row menu actions with scheduled or batch functions, such as `parseAllUnparsedLinks`.
6. Use installable time-driven triggers for Gmail scanning and link parsing.

## Important Differences

- A standalone script is not opened from `Extensions > Apps Script` inside the spreadsheet.
- Spreadsheet editors do not automatically see the standalone script source.
- The script can still edit a spreadsheet if it has permission and knows the spreadsheet ID.
- Custom menus are easier with a bound script. A standalone version should rely more on triggers, batch parsing, or a small web app/sidebar.

## Suggested Future Workflow

Users paste job links into the `Posting Link` column. The standalone script runs every few minutes, finds rows missing company/role/status, parses them, and updates the sheet automatically.

This keeps the spreadsheet as the user-facing dashboard while moving the private automation logic out of the spreadsheet.
