# Job Application Tracker MVP

This folder contains a Google Sheets + Apps Script MVP for the job tracker described in `JobTracker.txt`.

## What It Does

- Creates a job application tracker sheet with useful columns and status dropdowns.
- Creates a clean `Start Here` tab for shareable-template setup.
- Creates a dashboard sheet with KPI cards, status/source/date/month breakdowns, and recent applications.
- Creates a separate pipeline flow sheet for the application outcome graphic.
- Formats a bounded working area instead of every blank row, so setup stays fast.
- Adds a `Job Tracker` menu to Google Sheets.
- Parses a selected job posting URL into company, role, location, and source.
- Can automatically parse new links when they are pasted into the `Posting Link` column.
- Deletes the row when the `Posting Link` cell is emptied.
- Reopens the spreadsheet on the `Applications` tab at the last application row you selected.
- Adds quick filters for applications from today, this week, last week, and last month.
- Adds a clear-all filter action for quickly resetting the tracker view.
- Treats pasted job links as applied applications by default.
- Uses the posting link to keep `Source` short, usually as the job board or domain.
- Can mark stale applications as `No Response`.
- Uses local parsing first and calls AI only when the parsed posting looks incomplete or uncertain.
- Falls back to simple keyword heuristics when AI is not configured.
- Marks uncertain posting parses as `Needs Review`.

## Files

- `apps-script/Code.gs` - main Google Apps Script code.
- `apps-script/appsscript.json` - manifest with needed OAuth scopes.
- `docs/standalone-script-option.md` - notes for moving the automation into a private standalone Apps Script later.
- `docs/ideas.md` - saved future ideas, including the `Banana` no-paste workflow.

## Setup

1. Create a new Google Sheet.
2. Open `Extensions` > `Apps Script`.
3. Copy the contents of `apps-script/Code.gs` into the Apps Script editor.
4. In Apps Script, open `Project Settings` and make sure the manifest file is visible.
5. Copy `apps-script/appsscript.json` into the manifest.
6. Save the project.
7. Reload the Google Sheet.
8. Use `Job Tracker` > `Setup tracker sheet`. This creates `Start Here`, `Applications`, `Dashboard`, and `Pipeline Flow`.
9. Optional: use `Job Tracker` > `Install auto-parse trigger`.

The auto-parse trigger also records manual status changes in `Status History`.

## Configure OpenAI

In Apps Script:

1. Open `Project Settings` > `Script properties`.
2. Add `OPENAI_API_KEY` with your API key.
3. Optionally add `JOB_TRACKER_MODEL`. If omitted, the script uses `gpt-5`.
4. Reload the sheet and choose `Job Tracker` > `Verify OpenAI setup`.

The code uses the OpenAI Responses API, which OpenAI currently recommends for new text generation work:
https://platform.openai.com/docs/guides/text-generation

## Daily Use

1. Paste a job posting URL into the `Posting Link` column.
2. If auto-parse is installed, the tracker starts after the cell edit is committed, then fills company, role, location, apply date, and status automatically.
3. Strong local parses can complete without OpenAI. If company, role, or location is uncertain, the script can use OpenAI when configured.
4. To remove an application row, clear its `Posting Link`; the tracker will delete that row.
5. If auto-parse is not installed, select that row and choose `Job Tracker` > `Parse selected job link`.
6. Use `Job Tracker` > `Mark stale applications as no response` to flag old applications without updates.
7. Use the `Job Tracker` date-filter options to review recent applications.
8. Use `Job Tracker` > `Clear all filters` to reset the tracker view.

## Simple Mode

This version hides the previous Gmail and learning-rule surfaces. Existing support tabs such as `Processed Emails`, `Review Queue`, `Status History`, and `Email Learning Rules` are hidden by setup instead of deleted.

## No Response Rule

The no-response action marks:

- `Applied` rows as `No Response` after 14 days without an update.
- `Assessment`, `Recruiter Screen`, `Interview`, and `Final Round` rows as `No Response` after 7 days without an update.

It does not change `Offer`, `Rejected`, `Withdrawn`, `Needs Review`, or existing `No Response` rows.
