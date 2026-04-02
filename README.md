# sheets-caption-submission-alert

A Google Apps Script that monitors a Google Sheet for overdue caption submissions and sends automated daily email alerts to the relevant team.

## What it does

- Runs every day at 12:00 PM automatically
- Scans a sheet for rows that have a committed date in column F but no submission date in column G
- Skips rows where the committed date hasn't arrived yet
- Groups missed episodes by subject (Biology, Physics, Chemistry, etc.)
- Sends one email per subject to the vendor, CC'ing the relevant subject team lead

## Sheet structure expected

| A | B | C | D | E | F | G |
|---|---------|-------|-----|----------|-----------|-----------|
| ID | Subject | Grade | EP | Language | Committed | Submitted |

Data starts from row 3 (two header rows).

## Setup

1. Open your Google Sheet
2. Go to **Extensions → Apps Script**
3. Paste the contents of `CaptionsEmailAlert.gs`
4. Edit the `CONFIG` block at the top:
   - `companyEmail` — who receives the alert
   - `subjectLeads` — map each subject to its team lead email
   - `defaultCcEmail` — fallback CC if subject isn't listed
   - `sheetName` — name of your sheet tab
   - `firstDataRow` — first row that contains data (default: 3)
5. Run `installDailyTrigger()` once manually to activate the schedule
6. Approve the permissions when prompted

## Functions

| Function | Purpose |
|---|---|
| `sendMissedSubmissionAlerts` | Main function, runs on schedule |
| `installDailyTrigger` | Sets up the daily 12:00 PM trigger (run once) |
| `previewAlerts` | Dry run — logs what would be sent without emailing |

## Notes

- Trigger fires between 12:00–13:00 due to Google Apps Script platform limitation
- No deployment needed after saving changes — trigger always reads latest code
- Script sends from the Google account that owns the Apps Script project

## Requirements

- Google Workspace or personal Google account
- Access to Gmail and Google Sheets via Apps Script
