# Google Sheets to Google Calendar Import (Apps Script)

Import events from a Google Sheet into a Google Calendar, row by row, with duplicate protection and per-row status reporting.

<b>For noobs that just want to get this to work or test it out</b>: Open the "addtocall.gs" file here, highlight the entire code, copy, and then paste into Google Apps Script like in the video. 

---

## What this does

- Reads rows from the active Google Sheet tab.
- Creates either all-day events or timed events.
- Writes an import status into Column J:
  - IMPORTED for success
  - Missing subject/date for validation failures
  - ERROR if the row failed during processing

---

## Sheet format (required columns)

Your sheet should have the following columns (Row 1 = headers, data starts on Row 2):

| Column | Name | Required | Notes |
|---|---|---|---|
| A | Subject | Yes | Event title |
| B | Start Date | Yes | Date value |
| C | Start Time | No | Time value (optional for timed events) |
| D | End Date | Yes | Date value |
| E | End Time | No | Time value (optional for timed events) |
| F | All Day | No | TRUE, True, or boolean true treated as all-day |
| G | Description | No | Event description |
| H | Location | No | Event location |
| I | Private | No | Makes event Private |
| J | Imported On | No | Script writes status here (IMPORTED, ERROR, etc.) |

---

## Example sheet layout

This shows what a correctly formatted sheet might look like:

| Subject | Start Date | Start Time | End Date | End Time | All Day | Description | Location | Private | Imported On |
|--------|------------|------------|----------|----------|---------|-------------|----------|---------|--------------|
| Team Meeting | 12/29/2025 | 10:00 AM | 12/29/2025 | 11:00 AM | FALSE | Weekly project sync | Zoom | TRUE | |
| Vacation Day | 12/29/2025 | | 12/29/2025 | | TRUE | PTO | | FALSE | |
| Doctor Visit | 12/29/2025 | 2:30 PM |12/29/2025 | 3:30 PM | FALSE | Annual checkup | Clinic | FALSE | |

Dates and times must be real Google Sheets date and time values, not plain text.

---

## Calendar setup

The script targets this calendar ID:

tldwtutorials@gmail.com

Make sure the calendar exists and the account running the script has access to it.

To change the target calendar, update this line in the script:

CalendarApp.getCalendarById("tldwtutorials@gmail.com")

---

## Install and use

1. Open your Google Sheet.
2. Go to Extensions, then Apps Script.
3. Paste your script into the editor.
4. Save the project.
5. Run importToCalendar once from the editor.
6. Approve the requested permissions.
7. Return to the sheet and watch Column J update as rows process.

---

## Behavior notes

- Duplicate protection  
  If a row already has IMPORTED in Column J, the script skips it.

- Validation  
  Rows missing Subject, Start Date, or End Date are not imported, and Column J is set to Missing subject/date.

- All-day events  
  The script treats true, TRUE, or True in the All Day column as an all-day event.

- Timed events  
  If Start Time and or End Time are provided, the script applies those hours and minutes onto the Start Date and End Date.

- Error handling  
  Any exception while processing a row marks Column J as ERROR, and the script continues to the next row.

---

## Troubleshooting

Calendar not found  
Confirm the calendar ID is correct and that you are logged into the correct Google account.

Rows marked ERROR  
Common causes include invalid date or time values, missing permissions, or temporary Calendar service issues.

Times look wrong  
Ensure the Sheet timezone and Calendar timezone match and that time cells are formatted as time values.

---

## License

Free to use for personal or educational projects.
