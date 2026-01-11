function importToCalendar() {                                  // Main function wrapper that Google Sheets can run (e.g., from a menu or button).

  const calendar = CalendarApp.getCalendarById("tldwtutorials@gmail.com"); // Gets the Google Calendar object using the specific Calendar ID (email address).
  if (!calendar) throw new Error("Calendar not found.");        // Safety check: stop immediately if the calendar ID is wrong or inaccessible.

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet(); // Uses the currently active spreadsheet + currently active sheet tab.
  const data  = sheet.getDataRange().getValues();               // Pulls ALL values from the sheet into a 2D array (rows/columns) for fast reading.

  // --- HEADER (Column J) ---
  const headerCell = sheet.getRange(1, 10);                     // Targets cell J1 (row 1, column 10) where the "Imported On" header should live.
  headerCell.setValue("Imported On");                           // Writes the header label into J1.

  // Match bold formatting if other headers are bold
  const headerRow   = sheet.getRange(1, 1, 1, sheet.getLastColumn()); // Selects the entire first row (row 1) across all used columns (header row).
  const headerFonts = headerRow.getFontWeights();               // Reads the font weight (normal/bold) for each header cell as a 2D array.
  if (headerFonts[0].some(w => w === "bold")) {                 // If ANY cell in the first row is bold, treat headers as bold overall.
    headerCell.setFontWeight("bold");                           // Makes J1 bold so the new header matches the style of the existing headers.
  }

  // --- PROCESS ROWS ---
  for (let i = 1; i < data.length; i++) {                       // Loops through data rows starting at i=1 to skip header row (i=0 is headers).

    try {                                                       // Starts a per-row error handler so one bad row doesn't stop the entire import.

      const row = data[i];                                      // Pulls the current row array (0-based columns) into a variable for readability.

      const subject     = row[0];                               // Column A: event title/subject.
      const startDate   = row[1];                               // Column B: start date (date portion).
      const startTime   = row[2];                               // Column C: start time (time portion; may be blank for all-day).
      const endDate     = row[3];                               // Column D: end date (date portion).
      const endTime     = row[4];                               // Column E: end time (time portion; may be blank).
      const allDay      = row[5];                               // Column F: all-day flag (boolean or text versions of TRUE).
      const description = row[6];                               // Column G: event description/body text.
      const location    = row[7];                               // Column H: event location string.
      const isPrivate   = row[8];                               // Column I: privacy flag (truthy -> private visibility).
      const imported    = row[9];                               // Column J: import status marker (e.g., "IMPORTED") to prevent duplicates.

      // ----- DUPLICATE PROTECTION -----
      if (imported === "IMPORTED") continue;                    // If this row was already imported earlier, skip it and move to the next row.

      // ----- BASIC VALIDATION -----
      if (!subject || !startDate || !endDate) {                 // Ensures required fields exist; prevents creating empty/invalid calendar events.
        sheet.getRange(i + 1, 10).setValue("Missing subject/date"); // Writes a status message into column J for this row (i+1 converts 0-based to sheet row #).
        continue;                                               // Skips event creation for this invalid row and moves to the next.
      }

      let start = new Date(startDate);                          // Creates a JavaScript Date object from the start date cell value.
      let end   = new Date(endDate);                            // Creates a JavaScript Date object from the end date cell value.

      // ----- ALL-DAY EVENT -----
      if (allDay === true || allDay === "TRUE" || allDay === "True") { // Treats the row as all-day if the flag is boolean true or common TRUE strings.

        calendar.createAllDayEvent(subject, start, {            // Creates an all-day calendar event using the subject and the start date.
          description: description || "",                       // If description is blank/null, force an empty string so the API receives a valid value.
          location: location || "",                             // If location is blank/null, force an empty string to avoid undefined values.
          visibility: (isPrivate                                // Sets event visibility based on the isPrivate column value.
            ? CalendarApp.Visibility.PRIVATE                    // If isPrivate is truthy, set the event to PRIVATE.
            : CalendarApp.Visibility.DEFAULT)                   // Otherwise use DEFAULT calendar visibility behavior.
        });

      // ----- TIMED EVENT -----
      } else {                                                  // If not all-day, treat it as a timed event.

        if (startTime) {                                        // Only apply a start time if a startTime value exists in the sheet.
          const st = new Date(startTime);                       // Converts the startTime cell value into a Date so we can extract hours/minutes.
          start.setHours(st.getHours(), st.getMinutes());       // Applies the extracted hours/minutes onto the start DATE object (combines date + time).
        }

        if (endTime) {                                          // Only apply an end time if an endTime value exists in the sheet.
          const et = new Date(endTime);                         // Converts the endTime cell value into a Date so we can extract hours/minutes.
          end.setHours(et.getHours(), et.getMinutes());         // Applies the extracted hours/minutes onto the end DATE object (combines date + time).
        }

        calendar.createEvent(subject, start, end, {             // Creates a timed event from start -> end with extra options.
          description: description || "",                       // Writes description; defaults to empty string if missing.
          location: location || "",                             // Writes location; defaults to empty string if missing.
          visibility: (isPrivate                                // Sets event visibility based on the isPrivate column value.
            ? CalendarApp.Visibility.PRIVATE                    // If isPrivate is truthy, set the event to PRIVATE.
            : CalendarApp.Visibility.DEFAULT)                   // Otherwise use DEFAULT calendar visibility behavior.
        });
      }

      // ----- MARK AS IMPORTED -----
      sheet.getRange(i + 1, 10).setValue("IMPORTED");           // If event creation succeeded, write "IMPORTED" into column J for this row.

    } catch (err) {                                             // If ANY error occurs for this row (bad date/time, API error, permissions, etc.)...

      sheet.getRange(i + 1, 10).setValue("ERROR");              // ...mark the row as ERROR in column J so you know it failed.
    }
  }

  SpreadsheetApp.flush();                                      // Forces pending spreadsheet writes (status updates) to apply immediately.
}                                                              // End of function.
