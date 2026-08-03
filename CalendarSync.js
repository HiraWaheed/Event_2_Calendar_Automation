/**
 * Google Apps Script for Automating Google Calendar Events from Google Sheets
 *
 * Description: This script automates the creation of Google Calendar events
 * from data within a Google Sheet.  It processes rows, creates
 * events, and writes the event status and ID back to the sheet.
 *
 * Features:
 * -   Reads event data from a sheet named 'Calendar Events Data'.
 * -   Handles event titles, descriptions, start/end times, and attendees.
 * -   Skips rows where events have already been created (based on Event ID).
 * -   Writes event creation status and Event IDs back to the sheet.
 * -   Adds a custom menu to the Google Sheet for easy execution.
 *
 * Usage:
 * 1.  Ensure your Google Sheet is named 'Calendar Events Data' and has the
 * following headers in the first row: 'Event Title', 'Event Description',
 * 'Start Time', 'End Time', 'Attendees' (optional), 'Approve', 'Status', 'Event ID'.
 * 2.  Copy and paste this script into the Google Apps Script editor.
 * 3.  Run the 'createEventsFromSheet' function from the custom menu
 * 'Calendar Actions' in your Google Sheet.
 *
 * Author: Peter Horner
 * YouTube Channel: https://www.youtube.com/@PeterHornerGoogleTech
 *
 * License: Apache License, Version 2.0
 * (http://www.apache.org/licenses/LICENSE-2.0)
 *
 * Disclaimer:
 * This script is provided as-is, without any warranty.  Use at your own risk.
 */

// ============================================================================
//  Google Calendar Event Creation
// ============================================================================


/**
 * createEventsFromSheet: Creates Google Calendar events from rows in the 'Calendar Events Data' sheet.
 *
 * @param {number} [singleRow] - Optional. If provided, only this sheet row is
 *   processed and the Approve checkbox is required to be TRUE (used by the
 *   checkbox onEdit trigger). If omitted, all rows without an existing Event ID
 *   are processed regardless of Approve state (used by the desktop menu button).
 *   Rows with an existing Event ID are always skipped.
 */
const createEventsFromSheet = (singleRow) => {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName('Calendar Events Data');
  if (!sheet) {
    SpreadsheetApp.getUi().alert("Sheet named 'Calendar Events Data' not found.");
    return;
  }

  const dataRange = sheet.getDataRange();
  const [head, ...allData] = dataRange.getValues();

  const getColumnIndex = (columnName) => {
    const index = head.indexOf(columnName);
    if (index === -1) {
      SpreadsheetApp.getUi().alert(`Column '${columnName}' not found in the header row.`);
      throw new Error(`Column '${columnName}' not found.`);
    }
    return index;
  };

  try {
    const titleCol = getColumnIndex('Event Title');
    const descriptionCol = getColumnIndex('Event Description');
    const startTimeCol = getColumnIndex('Start Time');
    const endTimeCol = getColumnIndex('End Time');
    const attendeesCol = head.indexOf('Attendees'); // Optional
    const approveCol = head.indexOf('Approve'); // Optional but expected
    const statusCol = getColumnIndex('Status');
    const idCol = getColumnIndex('Event ID');

    const calendar = CalendarApp.getDefaultCalendar();

    // Determine which data rows to process:
    // - singleRow given -> process only that sheet row
    // - otherwise -> process all rows (manual menu run)
    let rowsToProcess;
    if (singleRow) {
      const dataIndex = singleRow - 2; // convert sheet row -> index into `allData`
      if (dataIndex < 0 || dataIndex >= allData.length) return;
      rowsToProcess = [{ row: allData[dataIndex], sheetRow: singleRow }];
    } else {
      rowsToProcess = allData.map((row, i) => ({ row, sheetRow: i + 2 }));
    }

    rowsToProcess.forEach(({ row, sheetRow }) => {
      const title = row[titleCol];
      const description = row[descriptionCol];
      const startTime = row[startTimeCol];
      const endTime = row[endTimeCol];
      const attendees = attendeesCol !== -1 ? row[attendeesCol] : '';
      // Only enforce the Approve checkbox for single-row (checkbox-triggered) runs.
      // The desktop menu button processes all unprocessed rows regardless of Approve.
      const isApproved = singleRow ? (approveCol !== -1 ? row[approveCol] === true : true) : true;
      const existingEventId = row[idCol];

      let statusToSet = "";
      let idToSet = existingEventId;

      if (existingEventId) {
        statusToSet = "Skipped: Event already created.";
        console.log(`Skipping row ${sheetRow}: Event already created (ID: ${existingEventId})`);
      } else if (!isApproved) {
        statusToSet = "Pending Review";
        idToSet = "";
      } else if (!title || !startTime || !endTime) {
        statusToSet = "Error: Missing title, start time, or end time.";
        idToSet = "";
        console.error(`Error creating event in row ${sheetRow}: Missing required fields.`);
      } else if (!(startTime instanceof Date) || !(endTime instanceof Date)) {
        statusToSet = "Error: Start and/or end time is not a valid date/time.";
        idToSet = "";
        console.error(`Error creating event in row ${sheetRow}: Invalid date/time format.`);
      } else {
        const eventOptions = {
          description: description || '',
          sendInvites: true,
        };
        if (attendees) {
          eventOptions.guests = attendees;
        }

        try {
          const event = calendar.createEvent(title, startTime, endTime, eventOptions);
          idToSet = event.getId();
          statusToSet = "Created";
          console.log('Created event with id:', idToSet);
        } catch (error) {
          statusToSet = `Error: ${error.message}`;
          idToSet = "";
          console.error(`Error creating event in row ${sheetRow}:`, error);
        }
      }

      sheet.getRange(sheetRow, statusCol + 1).setValue(statusToSet);
      sheet.getRange(sheetRow, idCol + 1).setValue(idToSet);
    });

    // Only show the alert for manual menu runs, not for silent checkbox-triggered single-row runs
    if (!singleRow) {
      SpreadsheetApp.getUi().alert('Calendar events creation process completed.');
    }

  } catch (error) {
    console.error("Error during script execution:", error);
    if (!singleRow) {
      SpreadsheetApp.getUi().alert(`An error occurred: ${error.message}`);
    }
  }
};
