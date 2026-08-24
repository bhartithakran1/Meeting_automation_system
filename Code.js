function processMeetings() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  const now = new Date();

  for (let i = 0; i < data.length; i++) {
    const rowNumber = i + 2;
    const row = data[i];

    const meetingId = row[0];
    const name = row[1];
    const email = row[2];
    const meetingDate = row[3];
    const meetingTime = row[4];
    const meetingLink = row[5];
    const emailSent = row[6];
    const reminderSent = row[7];
    const status = row[8];
    const calendarEventId = row[10];

    // Skip empty rows
    if (!meetingId && !name && !email) {
      continue;
    }

    // Validate required fields
    if (!meetingId || !name || !email || !meetingDate || !meetingTime) {
      Logger.log(
        "Row " + rowNumber + " skipped: missing required information."
      );
      continue;
    }

    // Create combined meeting date and time
    const meetingDateTime = createMeetingDateTime(
      meetingDate,
      meetingTime
    );

    if (!meetingDateTime) {
      Logger.log(
        "Row " + rowNumber + " skipped: invalid date/time."
      );
      continue;
    }

    // Calculate minutes until meeting
    const differenceMilliseconds =
      meetingDateTime.getTime() - now.getTime();

    const minutesUntilMeeting =
      differenceMilliseconds / (1000 * 60);

    Logger.log(
      "Meeting " +
      meetingId +
      " is approximately " +
      Math.round(minutesUntilMeeting) +
      " minutes away."
    );

    // Update meeting status
if (minutesUntilMeeting <= 0) {
  sheet.getRange(rowNumber, 9).setValue("Completed");

  Logger.log(
    "Meeting " + meetingId + " marked as Completed."
  );

  logAutomationEvent(
    meetingId,
    "Meeting Completed",
    email,
    "Success",
    "Meeting time has passed"
  );

  continue;
} else {
  sheet.getRange(rowNumber, 9).setValue("Scheduled");
}
// -----------------------------------------
// CREATE CALENDAR EVENT
// -----------------------------------------

if (!calendarEventId) {

  const eventId = createCalendarEvent(
    meetingId,
    name,
    email,
    meetingDateTime,
    meetingLink
  );

  sheet.getRange(rowNumber, 11).setValue(eventId);

  logAutomationEvent(
    meetingId,
    "Calendar Event Created",
    email,
    "Success",
    "Calendar event created successfully"
  );

  Logger.log(
    "Calendar event created for " + meetingId
  );
}


    // -----------------------------------------
    // SEND CONFIRMATION EMAIL
    // -----------------------------------------

    if (String(emailSent).toUpperCase() !== "YES") {

      sendConfirmationEmail(
  meetingId,
  name,
  email,
  meetingDateTime,
  meetingLink
);

      sheet.getRange(rowNumber, 7).setValue("YES");

      Logger.log(
        "Confirmation email sent to " + email
      );
      logAutomationEvent(
  meetingId,
  "Confirmation Email",
  email,
  "Success",
  "Confirmation email sent successfully"
);
    }

    // -----------------------------------------
    // SEND 1-HOUR REMINDER
    // -----------------------------------------

    if (
      minutesUntilMeeting >= 55 &&
      minutesUntilMeeting <= 65 &&
      String(reminderSent).toUpperCase() !== "YES"
    ) {

      sendReminderEmail(
        name,
        email,
        meetingDateTime,
        meetingLink
      );

      sheet.getRange(rowNumber, 8).setValue("YES");

      Logger.log(
        "1-hour reminder sent to " + email
      );
      logAutomationEvent(
  meetingId,
  "1-Hour Reminder",
  email,
  "Success",
  "1-hour reminder sent successfully"
);
    }
  }

  Logger.log("Meeting processing completed.");

}

// =============================================
// CREATE MEETING DATE + TIME
// =============================================

function createMeetingDateTime(meetingDate, meetingTime) {

  let day;
  let month;
  let year;

  // -----------------------------------------
  // HANDLE MEETING DATE
  // -----------------------------------------

  if (meetingDate instanceof Date) {

    day = meetingDate.getDate();
    month = meetingDate.getMonth();
    year = meetingDate.getFullYear();

  } else {

    // Handle text such as 24/08/2026
    const dateParts = String(meetingDate)
      .trim()
      .split("/");

    if (dateParts.length !== 3) {
      return null;
    }

    day = Number(dateParts[0]);
    month = Number(dateParts[1]) - 1;
    year = Number(dateParts[2]);
  }

  // -----------------------------------------
  // HANDLE MEETING TIME
  // -----------------------------------------

  let hours;
  let minutes;

  if (meetingTime instanceof Date) {

    hours = meetingTime.getHours();
    minutes = meetingTime.getMinutes();

  } else {

    // Handle text such as 12:30 PM
    const timeString = String(meetingTime)
      .trim()
      .toUpperCase()
      .replace(/\./g, "");

    const timeMatch = timeString.match(
      /^(\d{1,2}):(\d{2})\s*(AM|PM)$/
    );

    if (!timeMatch) {
      return null;
    }

    hours = Number(timeMatch[1]);
    minutes = Number(timeMatch[2]);

    const period = timeMatch[3];

    if (period === "PM" && hours !== 12) {
      hours += 12;
    }

    if (period === "AM" && hours === 12) {
      hours = 0;
    }
  }

  // -----------------------------------------
  // CREATE FINAL DATE + TIME
  // -----------------------------------------

  const meetingDateTime = new Date(
    year,
    month,
    day,
    hours,
    minutes,
    0,
    0
  );

  // Validate
  if (isNaN(meetingDateTime.getTime())) {
    return null;
  }

  return meetingDateTime;
}

// =============================================
// SEND CONFIRMATION EMAIL

// =============================================
function sendConfirmationEmail(
  meetingId,
  name,
  email,
  meetingDateTime,
  meetingLink
) {

  const timezone = Session.getScriptTimeZone();

  const formattedDate = Utilities.formatDate(
    meetingDateTime,
    timezone,
    "dd/MM/yyyy"
  );

  const formattedTime = Utilities.formatDate(
    meetingDateTime,
    timezone,
    "hh:mm a"
  );

  const subject = "Meeting Confirmation - " + meetingId;

  const body =
    "Hi " + name + ",\n\n" +
    "This is a confirmation for your upcoming meeting.\n\n" +
    "Date: " + formattedDate + "\n" +
    "Time: " + formattedTime + "\n" +
    "Meeting Link: " + meetingLink + "\n\n" +
    "Looking forward to seeing you!\n\n" +
    "Best regards,\n" +
    "Meeting Automation System";

  GmailApp.sendEmail(
    email,
    subject,
    body
  );
}


// =============================================
// SEND REMINDER EMAIL
// =============================================

function sendReminderEmail(
  name,
  email,
  meetingDateTime,
  meetingLink
) {

  const timezone = Session.getScriptTimeZone();

  const formattedDate = Utilities.formatDate(
    meetingDateTime,
    timezone,
    "dd/MM/yyyy"
  );

  const formattedTime = Utilities.formatDate(
    meetingDateTime,
    timezone,
    "hh:mm a"
  );

  const subject = "Meeting Reminder - 1 Hour";

  const body =
    "Hi " + name + ",\n\n" +
    "This is a reminder that you have a meeting in approximately 1 hour.\n\n" +
    "Date: " + formattedDate + "\n" +
    "Time: " + formattedTime + "\n" +
    "Meeting Link: " + meetingLink + "\n\n" +
    "See you there!\n\n" +
    "Best regards,\n" +
    "Meeting Automation System";

  GmailApp.sendEmail(
    email,
    subject,
    body
  );
}
function debugMeetingTime() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  const cell = sheet.getRange("E2");

  Logger.log("Spreadsheet: " + spreadsheet.getName());
  Logger.log("Spreadsheet URL: " + spreadsheet.getUrl());

  Logger.log("Cell: " + cell.getA1Notation());

  Logger.log("RAW VALUE: " + cell.getValue());
  Logger.log("DISPLAY VALUE: " + cell.getDisplayValue());
  Logger.log("FORMULA: " + cell.getFormula());

  Logger.log(
    "TIMEZONE: " + spreadsheet.getSpreadsheetTimeZone()
  );}
  function logAutomationEvent(meetingId, event, email, status, details) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Automation logs");

  if (!sheet) {
    Logger.log("Automation logs sheet not found.");
    return;
  }

  sheet.appendRow([
    new Date(),
    meetingId,
    event,
    email,
    status,
    details
  ]);
}
function createCalendarEvent(
  meetingId,
  name,
  email,
  meetingDateTime,
  meetingLink
) {
  const calendar = CalendarApp.getDefaultCalendar();

  const startTime = new Date(meetingDateTime);
  const endTime = new Date(
    startTime.getTime() + 60 * 60 * 1000
  );

  const title = "Meeting - " + meetingId;

  const description =
    "Meeting ID: " + meetingId + "\n" +
    "Participant: " + name + "\n" +
    "Email: " + email + "\n" +
    "Meeting Link: " + meetingLink;

  const event = calendar.createEvent(
    title,
    startTime,
    endTime,
    {
      description: description,
      guests: email,
      sendInvites: true
    }
  );

  Logger.log(
    "Calendar event created: " + event.getId()
  );

  return event.getId();
}
function testCalendarEvent() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  // Use M002 (row 3) for testing
  const row = sheet.getRange(3, 1, 1, 10).getValues()[0];

  const meetingId = row[0];
  const name = row[1];
  const email = row[2];
  const meetingDate = row[3];
  const meetingTime = row[4];
  const meetingLink = row[5];

  const meetingDateTime = createMeetingDateTime(
    meetingDate,
    meetingTime
  );

  if (!meetingDateTime) {
    Logger.log("Invalid meeting date/time.");
    return;
  }

  const eventId = createCalendarEvent(
    meetingId,
    name,
    email,
    meetingDateTime,
    meetingLink
  );

  Logger.log("TEST SUCCESS");
  Logger.log("Calendar Event ID: " + eventId);
}
function testCancellationDetection() {
  const threads = GmailApp.search(
    'in:anywhere newer_than:1d'
  );

  Logger.log("Threads found: " + threads.length);

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  const lastRow = sheet.getLastRow();
  const data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();

  for (let i = 0; i < threads.length; i++) {

    const messages = threads[i].getMessages();

    for (let j = 0; j < messages.length; j++) {

      const message = messages[j];
      const body = message.getPlainBody().toLowerCase();

      const isCancellation =
        body.includes("can't attend") ||
        body.includes("cannot attend") ||
        body.includes("can't make it") ||
        body.includes("cannot make it") ||
        body.includes("please cancel") ||
        body.includes("cancel the meeting");

      if (!isCancellation) {
        continue;
      }

      Logger.log("CANCELLATION MESSAGE FOUND");

      const fullBody = message.getPlainBody();

      const meetingIdMatch = fullBody.match(
        /Meeting ID:\s*(M\d+)/i
      );

      if (!meetingIdMatch) {
        Logger.log("Could not identify Meeting ID.");
        continue;
      }

      const meetingId = meetingIdMatch[1];

      Logger.log(
        "Meeting ID detected: " + meetingId
      );

      // FIND MEETING IN SHEET
      for (let k = 0; k < data.length; k++) {

        const row = data[k];

        const currentMeetingId = row[0];
        const status = row[8];

        if (currentMeetingId === meetingId) {

          Logger.log(
            "Meeting found in sheet: " + meetingId
          );

          Logger.log(
            "Current status: " + status
          );

          // ONLY PROCESS SCHEDULED MEETINGS
          if (String(status).toLowerCase() !== "scheduled") {

            Logger.log(
              "Skipping " + meetingId +
              " because its status is not Scheduled."
            );

            break;
          }

          Logger.log(
            "Cancellation request detected for " + meetingId
          );

          break;
        }
      }
    }
  }
}
function testCancellationLookup() {
  const meetingId = "M003";

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  const lastRow = sheet.getLastRow();
  const data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();

  for (let i = 0; i < data.length; i++) {

    const row = data[i];

    const currentMeetingId = row[0];
    const name = row[1];
    const email = row[2];
    const status = row[8];
    const calendarEventId = row[10];

    if (currentMeetingId === meetingId) {

      Logger.log("Meeting found: " + meetingId);
      Logger.log("Name: " + name);
      Logger.log("Email: " + email);
      Logger.log("Status: " + status);
      Logger.log(
        "Calendar Event ID: " + calendarEventId
      );

      return;
    }
  }

  Logger.log(
    "Meeting " + meetingId + " was not found."
  );
}
function cancelMeeting(meetingId) {

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 11).getValues();

  for (let i = 0; i < data.length; i++) {

    const row = data[i];

    const currentMeetingId = row[0];
    const name = row[1];
    const email = row[2];
    const status = row[8];
    const calendarEventId = row[10];

    if (currentMeetingId !== meetingId) {
      continue;
    }

    Logger.log("Meeting found: " + meetingId);

    // Only cancel scheduled meetings
    if (String(status).toLowerCase() !== "scheduled") {
      Logger.log(
        "Meeting " + meetingId +
        " is not Scheduled. Skipping cancellation."
      );
      return;
    }

    // Make sure Calendar Event ID exists
    if (!calendarEventId) {
      Logger.log(
        "No Calendar Event ID found for " + meetingId
      );
      return;
    }

    try {

      const calendar = CalendarApp.getDefaultCalendar();

      const event = calendar.getEventById(calendarEventId);

      if (event) {

        event.deleteEvent();

        Logger.log(
          "Calendar event cancelled for " + meetingId
        );

      } else {

        Logger.log(
          "Calendar event not found for " + meetingId
        );

      }

      // Update Sheet status
      sheet
        .getRange(i + 2, 9)
        .setValue("Cancelled");

      Logger.log(
        "Meeting " + meetingId +
        " marked as Cancelled."
      );

      // Log automation event
      logAutomationEvent(
        meetingId,
        "Meeting Cancelled",
        email,
        "Success",
        "Meeting cancelled after participant requested cancellation"
      );

      return;

    } catch (error) {

      Logger.log(
        "Cancellation failed for " +
        meetingId + ": " + error.message
      );

      logAutomationEvent(
        meetingId,
        "Meeting Cancellation",
        email,
        "Failed",
        error.message
      );

      return;
    }
  }

  Logger.log(
    "Meeting " + meetingId + " was not found."
  );
}
function testCancelMeeting() {
  cancelMeeting("M005");
}
function processCancellationEmails() {

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName("Meetings");

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 12).getValues();

  const threads = GmailApp.search(
    'in:anywhere newer_than:1d'
  );

  Logger.log("Threads found: " + threads.length);

  for (let i = 0; i < threads.length; i++) {

    const messages = threads[i].getMessages();

    for (let j = 0; j < messages.length; j++) {

      const message = messages[j];
      const body = message.getPlainBody();

      const lowerBody = body.toLowerCase();

      const isCancellation =
        lowerBody.includes("can't attend") ||
        lowerBody.includes("cannot attend") ||
        lowerBody.includes("can't make it") ||
        lowerBody.includes("cannot make it") ||
        lowerBody.includes("please cancel") ||
        lowerBody.includes("cancel the meeting");

      if (!isCancellation) {
        continue;
      }

      const meetingIdMatch = body.match(
        /Meeting ID:\s*(M\d+)/i
      );

      if (!meetingIdMatch) {
        Logger.log(
          "Cancellation found but Meeting ID could not be identified."
        );
        continue;
      }

      const meetingId = meetingIdMatch[1];

      Logger.log(
        "Cancellation request detected for " + meetingId
      );

      // Find meeting in Sheet
      for (let k = 0; k < data.length; k++) {

        const row = data[k];

        const currentMeetingId = row[0];
        const email = row[2];
        const status = row[8];
        const cancellationProcessed = row[11];

        if (currentMeetingId !== meetingId) {
          continue;
        }

        Logger.log(
          "Meeting found in Sheet: " + meetingId
        );

        // Don't process the same cancellation twice
        if (
          String(cancellationProcessed).toUpperCase() === "YES"
        ) {
          Logger.log(
            "Cancellation already processed for " + meetingId
          );
          break;
        }

        // Only cancel scheduled meetings
        if (
          String(status).toLowerCase() !== "scheduled"
        ) {
          Logger.log(
            "Skipping " + meetingId +
            " because status is " + status
          );
          break;
        }

        // Cancel the meeting
        cancelMeeting(meetingId);

        // Mark cancellation as processed
        sheet
          .getRange(k + 2, 12)
          .setValue("YES");

        Logger.log(
          "Cancellation processed for " + meetingId
        );

        break;
      }
    }
  }

  Logger.log("Cancellation processing completed.");
}