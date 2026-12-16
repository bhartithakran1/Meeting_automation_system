// =============================================
// CONFIGURATION
// All settings in one place. Change values here,
// not inside the functions.
// =============================================

const CONFIG = {
  GEMINI_MODEL: "gemini-3.5-flash-lite",
  MEETINGS_SHEET: "Meetings",
  LOGS_SHEET: "Automation logs",

  NUM_COLUMNS: 12,                 // A to L
  MEETING_DURATION_MINUTES: 60,    // length of each Calendar event
  REMINDER_MINUTES_BEFORE: 60,     // send reminder when meeting is this close

  // FIX (Bug 3 / 8): only look in the inbox (not Sent, Spam or Trash)
  GMAIL_SEARCH: "in:inbox newer_than:2d",

  CANCEL_PHRASES: [
    "can't attend",
    "cannot attend",
    "can't make it",
    "cannot make it",
    "please cancel",
    "cancel the meeting"
  ]
};

// Column positions in the "values" array (0 = column A).
// To write to the sheet, use COL.X + 1 (sheet columns start at 1).
const COL = {
  ID: 0,
  NAME: 1,
  EMAIL: 2,
  DATE: 3,
  TIME: 4,
  LINK: 5,
  EMAIL_SENT: 6,
  REMINDER_SENT: 7,
  STATUS: 8,
  CREATED_AT: 9,
  EVENT_ID: 10,
  CANCEL_PROCESSED: 11
};


// =============================================
// MAIN FUNCTION 1: PROCESS MEETINGS
// Run by a time-driven trigger every few minutes.
// =============================================

function processMeetings() {
  // FIX (Safety): a lock stops two runs from working at the same time,
  // which could otherwise send the same email twice.
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    Logger.log("Another run is still working. Skipping this run.");
    return;
  }

  try {
    processAllMeetings();
  } finally {
    lock.releaseLock();
  }
}

function processAllMeetings() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(CONFIG.MEETINGS_SHEET);

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return;
  }

  const range = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS);
  const data = range.getValues();

  // FIX (Bug 10): also read what the cells SHOW, used for the time column
  const displayData = range.getDisplayValues();

  const now = new Date();

  for (let i = 0; i < data.length; i++) {
    const rowNumber = i + 2;
    const row = data[i];

    // FIX (Bug 4): if one row fails (e.g. a wrong email address),
    // log the error and continue with the next row instead of
    // stopping the whole run.
    try {
      processOneMeeting(sheet, row, displayData[i], rowNumber, now);
    } catch (error) {
      Logger.log("Row " + rowNumber + " failed: " + error.message);

      logAutomationEvent(
        normalizeMeetingId(row[COL.ID]),
        "Processing Error",
        row[COL.EMAIL],
        "Failed",
        "Row " + rowNumber + ": " + error.message
      );
    }
  }

  Logger.log("Meeting processing completed.");
}

function processOneMeeting(sheet, row, displayRow, rowNumber, now) {
  const meetingId = normalizeMeetingId(row[COL.ID]);
  const name = row[COL.NAME];
  const email = String(row[COL.EMAIL]).trim();
  const meetingDate = row[COL.DATE];
  const meetingTime = row[COL.TIME];
  const meetingLink = row[COL.LINK];
  const emailSent = row[COL.EMAIL_SENT];
  const reminderSent = row[COL.REMINDER_SENT];
  const status = row[COL.STATUS];
  const calendarEventId = row[COL.EVENT_ID];

  // Skip empty rows
  if (!meetingId && !name && !email) {
    return;
  }

  // Validate required fields
  if (!meetingId || !name || !email || !meetingDate || !meetingTime) {
    Logger.log("Row " + rowNumber + " skipped: missing required information.");
    return;
  }

  // -----------------------------------------
  // STATUS CHECK (Bug 1 fix)
  // -----------------------------------------

  const currentStatus = String(status).trim().toLowerCase();

  // A cancelled or completed meeting needs no more work
  if (currentStatus === "cancelled" || currentStatus === "completed") {
    return;
  }

  // -----------------------------------------
  // WORK OUT THE MEETING TIME
  // -----------------------------------------

  const meetingDateTime = createMeetingDateTime(
    meetingDate,
    meetingTime,
    displayRow[COL.TIME]
  );

  if (!meetingDateTime) {
    Logger.log("Row " + rowNumber + " skipped: invalid date/time.");
    return;
  }

  const minutesUntilMeeting =
    (meetingDateTime.getTime() - now.getTime()) / (1000 * 60);

  Logger.log(
    "Meeting " + meetingId + " is approximately " +
    Math.round(minutesUntilMeeting) + " minutes away."
  );

  // FIX (Bug 12): mark Completed when the meeting ENDS, not when it starts
  if (minutesUntilMeeting <= -CONFIG.MEETING_DURATION_MINUTES) {
    sheet.getRange(rowNumber, COL.STATUS + 1).setValue("Completed");
    Logger.log("Meeting " + meetingId + " marked as Completed.");
    logAutomationEvent(meetingId, "Meeting Completed", email, "Success", "Meeting time has passed");
    return;
  }

  // Meeting is happening right now: nothing to send
  if (minutesUntilMeeting <= 0) {
    return;
  }

  // New meeting: set status to Scheduled (only when empty)
  if (currentStatus === "") {
    sheet.getRange(rowNumber, COL.STATUS + 1).setValue("Scheduled");
  }

  // -----------------------------------------
  // CREATE CALENDAR EVENT (once)
  // -----------------------------------------

  if (!calendarEventId) {
    const eventId = createCalendarEvent(
      meetingId,
      name,
      email,
      meetingDateTime,
      meetingLink
    );

    sheet.getRange(rowNumber, COL.EVENT_ID + 1).setValue(eventId);

    logAutomationEvent(meetingId, "Calendar Event Created", email, "Success", "Calendar event created successfully");
    Logger.log("Calendar event created for " + meetingId);
  }

  // -----------------------------------------
  // SEND CONFIRMATION EMAIL (once)
  // -----------------------------------------

  if (String(emailSent).toUpperCase() !== "YES") {
    sendConfirmationEmail(meetingId, name, email, meetingDateTime, meetingLink);

    sheet.getRange(rowNumber, COL.EMAIL_SENT + 1).setValue("YES");

    Logger.log("Confirmation email sent to " + email);
    logAutomationEvent(meetingId, "Confirmation Email", email, "Success", "Confirmation email sent successfully");
  }

  // -----------------------------------------
  // SEND REMINDER (once)
  // FIX (Bug 9): instead of a narrow 55-65 minute window, send it
  // on the first run when the meeting is within 60 minutes. A late
  // or skipped trigger run can no longer make us miss the reminder.
  // -----------------------------------------

  if (
    minutesUntilMeeting <= CONFIG.REMINDER_MINUTES_BEFORE &&
    String(reminderSent).toUpperCase() !== "YES"
  ) {
    sendReminderEmail(meetingId, name, email, meetingDateTime, meetingLink);

    sheet.getRange(rowNumber, COL.REMINDER_SENT + 1).setValue("YES");

    Logger.log("Reminder sent to " + email);
    logAutomationEvent(meetingId, "Reminder", email, "Success", "Reminder sent successfully");
  }
}


// =============================================
// CREATE MEETING DATE + TIME
// Returns a Date, or null if the date/time is invalid.
// =============================================

function createMeetingDateTime(meetingDate, meetingTime, displayTime) {
  let day;
  let month;
  let year;

  // -----------------------------------------
  // DATE
  // -----------------------------------------

  if (meetingDate instanceof Date) {
    day = meetingDate.getDate();
    month = meetingDate.getMonth();
    year = meetingDate.getFullYear();
  } else {
    // Text such as 24/08/2026
    const dateParts = String(meetingDate).trim().split("/");

    if (dateParts.length !== 3) {
      return null;
    }

    day = Number(dateParts[0]);
    month = Number(dateParts[1]) - 1;   // JavaScript months start at 0
    year = Number(dateParts[2]);
  }

  // -----------------------------------------
  // TIME
  // FIX (Bug 10): a time cell stored as a real time value is read
  // from what the cell SHOWS (e.g. "3:00 PM"). Reading the raw value
  // can be a few minutes off because of old 1899 time-zone offsets.
  // -----------------------------------------

  let timeParts = null;

  if (meetingTime instanceof Date) {
    timeParts = parseTimeText(displayTime);

    // Fallback: use the raw value if the shown text can't be read
    if (!timeParts) {
      timeParts = {
        hours: meetingTime.getHours(),
        minutes: meetingTime.getMinutes()
      };
    }
  } else {
    timeParts = parseTimeText(meetingTime);
  }

  if (!timeParts) {
    return null;
  }

  // -----------------------------------------
  // BUILD AND VALIDATE
  // -----------------------------------------

  const meetingDateTime = new Date(
    year, month, day,
    timeParts.hours, timeParts.minutes, 0, 0
  );

  if (isNaN(meetingDateTime.getTime())) {
    return null;
  }

  // FIX (Bug 11): JavaScript silently turns 31/02 into 3 March.
  // If the day or month changed, the date was invalid.
  if (
    meetingDateTime.getDate() !== day ||
    meetingDateTime.getMonth() !== month
  ) {
    return null;
  }

  return meetingDateTime;
}

// Reads times like "3:00 PM", "03:00:00 PM", "15:00" or "15:00:00".
// Returns { hours, minutes } in 24-hour format, or null.
function parseTimeText(text) {
  const timeString = String(text || "")
    .trim()
    .toUpperCase()
    .replace(/\./g, "");      // "p.m." → "PM"

  const match = timeString.match(
    /^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/
  );

  if (!match) {
    return null;
  }

  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const period = match[3];          // "AM", "PM" or undefined

  if (minutes > 59) {
    return null;
  }

  if (period) {
    // 12-hour format
    if (hours < 1 || hours > 12) return null;
    if (period === "PM" && hours !== 12) hours += 12;
    if (period === "AM" && hours === 12) hours = 0;
  } else {
    // FIX (Bug 11): 24-hour format such as 14:30 is now accepted
    if (hours > 23) return null;
  }

  return { hours: hours, minutes: minutes };
}


// =============================================
// EMAILS
// =============================================

function sendConfirmationEmail(meetingId, name, email, meetingDateTime, meetingLink) {
  const timezone = Session.getScriptTimeZone();

  const formattedDate = Utilities.formatDate(meetingDateTime, timezone, "dd/MM/yyyy");
  const formattedTime = Utilities.formatDate(meetingDateTime, timezone, "hh:mm a");

  const subject = "Meeting Confirmation - " + meetingId;

  // FIX (Bug 7): the Meeting ID is now in the email body too, so it
  // appears in the quoted text when the participant clicks Reply.
  // (Careful: never put cancellation phrases in our own emails,
  // or the script would detect them in quoted replies.)
  const body =
    "Hi " + name + ",\n\n" +
    "This is a confirmation for your upcoming meeting.\n\n" +
    "Meeting ID: " + meetingId + "\n" +
    "Date: " + formattedDate + "\n" +
    "Time: " + formattedTime + "\n" +
    "Meeting Link: " + meetingLink + "\n\n" +
    "Looking forward to seeing you!\n\n" +
    "Best regards,\n" +
    "Meeting Automation System";

  GmailApp.sendEmail(email, subject, body);
}

function sendReminderEmail(meetingId, name, email, meetingDateTime, meetingLink) {
  const timezone = Session.getScriptTimeZone();

  const formattedDate = Utilities.formatDate(meetingDateTime, timezone, "dd/MM/yyyy");
  const formattedTime = Utilities.formatDate(meetingDateTime, timezone, "hh:mm a");

  // FIX (Bug 7): Meeting ID added to the subject and body
  const subject = "Meeting Reminder - " + meetingId;

  const body =
    "Hi " + name + ",\n\n" +
    "This is a reminder that your meeting starts soon.\n\n" +
    "Meeting ID: " + meetingId + "\n" +
    "Date: " + formattedDate + "\n" +
    "Time: " + formattedTime + "\n" +
    "Meeting Link: " + meetingLink + "\n\n" +
    "See you there!\n\n" +
    "Best regards,\n" +
    "Meeting Automation System";

  GmailApp.sendEmail(email, subject, body);
}


// =============================================
// CALENDAR
// =============================================

function createCalendarEvent(meetingId, name, email, meetingDateTime, meetingLink) {
  const calendar = CalendarApp.getDefaultCalendar();

  const startTime = new Date(meetingDateTime);
  const endTime = new Date(
    startTime.getTime() + CONFIG.MEETING_DURATION_MINUTES * 60 * 1000
  );

  const title = "Meeting - " + meetingId;

  const description =
    "Meeting ID: " + meetingId + "\n" +
    "Participant: " + name + "\n" +
    "Email: " + email + "\n" +
    "Meeting Link: " + meetingLink;

  const event = calendar.createEvent(title, startTime, endTime, {
    description: description,
    guests: email,
    sendInvites: true
  });

  Logger.log("Calendar event created: " + event.getId());

  return event.getId();
}


// =============================================
// LOGGING
// =============================================

function logAutomationEvent(meetingId, event, email, status, details) {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(CONFIG.LOGS_SHEET);

  if (!sheet) {
    Logger.log("Automation logs sheet not found.");
    return;
  }

  sheet.appendRow([new Date(), meetingId, event, email, status, details]);
}


// =============================================
// MAIN FUNCTION 2: PROCESS CANCELLATION EMAILS
// Run by a time-driven trigger every few minutes.
// =============================================

function processCancellationEmails() {
  // Same lock as processMeetings, so the two never edit the sheet at once
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    Logger.log("Another run is still working. Skipping this run.");
    return;
  }

  try {
    processAllCancellationEmails();
  } finally {
    lock.releaseLock();
  }
}

function processAllCancellationEmails() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(CONFIG.MEETINGS_SHEET);

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS).getValues();

  const threads = GmailApp.search(CONFIG.GMAIL_SEARCH);
  Logger.log("Threads found: " + threads.length);

  for (let i = 0; i < threads.length; i++) {
    const messages = threads[i].getMessages();

    for (let j = 0; j < messages.length; j++) {
      const message = messages[j];
      const body = message.getPlainBody();

      // Step 1: is this a cancellation request?
      if (!isCancellationRequest(body)) {
        continue;
      }

      // Step 2: which meeting? (body first, then subject)
      const meetingId = extractMeetingId(message.getSubject(), body);

      if (!meetingId) {
        Logger.log("Cancellation found but Meeting ID could not be identified.");
        continue;
      }

      Logger.log("Cancellation request detected for " + meetingId);

      // Step 3: find the meeting in the sheet
      const k = findMeetingIndex(data, meetingId);

      if (k === -1) {
        Logger.log("Meeting " + meetingId + " was not found in the sheet.");
        continue;
      }

      const row = data[k];

      // Already handled?
      if (String(row[COL.CANCEL_PROCESSED]).toUpperCase() === "YES") {
        continue;
      }

      // Only scheduled meetings can be cancelled
      if (String(row[COL.STATUS]).trim().toLowerCase() !== "scheduled") {
        Logger.log("Skipping " + meetingId + " because status is " + row[COL.STATUS]);
        continue;
      }

      // FIX (Bug 3): only the participant of THIS meeting may cancel it
      const sender = extractEmailAddress(message.getFrom());
      const participant = String(row[COL.EMAIL]).trim().toLowerCase();

      if (sender !== participant) {
        Logger.log(
          "Ignored cancellation for " + meetingId +
          ": sent by " + sender + ", but participant is " + participant
        );
        continue;
      }

      // Step 4: cancel it
      // FIX (Bug 2): only mark as processed if cancellation really worked
      const cancelled = cancelMeeting(meetingId);

      if (cancelled) {
        sheet.getRange(k + 2, COL.CANCEL_PROCESSED + 1).setValue("YES");

        // Keep our in-memory copy up to date too, so a second
        // email about the same meeting in this run is skipped
        row[COL.STATUS] = "Cancelled";
        row[COL.CANCEL_PROCESSED] = "YES";

        Logger.log("Cancellation processed for " + meetingId);
      } else {
        Logger.log("Cancellation FAILED for " + meetingId + " - will retry on next run.");
      }
    }
  }

  Logger.log("Cancellation processing completed.");
}


// =============================================
// CANCEL A MEETING
// Returns true if the meeting is now cancelled, false if it failed.
// =============================================

function cancelMeeting(meetingId) {
  meetingId = normalizeMeetingId(meetingId);

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(CONFIG.MEETINGS_SHEET);

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return false;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS).getValues();
  const i = findMeetingIndex(data, meetingId);

  if (i === -1) {
    Logger.log("Meeting " + meetingId + " was not found.");
    return false;
  }

  const row = data[i];
  const email = row[COL.EMAIL];
  const status = row[COL.STATUS];
  const calendarEventId = row[COL.EVENT_ID];

  Logger.log("Meeting found: " + meetingId);

  // Only cancel scheduled meetings
  if (String(status).trim().toLowerCase() !== "scheduled") {
    Logger.log("Meeting " + meetingId + " is not Scheduled. Skipping cancellation.");
    return false;
  }

  try {
    if (calendarEventId) {
      const event = CalendarApp.getDefaultCalendar().getEventById(calendarEventId);

      if (event) {
        event.deleteEvent();
        Logger.log("Calendar event cancelled for " + meetingId);
      } else {
        Logger.log("Calendar event already gone for " + meetingId);
      }
    } else {
      // No event was ever created, so there is nothing to delete.
      // The meeting itself can still be cancelled.
      Logger.log("No Calendar Event ID for " + meetingId + ". Nothing to delete.");
    }

    sheet.getRange(i + 2, COL.STATUS + 1).setValue("Cancelled");

    Logger.log("Meeting " + meetingId + " marked as Cancelled.");

    logAutomationEvent(
      meetingId,
      "Meeting Cancelled",
      email,
      "Success",
      "Meeting cancelled after participant requested cancellation"
    );

    return true;

  } catch (error) {
    Logger.log("Cancellation failed for " + meetingId + ": " + error.message);
    logAutomationEvent(meetingId, "Meeting Cancellation", email, "Failed", error.message);
    return false;
  }
}


// =============================================
// SMALL HELPER FUNCTIONS
// =============================================

// " m005 " → "M005"
// FIX (Bug 6): IDs are always compared in the same format
function normalizeMeetingId(value) {
  return String(value || "").trim().toUpperCase();
}

// Returns the array index of the meeting, or -1 if not found
function findMeetingIndex(data, meetingId) {
  const target = normalizeMeetingId(meetingId);

  for (let i = 0; i < data.length; i++) {
    if (normalizeMeetingId(data[i][COL.ID]) === target) {
      return i;
    }
  }

  return -1;
}

// FIX (Bug 8): phones often type a curly apostrophe (can’t).
// Turn all apostrophe types into a normal one before checking.
function isCancellationRequest(body) {
  const text = String(body)
    .toLowerCase()
    .replace(/[‘’`´]/g, "'");

  return CONFIG.CANCEL_PHRASES.some(function (phrase) {
    return text.includes(phrase);
  });
}

// Looks for "Meeting ID: M005" in the body, then "M005" in the subject
// (e.g. "Re: Meeting Confirmation - M005"). Returns "M005" or null.
function extractMeetingId(subject, body) {
  const bodyMatch = String(body).match(/Meeting ID:\s*(M\d+)/i);
  if (bodyMatch) {
    return normalizeMeetingId(bodyMatch[1]);
  }

  const subjectMatch = String(subject).match(/\b(M\d+)\b/i);
  if (subjectMatch) {
    return normalizeMeetingId(subjectMatch[1]);
  }

  return null;
}

// "Riya Sharma <Riya@Gmail.com>" → "riya@gmail.com"
function extractEmailAddress(fromField) {
  const text = String(fromField);
  const match = text.match(/<([^>]+)>/);
  return (match ? match[1] : text).trim().toLowerCase();
}


// =============================================
// TEST AND DEBUG FUNCTIONS
// (to be moved to tests.gs on Day 5)
// =============================================

function debugMeetingTime() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(CONFIG.MEETINGS_SHEET);
  const cell = sheet.getRange("E2");

  Logger.log("Spreadsheet: " + spreadsheet.getName());
  Logger.log("Cell: " + cell.getA1Notation());
  Logger.log("RAW VALUE: " + cell.getValue());
  Logger.log("DISPLAY VALUE: " + cell.getDisplayValue());
  Logger.log("FORMULA: " + cell.getFormula());
  Logger.log("SHEET TIMEZONE: " + spreadsheet.getSpreadsheetTimeZone());
  Logger.log("SCRIPT TIMEZONE: " + Session.getScriptTimeZone());
}

// Checks the helper functions without touching Gmail, Calendar or the sheet.
function testHelpers() {
  Logger.log(parseTimeText("3:00 PM"));          // {hours=15, minutes=0}
  Logger.log(parseTimeText("12:30 am"));         // {hours=0, minutes=30}
  Logger.log(parseTimeText("14:30"));            // {hours=14, minutes=30}
  Logger.log(parseTimeText("25:00"));            // null
  Logger.log(createMeetingDateTime("31/02/2026", "3:00 PM"));   // null
  Logger.log(normalizeMeetingId(" m005 "));      // M005
  Logger.log(isCancellationRequest("Sorry, I can’t attend"));   // true
  Logger.log(extractMeetingId("Re: Meeting Confirmation - m007", "Sorry"));   // M007
  Logger.log(extractEmailAddress("Riya <Riya@Gmail.com>"));    // riya@gmail.com
}

// Shows what WOULD be cancelled, without cancelling anything
function testCancellationDetection() {
  const threads = GmailApp.search(CONFIG.GMAIL_SEARCH);
  Logger.log("Threads found: " + threads.length);

  threads.forEach(function (thread) {
    thread.getMessages().forEach(function (message) {
      const body = message.getPlainBody();
      if (!isCancellationRequest(body)) return;

      Logger.log(
        "Cancellation from " + extractEmailAddress(message.getFrom()) +
        " for meeting " + extractMeetingId(message.getSubject(), body)
      );
    });
  });
}
// =============================================
// AI EMAIL UNDERSTANDING (Day 3)
// Sends an email to Gemini and gets back what the person wants.
// Returns { intent, meetingId, newTime, confidence }
// intent is one of: cancel, reschedule, confirm, question, other
// =============================================

function classifyEmailWithAI(emailText) {
  // The API key is stored in Script Properties, NOT in the code,
  // because the code is public on GitHub.
  const apiKey = PropertiesService
    .getScriptProperties()
    .getProperty("GEMINI_API_KEY");

  if (!apiKey) {
    throw new Error("GEMINI_API_KEY is missing. Add it in Project Settings > Script Properties.");
  }

  const instructions =
    "You read replies to meeting confirmation emails.\n" +
    "Decide what the sender wants, based ONLY on the newest message they wrote. " +
    "Ignore quoted older text (lines starting with '>' or after 'On ... wrote:').\n\n" +
    "Return JSON with exactly these keys:\n" +
    "- intent: one of \"cancel\", \"reschedule\", \"confirm\", \"question\", \"other\"\n" +
    "- meetingId: the meeting ID like \"M005\" if it appears anywhere in the email, else null\n" +
    "- newTime: the new date/time they ask for if intent is reschedule, as written, else null\n" +
    "- confidence: a number from 0 to 1\n\n" +
    "Examples:\n" +
    "\"I can attend, no need to cancel the meeting\" -> confirm\n" +
    "\"Something came up, I won't be able to join\" -> cancel\n" +
    "\"Can we move it to 4 PM tomorrow?\" -> reschedule, newTime \"4 PM tomorrow\"";

  const url =
    "https://generativelanguage.googleapis.com/v1beta/models/" +
    CONFIG.GEMINI_MODEL + ":generateContent";

  const payload = {
    contents: [{
      parts: [{
        // Limit length so very long email threads don't waste quota
        text: instructions + "\n\nEMAIL:\n" + String(emailText).slice(0, 4000)
      }]
    }],
    generationConfig: {
      responseMimeType: "application/json",   // ask Gemini for pure JSON
      temperature: 0                          // same input -> same answer
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true        // let us read the error instead of crashing
  });

  const code = response.getResponseCode();

  if (code !== 200) {
    throw new Error("Gemini API error " + code + ": " + response.getContentText().slice(0, 300));
  }

  // Gemini's answer is inside candidates[0].content.parts[0].text
  const data = JSON.parse(response.getContentText());
  const answerText = data.candidates[0].content.parts[0].text;
  const result = JSON.parse(answerText);

  const allowed = ["cancel", "reschedule", "confirm", "question", "other"];
  const intent = String(result.intent || "other").toLowerCase();

  return {
    intent: allowed.indexOf(intent) !== -1 ? intent : "other",
    meetingId: result.meetingId ? normalizeMeetingId(result.meetingId) : null,
    newTime: result.newTime || null,
    confidence: Number(result.confidence) || 0
  };
}

// Tries the AI on sample emails, including tricky ones that
// fool the old keyword check. Safe: changes nothing.
function testAI() {
  const samples = [
    "Sorry, I can't attend. Meeting ID: M005",
    "I can attend, no need to cancel the meeting. Meeting ID: M006",
    "Something urgent came up, I won't be able to join today. (M007)",
    "Could we push it to 5 PM tomorrow instead? Meeting ID: M008",
    "Thanks, see you then!",
    "Is this meeting online or in person? Meeting ID: M009"
  ];

  samples.forEach(function (text) {
    const result = classifyEmailWithAI(text);
    Logger.log(
      text + "\n   -> AI: " + JSON.stringify(result) +
      "\n   -> Old keyword check says cancel: " + isCancellationRequest(text)
    );
  });
}
