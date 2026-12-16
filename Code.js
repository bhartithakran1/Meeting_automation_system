/**
 * Meeting Automation System - main logic.
 * Triggers: processMeetings and processReplies (every 5-10 minutes).
 * Settings are in config.js, tests in tests.js.
 */

// =============================================
// MAIN FUNCTION 1: PROCESS MEETINGS
// Run by a time-driven trigger every few minutes.
// =============================================

function processMeetings() {
  // a lock stops two runs from working at the same time,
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

  // also read what the cells SHOW, used for the time column
  const displayData = range.getDisplayValues();

  const now = new Date();

  // The same Meeting ID in two rows would make the script act on the
  // wrong meeting, so those rows are skipped until the ID is fixed.
  const duplicates = findDuplicateIds(data);

  for (let i = 0; i < data.length; i++) {
    const rowNumber = i + 2;
    const row = data[i];

    if (duplicates.has(normalizeMeetingId(row[COL.ID]))) {
      Logger.log(
        "Row " + rowNumber + " skipped: Meeting ID " + normalizeMeetingId(row[COL.ID]) +
        " is used in more than one row. Give each meeting a unique ID."
      );
      continue;
    }

    // if one row fails (e.g. a wrong email address),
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
  let reminderSent = row[COL.REMINDER_SENT];
  const status = row[COL.STATUS];
  const calendarEventId = row[COL.EVENT_ID];
  const scheduledFor = row[COL.SCHEDULED_FOR];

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
  // STATUS CHECK
  // -----------------------------------------

  const currentStatus = String(status).trim().toLowerCase();

  // Finished meetings need no more work
  if (["cancelled", "completed", "declined", "expired"].indexOf(currentStatus) !== -1) {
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

  // Waiting for the organiser's approval: no event or emails yet.
  // Only check whether the request has expired.
  if (currentStatus === "pending") {
    expirePendingIfOld(sheet, row, rowNumber, meetingId, name, email, meetingDateTime, now);
    return;
  }

  // mark Completed when the meeting ENDS, not when it starts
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
  // TIME CHANGED IN THE SHEET? (rescheduling)
  // Column M remembers the time the Calendar event was made for.
  // If the Date/Time columns now say something different, move
  // the event, tell the participant, and reset the reminder.
  // -----------------------------------------

  if (calendarEventId) {
    if (!(scheduledFor instanceof Date)) {
      // Older rows from before this feature: just remember the time
      sheet.getRange(rowNumber, COL.SCHEDULED_FOR + 1).setValue(meetingDateTime);
    } else if (Math.abs(scheduledFor.getTime() - meetingDateTime.getTime()) >= 60 * 1000) {
      rescheduleMeeting(
        sheet, rowNumber, meetingId, name, email,
        meetingDateTime, meetingLink, calendarEventId, scheduledFor
      );
      reminderSent = "";   // so a reminder is sent for the NEW time
    }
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
    sheet.getRange(rowNumber, COL.SCHEDULED_FOR + 1).setValue(meetingDateTime);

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
  // Sent on the first run when the meeting is within 60 minutes,
  // so a late or skipped trigger run can't make us miss it.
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
  // a time cell stored as a real time value is read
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

  // JavaScript silently turns 31/02 into 3 March.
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
    // 24-hour format such as 14:30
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

  // The Meeting ID is in the email body too, so it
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


function sendUpdatedEmail(meetingId, name, email, newDateTime, meetingLink, oldDateTime) {
  const timezone = Session.getScriptTimeZone();
  const format = function (d, pattern) { return Utilities.formatDate(d, timezone, pattern); };

  const subject = "Meeting Updated - " + meetingId;

  const body =
    "Hi " + name + ",\n\n" +
    "Your meeting has been moved to a new time.\n\n" +
    "Meeting ID: " + meetingId + "\n" +
    "New date: " + format(newDateTime, "dd/MM/yyyy") + "\n" +
    "New time: " + format(newDateTime, "hh:mm a") + "\n" +
    "(Previously: " + format(oldDateTime, "dd/MM/yyyy hh:mm a") + ")\n" +
    "Meeting Link: " + meetingLink + "\n\n" +
    "Looking forward to seeing you!\n\n" +
    "Best regards,\n" +
    "Meeting Automation System";

  GmailApp.sendEmail(email, subject, body);
}


// =============================================
// CALENDAR
// =============================================

// Moves an existing meeting to a new time (called when the
// Date/Time in the sheet was changed).
function rescheduleMeeting(sheet, rowNumber, meetingId, name, email, newDateTime, meetingLink, calendarEventId, oldDateTime) {
  const endTime = new Date(
    newDateTime.getTime() + CONFIG.MEETING_DURATION_MINUTES * 60 * 1000
  );

  const event = CalendarApp.getDefaultCalendar().getEventById(calendarEventId);

  if (event) {
    event.setTime(newDateTime, endTime);
  } else {
    // Event was deleted by hand: make a new one
    const newId = createCalendarEvent(meetingId, name, email, newDateTime, meetingLink);
    sheet.getRange(rowNumber, COL.EVENT_ID + 1).setValue(newId);
  }

  sendUpdatedEmail(meetingId, name, email, newDateTime, meetingLink, oldDateTime);

  sheet.getRange(rowNumber, COL.REMINDER_SENT + 1).setValue("");

  // Saved LAST: if anything above fails, the next run tries again
  sheet.getRange(rowNumber, COL.SCHEDULED_FOR + 1).setValue(newDateTime);

  Logger.log("Meeting " + meetingId + " moved to " + newDateTime);
  logAutomationEvent(
    meetingId, "Meeting Rescheduled", email, "Success",
    "Moved from " + oldDateTime + " to " + newDateTime
  );
}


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
// MAIN FUNCTION 2: PROCESS REPLIES
// Reads replies to meeting emails, asks the AI what each
// person wants, and acts on it.
// Run by a time-driven trigger every few minutes.
// =============================================

function processReplies() {
  // Same lock as processMeetings, so the two never edit the sheet at once
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    Logger.log("Another run is still working. Skipping this run.");
    return;
  }

  try {
    processAllReplies();
  } finally {
    lock.releaseLock();
  }
}

// Old name, kept so existing triggers keep working.
function processCancellationEmails() {
  processReplies();
}

function processAllReplies() {
  const organiser = getOrganiserEmail();

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName(CONFIG.MEETINGS_SHEET);

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    Logger.log("No meetings found.");
    return;
  }

  // Everything one reply needs, shared across the run
  const ctx = {
    organiser: organiser,
    sheet: sheet,
    data: sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS).getValues(),
    processedIds: getProcessedIds(),     // memory: emails already handled
    aiCalls: 0
  };

  ctx.duplicates = findDuplicateIds(ctx.data);

  const threads = GmailApp.search(CONFIG.GMAIL_SEARCH);
  Logger.log("Threads found: " + threads.length);

  for (let i = 0; i < threads.length; i++) {
    const messages = threads[i].getMessages();

    for (let j = 0; j < messages.length; j++) {
      // If one email causes an error, log it and carry on with the
      // others. It is not recorded, so it is tried again next run.
      try {
        const outcome = handleOneReply(messages[j], ctx);

        if (outcome === "STOP") {
          Logger.log("AI call limit reached for this run. Remaining emails wait for next run.");
          Logger.log("Reply processing completed.");
          return;
        }
      } catch (error) {
        Logger.log("Reply " + messages[j].getId() + " failed: " + error.message);
        logAutomationEvent(
          "", "Reply Processing Error", messages[j].getFrom(), "Failed",
          error.message + " (will retry next run)"
        );
      }
    }
  }

  Logger.log("Reply processing completed.");
}

// Handles one email. Returns "STOP" when the AI limit is reached.
function handleOneReply(message, ctx) {
  const messageId = message.getId();

  // 1. Already handled? Skip (no AI call)
  if (ctx.processedIds.has(messageId)) {
    return;
  }

  const sender = extractEmailAddress(message.getFrom());

  // 2. Our own emails (the confirmation itself, etc.) are in the
  //    same thread. Skip them silently.
  if (sender === ctx.organiser) {
    return;
  }

  const body = message.getPlainBody();
  const meetingId = extractMeetingId(message.getSubject(), body);

  // 3. Cheap checks BEFORE using the AI, to save quota
  if (!meetingId) {
    recordReply(messageId, sender, "", null, "-", "Ignored: no Meeting ID", body);
    ctx.processedIds.add(messageId);
    return;
  }

  // Duplicate ID in the sheet: don't guess which meeting they mean.
  // Not recorded, so it is handled once the sheet is fixed.
  if (ctx.duplicates.has(meetingId)) {
    Logger.log("Reply for " + meetingId + " waiting: this Meeting ID is used in more than one row.");
    return;
  }

  const k = findMeetingIndex(ctx.data, meetingId);

  if (k === -1) {
    recordReply(messageId, sender, meetingId, null, "-", "Ignored: meeting not in sheet", body);
    ctx.processedIds.add(messageId);
    return;
  }

  const row = ctx.data[k];
  const participant = String(row[COL.EMAIL]).trim().toLowerCase();

  // Only the participant of THIS meeting may act on it
  if (sender !== participant) {
    recordReply(messageId, sender, meetingId, null, "-", "Ignored: sender is not the participant", body);
    ctx.processedIds.add(messageId);
    return;
  }

  const status = String(row[COL.STATUS]).trim().toLowerCase();

  if (status !== "scheduled") {
    recordReply(messageId, sender, meetingId, null, "-", "Ignored: meeting is " + row[COL.STATUS], body);
    ctx.processedIds.add(messageId);
    return;
  }

  // 4. Protect the quota: stop after the limit, rest wait for next run
  if (ctx.aiCalls >= CONFIG.MAX_AI_CALLS_PER_RUN) {
    return "STOP";
  }

  // 5. What does the person want?
  ctx.aiCalls++;
  const result = understandReply(body);

  Logger.log(
    "Reply from " + sender + " for " + meetingId + ": " +
    result.intent + " (" + result.method + ")"
  );

  // 6. Act on it
  const action = actOnReply(result, meetingId, sender, body, ctx.sheet, k, row);

  // action is null when cancelling failed: don't record it,
  // so it is tried again on the next run
  if (action === null) {
    Logger.log("Cancellation FAILED for " + meetingId + " - will retry on next run.");
    return;
  }

  recordReply(messageId, sender, meetingId, result, result.method, action, body);
  ctx.processedIds.add(messageId);
}

// Asks the AI; if the AI fails (down, quota, bad key), falls back
// to the keyword check so the system keeps working.
function understandReply(body) {
  try {
    const ai = classifyEmailWithAI(body);
    ai.method = "AI";
    return ai;
  } catch (error) {
    Logger.log("AI failed, using keywords instead: " + error.message);

    return {
      intent: isCancellationRequest(body) ? "cancel" : "other",
      meetingId: null,
      newTime: null,
      confidence: null,
      method: "Keywords (AI failed)"
    };
  }
}

// Does the right thing for each intent.
// Returns a short description of the action, or null if cancelling failed.
function actOnReply(result, meetingId, sender, body, sheet, k, row) {
  const intent = result.intent;

  if (intent === "cancel") {
    // Human in the loop: if the AI is unsure, ask the organiser
    if (result.method === "AI" && result.confidence < CONFIG.AI_MIN_CONFIDENCE) {
      notifyOrganiser(
        "Possible cancellation for " + meetingId + " - please check",
        "The AI thinks this may be a cancellation, but it is not sure " +
        "(confidence " + result.confidence + "), so nothing was changed.",
        meetingId, sender, body
      );
      return "Unsure cancel: sent to organiser for review";
    }

    const cancelled = cancelMeeting(meetingId);

    if (!cancelled) {
      return null;
    }

    sheet.getRange(k + 2, COL.CANCEL_PROCESSED + 1).setValue("YES");

    // Keep the in-memory copy up to date for the rest of this run
    row[COL.STATUS] = "Cancelled";
    row[COL.CANCEL_PROCESSED] = "YES";

    return "Meeting cancelled";
  }

  if (intent === "reschedule") {
    notifyOrganiser(
      "Reschedule request for " + meetingId,
      "The participant wants to change the time" +
      (result.newTime ? " to: " + result.newTime : "") + ".\n" +
      "The meeting is still scheduled. If you agree, change the Date/Time in the sheet: " +
      "the Calendar event and the participant will be updated automatically.",
      meetingId, sender, body
    );
    logAutomationEvent(meetingId, "Reschedule Requested", sender, "Success", "New time: " + (result.newTime || "not given"));
    return "Reschedule request sent to organiser";
  }

  if (intent === "question") {
    notifyOrganiser(
      "Question about " + meetingId,
      "The participant asked a question. Please reply to them directly.",
      meetingId, sender, body
    );
    return "Question forwarded to organiser";
  }

  if (intent === "confirm") {
    logAutomationEvent(meetingId, "Attendance Confirmed", sender, "Success", "Participant confirmed by email");
    return "Participant confirmed";
  }

  return "No action needed";
}


// =============================================
// REPLY HELPERS
// =============================================

function getOrganiserEmail() {
  const email = String(CONFIG.ORGANISER_EMAIL).trim().toLowerCase();

  if (!email || email.indexOf("@") === -1) {
    throw new Error("Set ORGANISER_EMAIL in CONFIG to your own email address.");
  }

  return email;
}

// Sends an email to you (the organiser)
function notifyOrganiser(subject, message, meetingId, sender, originalBody) {
  // Note: this subject must NOT contain "Meeting Confirmation" or
  // "Meeting Reminder", or the script would pick it up as a reply.
  GmailApp.sendEmail(
    getOrganiserEmail(),
    "[Meeting Bot] " + subject,
    message + "\n\n" +
    "Meeting ID: " + meetingId + "\n" +
    "From: " + sender + "\n\n" +
    "Their message:\n" +
    "----------------------------------------\n" +
    getNewestMessageText(originalBody).slice(0, 2000),
    { replyTo: sender }   // clicking Reply goes straight to the participant
  );
}

// Keeps only what the person just wrote, removing the older
// quoted emails ("On ... wrote:" and lines starting with ">").
function getNewestMessageText(body) {
  const lines = String(body).split("\n");
  const kept = [];

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    const nextLine = String(lines[i + 1] || "");

    const isQuoteHeader =
      line.startsWith("On ") &&
      (line.includes("wrote:") || nextLine.includes("wrote:"));

    if (isQuoteHeader || line.startsWith(">")) {
      break;
    }

    kept.push(lines[i]);
  }

  const text = kept.join("\n").trim();
  return text || String(body).trim();   // if nothing left, keep the original
}

// The "Email Replies" sheet: created automatically the first time
function getRepliesSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(CONFIG.REPLIES_SHEET);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(CONFIG.REPLIES_SHEET);
    sheet.appendRow([
      "Message ID", "Processed At", "From", "Meeting ID",
      "Intent", "Confidence", "Method", "Action", "Email (start)",
      "Requested Time", "Done"
    ]);
    sheet.setFrozenRows(1);
  }

  // Sheets made before the dashboard: add the two newer headers
  if (sheet.getRange(1, 10).getValue() === "") {
    sheet.getRange(1, 10, 1, 2).setValues([["Requested Time", "Done"]]);
  }

  return sheet;
}

// Reads column A of "Email Replies" = every email already handled
function getProcessedIds() {
  const sheet = getRepliesSheet();
  const lastRow = sheet.getLastRow();
  const ids = new Set();

  if (lastRow < 2) {
    return ids;
  }

  sheet.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function (r) {
    ids.add(String(r[0]));
  });

  return ids;
}

// Adds one row to "Email Replies"
function recordReply(messageId, sender, meetingId, result, method, action, body) {
  // First line of their message only, for a quick look
  const snippet = String(body).replace(/\s+/g, " ").trim().slice(0, 150);

  getRepliesSheet().appendRow([
    messageId,
    new Date(),
    sender,
    meetingId,
    result ? result.intent : "-",
    result && result.confidence !== null ? result.confidence : "-",
    method,
    action,
    snippet,
    result && result.newTime ? result.newTime : "",   // for reschedule requests
    ""                                                  // "Done" (set from the dashboard)
  ]);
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

  if (findDuplicateIds(data).has(meetingId)) {
    Logger.log("Not cancelling " + meetingId + ": this Meeting ID is used in more than one row.");
    return false;
  }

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
// IDs are always compared in the same format
function normalizeMeetingId(value) {
  return String(value || "").trim().toUpperCase();
}

// Returns the set of Meeting IDs that appear in more than one row
function findDuplicateIds(data) {
  const seen = new Set();
  const duplicates = new Set();

  data.forEach(function (row) {
    const id = normalizeMeetingId(row[COL.ID]);
    if (!id) return;
    if (seen.has(id)) duplicates.add(id);
    seen.add(id);
  });

  return duplicates;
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

// phones often type a curly apostrophe (can’t).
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
// AI EMAIL UNDERSTANDING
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
    "- newTime: if intent is reschedule, ONLY the requested date/time words (e.g. \"6 PM\", \"4 PM tomorrow\"), else null\n" +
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
