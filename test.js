/**
 * Meeting Automation System - test and debug functions.
 */

// =============================================
// TEST AND DEBUG FUNCTIONS
// Safe to run from the editor. None of these send emails,
// create events or change the sheet.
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

// Shows which replies the search finds and what the keyword check
// thinks, without changing anything or using the AI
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
