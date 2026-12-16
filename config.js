/**
 * Meeting Automation System - settings and sheet column positions.
 */

// =============================================
// CONFIGURATION
// All settings in one place. Change values here,
// not inside the functions.
// =============================================

const CONFIG = {
  MEETINGS_SHEET: "Meetings",
  LOGS_SHEET: "Automation logs",

  NUM_COLUMNS: 14,                 // A to N
  MEETING_DURATION_MINUTES: 30,    // length of each meeting / Calendar event
  REMINDER_MINUTES_BEFORE: 60,     // send reminder when meeting is this close

  // YOUR email address. Reschedule requests and questions are sent here,
  // and the script ignores emails sent from this address.
  ORGANISER_EMAIL: "bhartithakran2006@gmail.com",

  // Only replies to our own meeting emails (saves AI quota).
  // In Gmail search, { } means OR.
  GMAIL_SEARCH: 'in:inbox newer_than:3d {subject:"Meeting Confirmation" subject:"Meeting Reminder" subject:"Invitation: Meeting" subject:"Meeting Updated"}',

  REPLIES_SHEET: "Email Replies",

  // AI settings
  GEMINI_MODEL: "gemini-3.5-flash-lite",
  AI_MIN_CONFIDENCE: 0.7,          // below this, a cancel goes to you for review
  MAX_AI_CALLS_PER_RUN: 20,        // protects the free quota; the rest wait for next run

  // Booking page (web app)
  BOOKING: {
    HOST_NAME: "Bharti",              // shown on the booking page and in emails
    MEETING_TITLE: "30-minute meeting",
    REQUIRE_APPROVAL: true,           // false = bookings are confirmed instantly
    WORK_DAYS: [1, 2, 3, 4, 5],       // 0 = Sunday ... 6 = Saturday
    START_HOUR: 10,                   // first slot starts at 10:00
    END_HOUR: 18,                     // last slot ends by 18:00
    SLOT_MINUTES: 30,
    DAYS_AHEAD: 14,                   // how far ahead people can book
    MIN_NOTICE_MINUTES: 120,          // no bookings starting sooner than this
    MAX_UPCOMING_PER_EMAIL: 3,        // spam limit per email address
    PENDING_EXPIRY_HOURS: 24,         // unanswered requests expire after this
    CHECK_CALENDAR_BUSY: true,        // also hide times when your Calendar is busy
    DEFAULT_MEETING_LINK: "https://meet.google.com/nji-qecu-who"
  },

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
  CANCEL_PROCESSED: 11,
  SCHEDULED_FOR: 12,     // the date/time the Calendar event was made for
  TOPIC: 13              // optional topic from the booking page
};
