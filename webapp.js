/**
 * Meeting Automation System - web app (booking page + approvals).
 *
 * Deploy > New deployment > Web app
 *   Execute as: Me      Who has access: Anyone
 *
 * Pages:
 *   .../exec                              booking page (public)
 *   .../exec?page=review&id=M023&key=...  approve / decline one request (organiser only)
 *   .../exec?page=admin&key=...           admin dashboard (organiser only, see admin.gs)
 */

// =============================================
// PAGE ROUTING
// =============================================

function doGet(e) {
  const params = (e && e.parameter) || {};

  if (params.page === "review") {
    return renderReviewPage(params.id, params.key);
  }

  if (params.page === "admin") {
    return renderAdminPage(params.key);
  }

  const template = HtmlService.createTemplateFromFile("booking");
  template.hostName = CONFIG.BOOKING.HOST_NAME;
  template.meetingTitle = CONFIG.BOOKING.MEETING_TITLE;
  template.requireApproval = CONFIG.BOOKING.REQUIRE_APPROVAL;
  template.slotMinutes = CONFIG.BOOKING.SLOT_MINUTES;
  template.hoursText = describeWorkingHours();

  return template.evaluate()
    .setTitle("Book a meeting with " + CONFIG.BOOKING.HOST_NAME)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function renderReviewPage(id, key) {
  const template = HtmlService.createTemplateFromFile("review");
  template.key = String(key || "");
  template.meeting = null;
  template.error = "";

  if (!isAdminKey(key)) {
    template.error = "This link is not valid.";
  } else {
    const found = findMeetingRow(id);
    if (!found) {
      template.error = "Meeting " + id + " was not found.";
    } else {
      template.meeting = describeMeetingRow(found.row);
    }
  }

  return template.evaluate()
    .setTitle("Review booking request")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}


// =============================================
// BOOKING PAGE: FREE SLOTS
// Called from booking.html with google.script.run
// =============================================

function getBookingInfo() {
  return {
    days: getAvailableDays(new Date())
  };
}

// Builds every slot in the booking window and marks which are free.
// Returns [{ key, dayShort, dayNum, longLabel, slots: [{ start, label, free }] }]
function getAvailableDays(now) {
  const B = CONFIG.BOOKING;
  const tz = Session.getScriptTimeZone();
  const earliest = now.getTime() + B.MIN_NOTICE_MINUTES * 60 * 1000;

  const windowStart = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const windowEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate() + B.DAYS_AHEAD + 1);
  const busy = getBusyIntervals(windowStart, windowEnd);

  const days = [];

  for (let d = 0; d < B.DAYS_AHEAD; d++) {
    const date = new Date(now.getFullYear(), now.getMonth(), now.getDate() + d);

    if (B.WORK_DAYS.indexOf(date.getDay()) === -1) {
      continue;
    }

    const slots = [];

    for (let m = B.START_HOUR * 60; m + B.SLOT_MINUTES <= B.END_HOUR * 60; m += B.SLOT_MINUTES) {
      const start = new Date(date.getFullYear(), date.getMonth(), date.getDate(), 0, m);
      const end = new Date(start.getTime() + B.SLOT_MINUTES * 60 * 1000);

      if (start.getTime() < earliest) {
        continue;   // in the past or too soon
      }

      slots.push({
        start: start.getTime(),
        label: Utilities.formatDate(start, tz, "h:mm a"),
        free: !overlapsAny(start.getTime(), end.getTime(), busy)
      });
    }

    if (slots.length === 0) {
      continue;
    }

    days.push({
      key: Utilities.formatDate(date, tz, "yyyy-MM-dd"),
      dayShort: Utilities.formatDate(date, tz, "EEE"),
      dayNum: Utilities.formatDate(date, tz, "d"),
      longLabel: Utilities.formatDate(date, tz, "EEEE, d MMMM"),
      slots: slots
    });
  }

  return days;
}

// Times that are already taken: meetings in the sheet (scheduled or
// waiting for approval) plus, optionally, events in your own Calendar.
function getBusyIntervals(from, to) {
  const busy = [];
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.MEETINGS_SHEET);
  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {
    const range = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS);
    const data = range.getValues();
    const display = range.getDisplayValues();

    for (let i = 0; i < data.length; i++) {
      const status = String(data[i][COL.STATUS]).trim().toLowerCase();

      if (["cancelled", "completed", "declined", "expired"].indexOf(status) !== -1) {
        continue;
      }

      const start = createMeetingDateTime(data[i][COL.DATE], data[i][COL.TIME], display[i][COL.TIME]);

      if (start) {
        busy.push([start.getTime(), start.getTime() + CONFIG.MEETING_DURATION_MINUTES * 60 * 1000]);
      }
    }
  }

  if (CONFIG.BOOKING.CHECK_CALENDAR_BUSY) {
    CalendarApp.getDefaultCalendar().getEvents(from, to).forEach(function (event) {
      if (!event.isAllDayEvent()) {
        busy.push([event.getStartTime().getTime(), event.getEndTime().getTime()]);
      }
    });
  }

  return busy;
}

function overlapsAny(start, end, intervals) {
  return intervals.some(function (b) {
    return start < b[1] && b[0] < end;
  });
}

function describeWorkingHours() {
  const names = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const B = CONFIG.BOOKING;
  const days = B.WORK_DAYS.slice().sort();
  const dayText = days.length === 5 && days[0] === 1 && days[4] === 5
    ? "Mon–Fri"
    : days.map(function (d) { return names[d]; }).join(", ");
  const fmt = function (h) { return (h % 12 || 12) + ":00 " + (h < 12 ? "AM" : "PM"); };
  return dayText + ", " + fmt(B.START_HOUR) + " – " + fmt(B.END_HOUR);
}


// =============================================
// BOOKING PAGE: MAKE A BOOKING
// Returns { ok: true, ... } or { ok: false, error: "message for the visitor" }
// =============================================

function bookMeeting(form) {
  form = form || {};

  // Hidden "website" field: real people never fill it, spam bots do.
  if (form.website) {
    return { ok: true, meetingId: "", summary: "", requireApproval: CONFIG.BOOKING.REQUIRE_APPROVAL };
  }

  const name = String(form.name || "").trim().replace(/\s+/g, " ");
  const email = String(form.email || "").trim().toLowerCase();
  const topic = String(form.topic || "").trim().slice(0, 300);
  const start = Number(form.start);

  if (name.length < 2 || name.length > 80) {
    return { ok: false, error: "Please enter your name." };
  }
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) || email.length > 120) {
    return { ok: false, error: "Please enter a valid email address." };
  }
  if (!start) {
    return { ok: false, error: "Please choose a time." };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return { ok: false, error: "We're busy right now. Please try again in a moment." };
  }

  try {
    // Re-check on the server: the slot must be one we offer, and still free.
    // (Someone else may have booked it since the page was loaded.)
    const slot = findOfferedSlot(start);

    if (!slot) {
      return { ok: false, error: "That time isn't available. Please choose another." };
    }
    if (!slot.free) {
      return { ok: false, error: "Sorry, that time was just taken. Please choose another.", refresh: true };
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.MEETINGS_SHEET);
    const lastRow = sheet.getLastRow();
    const data = lastRow >= 2
      ? sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS).getValues()
      : [];

    if (countUpcomingForEmail(data, email) >= CONFIG.BOOKING.MAX_UPCOMING_PER_EMAIL) {
      return { ok: false, error: "You already have the maximum number of upcoming meetings." };
    }

    const meetingId = nextMeetingId(data);
    const tz = Session.getScriptTimeZone();
    const startDate = new Date(start);
    const approval = CONFIG.BOOKING.REQUIRE_APPROVAL;

    const newRow = new Array(CONFIG.NUM_COLUMNS).fill("");
    newRow[COL.ID] = meetingId;
    newRow[COL.NAME] = name;
    newRow[COL.EMAIL] = email;
    newRow[COL.DATE] = Utilities.formatDate(startDate, tz, "dd/MM/yyyy");
    newRow[COL.TIME] = Utilities.formatDate(startDate, tz, "h:mm a");
    newRow[COL.LINK] = CONFIG.BOOKING.DEFAULT_MEETING_LINK;
    newRow[COL.STATUS] = approval ? "Pending" : "";
    newRow[COL.CREATED_AT] = new Date();
    newRow[COL.TOPIC] = topic;

    const rowNumber = lastRow + 1;
    // Date and time are stored as plain text, so Sheets can't
    // re-read "05/01/2027" as 1 May in a different locale.
    sheet.getRange(rowNumber, COL.DATE + 1, 1, 2).setNumberFormat("@");
    sheet.getRange(rowNumber, 1, 1, CONFIG.NUM_COLUMNS).setValues([newRow]);

    const when = Utilities.formatDate(startDate, tz, "EEEE, d MMMM 'at' h:mm a");
    logAutomationEvent(meetingId, approval ? "Booking Requested" : "Booked Online", email, "Success", when);

    if (approval) {
      sendRequestReceivedEmail(meetingId, name, email, when);
      notifyOrganiserOfRequest(meetingId, name, email, when, topic);
    } else {
      // No approval needed: create the event and confirmation right away
      processAllMeetings();
    }

    return { ok: true, meetingId: meetingId, summary: when + " (IST)", requireApproval: approval };

  } catch (error) {
    Logger.log("bookMeeting failed: " + error.message);
    logAutomationEvent("", "Booking Error", email, "Failed", error.message);
    return { ok: false, error: "Something went wrong. Please try again." };
  } finally {
    lock.releaseLock();
  }
}

function findOfferedSlot(start) {
  const days = getAvailableDays(new Date());

  for (let i = 0; i < days.length; i++) {
    for (let j = 0; j < days[i].slots.length; j++) {
      if (days[i].slots[j].start === start) {
        return days[i].slots[j];
      }
    }
  }

  return null;
}

function countUpcomingForEmail(data, email) {
  const now = new Date();
  let count = 0;

  data.forEach(function (row) {
    const status = String(row[COL.STATUS]).trim().toLowerCase();
    if (String(row[COL.EMAIL]).trim().toLowerCase() !== email) return;
    if (["", "pending", "scheduled"].indexOf(status) === -1) return;

    const when = createMeetingDateTime(row[COL.DATE], row[COL.TIME], "");
    if (!when || when > now) count++;
  });

  return count;
}

// Highest M-number in the sheet + 1, e.g. M022 -> M023
function nextMeetingId(data) {
  let max = 0;

  data.forEach(function (row) {
    const match = normalizeMeetingId(row[COL.ID]).match(/^M(\d+)$/);
    if (match) max = Math.max(max, Number(match[1]));
  });

  return "M" + String(max + 1).padStart(3, "0");
}


// =============================================
// APPROVE / DECLINE (organiser only)
// =============================================

function approveBooking(key, meetingId) {
  return changePendingBooking(key, meetingId, function (sheet, found) {
    // An empty status means "new meeting": processMeetings will set it
    // to Scheduled, create the Calendar event and send the confirmation.
    sheet.getRange(found.rowNumber, COL.STATUS + 1).setValue("");
    logAutomationEvent(found.id, "Booking Approved", found.row[COL.EMAIL], "Success", "Approved by organiser");
    processAllMeetings();
    return "Approved. " + found.row[COL.NAME] + " has been sent a confirmation and calendar invite.";
  });
}

function declineBooking(key, meetingId) {
  return changePendingBooking(key, meetingId, function (sheet, found) {
    sheet.getRange(found.rowNumber, COL.STATUS + 1).setValue("Declined");
    sendRequestClosedEmail(found.id, found.row[COL.NAME], found.row[COL.EMAIL], describeMeetingRow(found.row).when, false);
    logAutomationEvent(found.id, "Booking Declined", found.row[COL.EMAIL], "Success", "Declined by organiser");
    return "Declined. " + found.row[COL.NAME] + " has been told and the slot is free again.";
  });
}

function changePendingBooking(key, meetingId, action) {
  if (!isAdminKey(key)) {
    return { ok: false, message: "Not allowed." };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return { ok: false, message: "Busy. Please try again in a moment." };
  }

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.MEETINGS_SHEET);
    const found = findMeetingRow(meetingId);

    if (!found) {
      return { ok: false, message: "Meeting " + meetingId + " was not found." };
    }

    const status = String(found.row[COL.STATUS]).trim().toLowerCase();
    if (status !== "pending") {
      return { ok: false, message: "This request is no longer pending (status: " + (found.row[COL.STATUS] || "new") + ")." };
    }

    return { ok: true, message: action(sheet, found) };

  } catch (error) {
    Logger.log("changePendingBooking failed: " + error.message);
    return { ok: false, message: "Something went wrong: " + error.message };
  } finally {
    lock.releaseLock();
  }
}

// Called by processMeetings for each Pending row
function expirePendingIfOld(sheet, row, rowNumber, meetingId, name, email, meetingDateTime, now) {
  const createdAt = row[COL.CREATED_AT];
  const ageHours = createdAt instanceof Date ? (now - createdAt) / (60 * 60 * 1000) : 0;
  const startsSoon = meetingDateTime.getTime() - now.getTime() < CONFIG.BOOKING.MIN_NOTICE_MINUTES * 60 * 1000;

  if (ageHours < CONFIG.BOOKING.PENDING_EXPIRY_HOURS && !startsSoon) {
    return;
  }

  sheet.getRange(rowNumber, COL.STATUS + 1).setValue("Expired");
  sendRequestClosedEmail(meetingId, name, email, describeMeetingRow(row).when, true);
  logAutomationEvent(meetingId, "Booking Expired", email, "Success", "No answer from organiser in time");
  Logger.log("Booking request " + meetingId + " expired.");
}


// =============================================
// BOOKING EMAILS
// =============================================

function sendRequestReceivedEmail(meetingId, name, email, when) {
  GmailApp.sendEmail(
    email,
    "Meeting Request Received - " + meetingId,
    "Hi " + name + ",\n\n" +
    "Thanks for your request. " + CONFIG.BOOKING.HOST_NAME + " will review it soon.\n\n" +
    "Meeting ID: " + meetingId + "\n" +
    "Requested time: " + when + " (IST)\n\n" +
    "You'll get a confirmation email with the calendar invite once it is approved.\n\n" +
    "Best regards,\n" +
    "Meeting Automation System"
  );
}

function sendRequestClosedEmail(meetingId, name, email, when, expired) {
  const bookingUrl = getWebAppUrl();

  GmailApp.sendEmail(
    email,
    "Meeting Request Update - " + meetingId,
    "Hi " + name + ",\n\n" +
    (expired
      ? "Unfortunately your meeting request for " + when + " could not be confirmed in time."
      : "Unfortunately " + CONFIG.BOOKING.HOST_NAME + " isn't available at " + when + ".") + "\n\n" +
    (bookingUrl ? "Please choose another time here: " + bookingUrl + "\n\n" : "Please choose another time.\n\n") +
    "Meeting ID: " + meetingId + "\n\n" +
    "Best regards,\n" +
    "Meeting Automation System"
  );
}

function notifyOrganiserOfRequest(meetingId, name, email, when, topic) {
  const reviewUrl = getWebAppUrl()
    ? getWebAppUrl() + "?page=review&id=" + encodeURIComponent(meetingId) + "&key=" + encodeURIComponent(getAdminKey())
    : "";

  // Subject must not contain "Meeting Confirmation", "Meeting Reminder",
  // "Invitation: Meeting" or "Meeting Updated" (the reply search).
  GmailApp.sendEmail(
    getOrganiserEmail(),
    "[Meeting Bot] New booking request - " + meetingId,
    name + " (" + email + ") asked for a meeting.\n\n" +
    "Meeting ID: " + meetingId + "\n" +
    "When: " + when + " (IST)\n" +
    "Topic: " + (topic || "-") + "\n\n" +
    (reviewUrl ? "Approve or decline: " + reviewUrl + "\n" : "") +
    (getAdminUrl() ? "Dashboard: " + getAdminUrl() + "\n\n" : "\n") +
    "If you don't answer within " + CONFIG.BOOKING.PENDING_EXPIRY_HOURS +
    " hours, the request expires and the slot is freed."
  );
}


// =============================================
// HELPERS
// =============================================

function getWebAppUrl() {
  try {
    return ScriptApp.getService().getUrl() || "";
  } catch (error) {
    return "";
  }
}

// A secret key for organiser-only pages, kept in Script Properties
// (never in the code, which is public on GitHub). Made automatically.
function getAdminKey() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty("ADMIN_KEY");

  if (!key) {
    key = Utilities.getUuid().replace(/-/g, "");
    props.setProperty("ADMIN_KEY", key);
  }

  return key;
}

function isAdminKey(key) {
  return !!key && String(key) === getAdminKey();
}

// Returns { id, rowNumber, row } or null
function findMeetingRow(meetingId) {
  const id = normalizeMeetingId(meetingId);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.MEETINGS_SHEET);
  const lastRow = sheet.getLastRow();

  if (!id || lastRow < 2) {
    return null;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS).getValues();

  if (findDuplicateIds(data).has(id)) {
    return null;
  }

  const i = findMeetingIndex(data, id);
  return i === -1 ? null : { id: id, rowNumber: i + 2, row: data[i] };
}

// A readable summary of one row, for pages and emails
function describeMeetingRow(row) {
  const tz = Session.getScriptTimeZone();
  const start = createMeetingDateTime(row[COL.DATE], row[COL.TIME], "");

  return {
    id: normalizeMeetingId(row[COL.ID]),
    name: String(row[COL.NAME]),
    email: String(row[COL.EMAIL]),
    when: start ? Utilities.formatDate(start, tz, "EEEE, d MMMM 'at' h:mm a") : "(unknown time)",
    topic: String(row[COL.TOPIC] || ""),
    status: String(row[COL.STATUS] || "New")
  };
}
