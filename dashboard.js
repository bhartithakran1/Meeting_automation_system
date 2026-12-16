/**
 * Meeting Automation System - admin dashboard (server side).
 *
 * Open:  .../exec?page=admin&key=YOUR_ADMIN_KEY
 * Run showAdminLink() from the editor to print your link.
 *
 * Every function here checks the secret admin key first, because
 * anyone could call them from a browser if they knew their names.
 */

function renderAdminPage(key) {
  const template = HtmlService.createTemplateFromFile("admin");
  template.allowed = isAdminKey(key);
  template.key = template.allowed ? String(key) : "";

  return template.evaluate()
    .setTitle("Admin - Meeting Automation")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

// Run this from the editor: the log shows your private dashboard link
function showAdminLink() {
  const url = getAdminUrl();
  Logger.log(url
    ? "Your admin dashboard (keep it private): " + url
    : "Deploy the web app first (Deploy > New deployment > Web app).");
}

function getAdminUrl() {
  const base = getWebAppUrl();
  return base ? base + "?page=admin&key=" + encodeURIComponent(getAdminKey()) : "";
}

function requireAdmin(key) {
  if (!isAdminKey(key)) {
    throw new Error("Not allowed. Open the dashboard from your private link.");
  }
}


// =============================================
// ALL THE NUMBERS AND LISTS FOR THE DASHBOARD
// Only plain values (no Date objects) go back to the page.
// =============================================

function getDashboardData(key) {
  requireAdmin(key);

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const meetings = readMeetingsForDashboard(now, tz);

  const stats = { upcoming: 0, today: 0, pending: 0, completed: 0, cancelled: 0 };
  const todayKey = Utilities.formatDate(now, tz, "yyyy-MM-dd");

  meetings.forEach(function (m) {
    if (m.group === "upcoming") {
      stats.upcoming++;
      if (m.dateValue === todayKey) stats.today++;
    }
    if (m.group === "pending") stats.pending++;
    if (m.group === "completed") stats.completed++;
    if (m.group === "cancelled") stats.cancelled++;
  });

  const replies = readRepliesForDashboard(meetings);

  return {
    updatedAt: Utilities.formatDate(now, tz, "h:mm a"),
    stats: stats,
    meetings: meetings,
    pending: meetings.filter(function (m) { return m.group === "pending"; }),
    attention: replies.attention,
    intents: replies.intents,
    replyTotals: replies.totals
  };
}

function readMeetingsForDashboard(now, tz) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.MEETINGS_SHEET);
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const range = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS);
  const data = range.getValues();
  const display = range.getDisplayValues();
  const list = [];

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    const id = normalizeMeetingId(row[COL.ID]);
    if (!id) continue;

    const start = createMeetingDateTime(row[COL.DATE], row[COL.TIME], display[i][COL.TIME]);
    const status = String(row[COL.STATUS]).trim().toLowerCase();
    const isPast = start ? start.getTime() + CONFIG.MEETING_DURATION_MINUTES * 60000 < now.getTime() : false;

    let group;
    if (status === "pending") group = "pending";
    else if (["cancelled", "declined", "expired"].indexOf(status) !== -1) group = "cancelled";
    else if (status === "completed" || isPast) group = "completed";
    else group = "upcoming";   // Scheduled, or new (status empty)

    list.push({
      id: id,
      name: String(row[COL.NAME]),
      email: String(row[COL.EMAIL]),
      topic: String(row[COL.TOPIC] || ""),
      startMs: start ? start.getTime() : 0,
      when: start ? Utilities.formatDate(start, tz, "EEE d MMM, h:mm a") : "Invalid date/time",
      dateValue: start ? Utilities.formatDate(start, tz, "yyyy-MM-dd") : "",
      timeValue: start ? Utilities.formatDate(start, tz, "HH:mm") : "",
      status: row[COL.STATUS] ? String(row[COL.STATUS]) : "New",
      group: group,
      reminder: String(row[COL.REMINDER_SENT]).toUpperCase() === "YES" ? "Sent" : (group === "upcoming" ? "Pending" : "-")
    });
  }

  // Upcoming and pending first (soonest first), then the rest (latest first)
  list.sort(function (a, b) {
    const aOpen = a.group === "upcoming" || a.group === "pending";
    const bOpen = b.group === "upcoming" || b.group === "pending";
    if (aOpen !== bOpen) return aOpen ? -1 : 1;
    return aOpen ? a.startMs - b.startMs : b.startMs - a.startMs;
  });

  return list;
}

function readRepliesForDashboard(meetings) {
  const intents = { cancel: 0, reschedule: 0, confirm: 0, question: 0, other: 0 };
  const totals = { handled: 0, ai: 0, keywords: 0 };
  const attention = [];

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REPLIES_SHEET);
  if (!sheet || sheet.getLastRow() < 2) {
    return { intents: intents, totals: totals, attention: attention };
  }

  const width = Math.max(sheet.getLastColumn(), 11);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues();
  const byId = {};
  meetings.forEach(function (m) { byId[m.id] = m; });

  rows.forEach(function (r) {
    const intent = String(r[4]).toLowerCase();
    const method = String(r[6]);
    const action = String(r[7]);

    if (intents.hasOwnProperty(intent)) {
      intents[intent]++;
      totals.handled++;
      if (method === "AI") totals.ai++; else totals.keywords++;
    }

    // Items you still need to act on
    let kind = "";
    if (action.indexOf("Reschedule request") === 0) kind = "reschedule";
    else if (action.indexOf("Question forwarded") === 0) kind = "question";
    else if (action.indexOf("Unsure cancel") === 0) kind = "unsure";

    const meeting = byId[normalizeMeetingId(r[3])];
    const done = String(r[10]).toLowerCase() === "done";

    if (kind && !done && meeting && meeting.group === "upcoming") {
      attention.push({
        messageId: String(r[0]),
        kind: kind,
        meetingId: meeting.id,
        name: meeting.name,
        email: meeting.email,
        when: meeting.when,
        dateValue: meeting.dateValue,
        timeValue: meeting.timeValue,
        message: String(r[8]),
        requestedTime: String(r[9] || "")
      });
    }
  });

  return { intents: intents, totals: totals, attention: attention };
}


// =============================================
// DASHBOARD ACTIONS
// Each returns { ok, message } for the page to show.
// =============================================

function adminCancelMeeting(key, meetingId) {
  requireAdmin(key);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    return { ok: false, message: "Busy. Please try again in a moment." };
  }

  try {
    const found = findMeetingRow(meetingId);
    if (!found) {
      return { ok: false, message: "Meeting " + meetingId + " was not found." };
    }

    const info = describeMeetingRow(found.row);

    if (!cancelMeeting(found.id)) {
      return { ok: false, message: "Could not cancel " + found.id + " (status: " + info.status + ")." };
    }

    GmailApp.sendEmail(
      info.email,
      "Meeting Cancelled - " + found.id,
      "Hi " + info.name + ",\n\n" +
      "Unfortunately your meeting on " + info.when + " (IST) has been cancelled.\n\n" +
      "Meeting ID: " + found.id + "\n" +
      (getWebAppUrl() ? "You're welcome to book another time: " + getWebAppUrl() + "\n\n" : "\n") +
      "Best regards,\n" +
      "Meeting Automation System"
    );

    return { ok: true, message: found.id + " cancelled and " + info.name + " has been emailed." };

  } finally {
    lock.releaseLock();
  }
}

// dateValue "2026-12-18", timeValue "15:30" (from the page's date and time inputs)
function adminChangeTime(key, meetingId, dateValue, timeValue) {
  requireAdmin(key);

  const d = String(dateValue).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const t = String(timeValue).match(/^(\d{2}):(\d{2})$/);
  if (!d || !t) {
    return { ok: false, message: "Please choose a date and a time." };
  }

  const newStart = new Date(Number(d[1]), Number(d[2]) - 1, Number(d[3]), Number(t[1]), Number(t[2]));
  if (newStart.getTime() <= Date.now()) {
    return { ok: false, message: "The new time must be in the future." };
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
    if (status !== "scheduled" && status !== "pending") {
      return { ok: false, message: "Only scheduled or pending meetings can be moved." };
    }

    const clash = findClash(sheet, found.id, newStart);
    if (clash) {
      return { ok: false, message: "That time overlaps " + clash + ". Please pick another." };
    }

    const tz = Session.getScriptTimeZone();
    const dateCell = sheet.getRange(found.rowNumber, COL.DATE + 1, 1, 2);
    dateCell.setNumberFormat("@");
    dateCell.setValues([[
      Utilities.formatDate(newStart, tz, "dd/MM/yyyy"),
      Utilities.formatDate(newStart, tz, "h:mm a")
    ]]);

    const when = Utilities.formatDate(newStart, tz, "EEE d MMM, h:mm a");

    if (status === "pending") {
      return { ok: true, message: found.id + " moved to " + when + ". It is still waiting for your approval." };
    }

    // Scheduled: the normal run sees the new time, moves the Calendar
    // event, emails the participant and resets the reminder.
    processAllMeetings();
    return { ok: true, message: found.id + " moved to " + when + ". " + found.row[COL.NAME] + " has been emailed the new time." };

  } finally {
    lock.releaseLock();
  }
}

// Another open meeting at the same time? Returns its ID or "".
function findClash(sheet, ownId, newStart) {
  const lastRow = sheet.getLastRow();
  const range = sheet.getRange(2, 1, lastRow - 1, CONFIG.NUM_COLUMNS);
  const data = range.getValues();
  const display = range.getDisplayValues();
  const length = CONFIG.MEETING_DURATION_MINUTES * 60000;
  const a = newStart.getTime();

  for (let i = 0; i < data.length; i++) {
    const id = normalizeMeetingId(data[i][COL.ID]);
    const status = String(data[i][COL.STATUS]).trim().toLowerCase();
    if (!id || id === ownId) continue;
    if (["cancelled", "completed", "declined", "expired"].indexOf(status) !== -1) continue;

    const start = createMeetingDateTime(data[i][COL.DATE], data[i][COL.TIME], display[i][COL.TIME]);
    if (start && a < start.getTime() + length && start.getTime() < a + length) {
      return id;
    }
  }

  return "";
}

// Hides a reschedule request or question from "Needs your attention"
function markAttentionDone(key, messageId) {
  requireAdmin(key);

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.REPLIES_SHEET);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: false, message: "Nothing to update." };
  }

  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();

  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(messageId)) {
      sheet.getRange(i + 2, 11).setValue("Done");
      return { ok: true, message: "Marked as done." };
    }
  }

  return { ok: false, message: "That item was not found." };
}
