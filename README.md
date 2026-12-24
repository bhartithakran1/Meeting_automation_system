# Meeting Automation System

A full-stack meeting scheduler built on **[Google Apps Script](https://developers.google.com/apps-script)**. People book a slot on a public page, the organiser approves it from a private dashboard, and the system handles the rest: Calendar events, confirmations, reminders, and replies. An **AI ([Gemini](https://ai.google.dev/gemini-api/docs))** reads participants' email replies to work out whether they want to cancel, reschedule, confirm, or ask a question.

No servers, no paid tools: everything runs on [Google Sheets](https://workspace.google.com/products/sheets/), [Gmail](https://workspace.google.com/products/gmail/), [Google Calendar](https://workspace.google.com/products/calendar/) and Apps Script.

### Contents
- [The problem](#the-problem)
- [Features](#features)
- [Architecture](#architecture)
- [How a meeting flows through the system](#how-a-meeting-flows-through-the-system)
- [Results: AI vs keyword matching](#results-ai-vs-keyword-matching)
- [Tech stack](#tech-stack)
- [Project structure](#project-structure)
- [Setup](#setup)
- [Challenges and how I solved them](#challenges-and-how-i-solved-them)
- [Limitations and future work](#limitations-and-future-work)
- [Author](#author)

---

## The problem

Running many one-to-one meetings (interviews, mentoring sessions, client calls) means a lot of repetitive admin: creating Calendar events, sending confirmations and reminders, watching the inbox for "sorry, I can't make it", and keeping a spreadsheet in sync. It takes time, and mistakes slip through: a forgotten reminder, a cancelled meeting still blocking the calendar, the same email sent twice.

This project automates that whole loop, while keeping a human in control of the decisions that matter.

---

## Features

**Public booking page**
- Shows free 30-minute slots for the next 14 working days, hiding times already booked or busy in the organiser's Google Calendar
- Re-checks the slot on the server when someone books, so two people can never book the same time
- Input validation, a hidden spam-bot trap, and a limit on upcoming meetings per email address
- Works on phones and desktops

**Approval flow**
- New bookings are saved as **Pending** and hold their slot
- The organiser gets an email with a one-click review page to **Approve** or **Decline**
- Approval creates the Calendar event and sends the confirmation; declining sends a polite email and frees the slot
- Requests left unanswered for 24 hours **expire** automatically
- Can be switched off for instant booking (`REQUIRE_APPROVAL: false` in [`config.js`](config.js))

**Automation (runs every 5 minutes on a [time-driven trigger](https://developers.google.com/apps-script/guides/triggers/installable))**
- Creates Google Calendar events and invites participants
- Sends confirmation emails and a reminder 1 hour before
- Changing a meeting's time in the sheet moves the Calendar event, emails the participant, and resets the reminder
- Marks meetings Completed once they end

**AI reply understanding ([Gemini API](https://ai.google.dev/gemini-api/docs))**
- Reads replies to meeting emails and classifies them as **cancel, reschedule, confirm, question, or other**
- Cancels automatically when confident, and sends unsure cases to the organiser instead (human in the loop)
- Forwards reschedule requests and questions to the organiser, trimmed to just the new message
- Falls back to keyword matching if the AI is unavailable, so the system never stops working
- Only the meeting's own participant can act on it (sender check)

**Admin dashboard (private)**
- Stats: upcoming, waiting for approval, completed, replies handled (AI vs keywords)
- "Needs your attention": booking requests, reschedule requests, questions, and unsure cancellations, each with action buttons
- Chart of what replies said
- Meetings table with filters, **Change time** and **Cancel** buttons

---

## Architecture

```mermaid
flowchart TB
    V[Visitor] --> BP[Booking page<br/>public]
    O[Organiser] --> AD[Admin dashboard<br/>private, secret key]
    T[Time trigger<br/>every 5 min]

    BP --> WA[webapp.js + dashboard.js<br/>slots, bookings, approvals, admin actions]
    AD --> WA
    T --> CO[Code.js<br/>meetings, reminders, replies, AI]

    WA --> SH[(Google Sheets<br/>Meetings, Email Replies, Logs)]
    CO --> SH
    WA --> CAL[Google Calendar<br/>events, busy times]
    CO --> CAL
    WA --> GM[Gmail<br/>send emails]
    CO --> GM
    CO --> AI[Gemini API<br/>reply intent]

    GM <--> P[Participant<br/>emails, invite, replies]
```

**Three layers:**
1. **Entry points:** the booking page (visitors), the admin dashboard (organiser), and a time trigger that runs the automation every 5 minutes.
2. **Logic:** Apps Script server code. The pages are served by [`HtmlService`](https://developers.google.com/apps-script/guides/html) as a [web app](https://developers.google.com/apps-script/guides/web) and call the server through [`google.script.run`](https://developers.google.com/apps-script/guides/html/reference/run).
3. **Google services:** Sheets is the database and audit log, Calendar holds events and busy times, Gmail sends and reads email, and Gemini understands replies.

---

## How a meeting flows through the system

```text
Visitor books a slot ──► Status: Pending (slot held)
                         Visitor: "Request received"   Organiser: review link
                                   │
              ┌────────────────────┼─────────────────────┐
           Approve              Decline           No answer in 24 h
              │                    │                     │
     Status: Scheduled      Status: Declined      Status: Expired
     Calendar event +       polite email,         email, slot freed
     confirmation email     slot freed
              │
     Reminder 1 hour before
              │
     Participant replies? ──► AI reads it
              │                 ├─ cancel     → meeting cancelled (if confident)
              │                 ├─ reschedule → organiser notified, changes time in one click
              │                 ├─ question   → forwarded to organiser
              │                 └─ confirm    → logged
              │
     Meeting ends ──► Status: Completed
```

---

## Results: AI vs keyword matching

The original version detected cancellations by looking for phrases like "can't attend". I measured both methods on **30 realistic replies**, each labelled with the correct answer and including deliberately tricky ones (`measureAiAccuracy()` in [`test.js`](test.js)).

| | Gemini AI | Keyword matching |
|---|---|---|
| Correct intent (5 types) | **27 / 27** answered | Can only detect "cancel" |
| Real cancellations caught | **7 / 7** answered | **4 / 8** |
| Meetings wrongly cancelled | **0** | **2** |

*3 of the 30 AI calls failed because Gemini was temporarily overloaded (HTTP 503). This led to adding automatic retries with backoff, and those replies were left out of the AI's score.*

Examples that keyword matching gets wrong:
- *"I can attend, no need to cancel the meeting."* → keywords **cancel it**
- *"My colleague can't attend, but I will still join."* → keywords **cancel it**
- *"Something urgent came up, I won't be able to join."* → keywords **miss it**

---

## Tech stack

| Layer | Technology |
|---|---|
| Backend | [Google Apps Script](https://developers.google.com/apps-script) (JavaScript, [V8 runtime](https://developers.google.com/apps-script/guides/v8-runtime)) |
| Frontend | HTML, CSS, vanilla JavaScript served by [`HtmlService`](https://developers.google.com/apps-script/reference/html/html-service) |
| Database | Google Sheets via [`SpreadsheetApp`](https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app) |
| Integrations | [`CalendarApp`](https://developers.google.com/apps-script/reference/calendar/calendar-app), [`GmailApp`](https://developers.google.com/apps-script/reference/gmail/gmail-app), [Gemini API](https://ai.google.dev/gemini-api/docs) via [`UrlFetchApp`](https://developers.google.com/apps-script/reference/url-fetch/url-fetch-app) |
| Concurrency | [`LockService`](https://developers.google.com/apps-script/reference/lock/lock-service) (prevents double booking and duplicate emails) |
| Secrets | [Script Properties](https://developers.google.com/apps-script/guides/properties) (API key and admin key are never in the code) |
| Version control | Git, GitHub, [`clasp`](https://github.com/google/clasp) |

---

## Project structure

| File | What it does |
|---|---|
| [`config.js`](config.js) | All settings: sheet names, column positions, booking hours, AI model, limits |
| [`Code.js`](Code.js) | Main automation: meetings, reminders, rescheduling, reply handling, AI calls |
| [`webapp.js`](webapp.js) | Web app routes, free slots, booking, approve / decline, expiry |
| [`dashboard.js`](dashboard.js) | Admin dashboard data and actions (cancel, change time, mark done) |
| [`booking.html`](booking.html) | Public booking page |
| [`review.html`](review.html) | Approve / decline page for one request |
| [`admin.html`](admin.html) | Admin dashboard |
| [`test.js`](test.js) | Safe test functions, including the AI accuracy test |
| [`appsscript.json`](appsscript.json) | Manifest: time zone, permissions, web app settings |

### Sheet structure

**Meetings** (one row per meeting)

| A | B | C | D | E | F | G | H | I | J | K | L | M | N |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Meeting ID | Name | Email | Date | Time | Meeting Link | Email Sent | Reminder Sent | Status | Created At | Calendar Event ID | Cancellation Processed | Scheduled For | Topic |

Statuses: `Pending`, `Scheduled`, `Completed`, `Cancelled`, `Declined`, `Expired`.

**Email Replies:** every processed reply with its intent, confidence, method (AI or keywords) and the action taken.
**Automation logs:** a timestamped record of everything the system does.

---

## Setup

1. **Create the Google Sheet** with three tabs: `Meetings` (headers as above), `Automation logs`, and `Email Replies` (created automatically).
2. **Open Extensions → Apps Script** ([how to](https://developers.google.com/apps-script/guides/bound)) and add the files from this repo (script files without `.js`, HTML files with the same names).
3. **Show the manifest:** Project Settings → tick *Show "appsscript.json"*, then replace it with the one in this repo.
4. **Add your Gemini API key:** get a free key from [Google AI Studio](https://aistudio.google.com/apikey), then Project Settings → Script Properties → add `GEMINI_API_KEY`.
5. **Edit [`config.js`](config.js):** set `ORGANISER_EMAIL`, `BOOKING.HOST_NAME` and `BOOKING.DEFAULT_MEETING_LINK`.
6. **Add [triggers](https://developers.google.com/apps-script/guides/triggers/installable)** (clock icon): `processMeetings` and `processReplies`, time-driven, every 5 minutes.
7. **Deploy as a [web app](https://developers.google.com/apps-script/guides/web):** Deploy → New deployment → Web app, *Execute as: Me*, *Who has access: Anyone*. The URL is your booking page.
8. **Get your dashboard link:** run `showAdminLink()` and open the link it logs. Keep it private.

After changing code, update the deployment (Manage deployments → Edit → New version) so the web app uses it.

### Key settings ([`config.js`](config.js))

| Setting | Default | Meaning |
|---|---|---|
| `REQUIRE_APPROVAL` | `true` | Bookings wait for the organiser's approval |
| `WORK_DAYS`, `START_HOUR`, `END_HOUR` | Mon–Fri, 10–18 | Bookable hours |
| `SLOT_MINUTES` | `30` | Length of each slot |
| `DAYS_AHEAD` | `14` | How far ahead people can book |
| `PENDING_EXPIRY_HOURS` | `24` | Unanswered requests expire after this |
| `AI_MIN_CONFIDENCE` | `0.7` | Below this, a "cancel" goes to the organiser instead |
| `MAX_PENDING_TOTAL` | `15` | Stops anyone filling every slot with requests |

---

## Challenges and how I solved them

| Challenge | Solution |
|---|---|
| The script runs every 5 minutes, so tasks could repeat | **[Idempotent](https://en.wikipedia.org/wiki/Idempotence)** processing: each step writes a flag (Email Sent, Reminder Sent, Event ID) and is skipped once done |
| Cancelled meetings were being reset to Scheduled and still got reminders | Status is treated as a **[state machine](https://en.wikipedia.org/wiki/Finite-state_machine)**; finished meetings are never touched again |
| Times read from Sheets can be a few minutes off | Time-only cells are stored as 1899 dates with a historical time-zone offset; the code reads the displayed text instead |
| Two people booking the same slot at the same moment (race condition) | A script **[lock](https://developers.google.com/apps-script/reference/lock/lock-service)** plus a server-side re-check of the slot before saving |
| Keyword matching cancelled meetings people wanted to keep | Gemini intent detection, a confidence threshold, and a human in the loop |
| Gemini occasionally overloaded (HTTP 503) | **[Retry with backoff](https://en.wikipedia.org/wiki/Exponential_backoff)** (2 s, then 4 s), then fall back to keywords |
| Visitor text starting with `=` became a spreadsheet formula ([formula injection](https://community.owasp.org/attacks/CSV_Injection)) | Visitor input is always stored as plain text |
| Anyone could cancel any meeting by email | Only the meeting's own participant can act on it |
| One bad row or email stopped the whole run | Errors are caught per row and per email, logged, and retried next run |

---

## Limitations and future work

- **Email verification:** anyone can currently book with someone else's address; a "confirm your email" step would prevent this
- **Automatic Google Meet links** per meeting instead of one fixed link
- **Multiple participants** and **multiple hosts / meeting types**
- **Treat a "Declined" Calendar RSVP as a cancellation**
- Free Gmail accounts have [daily email quotas](https://developers.google.com/apps-script/guides/services/quotas), which limits volume

---

## Author

**Bharti Thakran**
B.Tech, Instrumentation and Control Engineering, Netaji Subhas University of Technology (NSUT), Delhi
[GitHub](https://github.com/bhartithakran1)
