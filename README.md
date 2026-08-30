# Meeting Automation System

An automated meeting management system built with Google Apps Script that connects Google Sheets, Gmail, and Google Calendar to manage meetings, notifications, reminders, and cancellation requests.

## Overview

The system uses Google Sheets as the meeting database and Google Apps Script as the automation layer.

It can:

- Create Google Calendar events from meeting records
- Send automated confirmation emails
- Send meeting reminders
- Monitor Gmail for cancellation requests
- Identify the meeting associated with a participant's reply
- Cancel scheduled Google Calendar events automatically
- Update meeting status in Google Sheets
- Maintain execution and automation logs
- Prevent duplicate confirmation emails

## System Workflow

```text
Google Sheets
      |
      v
Google Apps Script
      |
      +-------------------+
      |                   |
      v                   v
   Calendar             Gmail
      |                   |
      |             Participant Reply
      |                   |
      |                   v
      |          Cancellation Detection
      |                   |
      +---------+---------+
                |
                v
        Meeting ID Lookup
                |
                v
        Check Meeting Status
           /           \
          /             \
   Scheduled       Completed/Cancelled
       |                    |
       v                    v
Cancel Calendar           Skip
     Event
       |
       v
Update Sheet -> Cancelled
```

## Key Features

### 1. Meeting Management

Meeting details are maintained in Google Sheets.

| Column | Purpose |
|---|---|
| Meeting ID | Unique meeting identifier |
| Name | Participant name |
| Email | Participant email |
| Meeting Date | Scheduled date |
| Meeting Time | Scheduled time |
| Meeting Link | Meeting URL |
| Email Sent | Confirmation email status |
| Reminder Sent | Reminder status |
| Status | Current meeting status |
| Created At | Meeting creation timestamp |
| Calendar Event ID | Google Calendar event identifier |

### 2. Calendar Automation

When a meeting is processed, the system creates a Google Calendar event using the meeting details and stores the generated Calendar Event ID in the spreadsheet.

### 3. Confirmation Emails

The system automatically sends a confirmation email containing the meeting details.

Before sending, it checks the `Email Sent` field so the same meeting does not receive duplicate confirmation emails.

### 4. Automated Reminders

A time-driven trigger periodically runs the meeting processing function and checks upcoming meetings to determine whether a reminder needs to be sent.

### 5. Cancellation Detection

The system monitors Gmail for participant responses containing cancellation-related phrases such as:

- `can't attend`
- `cannot attend`
- `can't make it`
- `cannot make it`
- `please cancel`
- `cancel the meeting`

Once a cancellation request is detected, the system extracts the Meeting ID from the email and looks up the corresponding meeting.

### 6. Cancellation Validation

Before cancelling an event, the system checks the meeting status.

If the status is:

`Scheduled` → cancel the Google Calendar event and mark the meeting as `Cancelled`.

If the status is:

`Completed` or `Cancelled` → skip the request.

This prevents already completed or cancelled meetings from being modified.

## Example

A participant replies:

```text
Sorry I can't attend the meeting.
Please cancel it.

Meeting ID: M005
```

The automation processes the request:

```text
Cancellation request detected for M005
        ↓
Meeting found in Sheet: M005
        ↓
Current status: Scheduled
        ↓
Calendar event cancelled for M005
        ↓
Meeting M005 marked as Cancelled
```

The Google Calendar event and Google Sheets record are therefore kept synchronized.

## Automation & Logging

The system uses Google Apps Script time-driven triggers for periodic processing.

Typical execution logs include:

```text
Cancellation request detected for M005
Meeting found in Sheet: M005
Current status: Scheduled
Calendar event cancelled for M005
Meeting M005 marked as Cancelled
```

Logging makes the automation easier to monitor, test, and debug.

## Tech Stack

- Google Apps Script
- JavaScript
- Google Sheets
- Gmail
- Google Calendar
- Google Meet
- Node.js
- clasp
- Git
- GitHub

## Project Structure

```text
Meeting_automation_system/
├── Code.js
├── appsscript.json
├── .clasp.json
└── README.md
```

### Code.js

Contains the main automation logic for:

- Meeting processing
- Calendar event creation
- Confirmation emails
- Reminders
- Gmail cancellation detection
- Meeting lookup
- Calendar event cancellation
- Status updates
- Logging

### appsscript.json

Contains the Google Apps Script project configuration.

### .clasp.json

Contains the local clasp configuration used to synchronize the project with Google Apps Script.

## Setup

### Prerequisites

- Google account
- Google Sheets
- Gmail
- Google Calendar
- Node.js
- Git
- Google Apps Script
- clasp

### Clone the Repository

```bash
git clone https://github.com/bhartithakran1/Meeting_automation_system.git
cd Meeting_automation_system
```

### Install clasp

```bash
npm install -g @google/clasp
```

### Authenticate with Google

```bash
clasp login
```

Sign in with the Google account that owns the Apps Script project.

### Pull the Apps Script Project

```bash
clasp pull
```

After making local changes:

```bash
clasp push
```

## Reliability

The system includes safeguards such as:

- Duplicate confirmation email prevention
- Meeting status validation
- Meeting ID-based lookup
- Stored Calendar Event IDs
- Skipping completed meetings
- Skipping cancelled meetings
- Execution logging

## Current Status

### Implemented

- Google Sheets meeting database
- Google Calendar event creation
- Confirmation email automation
- Reminder processing
- Time-driven meeting processing
- Meeting status tracking
- Gmail cancellation detection
- Meeting ID extraction
- Meeting lookup
- Calendar event cancellation
- Cancellation status updates
- Automation logging
- GitHub integration

### Future Improvements

- Advanced email intent detection
- Automatic meeting rescheduling
- Multiple participant support
- Meeting conflict detection
- Analytics dashboard
- Retry handling for failed operations
- Improved timezone handling
- Automated follow-up emails
- Web interface for meeting management

## Project Objective

The project demonstrates how multiple Google services can be integrated into a practical business workflow.

It showcases:

- API and service integration
- Workflow automation
- Scheduled task execution
- Email processing
- Calendar automation
- State management
- Data persistence
- Logging and monitoring
- Git-based development

## Author
Live Demo
Launch meeting Automation: https://script.google.com/macros/s/AKfycbx9uPhKp2SiWNdt7lTO23hLdHIF2fLYXW-FhSdHUjdhT23Ofc-mC-WfDv5YrR-yPUFv/exec

**Bharti Thakran**

B.Tech — Instrumentation & Control Engineering  
Netaji Subhas University of Technology (NSUT)

GitHub: https://github.com/bhartithakran1
