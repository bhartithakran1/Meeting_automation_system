\# Meeting Automation System



An automated meeting management system built with Google Apps Script that handles meeting scheduling, email notifications, Google Calendar events, reminders, cancellation requests, and status tracking using Google Sheets.



\## 🚀 Overview



The Meeting Automation System reduces manual work involved in managing meetings.



Meeting information is stored in Google Sheets, while Google Apps Script connects Gmail and Google Calendar to automatically process meeting events and participant responses.



The system continuously checks meeting records and email responses to keep meeting status synchronized with real-world actions.



\## ✨ Features



\- 📅 Automated Google Calendar event creation

\- 📧 Automated meeting confirmation emails

\- ⏰ Time-based meeting processing

\- 🔔 Automated reminder handling

\- ❌ Cancellation request detection from email replies

\- 🗓️ Automatic Google Calendar event cancellation

\- 📊 Meeting status tracking through Google Sheets

\- 📝 Automation event logging

\- 🔍 Meeting identification using Meeting IDs

\- 🛡️ Prevents duplicate confirmation emails

\- 🔄 Periodic processing using time-driven triggers

\- 📬 Gmail integration for detecting participant responses



\## 🏗️ System Architecture



```text

&#x20;                   Google Sheets

&#x20;                        │

&#x20;                        ▼

&#x20;                Google Apps Script

&#x20;                        │

&#x20;         ┌──────────────┼──────────────┐

&#x20;         │              │              │

&#x20;         ▼              ▼              ▼

&#x20;      Gmail          Calendar       Automation

&#x20;     Service          Service          Logs

&#x20;         │              │              │

&#x20;         ▼              ▼              ▼

&#x20;  Participant      Meeting Event     Execution

&#x20;   Responses        Management       Tracking

&#x20;         │

&#x20;         ▼

&#x20;  Cancellation Detection

&#x20;         │

&#x20;         ▼

&#x20;  Update Meeting Status

&#x20;         │

&#x20;         ▼

&#x20;  Cancel Calendar Event



📋 Meeting Database



Meeting information is stored in a Google Sheet.



Column	Description

Meeting ID	Unique identifier such as M001, M002, M003

Name	Participant name

Email	Participant email

Meeting Date	Scheduled meeting date

Meeting Time	Scheduled meeting time

Meeting Link	Google Meet meeting link

Email Sent	Tracks whether confirmation email was sent

Reminder Sent	Tracks whether reminder was sent

Status	Current meeting status

Created At	Meeting creation timestamp

Calendar Event ID	Google Calendar event identifier

🔄 Workflow

1\. Meeting Creation



A meeting is added to the Google Sheets meeting database.



Each meeting receives a unique Meeting ID such as:



M001

M002

M003



The system reads the meeting information from the spreadsheet.



2\. Google Calendar Event Creation



The automation creates a Google Calendar event using the meeting information.



The event contains information such as:



Meeting ID

Participant name

Participant email

Meeting date

Meeting time

Meeting link



The generated Calendar Event ID is stored in the spreadsheet.



3\. Confirmation Email



The participant receives an automated confirmation email containing the meeting details.



Example:



Meeting ID: M003

Participant: Ridansh

Meeting Date: 24/08/2026

Meeting Time: 05:00 PM

Meeting Link: https://meet.google.com/...



The system checks the Email Sent field before sending the email.



If the email has already been sent, the system avoids sending another confirmation email.



This prevents duplicate notifications.



4\. Time-Driven Processing



A Google Apps Script time-driven trigger periodically executes the meeting processing function.



The system checks the scheduled meeting time and determines what action should be performed.



Example processing logs:



Meeting M001 is approximately 30 minutes away.

Meeting M002 is approximately 120 minutes away.

Meeting M003 is approximately 5 minutes away.



The system updates meeting status as appropriate.



5\. Cancellation Detection



The system monitors Gmail for participant responses.



Cancellation messages can contain phrases such as:



can't attend

cannot attend

can't make it

cannot make it

please cancel

cancel the meeting



The system detects these messages automatically.



6\. Meeting ID Extraction



After detecting a cancellation request, the system searches the email content for the Meeting ID.



For example:



Meeting ID: M005



The automation extracts:



M005



This allows the system to determine exactly which meeting the participant wants to cancel.



7\. Meeting Lookup



The extracted Meeting ID is searched in the Google Sheets meeting database.



The system retrieves:



Participant name

Participant email

Meeting status

Calendar Event ID



Example:



Meeting found: M005

Name: Test Person

Email: participant@example.com

Status: Scheduled

Calendar Event ID: ...

8\. Cancellation Validation



Before cancelling a meeting, the system checks its current status.



If the meeting is:



Scheduled



the cancellation is processed.



If the meeting has already been:



Cancelled



or:



Completed



the system skips it.



Example:



Cancellation request detected for M005

Meeting found in Sheet: M005

Current status: Scheduled



After cancellation:



Calendar event cancelled for M005

Meeting M005 marked as Cancelled

9\. Google Calendar Cancellation



If a valid cancellation request is received for a scheduled meeting, the system uses the stored Calendar Event ID to cancel the corresponding Google Calendar event.



The spreadsheet status is then updated from:



Scheduled



to:



Cancelled



This keeps the spreadsheet and Google Calendar synchronized.



🧪 Example End-to-End Scenario



Suppose the Google Sheet contains:



Meeting ID: M005

Participant: Test Person

Status: Scheduled

Calendar Event ID: <calendar-event-id>



The participant replies:



Sorry I can't attend the meeting.

Please cancel it.



Meeting ID: M005



The automation detects the cancellation request.



Step 1 — Detect email

Cancellation request detected for M005

Step 2 — Find meeting

Meeting found in Sheet: M005

Current status: Scheduled

Step 3 — Cancel Calendar event

Calendar event cancelled for M005

Step 4 — Update spreadsheet

Meeting M005 marked as Cancelled.



The complete workflow therefore becomes:



Participant Email

&#x20;      ↓

Cancellation Detection

&#x20;      ↓

Meeting ID Extraction

&#x20;      ↓

Google Sheets Lookup

&#x20;      ↓

Check Meeting Status

&#x20;      ↓

Scheduled?

&#x20;  ↙          ↘

&#x20;Yes           No

&#x20; ↓             ↓

Cancel       Skip

Calendar     Processing

Event

&#x20; ↓

Update Sheet

&#x20; ↓

Cancelled

📊 Automation Logging



The system maintains logs to make automated operations easier to monitor and debug.



Examples of logged events include:



Calendar Event Created

Confirmation Email Sent

Cancellation Request Detected

Meeting Found

Calendar Event Cancelled

Meeting Marked as Cancelled

Meeting Processing Completed



Example execution log:



Threads found: 15



Cancellation request detected for M005



Meeting found in Sheet: M005



Current status: Scheduled



Calendar event cancelled for M005



Meeting M005 marked as Cancelled.



These logs make it possible to trace the automation workflow and identify failures.



🛠️ Tech Stack

Backend / Automation

Google Apps Script

JavaScript

Google Services

Google Sheets

Gmail

Google Calendar

Google Meet

Development Tools

Node.js

clasp

Git

GitHub

📁 Project Structure

Meeting\_automation\_system/

│

├── Code.js

├── appsscript.json

├── .clasp.json

└── README.md

Code.js



Contains the main automation logic including:



Meeting processing

Calendar event creation

Confirmation emails

Reminder processing

Gmail cancellation detection

Meeting lookup

Calendar event cancellation

Status updates

Logging

appsscript.json



Contains the Google Apps Script project configuration.



.clasp.json



Contains the local configuration used by clasp to connect the local project with Google Apps Script.



⚙️ Setup

Prerequisites



You need:



A Google account

Google Sheets

Gmail

Google Calendar

Google Apps Script

Node.js

Git

clasp

1\. Clone the Repository

git clone https://github.com/bhartithakran1/Meeting\_automation\_system.git



Navigate into the project:



cd Meeting\_automation\_system

2\. Install clasp

npm install -g @google/clasp

3\. Authenticate with Google

clasp login



Sign in using the Google account that owns the Apps Script project.



4\. Pull Apps Script Changes

clasp pull

5\. Push Local Changes



After making changes locally:



clasp push



This synchronizes the local project with Google Apps Script.



🔐 Required Permissions



The system requires authorization to access Google services used by the automation.



Depending on the implemented functionality, permissions may include:



Gmail

Google Sheets

Google Calendar

Apps Script execution services



Google will request authorization when the script is executed for the first time.



⏱️ Automation



The system uses Google Apps Script time-driven triggers to periodically execute the meeting processing workflow.



This allows the system to operate automatically without requiring the user to manually run the script every time.



Example:



Time-Driven Trigger

&#x20;       ↓

processMeetings()

&#x20;       ↓

Read Meeting Data

&#x20;       ↓

Check Meeting Times

&#x20;       ↓

Send Required Notifications

&#x20;       ↓

Update Meeting Status

🛡️ Reliability Considerations



The system includes several checks to avoid unnecessary processing:



Prevents duplicate confirmation emails

Checks meeting status before cancellation

Skips already completed meetings

Skips already cancelled meetings

Uses Meeting IDs to identify meetings

Stores Calendar Event IDs for later operations

Logs important automation events

🚀 Future Improvements



Potential future improvements include:



🤖 More advanced email intent detection

🔄 Automatic meeting rescheduling

👥 Support for multiple participants

⚠️ Meeting conflict detection

📊 Web-based meeting analytics dashboard

📈 Meeting statistics and reporting

🔁 Retry handling for failed operations

🌍 Improved timezone handling

📧 Automated follow-up emails

⚙️ Centralized configuration

🔎 More robust cancellation-message matching

🔐 Improved security and configuration management

🌐 Web interface for creating and managing meetings

🎯 Project Objective



The primary objective of this project is to demonstrate how multiple cloud services can be integrated into an automated business workflow.



Instead of manually:



Creating calendar events

Sending confirmation emails

Checking participant responses

Cancelling meetings

Updating meeting records



the system automates these operations using Google Apps Script.



The project demonstrates practical concepts including:



API/service integration

Event-driven automation

Scheduled task execution

Email processing

Data persistence

Workflow automation

State management

Logging and monitoring

Git-based development

📌 Current Status



The core meeting automation workflow is implemented and tested.



Implemented

&#x20;Google Sheets meeting database

&#x20;Calendar event creation

&#x20;Confirmation email automation

&#x20;Time-driven meeting processing

&#x20;Meeting status tracking

&#x20;Gmail cancellation detection

&#x20;Meeting ID extraction

&#x20;Meeting lookup

&#x20;Calendar event cancellation

&#x20;Cancellation status updates

&#x20;Automation logging

&#x20;GitHub integration

Planned

&#x20;Advanced email intent detection

&#x20;Automatic rescheduling

&#x20;Meeting conflict detection

&#x20;Analytics dashboard

&#x20;Improved error handling

&#x20;Additional notification workflows

👩‍💻 Author



Bharti Thakran



B.Tech — Instrumentation \& Control Engineering

Netaji Subhas University of Technology (NSUT)



GitHub:

https://github.com/bhartithakran1



⭐ Project



If you find this project useful or interesting, consider giving the repository a star.





