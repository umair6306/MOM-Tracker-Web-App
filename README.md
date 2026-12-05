# MOM-Tracker
A Minutes-of-Meeting (MOM) action tracker built as a Google Apps Script web app on top of Google Sheets. Admins publish MOM alerts to one or many agents, agents acknowledge them with a written response, and the app chases the pending ones automatically by email — with a BU-wise dashboard that shows who has actually closed their actions.


# Features

Alert creation & allocation

1. Create a MOM alert with BU group, alert name, rich-text description and multi-agent
    allocation (select all users or a filtered subset).
2. Broadcast mode — send one alert to every agent, skipping the BU selector.
3. Each allocated agent gets their own row, unique Record ID and dedicated email, so
    acknowledgements are tracked per person, not per meeting.
4. Written description is converted from rich HTML to clean plain text for the sheet, while
    formatted HTML is used in the email.


# Acknowledgement workflow

1. Agents see only their own alerts (server-side filter, not just UI).
2. View → Acknowledge → optional written response, stored in a separate Agent Responses sheet.
3. View and acknowledgement timestamps are recorded, giving a full audit trail.


# Dashboard & analytics

1. BU-wise metrics: assigned, viewed, acknowledged, pending, completion %.
2. Average response time and per-BU comparison table.
3. Date drill-down tree (year → month → day) with multi-select and search, plus Excel-style
    column filters/slicers on every grid column.


# Email automation

1. Branded HTML alert email to each allocated agent.
2. Automated reminders for alerts still unacknowledged after REMINDER_INTERVAL_HOURS
    (default 12 h), driven by a time-based trigger that runs every TRIGGER_FREQUENCY_HOURS
     (default 6 h). Reminder columns in the sheet prevent duplicate sends.
3. setupReminderTrigger() / deleteAllTriggers() manage the trigger from the editor.


# Roles

 Role ---------------->  Sees ----------------> Can do
Super Admin -->	All BUs, all records --->	Create/broadcast alerts, delete, all dashboards, all admin tools
Supervisor	--> Only their own BU	---> Create alerts for their BU, view/delete their BU's records
Agent	    --> Only rows allocated to them. ---> View details, acknowledge with a response

#Roles come from the Users sheet and every server function re-checks them — the UI never decides
access on its own.


# Data model

Sheet	                                                   Purpose
Sheet1 (records)	          -->               One row per agent per alert: Record ID, BU Group, Alert Name, Allocated To, Designation,
                                                 Status, created/viewed/acknowledged timestamps, Description, Reminder flags
                                                 
Sheet2 (summary)	          -->               Alert-level roll-up: assigned vs acknowledged counts

Agent Responses	            -->               Timestamp, Record ID, BU, alert, agent and the written response

Users spreadsheet           -->               A email · B name · C role · D BU.


# Tech

Google Apps Script (V8) · HTML service · Google Sheets API via SpreadsheetApp · MailApp ·
CacheService · time-driven triggers · vanilla JavaScript/HTML/CSS (no framework, no build step).
