# Automated Recurring Task Tracker & Escalation System

A Google Sheets and Google Apps Script-based automation system designed to manage recurring tasks, monitor employee completion, notify managers about missed deadlines, and escalate overdue tasks to leadership based on predefined SLA rules.

🔗 [Live Demo Google Sheet (View Only)](https://docs.google.com/spreadsheets/d/1oALieiETWYIkiRAzBU1Q6HeSpzCzyDHqIjvzrRziTlI/edit?usp=sharing)

## Project Features

- Automated recurring task scheduling (Daily, 7-day, 15-day, and 30-day cycles).
- Centralized employee task tracking through Employee_View.
- Automatic completion tracking using Ticket ID or checkbox.
- Manager alerts for overdue tasks.
- Manager acknowledgement tracking.
- Leadership escalation based on SLA conditions.
- Working-day and email quiet-hour handling.
- Duplicate email prevention using timestamps and script locks.
- Automated testing with 8 test cases.

## Technology Stack

- Google Sheets
- Google Apps Script
- JavaScript
- Gmail Automation

## Project Structure

- `Code.gs` – Main automation script.
- `README_Setup_and_Design.pdf` – Project setup, architecture, SLA logic, and test documentation.

## SLA & Escalation

- Employee reminder: 120 minutes before deadline.
- Manager alert: 30 minutes after deadline.
- Manager acknowledgement: Within 240 minutes.
- Leadership escalation: Based on acknowledgement and task completion status.

## Testing

The project includes 8 automated demo test cases covering recurring cycles, task completion, daily tasks, manager alerts, acknowledgement, leadership escalation, timing logic, and duplicate prevention.

## Documentation

Refer to `README_Setup_and_Design.pdf` for complete setup instructions, system design, SLA details, test mapping, and limitations.

## Author

Shubham Upadhyay

GitHub: https://github.com/shubham-upadhyay26
