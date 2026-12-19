
# Telegram Count Tracker

A personal counting and analytics automation built using
Google Apps Script, Telegram Bot API and Google Sheets.

## Features

- Telegram-based count submissions
- Positive and negative count entries
- Automatic daily aggregation
- Transaction history
- Daily, weekly, monthly and yearly reports
- Custom date-range analytics
- Graph generation
- Milestone tracking
- CSV export
- Google Sheets dashboard

## Technology Stack

- Google Apps Script
- Telegram Bot API
- Google Sheets
- Google Charts Service
- Google clasp
- Git and GitHub

## Architecture

Telegram Bot
    |
    v
Google Apps Script
    |
    v
Google Sheets
    |
    v
Reports and Analytics

## Configuration

Configure these Script Properties in Google Apps Script:

- BOT_TOKEN
- SPREADSHEET_ID
- OWNER_USER_ID
- OWNER_CHAT_ID

Never commit actual credentials.

## Timezone

Asia/Kolkata

## Development

Install clasp:

npm install -g @google/clasp

Authenticate:

clasp login

Download latest Apps Script source:

clasp pull

Upload local changes to Apps Script:

clasp push
