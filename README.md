# Multi-Currency Forex P&L Dashboard

Single-page dashboard (`index.html`) with a Google Apps Script backend (`Code.gs`) that stores data in Google Sheets.

## Features
Summary of payables and receivables, group P&L statements, Forex ledger, cash book, calculator with notes and attachments, user logins with levels and tab access, audit log.

## Backend setup
1. In the Google Sheet, open Extensions > Apps Script and paste `Code.gs`.
2. Add the script property `ADMIN_KEY` (a long random secret) under Project Settings.
3. Run `setupAttachments`, `setupCalculator` and `refreshStatement` once.
4. Deploy > Manage deployments > edit > New version (execute as you, access: Anyone).

## Front end
Open `index.html`, or host it. The Web App URL is set in the `value` of the `apiUrl` input.
A new deployment creates a new URL; update it there.

## Never commit
Passwords, `ADMIN_KEY`, data exports (CSV/XLSX) or attachments.
