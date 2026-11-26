# Latrobe Procurement & Requisition Desk

Standalone employee purchase requisition portal, management approval tracker, and 48-hour HR escalation board with two-way Google Sheets sync.

## Features

- **Employee Requirement Form**: Submit purchase requisitions with item description, quantity, urgency, required-by date, and business justification.
- **Management & HR Live Board**: Track statuses (`Pending Approval`, `Approved`, `Ordered`, `Received`, `Not Ordered`), mandatory delay remarks, and automatic 48-hour SLA breach alerts.
- **Two-Way Google Sheets Storage**: Syncs new requirements, status changes, and delay reasons with a Google Sheet via Google Apps Script (`google-apps-script.gs`), with `localStorage` caching.
- **Excel Export**: One-click `.xlsx` export via SheetJS.

## Google Sheet Setup

1. Open or create a Google Sheet and go to **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with [`google-apps-script.gs`](./google-apps-script.gs) and save.
3. Click **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
4. Copy the generated `https://script.google.com/macros/s/.../exec` Web App URL.
5. Open the web app, click **Connect Google Sheet**, paste the URL, and click **Save & Connect**.
