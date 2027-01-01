# CRAZY CRAWLER — RC Event Registration

A mobile-first RC crawler event registration web app hosted on **GitHub Pages** with **Live Multi-Device Sync** (Google Apps Script + Google Sheets + automatic Gmail Entry Pass emails) and **Edit-Mode-only Excel (`.xlsx`) export**.

## Key Features

- **Live Multi-Device Sync (`backend/Code.gs`)**: Edits made by any organiser on any device (using your Edit Mode passcode) and registrations submitted by drivers on any phone reflect immediately for everyone — no tokens needed on each device.
- **Automatic Entry Pass Emails via Gmail**: Every driver registration automatically emails a Crazy Crawler-themed HTML Entry Pass straight to the driver's registered email address using Apps Script's built-in `MailApp.sendEmail` (100% free).
- **Edit Mode Access Control**: Entering **`✎ Edit`** requires your organiser passcode (default: **`CRAZY2027`**). Verified both in the browser and server-side in `Code.gs` via salted SHA-256 hash. Change your passcode or hide the `✎ Edit` button anytime in **`🔒 Access`**.
- **15-per-Page Registered Driver Roster**: Automatically paginates registered drivers at 15 per page.
- **Edit-Mode-Only Excel (`.xlsx`) Export**: Inside unlocked Edit Mode, click **`↓ Export .xlsx`** to download a complete 3-sheet Excel workbook (`Registrations`, `Segments`, `Config`) of all live data. Public visitors cannot see or use export.

## 2-Minute Live Multi-Device Setup

1. Open your pre-formatted Google Sheet:
   https://docs.google.com/spreadsheets/d/1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A/edit
2. Click **Extensions → Apps Script**, paste the contents of `backend/Code.gs` into `Code.gs`, and save (`Ctrl+S`).
3. Click **Deploy → New deployment → Web app**:
   - **Execute as**: `Me`
   - **Who has access**: `Anyone`
   - Authorize Google Sheets, Google Drive, and Gmail (send email) permissions, then copy the `/exec` URL.
4. Paste that `/exec` URL into `cloudApiUrl` inside `js/config.js` and push to GitHub (so **every visitor & device** connects automatically!), or paste it into **`✎ Edit` → `⚡ Live Sync`** to test immediately.
