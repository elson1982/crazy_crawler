# CRAZY CRAWLER — Multi-Organizer RC Event Registration Platform

A multi-tenant, mobile-first RC crawler event registration platform hosted on **GitHub Pages**, powered by a free **Google Apps Script** backend with **dedicated Google Sheets per event**, **automatic Gmail Entry Pass emails**, **Super-Admin Portal**, and **Edit-Mode-only Excel (`.xlsx`) export**.

## Pages & URLs

- **Default Event**: `index.html` (opens whichever event is marked `Default` in `admin.html`)
- **Organizer-Specific Event**: `index.html?event=EVENT-ID` (e.g. `?event=TAWAU-SAFARI-2027`)
- **Event Rules**: `rules.html?event=EVENT-ID`
- **Super-Admin Portal**: `admin.html` (protected by your Master Passcode — default: **`CRAZY2027`**)

## How Multi-Organizer Assignment Works

1. Open **`admin.html`** and unlock with your Super-Admin Master Passcode (default: `CRAZY2027`, changeable via **`🔒 Master Passcode`**).
2. Click **`+ Create New Race Event`**:
   - Enter a unique Event ID slug (e.g. `TAWAU-SAFARI-2027`), Organizer Name, Event Title, Date, Venue, Fee, Slots, and optional Organizer Gmail.
   - Assign a unique **Organizer Edit Mode Passcode** (or click `Random`).
   - Clicking **Create** automatically creates a **brand-new isolated Google Sheet** + **Drive folder** for that event and shares the Sheet directly with the organizer's Gmail!
3. Click **Copy** to hand the organizer their dedicated `?event=...` URL and passcode. They can edit only their own event's logo, banner, details, payment QR, stages, rules, roster, and Excel export.

## Upgrading Your Apps Script Deployment (1 Minute)

1. Open your Master Google Sheet:
   https://docs.google.com/spreadsheets/d/1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A/edit
2. Click **Extensions → Apps Script** → replace `Code.gs` with the latest `backend/Code.gs` → Save (`Ctrl+S`).
3. Click **Deploy → Manage deployments → ✎ Edit → Version: New version → Deploy** (keeping the same deployment preserves your existing `/exec` URL!).
