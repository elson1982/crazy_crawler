# CRAZY CRAWLER — RC Event Registration

A zero-server, static RC crawler event registration page built to run locally and deploy directly to **GitHub Pages**, with all registrations and editable page segments stored in a multi-sheet **Excel (`.xlsx`)** workbook.

## Project Structure

- `index.html` — Main event registration page (Overview, 15-per-page Registered Driver list, Multi-step Registration Form, Entry Pass lookup & printable ticket, and inline Edit Mode)
- `rules.html` — Standalone Event Rules & Scoring page (automatically reflects edits saved in `data/registrations.xlsx`)
- `data/settings.json` — Published JSON settings file containing all editable segments (`brand`, `banner`, `event`, `stages`, `rules`, `access`, `email`) loaded automatically for every visitor
- `data/registrations.xlsx` — Multi-sheet Excel workbook containing:
  - **`Registrations`** — Registered driver records (`Timestamp`, `Pass Code`, `Race #`, `Name`, `Team Members`, `WhatsApp`, `Email`, `Payment Method`, `Payment Status`, `Status`, `Checked In`, `Receipt File Name`, `Updated At`)
  - **`Segments`** — Human-readable table of all 5 editable page segments (`Brand`, `Banner`, `Event`, `Special Stages`, `Rules`)
  - **`Config`** — Structured JSON used by the site to load all editable segments accurately
- `assets/` — Brand logo (`logo.jpeg`), Hero banner (`image.jpeg`), and Payment QR (`demo-qr.svg`)
- `js/excel-store.js` — Zero-dependency `.xlsx` reader & writer (no external CDN required)
- `js/config.js` — Default fallback event configuration
- `js/app.js` — Registration workflow, 15-per-page pagination, per-segment editors, and Local Excel storage

## Edit Mode Access Control

- Entering **`✎ Edit`** requires the organiser passcode (default: **`CRAZY2027`**).
- Only a salted **SHA-256 hash** of the passcode is stored in `js/config.js` and `data/registrations.xlsx` (never the plain passcode).
- After 5 wrong attempts, access is temporarily locked for 60 seconds.
- Inside Edit Mode, click **`🔒 Access`** to change your passcode or enable **Hide `✎ Edit` button from public visitors** (you can still unlock anytime with `?admin=1` in the URL or `Ctrl+Shift+E`).
- Click **`🔒 Lock`** to immediately end your organiser session.
- Exporting the registration Excel file (`.xlsx`) is restricted to unlocked **Edit Mode** only.

## Entry Pass Email Delivery

- Registration collects each driver's **Email address** alongside their WhatsApp number.
- Inside Edit Mode, click **`✉ Email`** to configure **EmailJS** (free 200 emails/month, works straight from GitHub Pages with no backend) or a **Custom Webhook URL** so the formatted Entry Pass is automatically emailed as soon as a registration is saved.
- Before configuring an automated email provider, the Entry Pass ticket displays a 1-click **`✉ Send Entry Pass`** button that opens a pre-filled email addressed to the driver's registered email with their full Entry Pass details.

## Saving to a Local Excel File (`.xlsx`)

1. Open `index.html` in Chrome or Edge (via local server or your deployed GitHub Pages URL).
2. Click **`✎ Edit`** in the top-right header → click **`📊 Excel Storage (.xlsx)`**.
3. Click **`Link / Create Local Excel (.xlsx) · Auto-Save`** (or **`Open Existing Excel (.xlsx)`**) and select `data/registrations.xlsx` on your local drive.
4. From that point on, every new driver registration, status update, check-in, and segment edit (`Brand & Logo`, `Hero Banner`, `Event Summary & Payment`, `Special Stages`, `Rules & Scoring`) **auto-saves directly into that `.xlsx` file** on your computer.
5. In any browser (including Firefox, Safari, or mobile), you can also click **`↓ Save Excel (.xlsx)`** or **`↓ Export .xlsx`** at any time to download the updated workbook.

## Deploying to GitHub Pages

1. Push this entire folder (including `data/registrations.xlsx` and `assets/`) to a GitHub repository.
2. In your GitHub repo, go to **Settings → Pages** → choose **Deploy from a branch** → select `main` and `/ (root)` → click **Save**.
3. Whenever you update `data/registrations.xlsx` locally (either via the page's Edit Mode or directly in Microsoft Excel), commit and push `data/registrations.xlsx` to GitHub — visitors automatically load the latest Registered Drivers and edited segments from `data/registrations.xlsx`.
