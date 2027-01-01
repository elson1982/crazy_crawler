/**
 * CRAZY CRAWLER — Live Multi-Device Registration Backend (Google Apps Script)
 *
 * Pre-configured for your Google Sheet:
 *   https://docs.google.com/spreadsheets/d/1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A/edit
 *
 * Features:
 * 1. Instant multi-device sync for ALL editable segments (Brand, Banner, Event, Stages, Rules, Access)
 *    stored in "Config" + human-readable "Segments" tabs.
 * 2. Live "Registered Driver" roster served directly from the "Registrations" tab.
 * 3. Server-side SHA-256 passcode verification (matches your Edit Mode passcode, default: CRAZY2027).
 * 4. Free automatic HTML Entry Pass emails sent via Gmail (MailApp.sendEmail) on registration save.
 * 5. Automatic Google Drive storage for uploaded payment receipts & custom Logo/Banner/QR images.
 *
 * Deploy Steps (2 minutes):
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Paste this entire file into Code.gs and click Save (Ctrl+S).
 * 3. Click Deploy -> New deployment -> Web app:
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 4. Authorize Google Sheets, Google Drive, and Gmail (send email) permissions.
 * 5. Copy the Web App URL (https://script.google.com/macros/s/.../exec) and paste it into
 *    js/config.js (cloudApiUrl) or inside Edit Mode -> "☁ Live Sync".
 */

const SETTINGS = {
  SPREADSHEET_ID: "1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A",
  DRIVE_FOLDER_ID: "",
  ROOT_FOLDER_NAME: "CRAZY CRAWLER - Registration Files",

  SHEET_REGISTRATIONS: "Registrations",
  SHEET_CONFIG: "Config",
  SHEET_SEGMENTS: "Segments",
  SHEET_HOLDS: "Holds",

  // Default salted SHA-256 hash for passcode "CRAZY2027" (overridden automatically when changed in Edit Mode -> Access)
  DEFAULT_PASSCODE_HASH: "6d0c8f703b273c3ed78e963ff905ea74cea8cb4d2735e7b69535e52821d8aa4b",
  DEFAULT_START_NUMBER: 101,
};

const REG_HEADERS = [
  "Timestamp",
  "Pass Code",
  "Race #",
  "Name",
  "Team Members",
  "WhatsApp",
  "Email",
  "Payment Method",
  "Payment Status",
  "Status",
  "Checked In",
  "Receipt File URL",
  "Receipt File Name",
  "Updated At",
];

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || "view";
    return jsonResponse(routeAction(action, params));
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const action = payload.action || "view";
    return jsonResponse(routeAction(action, payload));
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message || String(err) });
  }
}

function routeAction(action, payload) {
  switch (action) {
    case "ping":
    case "view":
      return handleView();
    case "reserve":
      return handleReserve(payload);
    case "releaseHold":
      return handleReleaseHold(payload);
    case "submit":
      return handleSubmit(payload);
    case "track":
      return handleTrack(payload);
    case "checkin":
      return handleCheckin(payload);
    case "resendEmail":
      return handleResendEmail(payload);
    case "saveConfig":
      return handleSaveConfig(payload);
    case "saveAllConfig":
      return handleSaveAllConfig(payload);
    case "adminList":
      return handleAdminList(payload);
    case "adminUpdateEntry":
      return handleAdminUpdateEntry(payload);
    case "adminAddEntry":
      return handleAdminAddEntry(payload);
    case "adminDeleteEntry":
      return handleAdminDeleteEntry(payload);
    case "adminClearEntries":
      return handleAdminClearEntries(payload);
    default:
      return { ok: false, error: "Unknown action: " + action };
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

/* =========================
 * Spreadsheet & Drive Helpers
 * ========================= */

function getSpreadsheet() {
  if (SETTINGS.SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SETTINGS.SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error("No spreadsheet found. Set SETTINGS.SPREADSHEET_ID.");
  return active;
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0 && headers && headers.length) {
    sheet.appendRow(headers);
    const range = sheet.getRange(1, 1, 1, headers.length);
    range.setFontWeight("bold");
    range.setBackground("#19191d");
    range.setFontColor("#f8f7f4");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getSheets() {
  const ss = getSpreadsheet();
  return {
    ss: ss,
    registrations: ensureSheet(ss, SETTINGS.SHEET_REGISTRATIONS, REG_HEADERS),
    config: ensureSheet(ss, SETTINGS.SHEET_CONFIG, ["Segment", "Value JSON", "Updated At"]),
    segments: ensureSheet(ss, SETTINGS.SHEET_SEGMENTS, ["Segment", "Field", "Value", "Updated At"]),
    holds: ensureSheet(ss, SETTINGS.SHEET_HOLDS, ["Hold ID", "Expires At", "Created At"]),
  };
}

function getOrCreateFolder(parent, name) {
  const it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}

function getDriveFolders() {
  const root = SETTINGS.DRIVE_FOLDER_ID
    ? DriveApp.getFolderById(SETTINGS.DRIVE_FOLDER_ID)
    : getOrCreateFolder(null, SETTINGS.ROOT_FOLDER_NAME);
  return {
    root: root,
    receipts: getOrCreateFolder(root, "Receipts"),
    assets: getOrCreateFolder(root, "Assets"),
  };
}

function verifyAdminAuth(configMap, authHash) {
  const expected =
    (configMap && configMap.access && configMap.access.passcodeHash) ||
    SETTINGS.DEFAULT_PASSCODE_HASH;
  if (!expected) return true;
  return String(authHash || "").trim().toLowerCase() === String(expected).trim().toLowerCase();
}

function mimeToExt(mime) {
  if (mime === "image/png") return ".png";
  if (mime === "application/pdf") return ".pdf";
  if (mime === "image/webp") return ".webp";
  if (mime === "image/svg+xml") return ".svg";
  return ".jpg";
}

function sanitizeFilename(name) {
  return String(name || "file")
    .replace(/[^a-zA-Z0-9._-]+/g, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 80);
}

function saveDataUrlToDrive(folder, dataUrl, baseFileName, makePublicImage) {
  if (!dataUrl || typeof dataUrl !== "string" || dataUrl.indexOf("data:") !== 0) return null;
  const match = dataUrl.match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return null;

  const mimeType = match[1];
  const bytes = Utilities.base64Decode(match[2]);
  const ext = mimeToExt(mimeType);
  const safeName =
    sanitizeFilename(baseFileName) + (baseFileName.toLowerCase().endsWith(ext) ? "" : ext);
  const blob = Utilities.newBlob(bytes, mimeType, safeName);
  const file = folder.createFile(blob);

  if (makePublicImage) {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return {
      id: file.getId(),
      name: file.getName(),
      url: "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1600",
      viewUrl: file.getUrl(),
    };
  }
  return { id: file.getId(), name: file.getName(), url: file.getUrl() };
}

/* =========================
 * Config & Sheet Read/Write
 * ========================= */

function readConfigMap(configSheet) {
  const lastRow = configSheet.getLastRow();
  const out = {};
  if (lastRow < 2) return out;
  const rows = configSheet.getRange(2, 1, lastRow - 1, 2).getValues();
  rows.forEach(function (r) {
    const key = String(r[0] || "").trim();
    const raw = r[1];
    if (!key || !raw) return;
    try {
      out[key] = JSON.parse(raw);
    } catch (e) {
      // skip malformed JSON
    }
  });
  return out;
}

function writeConfigKey(configSheet, key, valueObj) {
  const lastRow = configSheet.getLastRow();
  const nowIso = new Date().toISOString();
  const json = JSON.stringify(valueObj);
  if (lastRow >= 2) {
    const keys = configSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === key) {
        configSheet.getRange(i + 2, 2, 1, 2).setValues([[json, nowIso]]);
        return;
      }
    }
  }
  configSheet.appendRow([key, json, nowIso]);
}

function syncReadableSegmentsSheet(segmentsSheet, fullConfig) {
  const nowIso = new Date().toISOString();
  const rows = [];
  function pushRow(seg, field, val) {
    rows.push([seg, field, val === undefined || val === null ? "" : String(val), nowIso]);
  }
  if (fullConfig.brand) {
    pushRow("Brand", "Title", fullConfig.brand.title);
    pushRow("Brand", "Subtitle", fullConfig.brand.subtitle);
    pushRow("Brand", "Logo URL", fullConfig.brand.badgeUrl);
  }
  if (fullConfig.banner) {
    pushRow("Banner", "Banner URL", fullConfig.banner.bannerUrl);
    pushRow("Banner", "Banner Alt", fullConfig.banner.bannerAlt);
  }
  if (fullConfig.event) {
    const ev = fullConfig.event;
    pushRow("Event", "Event ID", ev.id);
    pushRow("Event", "Status", ev.status);
    pushRow("Event", "Title", ev.title);
    pushRow("Event", "Date", ev.dateText);
    pushRow("Event", "Venue", ev.venue);
    pushRow("Event", "Registration Deadline", ev.deadlineText);
    pushRow("Event", "Team Size", ev.teamSize);
    pushRow("Event", "Max Slots", ev.maxSlots);
    pushRow("Event", "Hold Minutes", ev.holdMinutes);
    pushRow("Event", "Currency", ev.currency);
    pushRow("Event", "Entry Fee", ev.feeAmount);
    pushRow("Event", "Payment Mode", ev.paymentMode);
    pushRow("Event", "Payment Recipient", ev.paymentRecipient);
    pushRow("Event", "Payment QR URL", ev.paymentQrUrl);
    pushRow("Event", "Show Roster", ev.showRoster);
    pushRow("Event", "Event Rules PDF URL", ev.eventPdfUrl);
  }
  if (Array.isArray(fullConfig.stages)) {
    fullConfig.stages.forEach(function (s) {
      pushRow("Special Stages", s.code, s.gates + " gates · " + s.timeLimitMin + " min");
    });
  }
  if (fullConfig.rules) {
    const r = fullConfig.rules;
    pushRow("Rules", "Live Banner", r.liveBanner);
    pushRow("Rules", "Scoring Format", r.scoringFormatName);
    pushRow("Rules", "Scoring Description", r.scoringFormatDesc);
    (r.penalties || []).forEach(function (p) {
      pushRow("Rules · Penalty", p.type, p.value);
    });
    pushRow("Rules", "Penalty Footnote", r.penaltyFootnote);
    (r.howScoringWorks || []).forEach(function (item, idx) {
      pushRow("Rules · Scoring", "Rule " + (idx + 1), item);
    });
    (r.importantRules || []).forEach(function (item, idx) {
      pushRow("Rules · Important", "Rule " + (idx + 1), item);
    });
  }
  if (fullConfig.access) {
    pushRow(
      "Access Control",
      "Passcode Protection",
      fullConfig.access.passcodeHash ? "Enabled (SHA-256)" : "Disabled"
    );
    pushRow("Access Control", "Hide Edit Button For Public", Boolean(fullConfig.access.hideEditButton));
  }
  if (fullConfig.email) {
    pushRow("Email Delivery", "Provider", fullConfig.email.provider || "apps_script_gmail");
    pushRow("Email Delivery", "Sender Name", fullConfig.email.fromName || "CRAZY CRAWLER");
    pushRow("Email Delivery", "Reply-To Email", fullConfig.email.replyTo || "");
  }

  const lastRow = segmentsSheet.getLastRow();
  if (lastRow > 1) segmentsSheet.getRange(2, 1, lastRow - 1, 4).clearContent();
  if (rows.length) segmentsSheet.getRange(2, 1, rows.length, 4).setValues(rows);
}

function readAllRegistrations(regSheet) {
  const lastRow = regSheet.getLastRow();
  if (lastRow < 2) return [];
  const lastCol = Math.max(REG_HEADERS.length, regSheet.getLastColumn());
  const headers = regSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h || "").trim().toLowerCase();
  });

  function col(names, fallback) {
    for (let i = 0; i < headers.length; i++) {
      for (let j = 0; j < names.length; j++) {
        if (headers[i].indexOf(names[j]) !== -1) return i;
      }
    }
    return fallback;
  }

  const idxTs = col(["timestamp"], 0);
  const idxCode = col(["pass code"], 1);
  const idxNum = col(["race"], 2);
  const idxName = col(["name"], 3);
  const idxMembers = col(["team member", "member"], 4);
  const idxPhone = col(["whatsapp", "phone"], 5);
  const idxEmail = col(["email"], 6);
  const idxMethod = col(["payment method"], 7);
  const idxPayStatus = col(["payment status"], 8);
  const idxStatus = headers.indexOf("status") !== -1 ? headers.indexOf("status") : 9;
  const idxChecked = col(["checked in"], 10);
  const idxRecUrl = col(["receipt file url"], 11);
  const idxRecName = col(["receipt file name"], 12);
  const idxUpdated = col(["updated"], 13);

  const rows = regSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const items = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const passCode = String(r[idxCode] || "").trim();
    const name = String(r[idxName] || "").trim();
    if (!passCode && !name) continue;
    let members = [];
    try {
      members = r[idxMembers] ? JSON.parse(r[idxMembers]) : [];
    } catch (e) {
      members = String(r[idxMembers] || "")
        .split(",")
        .map(function (s) {
          return s.trim();
        })
        .filter(Boolean);
    }
    items.push({
      rowIndex: i + 2,
      createdAt: r[idxTs] instanceof Date ? r[idxTs].getTime() : Date.parse(r[idxTs]) || 0,
      code: passCode,
      raceNumber: Number(r[idxNum]) || 0,
      name: name,
      members: members,
      phone: String(r[idxPhone] || ""),
      email: String(r[idxEmail] || "").trim(),
      paymentMethod: String(r[idxMethod] || "QR"),
      paymentStatus: String(r[idxPayStatus] || ""),
      status: String(r[idxStatus] || "Confirmed"),
      checkedIn: r[idxChecked] === true || String(r[idxChecked]).toUpperCase() === "TRUE",
      receiptUrl: String(r[idxRecUrl] || ""),
      receiptName: String(r[idxRecName] || ""),
      updatedAt: r[idxUpdated] instanceof Date ? r[idxUpdated].getTime() : Date.parse(r[idxUpdated]) || 0,
    });
  }
  return items;
}

function buildPublicRoster(entries) {
  return entries
    .filter(function (e) {
      const st = String(e.status || "").toLowerCase();
      return st !== "cancelled" && st !== "rejected";
    })
    .sort(function (a, b) {
      return (a.raceNumber || 0) - (b.raceNumber || 0);
    })
    .map(function (e) {
      return {
        number: e.raceNumber,
        name: e.name,
        status: e.status,
        pending: String(e.status || "").toLowerCase() === "awaiting review",
      };
    });
}

function purgeAndCountHolds(holdsSheet) {
  const lastRow = holdsSheet.getLastRow();
  if (lastRow < 2) return 0;
  const now = Date.now();
  const rows = holdsSheet.getRange(2, 1, lastRow - 1, 3).getValues();
  let active = 0;
  for (let i = rows.length - 1; i >= 0; i--) {
    const exp = Number(rows[i][1]) || 0;
    if (exp <= now) holdsSheet.deleteRow(i + 2);
    else active++;
  }
  return active;
}

function generatePassCode() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  function chunk(len) {
    let s = "";
    for (let i = 0; i < len; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
    return s;
  }
  return "CCW-" + chunk(4) + "-" + chunk(4);
}

/* =========================
 * Automatic Gmail Entry Pass Mailer
 * ========================= */

function escHtml(s) {
  return String(s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function sendEntryPassViaGmail(entry, configMap, pageUrl) {
  if (!entry || !entry.email || entry.email.indexOf("@") === -1) {
    return { sent: false, mode: "gmail", error: "No valid email address" };
  }
  try {
    const brandTitle = (configMap.brand && configMap.brand.title) || "CRAZY CRAWLER";
    const ev = configMap.event || {};
    const evTitle = ev.title || "BORNEO RC SAFARI";
    const evDate = ev.dateText || "";
    const evVenue = ev.venue || "";
    const em = configMap.email || {};
    const senderName = em.fromName || brandTitle;
    const subject = "Entry Pass — " + evTitle + " (#" + entry.raceNumber + " · " + entry.code + ")";
    const cleanPageUrl = pageUrl || "";

    const plainBody = [
      brandTitle + " — " + evTitle,
      evDate + (evVenue ? " · " + evVenue : ""),
      "",
      "YOUR ENTRY PASS",
      "----------------------------------------",
      "Race Number  : #" + entry.raceNumber,
      "Name         : " + entry.name,
      entry.members && entry.members.length ? "Team Members : " + entry.members.join(", ") : "",
      "Private Code : " + entry.code,
      "Status       : " + entry.status,
      "Payment      : " + entry.paymentMethod + " (" + entry.paymentStatus + ")",
      "WhatsApp     : " + entry.phone,
      "----------------------------------------",
      "Keep your private pass code safe. Show this pass at event check-in.",
      cleanPageUrl ? "Event page: " + cleanPageUrl : "",
    ]
      .filter(function (l) {
        return l !== "";
      })
      .join("\n");

    const htmlBody =
      '<div style="font-family:system-ui,-apple-system,sans-serif;max-width:520px;margin:0 auto;background:#131316;color:#f8f7f4;padding:24px;border-radius:14px;border:1px solid #35322a;border-top:4px solid #e52229;">' +
      '<p style="margin:0 0 4px;color:#ff5258;font-size:12px;font-weight:800;letter-spacing:1px;text-transform:uppercase;">' +
      escHtml(brandTitle) +
      " · ENTRY PASS</p>" +
      '<h2 style="margin:0 0 4px;color:#f8f7f4;">' +
      escHtml(evTitle) +
      "</h2>" +
      '<p style="margin:0 0 16px;color:#b6b2a6;font-size:14px;">' +
      escHtml(evDate + (evVenue ? " · " + evVenue : "")) +
      "</p>" +
      '<div style="background:#111114;border:1px solid #464236;border-radius:10px;padding:12px 14px;margin-bottom:16px;">' +
      '<div style="font-size:12px;color:#b6b2a6;">Private Pass Code</div>' +
      '<div style="font-family:monospace;font-size:20px;font-weight:800;color:#f7ce16;letter-spacing:2px;">' +
      escHtml(entry.code) +
      "</div></div>" +
      '<table style="width:100%;border-collapse:collapse;font-size:14px;">' +
      '<tr><td style="padding:6px 0;color:#b6b2a6;">Race Number</td><td style="padding:6px 0;text-align:right;font-weight:800;color:#ff4d53;">#' +
      escHtml(entry.raceNumber) +
      "</td></tr>" +
      '<tr><td style="padding:6px 0;color:#b6b2a6;">Name</td><td style="padding:6px 0;text-align:right;font-weight:700;color:#f8f7f4;">' +
      escHtml(entry.name) +
      "</td></tr>" +
      '<tr><td style="padding:6px 0;color:#b6b2a6;">Status</td><td style="padding:6px 0;text-align:right;font-weight:700;color:#6ae6b1;">' +
      escHtml(entry.status) +
      "</td></tr>" +
      '<tr><td style="padding:6px 0;color:#b6b2a6;">Payment</td><td style="padding:6px 0;text-align:right;font-weight:700;color:#f8f7f4;">' +
      escHtml(entry.paymentMethod + " (" + entry.paymentStatus + ")") +
      "</td></tr>" +
      '<tr><td style="padding:6px 0;color:#b6b2a6;">WhatsApp</td><td style="padding:6px 0;text-align:right;font-weight:700;color:#f8f7f4;">' +
      escHtml(entry.phone) +
      "</td></tr></table>" +
      '<p style="margin:16px 0 0;font-size:12.5px;color:#b6b2a6;">Show this entry pass at event check-in.' +
      (cleanPageUrl
        ? ' <a href="' + escHtml(cleanPageUrl) + '" style="color:#ffd94a;">Open event page</a>'
        : "") +
      "</p></div>";

    const mailOpts = {
      name: senderName,
      htmlBody: htmlBody,
    };
    if (em.replyTo) mailOpts.replyTo = em.replyTo;

    MailApp.sendEmail(entry.email, subject, plainBody, mailOpts);
    return { sent: true, mode: "gmail", sentAt: Date.now() };
  } catch (err) {
    return { sent: false, mode: "gmail", error: err.message || String(err) };
  }
}

/* =========================
 * Action Handlers
 * ========================= */

function handleView() {
  const sheets = getSheets();
  const config = readConfigMap(sheets.config);
  const allEntries = readAllRegistrations(sheets.registrations);
  const roster = buildPublicRoster(allEntries);
  const activeHolds = purgeAndCountHolds(sheets.holds);

  return {
    ok: true,
    config: config,
    roster: roster,
    activeHolds: activeHolds,
    sheetUrl: sheets.ss.getUrl(),
    syncedAt: new Date().toISOString(),
  };
}

function handleReserve(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheets = getSheets();
    const config = readConfigMap(sheets.config);
    const maxSlots = (config.event && Number(config.event.maxSlots)) || Number(payload.maxSlots) || 60;
    const holdMinutes = (config.event && Number(config.event.holdMinutes)) || Number(payload.holdMinutes) || 30;
    const roster = buildPublicRoster(readAllRegistrations(sheets.registrations));
    const activeHolds = purgeAndCountHolds(sheets.holds);
    if (roster.length + activeHolds >= maxSlots) {
      return { ok: false, error: "Event is currently fully booked." };
    }
    const holdId = "H-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const now = Date.now();
    const expiresAt = now + holdMinutes * 60 * 1000;
    sheets.holds.appendRow([holdId, expiresAt, new Date(now).toISOString()]);
    return { ok: true, holdId: holdId, expiresAt: expiresAt };
  } finally {
    lock.releaseLock();
  }
}

function handleReleaseHold(payload) {
  if (!payload.holdId) return { ok: true };
  const sheets = getSheets();
  const lastRow = sheets.holds.getLastRow();
  if (lastRow < 2) return { ok: true };
  const rows = sheets.holds.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]) === String(payload.holdId)) {
      sheets.holds.deleteRow(i + 2);
    }
  }
  return { ok: true };
}

function handleSubmit(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheets = getSheets();
    const config = readConfigMap(sheets.config);
    const incoming = payload.entry || {};
    const allEntries = readAllRegistrations(sheets.registrations);

    const existing = incoming.code
      ? allEntries.find(function (e) {
          return e.code.toUpperCase() === String(incoming.code).toUpperCase();
        })
      : null;

    let maxRaceNum = SETTINGS.DEFAULT_START_NUMBER - 1;
    allEntries.forEach(function (e) {
      if (e.raceNumber > maxRaceNum) maxRaceNum = e.raceNumber;
    });

    const raceNumber = existing ? existing.raceNumber : maxRaceNum + 1;
    const passCode = existing ? existing.code : generatePassCode();
    const nowIso = new Date().toISOString();

    let receiptUrl = existing ? existing.receiptUrl : "";
    let receiptName = existing ? existing.receiptName : "";
    if (incoming.receipt && incoming.receipt.dataUrl) {
      const folders = getDriveFolders();
      const savedReceipt = saveDataUrlToDrive(
        folders.receipts,
        incoming.receipt.dataUrl,
        "#" + raceNumber + "_" + (incoming.name || "DRIVER") + "_" + (incoming.receipt.name || "receipt"),
        false
      );
      if (savedReceipt) {
        receiptUrl = savedReceipt.url;
        receiptName = incoming.receipt.name || savedReceipt.name;
      }
    }

    const method = incoming.paymentMethod || "QR";
    const status = existing ? existing.status : method === "QR" ? "Awaiting review" : "Confirmed";

    const entryRecord = {
      code: passCode,
      raceNumber: raceNumber,
      name: String(incoming.name || "").trim().toUpperCase(),
      members: Array.isArray(incoming.members) ? incoming.members : [],
      phone: String(incoming.phone || "").trim(),
      email: String(incoming.email || "").trim().toLowerCase(),
      paymentMethod: method,
      paymentStatus: String(incoming.paymentStatus || ""),
      status: status,
      checkedIn: existing ? existing.checkedIn : false,
      receiptUrl: receiptUrl,
      receiptName: receiptName,
      createdAt: existing ? existing.createdAt : Date.now(),
      updatedAt: Date.now(),
    };

    const rowValues = [
      existing ? new Date(existing.createdAt).toISOString() : nowIso,
      entryRecord.code,
      entryRecord.raceNumber,
      entryRecord.name,
      JSON.stringify(entryRecord.members),
      entryRecord.phone,
      entryRecord.email,
      entryRecord.paymentMethod,
      entryRecord.paymentStatus,
      entryRecord.status,
      entryRecord.checkedIn,
      entryRecord.receiptUrl,
      entryRecord.receiptName,
      nowIso,
    ];

    if (existing) {
      sheets.registrations.getRange(existing.rowIndex, 1, 1, REG_HEADERS.length).setValues([rowValues]);
    } else {
      sheets.registrations.appendRow(rowValues);
    }

    if (payload.holdId) handleReleaseHold({ holdId: payload.holdId });

    // Automatically send Entry Pass email via Gmail!
    if (entryRecord.email && payload.sendEmail !== false) {
      entryRecord.emailDelivery = sendEntryPassViaGmail(entryRecord, config, payload.pageUrl);
    }

    const updatedRoster = buildPublicRoster(readAllRegistrations(sheets.registrations));
    return { ok: true, entry: entryRecord, roster: updatedRoster };
  } finally {
    lock.releaseLock();
  }
}

function handleResendEmail(payload) {
  const code = String(payload.code || "").trim().toUpperCase();
  if (!code) return { ok: false, error: "Pass code is required." };
  const sheets = getSheets();
  const config = readConfigMap(sheets.config);
  const entries = readAllRegistrations(sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry not found." };
  const emailRes = sendEntryPassViaGmail(found, config, payload.pageUrl);
  found.emailDelivery = emailRes;
  return { ok: emailRes.sent, entry: found, emailDelivery: emailRes, error: emailRes.error };
}

function handleTrack(payload) {
  const code = String(payload.code || "").trim().toUpperCase();
  if (!code) return { ok: false, error: "Pass code is required." };
  const sheets = getSheets();
  const entries = readAllRegistrations(sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry pass code not found." };
  return { ok: true, entry: found };
}

function handleCheckin(payload) {
  const code = String(payload.code || "").trim().toUpperCase();
  if (!code) return { ok: false, error: "Pass code is required." };
  const sheets = getSheets();
  const entries = readAllRegistrations(sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry pass code not found." };

  found.checkedIn = true;
  found.status = "Checked in";
  found.updatedAt = Date.now();
  sheets.registrations.getRange(found.rowIndex, 10, 1, 2).setValues([["Checked in", true]]);
  sheets.registrations.getRange(found.rowIndex, 14).setValue(new Date().toISOString());
  return { ok: true, entry: found };
}

function uploadSegmentAssetsToDrive(segment, data) {
  if (!data || typeof data !== "object") return data;
  if (segment === "brand" && data.badgeUrl && data.badgeUrl.indexOf("data:") === 0) {
    const img = saveDataUrlToDrive(getDriveFolders().assets, data.badgeUrl, "brand_logo_" + Date.now(), true);
    if (img) data.badgeUrl = img.url;
  }
  if (segment === "banner" && data.bannerUrl && data.bannerUrl.indexOf("data:") === 0) {
    const img = saveDataUrlToDrive(getDriveFolders().assets, data.bannerUrl, "hero_banner_" + Date.now(), true);
    if (img) data.bannerUrl = img.url;
  }
  if (segment === "event") {
    if (data.bannerUrl && data.bannerUrl.indexOf("data:") === 0) {
      const img = saveDataUrlToDrive(getDriveFolders().assets, data.bannerUrl, "hero_banner_" + Date.now(), true);
      if (img) data.bannerUrl = img.url;
    }
    if (data.paymentQrUrl && data.paymentQrUrl.indexOf("data:") === 0) {
      const qr = saveDataUrlToDrive(getDriveFolders().assets, data.paymentQrUrl, "payment_qr_" + Date.now(), true);
      if (qr) data.paymentQrUrl = qr.url;
    }
  }
  return data;
}

function handleSaveConfig(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  const segment = String(payload.segment || "").trim();
  const data = payload.data;
  if (!segment || !data) return { ok: false, error: "Segment name and data are required." };

  uploadSegmentAssetsToDrive(segment, data);
  writeConfigKey(sheets.config, segment, data);
  const fullConfig = readConfigMap(sheets.config);
  syncReadableSegmentsSheet(sheets.segments, fullConfig);
  return { ok: true, config: fullConfig, syncedAt: new Date().toISOString() };
}

function handleSaveAllConfig(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  const segments = payload.segments || {};
  ["brand", "banner", "event", "stages", "rules", "access", "email"].forEach(function (seg) {
    if (segments[seg] !== undefined) {
      uploadSegmentAssetsToDrive(seg, segments[seg]);
      writeConfigKey(sheets.config, seg, segments[seg]);
    }
  });
  const fullConfig = readConfigMap(sheets.config);
  syncReadableSegmentsSheet(sheets.segments, fullConfig);
  return { ok: true, config: fullConfig, syncedAt: new Date().toISOString() };
}

function handleAdminList(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  const entries = readAllRegistrations(sheets.registrations);
  return {
    ok: true,
    entries: entries,
    sheetUrl: sheets.ss.getUrl(),
  };
}

function handleAdminUpdateEntry(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  const code = String(payload.code || "").trim().toUpperCase();
  const entries = readAllRegistrations(sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry not found." };

  if (payload.status !== undefined) found.status = String(payload.status);
  if (found.status === "Checked in") found.checkedIn = true;

  sheets.registrations.getRange(found.rowIndex, 10, 1, 2).setValues([[found.status, found.checkedIn]]);
  sheets.registrations.getRange(found.rowIndex, 14).setValue(new Date().toISOString());

  return {
    ok: true,
    entry: found,
    roster: buildPublicRoster(readAllRegistrations(sheets.registrations)),
  };
}

function handleAdminAddEntry(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  return handleSubmit({
    sendEmail: Boolean(payload.email),
    pageUrl: payload.pageUrl || "",
    entry: {
      name: payload.name,
      phone: payload.phone || "-",
      email: payload.email || "",
      paymentMethod: "Cash",
      paymentStatus: "Added by organiser",
    },
  });
}

function handleAdminDeleteEntry(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  const code = String(payload.code || "").trim().toUpperCase();
  const entries = readAllRegistrations(sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry not found." };

  sheets.registrations.deleteRow(found.rowIndex);
  return {
    ok: true,
    roster: buildPublicRoster(readAllRegistrations(sheets.registrations)),
  };
}

function handleAdminClearEntries(payload) {
  const sheets = getSheets();
  const currentConfig = readConfigMap(sheets.config);
  if (!verifyAdminAuth(currentConfig, payload.authHash)) {
    return { ok: false, error: "Unauthorized: invalid organiser passcode." };
  }
  const lastRow = sheets.registrations.getLastRow();
  if (lastRow > 1) {
    sheets.registrations.deleteRows(2, lastRow - 1);
  }
  return { ok: true, roster: [] };
}
