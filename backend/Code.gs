/**
 * CRAZY CRAWLER — Multi-Organizer Live Registration Backend (Google Apps Script)
 *
 * Master Registry Spreadsheet:
 *   https://docs.google.com/spreadsheets/d/1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A/edit
 *
 * Multi-Organizer Architecture:
 * - Master Sheet contains an "Events" tab mapping each Event ID -> its own dedicated Google Sheet & Drive folder.
 * - Your existing event ("BORNEO-RC-SAFARI-2027") remains the Default Event (Is Default = TRUE),
 *   using this Master Sheet's Registrations/Config/Segments/Holds tabs with zero data loss.
 * - Creating a new event from admin.html automatically creates a brand-new formatted Google Sheet
 *   and Google Drive subfolder for that event, and optionally shares the Sheet with the organizer's Gmail.
 * - Each organizer unlocks Edit Mode on their own ?event=EVENT-ID link with their own unique passcode.
 * - Super-Admin (admin.html) uses your Master Passcode (default: CRAZY2027, changeable in admin.html).
 *
 * Re-Deploy Steps after pasting:
 * 1. Open your Master Google Sheet -> Extensions -> Apps Script -> paste this entire file -> Save (Ctrl+S).
 * 2. Click Deploy -> Manage deployments -> ✎ Edit -> Version: "New version" -> Deploy.
 *    (Keeping the same deployment preserves your existing /exec URL!)
 */

const SETTINGS = {
  MASTER_SPREADSHEET_ID: "1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A",
  // Dedicated "Event Registration" folder in Google Drive — all event spreadsheets are saved directly here
  ROOT_FOLDER_ID: "13rSZUbjyek2PsJ63puzMQWOW4DGYh9hT",
  ROOT_FOLDER_NAME: "Event Registration",
  FILES_SUBFOLDER_NAME: "Event Files",

  SHEET_EVENTS: "Events",
  SHEET_PLATFORM: "Platform",
  SHEET_REGISTRATIONS: "Registrations",
  SHEET_CONFIG: "Config",
  SHEET_SEGMENTS: "Segments",
  SHEET_HOLDS: "Holds",

  // Default salted SHA-256 hashes for passcode "CRAZY2027"
  DEFAULT_EVENT_PASSCODE_HASH: "6d0c8f703b273c3ed78e963ff905ea74cea8cb4d2735e7b69535e52821d8aa4b",
  DEFAULT_SUPER_ADMIN_HASH: "c5065072e63450909bf7b639183cde4ea550079c7797755a33b0a080da01a40b",
  DEFAULT_EVENT_ID: "BORNEO-RC-SAFARI-2027",
  DEFAULT_START_NUMBER: 101,
};

const EVENTS_HEADERS = [
  "Event ID",
  "Organizer Name",
  "Organizer Email",
  "Spreadsheet ID",
  "Sheet URL",
  "Drive Folder ID",
  "Drive Folder URL",
  "Status",
  "Is Default",
  "Passcode Hash",
  "Created At",
  "Updated At",
];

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
    // Public & Organizer per-event actions
    case "ping":
    case "view":
      return handleView(payload);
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

    // Super-Admin Platform actions (admin.html)
    case "superVerify":
      return handleSuperVerify(payload);
    case "superListEvents":
      return handleSuperListEvents(payload);
    case "superCreateEvent":
      return handleSuperCreateEvent(payload);
    case "superUpdateEvent":
      return handleSuperUpdateEvent(payload);
    case "superChangeMasterPasscode":
      return handleSuperChangeMasterPasscode(payload);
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
 * Master Registry & Event Resolution
 * ========================= */

function getMasterSpreadsheet() {
  if (SETTINGS.MASTER_SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SETTINGS.MASTER_SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error("No master spreadsheet found.");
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

function getOrCreateFolder(parent, name) {
  const it = parent ? parent.getFoldersByName(name) : DriveApp.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return parent ? parent.createFolder(name) : DriveApp.createFolder(name);
}

function getRootDriveFolder() {
  if (SETTINGS.ROOT_FOLDER_ID) {
    try {
      return DriveApp.getFolderById(SETTINGS.ROOT_FOLDER_ID);
    } catch (e) {
      // fall back to folder lookup by name
    }
  }
  return getOrCreateFolder(null, SETTINGS.ROOT_FOLDER_NAME);
}

function getEventFilesParentFolder() {
  return getOrCreateFolder(getRootDriveFolder(), SETTINGS.FILES_SUBFOLDER_NAME);
}

function ensureMasterRegistry() {
  const master = getMasterSpreadsheet();
  const eventsSheet = ensureSheet(master, SETTINGS.SHEET_EVENTS, EVENTS_HEADERS);
  const platformSheet = ensureSheet(master, SETTINGS.SHEET_PLATFORM, ["Key", "Value", "Updated At"]);

  // Auto-seed existing default event row if Events tab is empty
  if (eventsSheet.getLastRow() < 2) {
    const nowIso = new Date().toISOString();
    eventsSheet.appendRow([
      SETTINGS.DEFAULT_EVENT_ID,
      "CRAZY CRAWLER",
      "",
      master.getId(),
      master.getUrl(),
      "",
      "",
      "Active",
      true,
      SETTINGS.DEFAULT_EVENT_PASSCODE_HASH,
      nowIso,
      nowIso,
    ]);
  }
  return { master: master, eventsSheet: eventsSheet, platformSheet: platformSheet };
}

function readEventsRegistry(eventsSheet) {
  const lastRow = eventsSheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = eventsSheet.getRange(2, 1, lastRow - 1, EVENTS_HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const id = String(r[0] || "").trim().toUpperCase();
    if (!id) continue;
    out.push({
      rowIndex: i + 2,
      eventId: id,
      organizerName: String(r[1] || "").trim(),
      organizerEmail: String(r[2] || "").trim(),
      spreadsheetId: String(r[3] || "").trim(),
      sheetUrl: String(r[4] || "").trim(),
      driveFolderId: String(r[5] || "").trim(),
      driveFolderUrl: String(r[6] || "").trim(),
      status: String(r[7] || "Active").trim(),
      isDefault: r[8] === true || String(r[8]).toUpperCase() === "TRUE",
      passcodeHash: String(r[9] || "").trim() || SETTINGS.DEFAULT_EVENT_PASSCODE_HASH,
      createdAt: String(r[10] || ""),
      updatedAt: String(r[11] || ""),
    });
  }
  return out;
}

function getSuperAdminHash(platformSheet) {
  const lastRow = platformSheet.getLastRow();
  if (lastRow >= 2) {
    const rows = platformSheet.getRange(2, 1, lastRow - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === "superAdminHash" && String(rows[i][1]).trim()) {
        return String(rows[i][1]).trim().toLowerCase();
      }
    }
  }
  return SETTINGS.DEFAULT_SUPER_ADMIN_HASH;
}

function verifySuperAuth(platformSheet, superAuthHash) {
  const expected = getSuperAdminHash(platformSheet);
  return String(superAuthHash || "").trim().toLowerCase() === expected;
}

function sanitizeEventSlug(raw) {
  return String(raw || "")
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9_-]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 48);
}

function resolveEventContext(requestedSlug, { allowArchived = false } = {}) {
  const reg = ensureMasterRegistry();
  const events = readEventsRegistry(reg.eventsSheet);
  const cleanSlug = sanitizeEventSlug(requestedSlug || "");

  let meta = null;
  if (cleanSlug) {
    meta = events.find(function (ev) {
      return ev.eventId === cleanSlug;
    });
    if (!meta) {
      throw new Error('Event "' + cleanSlug + '" was not found. Please check your event link.');
    }
  } else {
    meta =
      events.find(function (ev) {
        return ev.isDefault;
      }) || events[0];
    if (!meta) throw new Error("No default event configured.");
  }

  if (!allowArchived && String(meta.status || "").toLowerCase() === "archived") {
    throw new Error('Event "' + meta.eventId + '" has been archived.');
  }

  const ss =
    meta.spreadsheetId && meta.spreadsheetId !== reg.master.getId()
      ? SpreadsheetApp.openById(meta.spreadsheetId)
      : reg.master;

  const sheets = {
    ss: ss,
    registrations: ensureSheet(ss, SETTINGS.SHEET_REGISTRATIONS, REG_HEADERS),
    config: ensureSheet(ss, SETTINGS.SHEET_CONFIG, ["Segment", "Value JSON", "Updated At"]),
    segments: ensureSheet(ss, SETTINGS.SHEET_SEGMENTS, ["Segment", "Field", "Value", "Updated At"]),
    holds: ensureSheet(ss, SETTINGS.SHEET_HOLDS, ["Hold ID", "Expires At", "Created At"]),
  };

  return {
    master: reg.master,
    eventsSheet: reg.eventsSheet,
    platformSheet: reg.platformSheet,
    meta: meta,
    sheets: sheets,
  };
}

function getEventDriveFolders(ctx) {
  let eventFolder;
  if (ctx.meta.driveFolderId) {
    try {
      eventFolder = DriveApp.getFolderById(ctx.meta.driveFolderId);
    } catch (e) {
      eventFolder = null;
    }
  }
  if (!eventFolder) {
    const filesParent = getEventFilesParentFolder();
    eventFolder = getOrCreateFolder(filesParent, ctx.meta.eventId);
    // Persist folder ID back to Events registry row
    ctx.eventsSheet
      .getRange(ctx.meta.rowIndex, 6, 1, 2)
      .setValues([[eventFolder.getId(), eventFolder.getUrl()]]);
    ctx.meta.driveFolderId = eventFolder.getId();
    ctx.meta.driveFolderUrl = eventFolder.getUrl();
  }
  return {
    root: eventFolder,
    receipts: getOrCreateFolder(eventFolder, "Receipts"),
    assets: getOrCreateFolder(eventFolder, "Assets"),
  };
}

function verifyOrganizerOrSuperAuth(ctx, configMap, authHash, superAuthHash) {
  if (superAuthHash && verifySuperAuth(ctx.platformSheet, superAuthHash)) return true;
  const expected =
    (configMap && configMap.access && configMap.access.passcodeHash) ||
    ctx.meta.passcodeHash ||
    SETTINGS.DEFAULT_EVENT_PASSCODE_HASH;
  if (!expected) return true;
  return String(authHash || "").trim().toLowerCase() === String(expected).trim().toLowerCase();
}

/* =========================
 * Drive & Sheet Data Helpers
 * ========================= */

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
  const headers = regSheet
    .getRange(1, 1, 1, lastCol)
    .getValues()[0]
    .map(function (h) {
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

function generatePassCode(eventSlug) {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  function chunk(len) {
    let s = "";
    for (let i = 0; i < len; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
    return s;
  }
  const prefix = String(eventSlug || "CCW").replace(/[^A-Z0-9]/g, "").slice(0, 3) || "CCW";
  return prefix + "-" + chunk(4) + "-" + chunk(4);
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
    const evTitle = ev.title || "RC EVENT";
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

    const mailOpts = { name: senderName, htmlBody: htmlBody };
    if (em.replyTo) mailOpts.replyTo = em.replyTo;

    MailApp.sendEmail(entry.email, subject, plainBody, mailOpts);
    return { sent: true, mode: "gmail", sentAt: Date.now() };
  } catch (err) {
    return { sent: false, mode: "gmail", error: err.message || String(err) };
  }
}

/* =========================
 * Per-Event Action Handlers
 * ========================= */

function handleView(payload) {
  const ctx = resolveEventContext(payload.event);
  const config = readConfigMap(ctx.sheets.config);
  // Ensure access hash from Events registry is present if Config tab hasn't stored one yet
  if (!config.access) {
    config.access = { passcodeHash: ctx.meta.passcodeHash, hideEditButton: false };
  }
  const allEntries = readAllRegistrations(ctx.sheets.registrations);
  const roster = buildPublicRoster(allEntries);
  const activeHolds = purgeAndCountHolds(ctx.sheets.holds);

  return {
    ok: true,
    eventId: ctx.meta.eventId,
    organizerName: ctx.meta.organizerName,
    config: config,
    roster: roster,
    activeHolds: activeHolds,
    sheetUrl: ctx.sheets.ss.getUrl(),
    syncedAt: new Date().toISOString(),
  };
}

function handleReserve(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ctx = resolveEventContext(payload.event);
    const config = readConfigMap(ctx.sheets.config);
    const maxSlots = (config.event && Number(config.event.maxSlots)) || Number(payload.maxSlots) || 60;
    const holdMinutes = (config.event && Number(config.event.holdMinutes)) || Number(payload.holdMinutes) || 30;
    const roster = buildPublicRoster(readAllRegistrations(ctx.sheets.registrations));
    const activeHolds = purgeAndCountHolds(ctx.sheets.holds);
    if (roster.length + activeHolds >= maxSlots) {
      return { ok: false, error: "Event is currently fully booked." };
    }
    const holdId = "H-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const now = Date.now();
    const expiresAt = now + holdMinutes * 60 * 1000;
    ctx.sheets.holds.appendRow([holdId, expiresAt, new Date(now).toISOString()]);
    return { ok: true, holdId: holdId, expiresAt: expiresAt };
  } finally {
    lock.releaseLock();
  }
}

function handleReleaseHold(payload) {
  if (!payload.holdId) return { ok: true };
  const ctx = resolveEventContext(payload.event);
  const lastRow = ctx.sheets.holds.getLastRow();
  if (lastRow < 2) return { ok: true };
  const rows = ctx.sheets.holds.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0]) === String(payload.holdId)) {
      ctx.sheets.holds.deleteRow(i + 2);
    }
  }
  return { ok: true };
}

function handleSubmit(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ctx = resolveEventContext(payload.event);
    const config = readConfigMap(ctx.sheets.config);
    const incoming = payload.entry || {};
    const allEntries = readAllRegistrations(ctx.sheets.registrations);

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
    const passCode = existing ? existing.code : generatePassCode(ctx.meta.eventId);
    const nowIso = new Date().toISOString();

    let receiptUrl = existing ? existing.receiptUrl : "";
    let receiptName = existing ? existing.receiptName : "";
    if (incoming.receipt && incoming.receipt.dataUrl) {
      const folders = getEventDriveFolders(ctx);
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
      eventId: ctx.meta.eventId,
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
      ctx.sheets.registrations.getRange(existing.rowIndex, 1, 1, REG_HEADERS.length).setValues([rowValues]);
    } else {
      ctx.sheets.registrations.appendRow(rowValues);
    }

    if (payload.holdId) handleReleaseHold({ event: ctx.meta.eventId, holdId: payload.holdId });

    if (entryRecord.email && payload.sendEmail !== false) {
      entryRecord.emailDelivery = sendEntryPassViaGmail(entryRecord, config, payload.pageUrl);
    }

    const updatedRoster = buildPublicRoster(readAllRegistrations(ctx.sheets.registrations));
    return { ok: true, eventId: ctx.meta.eventId, entry: entryRecord, roster: updatedRoster };
  } finally {
    lock.releaseLock();
  }
}

function handleResendEmail(payload) {
  const code = String(payload.code || "").trim().toUpperCase();
  if (!code) return { ok: false, error: "Pass code is required." };
  const ctx = resolveEventContext(payload.event);
  const config = readConfigMap(ctx.sheets.config);
  const entries = readAllRegistrations(ctx.sheets.registrations);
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
  const ctx = resolveEventContext(payload.event);
  const entries = readAllRegistrations(ctx.sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry pass code not found." };
  return { ok: true, entry: found };
}

function handleCheckin(payload) {
  const code = String(payload.code || "").trim().toUpperCase();
  if (!code) return { ok: false, error: "Pass code is required." };
  const ctx = resolveEventContext(payload.event);
  const entries = readAllRegistrations(ctx.sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry pass code not found." };

  found.checkedIn = true;
  found.status = "Checked in";
  found.updatedAt = Date.now();
  ctx.sheets.registrations.getRange(found.rowIndex, 10, 1, 2).setValues([["Checked in", true]]);
  ctx.sheets.registrations.getRange(found.rowIndex, 14).setValue(new Date().toISOString());
  return { ok: true, entry: found };
}

function uploadSegmentAssetsToDrive(ctx, segment, data) {
  if (!data || typeof data !== "object") return data;
  if (segment === "brand" && data.badgeUrl && data.badgeUrl.indexOf("data:") === 0) {
    const img = saveDataUrlToDrive(getEventDriveFolders(ctx).assets, data.badgeUrl, "brand_logo_" + Date.now(), true);
    if (img) data.badgeUrl = img.url;
  }
  if (segment === "banner" && data.bannerUrl && data.bannerUrl.indexOf("data:") === 0) {
    const img = saveDataUrlToDrive(getEventDriveFolders(ctx).assets, data.bannerUrl, "hero_banner_" + Date.now(), true);
    if (img) data.bannerUrl = img.url;
  }
  if (segment === "event") {
    if (data.bannerUrl && data.bannerUrl.indexOf("data:") === 0) {
      const img = saveDataUrlToDrive(getEventDriveFolders(ctx).assets, data.bannerUrl, "hero_banner_" + Date.now(), true);
      if (img) data.bannerUrl = img.url;
    }
    if (data.paymentQrUrl && data.paymentQrUrl.indexOf("data:") === 0) {
      const qr = saveDataUrlToDrive(getEventDriveFolders(ctx).assets, data.paymentQrUrl, "payment_qr_" + Date.now(), true);
      if (qr) data.paymentQrUrl = qr.url;
    }
  }
  return data;
}

function handleSaveConfig(payload) {
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  const segment = String(payload.segment || "").trim();
  const data = payload.data;
  if (!segment || !data) return { ok: false, error: "Segment name and data are required." };

  uploadSegmentAssetsToDrive(ctx, segment, data);
  writeConfigKey(ctx.sheets.config, segment, data);

  // If organizer changed their passcode, mirror the hash in the Master Events registry
  if (segment === "access" && data.passcodeHash) {
    ctx.eventsSheet.getRange(ctx.meta.rowIndex, 10).setValue(data.passcodeHash);
    ctx.eventsSheet.getRange(ctx.meta.rowIndex, 12).setValue(new Date().toISOString());
  }

  const fullConfig = readConfigMap(ctx.sheets.config);
  syncReadableSegmentsSheet(ctx.sheets.segments, fullConfig);
  return { ok: true, config: fullConfig, syncedAt: new Date().toISOString() };
}

function handleSaveAllConfig(payload) {
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  const segments = payload.segments || {};
  ["brand", "banner", "event", "stages", "rules", "access", "email"].forEach(function (seg) {
    if (segments[seg] !== undefined) {
      uploadSegmentAssetsToDrive(ctx, seg, segments[seg]);
      writeConfigKey(ctx.sheets.config, seg, segments[seg]);
    }
  });
  const fullConfig = readConfigMap(ctx.sheets.config);
  syncReadableSegmentsSheet(ctx.sheets.segments, fullConfig);
  return { ok: true, config: fullConfig, syncedAt: new Date().toISOString() };
}

function handleAdminList(payload) {
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  const entries = readAllRegistrations(ctx.sheets.registrations);
  return { ok: true, entries: entries, sheetUrl: ctx.sheets.ss.getUrl() };
}

function handleAdminUpdateEntry(payload) {
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  const code = String(payload.code || "").trim().toUpperCase();
  const entries = readAllRegistrations(ctx.sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry not found." };

  if (payload.status !== undefined) found.status = String(payload.status);
  if (found.status === "Checked in") found.checkedIn = true;

  ctx.sheets.registrations.getRange(found.rowIndex, 10, 1, 2).setValues([[found.status, found.checkedIn]]);
  ctx.sheets.registrations.getRange(found.rowIndex, 14).setValue(new Date().toISOString());

  return {
    ok: true,
    entry: found,
    roster: buildPublicRoster(readAllRegistrations(ctx.sheets.registrations)),
  };
}

function handleAdminAddEntry(payload) {
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  return handleSubmit({
    event: ctx.meta.eventId,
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
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  const code = String(payload.code || "").trim().toUpperCase();
  const entries = readAllRegistrations(ctx.sheets.registrations);
  const found = entries.find(function (e) {
    return e.code.toUpperCase() === code;
  });
  if (!found) return { ok: false, error: "Entry not found." };

  ctx.sheets.registrations.deleteRow(found.rowIndex);
  return {
    ok: true,
    roster: buildPublicRoster(readAllRegistrations(ctx.sheets.registrations)),
  };
}

function handleAdminClearEntries(payload) {
  const ctx = resolveEventContext(payload.event, { allowArchived: true });
  const currentConfig = readConfigMap(ctx.sheets.config);
  if (!verifyOrganizerOrSuperAuth(ctx, currentConfig, payload.authHash, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: invalid organizer passcode." };
  }
  const lastRow = ctx.sheets.registrations.getLastRow();
  if (lastRow > 1) ctx.sheets.registrations.deleteRows(2, lastRow - 1);
  return { ok: true, roster: [] };
}

/* =========================
 * Super-Admin Platform Handlers (admin.html)
 * ========================= */

function handleSuperVerify(payload) {
  const reg = ensureMasterRegistry();
  if (!verifySuperAuth(reg.platformSheet, payload.superAuthHash)) {
    return { ok: false, error: "Incorrect Super-Admin master passcode." };
  }
  return { ok: true, masterSheetUrl: reg.master.getUrl() };
}

function handleSuperListEvents(payload) {
  const reg = ensureMasterRegistry();
  if (!verifySuperAuth(reg.platformSheet, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: Super-Admin passcode required." };
  }
  const events = readEventsRegistry(reg.eventsSheet);
  const enriched = events.map(function (ev) {
    let eventTitle = ev.eventId;
    let brandTitle = ev.organizerName || "CRAZY CRAWLER";
    let maxSlots = 60;
    let registeredCount = 0;
    let regStatus = "open";
    try {
      const ss =
        ev.spreadsheetId && ev.spreadsheetId !== reg.master.getId()
          ? SpreadsheetApp.openById(ev.spreadsheetId)
          : reg.master;
      const cfgSheet = ss.getSheetByName(SETTINGS.SHEET_CONFIG);
      const regSheet = ss.getSheetByName(SETTINGS.SHEET_REGISTRATIONS);
      if (cfgSheet) {
        const cm = readConfigMap(cfgSheet);
        if (cm.event) {
          eventTitle = cm.event.title || eventTitle;
          maxSlots = Number(cm.event.maxSlots) || 60;
          regStatus = cm.event.status || "open";
        }
        if (cm.brand && cm.brand.title) brandTitle = cm.brand.title;
      }
      if (regSheet) {
        registeredCount = buildPublicRoster(readAllRegistrations(regSheet)).length;
      }
    } catch (e) {
      // keep fallback metadata if sheet unreachable
    }
    return {
      eventId: ev.eventId,
      organizerName: ev.organizerName,
      organizerEmail: ev.organizerEmail,
      brandTitle: brandTitle,
      eventTitle: eventTitle,
      regStatus: regStatus,
      registeredCount: registeredCount,
      maxSlots: maxSlots,
      sheetUrl: ev.sheetUrl,
      driveFolderUrl: ev.driveFolderUrl,
      status: ev.status,
      isDefault: ev.isDefault,
      createdAt: ev.createdAt,
      updatedAt: ev.updatedAt,
    };
  });

  return {
    ok: true,
    masterSheetUrl: reg.master.getUrl(),
    events: enriched,
  };
}

function handleSuperCreateEvent(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const reg = ensureMasterRegistry();
    if (!verifySuperAuth(reg.platformSheet, payload.superAuthHash)) {
      return { ok: false, error: "Unauthorized: Super-Admin passcode required." };
    }

    const eventId = sanitizeEventSlug(payload.eventId);
    if (!eventId || eventId.length < 3) {
      return { ok: false, error: "Event ID must be at least 3 characters (letters, numbers, hyphens)." };
    }

    const existing = readEventsRegistry(reg.eventsSheet);
    if (
      existing.some(function (e) {
        return e.eventId === eventId;
      })
    ) {
      return { ok: false, error: 'Event ID "' + eventId + '" already exists. Choose a different ID.' };
    }

    const organizerName = String(payload.organizerName || "EVENT ORGANIZER").trim();
    const organizerEmail = String(payload.organizerEmail || "").trim().toLowerCase();
    const eventTitle = String(payload.eventTitle || eventId).trim();
    const brandTitle = String(payload.brandTitle || organizerName || "CRAZY CRAWLER").trim();
    const dateText = String(payload.dateText || "TBA").trim();
    const venue = String(payload.venue || "Sabah").trim();
    const deadlineText = String(payload.deadlineText || "TBA").trim();
    const feeAmount = Math.max(0, Number(payload.feeAmount) || 0);
    const maxSlots = Math.max(1, Number(payload.maxSlots) || 60);
    const passcodeHash = String(payload.passcodeHash || "").trim() || SETTINGS.DEFAULT_EVENT_PASSCODE_HASH;
    const setAsDefault = Boolean(payload.isDefault);

    // 1. Create dedicated Google Drive subfolder for receipts/assets inside Event Registration/Event Files/<EVENT_ID>
    const rootFolder = getRootDriveFolder();
    const filesParent = getEventFilesParentFolder();
    const eventFolder = getOrCreateFolder(filesParent, eventId);
    getOrCreateFolder(eventFolder, "Receipts");
    getOrCreateFolder(eventFolder, "Assets");

    // 2. Create dedicated Google Sheet for this event & save directly inside the "Event Registration" folder
    const newSs = SpreadsheetApp.create(eventTitle + " — " + organizerName + " (Registration)");
    try {
      const ssFile = DriveApp.getFileById(newSs.getId());
      ssFile.moveTo(rootFolder);
    } catch (e) {
      // keep in Drive root if move fails
    }

    // Repurpose initial "Sheet1" into "Registrations"
    const firstSheet = newSs.getSheets()[0];
    firstSheet.setName(SETTINGS.SHEET_REGISTRATIONS);
    firstSheet.getRange(1, 1, 1, REG_HEADERS.length).setValues([REG_HEADERS]);
    firstSheet.getRange(1, 1, 1, REG_HEADERS.length).setFontWeight("bold").setBackground("#19191d").setFontColor("#f8f7f4");
    firstSheet.setFrozenRows(1);
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Confirmed", "Approved", "Awaiting review", "Checked in", "Cancelled"], true)
      .build();
    firstSheet.getRange("J2:J300").setDataValidation(statusRule);

    const configSheet = ensureSheet(newSs, SETTINGS.SHEET_CONFIG, ["Segment", "Value JSON", "Updated At"]);
    const segmentsSheet = ensureSheet(newSs, SETTINGS.SHEET_SEGMENTS, ["Segment", "Field", "Value", "Updated At"]);
    ensureSheet(newSs, SETTINGS.SHEET_HOLDS, ["Hold ID", "Expires At", "Created At"]);

    // 3. Seed initial event configuration (cloned from defaults or payload template)
    const initialSegments = {
      brand: {
        title: brandTitle,
        subtitle: "RC CRAWLER · REGISTRATION",
        badgeUrl: "assets/logo.jpeg",
      },
      banner: {
        bannerUrl: "assets/image.jpeg",
        bannerAlt: eventTitle + " banner",
      },
      event: {
        id: eventId,
        title: eventTitle,
        dateText: dateText,
        venue: venue,
        deadlineText: deadlineText,
        status: "open",
        bannerUrl: "assets/image.jpeg",
        bannerAlt: eventTitle + " banner",
        teamSize: Math.max(1, Number(payload.teamSize) || 1),
        maxSlots: maxSlots,
        holdMinutes: 30,
        currency: String(payload.currency || "RM").trim() || "RM",
        feeAmount: feeAmount,
        paymentMode: feeAmount > 0 ? "Both" : "Free",
        paymentQrUrl: "assets/demo-qr.svg",
        paymentRecipient: organizerName.toUpperCase(),
        showRoster: true,
        nextStartNumber: 101,
        eventPdfUrl: "",
      },
      stages: [
        { code: "SS1", gates: 10, timeLimitMin: 10 },
        { code: "SS2", gates: 10, timeLimitMin: 10 },
        { code: "SS3", gates: 10, timeLimitMin: 10 },
        { code: "SS4", gates: 10, timeLimitMin: 10 },
        { code: "SS5", gates: 10, timeLimitMin: 10 },
      ],
      rules: {
        liveBanner: "LIVE EVENT SETTINGS · CLASSIC BS",
        scoringFormatName: "Classic BS",
        scoringFormatDesc: "Highest total points wins. Penalty values below are deducted from stage points.",
        penalties: [
          { type: "POLE / MARKER", value: "-15 pts / tap" },
          { type: "OUTRACK", value: "-5 pts / tap" },
          { type: "ROLL OVER", value: "-10 pts / tap" },
          { type: "STARTING BOX", value: "-20 pts / tap" },
        ],
        penaltyFootnote: "Live values from Main Control.",
        howScoringWorks: [
          "FINISH: position points minus recorded penalty deductions (minimum 21 points).",
          "DNF: fixed at 20 points.",
          "DNS: 0 points.",
        ],
        importantRules: [
          "Jump Gate is recorded as DNF.",
          "Penalty values apply consistently across all Special Stages (SS).",
          "Drivers must complete check-in before Stage SS1 begins.",
        ],
      },
      access: {
        passcodeHash: passcodeHash,
        hideEditButton: false,
      },
      email: {
        provider: "apps_script_gmail",
        fromName: brandTitle,
        replyTo: organizerEmail,
      },
    };

    Object.keys(initialSegments).forEach(function (k) {
      writeConfigKey(configSheet, k, initialSegments[k]);
    });
    syncReadableSegmentsSheet(segmentsSheet, initialSegments);

    // 4. Share dedicated Google Sheet & Drive folder directly with Organizer's Gmail (if given)
    let sharedWarning = "";
    if (organizerEmail && organizerEmail.indexOf("@") !== -1) {
      try {
        newSs.addEditor(organizerEmail);
        eventFolder.addEditor(organizerEmail);
      } catch (e) {
        sharedWarning = "Could not share with " + organizerEmail + ": " + e.message;
      }
    }

    // 5. Clear previous default flag if setAsDefault is true
    if (setAsDefault && existing.length) {
      existing.forEach(function (ev) {
        if (ev.isDefault) reg.eventsSheet.getRange(ev.rowIndex, 9).setValue(false);
      });
    }

    // 6. Register new event in Master Events tab
    const nowIso = new Date().toISOString();
    reg.eventsSheet.appendRow([
      eventId,
      organizerName,
      organizerEmail,
      newSs.getId(),
      newSs.getUrl(),
      eventFolder.getId(),
      eventFolder.getUrl(),
      "Active",
      setAsDefault,
      passcodeHash,
      nowIso,
      nowIso,
    ]);

    return {
      ok: true,
      event: {
        eventId: eventId,
        organizerName: organizerName,
        organizerEmail: organizerEmail,
        eventTitle: eventTitle,
        sheetUrl: newSs.getUrl(),
        driveFolderUrl: eventFolder.getUrl(),
        isDefault: setAsDefault,
      },
      warning: sharedWarning,
    };
  } finally {
    lock.releaseLock();
  }
}

function handleSuperUpdateEvent(payload) {
  const reg = ensureMasterRegistry();
  if (!verifySuperAuth(reg.platformSheet, payload.superAuthHash)) {
    return { ok: false, error: "Unauthorized: Super-Admin passcode required." };
  }
  const eventId = sanitizeEventSlug(payload.eventId);
  const events = readEventsRegistry(reg.eventsSheet);
  const target = events.find(function (e) {
    return e.eventId === eventId;
  });
  if (!target) return { ok: false, error: "Event not found: " + eventId };

  const nowIso = new Date().toISOString();
  if (payload.organizerName !== undefined) {
    reg.eventsSheet.getRange(target.rowIndex, 2).setValue(String(payload.organizerName).trim());
  }
  if (payload.organizerEmail !== undefined) {
    const newEmail = String(payload.organizerEmail).trim().toLowerCase();
    reg.eventsSheet.getRange(target.rowIndex, 3).setValue(newEmail);
    if (newEmail && newEmail.indexOf("@") !== -1 && target.spreadsheetId !== reg.master.getId()) {
      try {
        SpreadsheetApp.openById(target.spreadsheetId).addEditor(newEmail);
      } catch (e) {
        // ignore share errors
      }
    }
  }
  if (payload.status !== undefined) {
    reg.eventsSheet.getRange(target.rowIndex, 8).setValue(String(payload.status));
  }
  if (payload.isDefault === true) {
    events.forEach(function (ev) {
      reg.eventsSheet.getRange(ev.rowIndex, 9).setValue(ev.eventId === eventId);
    });
  }
  if (payload.newPasscodeHash) {
    const newHash = String(payload.newPasscodeHash).trim();
    reg.eventsSheet.getRange(target.rowIndex, 10).setValue(newHash);
    // Sync into the event's own Config tab so the event's Edit Mode unlocks with the new passcode
    const ss =
      target.spreadsheetId && target.spreadsheetId !== reg.master.getId()
        ? SpreadsheetApp.openById(target.spreadsheetId)
        : reg.master;
    const cfgSheet = ensureSheet(ss, SETTINGS.SHEET_CONFIG, ["Segment", "Value JSON", "Updated At"]);
    const cm = readConfigMap(cfgSheet);
    const nextAcc = cm.access || { hideEditButton: false };
    nextAcc.passcodeHash = newHash;
    writeConfigKey(cfgSheet, "access", nextAcc);
  }
  reg.eventsSheet.getRange(target.rowIndex, 12).setValue(nowIso);
  return { ok: true };
}

function handleSuperChangeMasterPasscode(payload) {
  const reg = ensureMasterRegistry();
  if (!verifySuperAuth(reg.platformSheet, payload.superAuthHash)) {
    return { ok: false, error: "Current Super-Admin passcode is incorrect." };
  }
  const nextHash = String(payload.newSuperAuthHash || "").trim().toLowerCase();
  if (!nextHash || nextHash.length < 32) {
    return { ok: false, error: "Invalid new passcode hash." };
  }
  const ps = reg.platformSheet;
  const nowIso = new Date().toISOString();
  const lastRow = ps.getLastRow();
  let updated = false;
  if (lastRow >= 2) {
    const keys = ps.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim() === "superAdminHash") {
        ps.getRange(i + 2, 2, 1, 2).setValues([[nextHash, nowIso]]);
        updated = true;
        break;
      }
    }
  }
  if (!updated) ps.appendRow(["superAdminHash", nextHash, nowIso]);
  return { ok: true };
}
