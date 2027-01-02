(function () {
  "use strict";

  const baseCfg = window.EVENT_CONFIG;
  if (!baseCfg) {
    console.error("EVENT_CONFIG is missing.");
    return;
  }

  const MAX_RECEIPT_BYTES = 3 * 1024 * 1024; // 3 MB
  const MAX_ASSET_BYTES = 4 * 1024 * 1024; // 4 MB
  const ROSTER_PAGE_SIZE = 15;
  const PASSCODE_SALT = "ccw-admin-v1:";
  const MAX_FAILED_ATTEMPTS = 5;
  const LOCKOUT_MS = 60 * 1000;

  // Multi-event URL routing (?event=EVENT-ID). Empty means Default Event.
  const urlParams = new URLSearchParams(window.location.search);
  const REQUESTED_EVENT_SLUG = (urlParams.get("event") || "")
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9_-]+/g, "-")
    .replace(/^-+|-+$/g, "");
  const EVENT_SCOPE = REQUESTED_EVENT_SLUG || "DEFAULT";

  const GLOBAL_KEYS = {
    overrides: `ccw-config-overrides:${EVENT_SCOPE}`,
    sessionAuth: `ccw-admin-session-hash:${EVENT_SCOPE}`,
    lockout: `ccw-admin-lockout:${EVENT_SCOPE}`,
    cloudApiUrl: "ccw-cloud-api-url",
    cloudCache: `ccw-cloud-cache:${EVENT_SCOPE}`,
    superSessionAuth: "ccw-super-admin-hash",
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
    "Receipt File Name",
    "Updated At",
  ];

  function readJson(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch {
      return fallback;
    }
  }

  function writeJson(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
      return true;
    } catch (err) {
      console.warn("Storage write failed:", err);
      return false;
    }
  }

  function clone(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  // Active merged config (defaults + Excel workbook Config + local overrides)
  let cfg = clone(baseCfg);

  function loadLocalOverridesIntoCfg() {
    const ov = readJson(GLOBAL_KEYS.overrides, null);
    cfg = clone(baseCfg);
    if (!cfg.access) {
      cfg.access = {
        passcodeHash: "6d0c8f703b273c3ed78e963ff905ea74cea8cb4d2735e7b69535e52821d8aa4b",
        hideEditButton: false,
      };
    }
    if (!cfg.email) {
      cfg.email = {
        provider: "none",
        fromName: "CRAZY CRAWLER",
        replyTo: "",
        emailjsServiceId: "",
        emailjsTemplateId: "",
        emailjsPublicKey: "",
        webhookUrl: "",
      };
    }
    if (!ov) return;
    if (ov.brand) cfg.brand = { ...cfg.brand, ...ov.brand };
    if (ov.event) cfg.event = { ...cfg.event, ...ov.event };
    if (ov.banner) cfg.event = { ...cfg.event, ...ov.banner };
    if (Array.isArray(ov.stages)) cfg.stages = ov.stages;
    if (ov.rules) cfg.rules = { ...cfg.rules, ...ov.rules };
    if (ov.access) cfg.access = { ...cfg.access, ...ov.access };
    if (ov.email) cfg.email = { ...cfg.email, ...ov.email };
  }

  loadLocalOverridesIntoCfg();

  function storageKeys() {
    const eventId = REQUESTED_EVENT_SLUG || cfg.event.id || "EVENT";
    return {
      entries: `bsara-entries:${eventId}`,
      savedCode: `bsara-pass-${eventId}`,
      hold: `bsara-hold:${eventId}`,
    };
  }

  // DOM References
  const $ = (id) => document.getElementById(id);
  const el = {
    brandHomeLink: $("brandHomeLink"),
    brandBadge: $("brandBadge"),
    brandTitle: $("brandTitle"),
    brandSubtitle: $("brandSubtitle"),
    editModeBtn: $("editModeBtn"),
    headerActionBtn: $("headerActionBtn"),

    editorBar: $("editorBar"),
    excelSyncPill: $("excelSyncPill"),
    openCloudSyncBtn: $("openCloudSyncBtn"),
    openExcelStorageBtn: $("openExcelStorageBtn"),
    saveExcelNowBtn: $("saveExcelNowBtn"),
    openEmailSettingsBtn: $("openEmailSettingsBtn"),
    openAccessModalBtn: $("openAccessModalBtn"),
    resetDefaultsBtn: $("resetDefaultsBtn"),
    lockEditBtn: $("lockEditBtn"),
    doneEditingBtn: $("doneEditingBtn"),

    liveBootLoader: $("liveBootLoader"),
    eventErrorCard: $("eventErrorCard"),
    eventErrorTitle: $("eventErrorTitle"),
    eventErrorMsg: $("eventErrorMsg"),
    viewOverview: $("viewOverview"),
    heroBanner: $("heroBanner"),
    statusTag: $("statusTag"),
    eventTitle: $("eventTitle"),
    eventPlace: $("eventPlace"),
    statFormat: $("statFormat"),
    statFee: $("statFee"),
    availText: $("availText"),
    takenText: $("takenText"),
    capacityBar: $("capacityBar"),
    deadlineText: $("deadlineText"),
    topRegisterBtn: $("topRegisterBtn"),
    openSavedBtn: $("openSavedBtn"),
    bottomRegisterBtn: $("bottomRegisterBtn"),

    rosterSection: $("rosterSection"),
    rosterHeading: $("rosterHeading"),
    rosterSourcePill: $("rosterSourcePill"),
    downloadRosterXlsxBtn: $("downloadRosterXlsxBtn"),
    refreshRosterBtn: $("refreshRosterBtn"),
    rosterList: $("rosterList"),
    rosterPagination: $("rosterPagination"),
    rosterPageMeta: $("rosterPageMeta"),
    rosterPrevBtn: $("rosterPrevBtn"),
    rosterPageNumbers: $("rosterPageNumbers"),
    rosterNextBtn: $("rosterNextBtn"),

    eventPdfWrap: $("eventPdfWrap"),
    eventPdfLink: $("eventPdfLink"),
    stagesBody: $("stagesBody"),
    rulesLiveBanner: $("rulesLiveBanner"),
    scoringFormatName: $("scoringFormatName"),
    scoringFormatDesc: $("scoringFormatDesc"),
    penaltiesBody: $("penaltiesBody"),
    penaltyFootnote: $("penaltyFootnote"),
    scoringWorksList: $("scoringWorksList"),
    importantRulesList: $("importantRulesList"),

    entryForm: $("entryForm"),
    formEyebrow: $("formEyebrow"),
    formHeading: $("formHeading"),
    tabStep1: $("tabStep1"),
    tabStep2: $("tabStep2"),
    holdBanner: $("holdBanner"),
    holdLabel: $("holdLabel"),
    holdClock: $("holdClock"),
    identity: $("identity"),
    identityFields: $("identityFields"),
    phoneInput: $("phoneInput"),
    emailInput: $("emailInput"),
    nextStep: $("nextStep"),
    review: $("review"),
    recapRows: $("recapRows"),
    editDetails: $("editDetails"),
    paymentCard: $("paymentCard"),
    paymentFeeNote: $("paymentFeeNote"),
    paymentMethod: $("paymentMethod"),
    paymentInstructions: $("paymentInstructions"),
    proofSection: $("proofSection"),
    paymentQrLink: $("paymentQrLink"),
    paymentQrImg: $("paymentQrImg"),
    receiptFile: $("receiptFile"),
    filePreview: $("filePreview"),
    filePreviewName: $("filePreviewName"),
    clearFileBtn: $("clearFileBtn"),
    dueSummary: $("dueSummary"),
    acceptRules: $("acceptRules"),
    submitRegBtn: $("submitRegBtn"),

    passLookup: $("passLookup"),
    lookupForm: $("lookupForm"),
    passCodeInput: $("passCodeInput"),

    passTicket: $("passTicket"),
    ticketEventTitle: $("ticketEventTitle"),
    ticketStatusTag: $("ticketStatusTag"),
    ticketPrimaryName: $("ticketPrimaryName"),
    ticketSubMeta: $("ticketSubMeta"),
    ticketPassCode: $("ticketPassCode"),
    copyCodeBtn: $("copyCodeBtn"),
    ticketEmailBanner: $("ticketEmailBanner"),
    ticketEmailStatusText: $("ticketEmailStatusText"),
    resendEmailBtn: $("resendEmailBtn"),
    ticketMetaRows: $("ticketMetaRows"),
    editRegBtn: $("editRegBtn"),
    confirmAttendanceBtn: $("confirmAttendanceBtn"),
    refreshStatusBtn: $("refreshStatusBtn"),
    printPassBtn: $("printPassBtn"),
    ticketBackEventBtn: $("ticketBackEventBtn"),

    alertBar: $("alertBar"),

    // Modal
    editorModal: $("editorModal"),
    modalTitle: $("modalTitle"),
    modalBody: $("modalBody"),
    modalFooter: $("modalFooter"),
    closeModalBtn: $("closeModalBtn"),
    cancelModalBtn: $("cancelModalBtn"),
    saveModalBtn: $("saveModalBtn"),
  };

  // App State
  const state = {
    view: "overview",
    step: 1,
    rosterPage: 1,
    editMode: false,
    holdTimerId: null,
    holdExpired: false,
    editingCode: null,
    activeTicketCode: null,
    activeTicketEntry: null,
    selectedReceipt: null,

    // Local Excel File System Access handle & Live Cloud Sync state
    resolvedEventId: REQUESTED_EVENT_SLUG || cfg.event.id || "",
    excelFileHandle: null,
    excelFileName: cfg.excelFileName || "registrations.xlsx",
    excelSource: "browser", // "cloud_live" | "linked_file" | "repo_xlsx" | "imported_xlsx" | "browser"
    cloudConnected: false,
    cloudRoster: null,
    cloudActiveHolds: 0,
    cloudSheetUrl: "https://docs.google.com/spreadsheets/d/1JRqI18WPzZdBV_lzPWSxIeYroawsfmO_UZebjvHtY2A/edit",
    remoteHoldId: null,
    lastSavedAt: "",
    activeModalSave: null,
  };

  // Helpers
  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function isTeam() {
    return Number(cfg.event.teamSize) > 1;
  }

  function unitLabel() {
    return isTeam() ? "team" : "driver";
  }

  function unitCap() {
    return isTeam() ? "Team" : "Driver";
  }

  function formatMoney(amount) {
    return `${cfg.event.currency || "RM"}${Number(amount || 0).toFixed(2)}`;
  }

  function formatFeeShort() {
    if (cfg.event.paymentMode === "Free" || Number(cfg.event.feeAmount) <= 0) return "Free";
    return `${formatMoney(cfg.event.feeAmount)} / ${unitLabel()}`;
  }

  function formatFeePer() {
    if (cfg.event.paymentMode === "Free" || Number(cfg.event.feeAmount) <= 0) return "Free entry";
    return `${formatMoney(cfg.event.feeAmount)} per ${unitLabel()}`;
  }

  function formatDuration(ms) {
    const totalSec = Math.max(0, Math.floor(ms / 1000));
    const hrs = String(Math.floor(totalSec / 3600)).padStart(2, "0");
    const mins = String(Math.floor((totalSec % 3600) / 60)).padStart(2, "0");
    const secs = String(totalSec % 60).padStart(2, "0");
    return `${hrs}:${mins}:${secs}`;
  }

  function generatePassCode() {
    const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
    const chunk = (len) =>
      Array.from({ length: len }, () => chars[Math.floor(Math.random() * chars.length)]).join("");
    return `CCW-${chunk(4)}-${chunk(4)}`;
  }

  function getStoredEntries() {
    return readJson(storageKeys().entries, {});
  }

  function replaceAllStoredEntries(entriesMap) {
    writeJson(storageKeys().entries, entriesMap);
  }

  function saveStoredEntry(entry) {
    const keys = storageKeys();
    const entries = getStoredEntries();
    entries[entry.code] = entry;
    writeJson(keys.entries, entries);
    localStorage.setItem(keys.savedCode, entry.code);
  }

  function deleteLocalEntry(code) {
    const keys = storageKeys();
    const entries = getStoredEntries();
    delete entries[code];
    writeJson(keys.entries, entries);
  }

  function getSavedPassCode() {
    return localStorage.getItem(storageKeys().savedCode) || "";
  }

  function getActiveLocalHold() {
    const hold = readJson(storageKeys().hold, null);
    if (!hold || !hold.expiresAt) return null;
    if (Date.now() >= hold.expiresAt) return null;
    return hold;
  }

  function clearHold(notifyCloud = false) {
    const holdId = state.remoteHoldId;
    state.remoteHoldId = null;
    localStorage.removeItem(storageKeys().hold);
    if (state.holdTimerId) {
      clearInterval(state.holdTimerId);
      state.holdTimerId = null;
    }
    if (notifyCloud && holdId && getCloudApiUrl()) {
      cloudCall("releaseHold", { holdId }).catch(() => {});
    }
  }

  function showAlert(message, { busy = false, autoClearMs = 0 } = {}) {
    el.alertBar.textContent = message || "";
    if (busy) {
      el.alertBar.setAttribute("aria-busy", "true");
    } else {
      el.alertBar.removeAttribute("aria-busy");
    }
    if (autoClearMs > 0 && message) {
      window.setTimeout(() => {
        if (el.alertBar.textContent === message) {
          el.alertBar.textContent = "";
          el.alertBar.removeAttribute("aria-busy");
        }
      }, autoClearMs);
    }
  }

  function readFileAsDataUrl(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(typeof reader.result === "string" ? reader.result : "");
      reader.onerror = () => reject(new Error("Could not read file."));
      reader.readAsDataURL(file);
    });
  }

  /* ============================================
   * Edit Mode Access Control (SHA-256 + Lockout)
   * ============================================ */

  function sha256Fallback(ascii) {
    const rightRotate = (value, amount) => (value >>> amount) | (value << (32 - amount));
    const maxWord = Math.pow(2, 32);
    const words = [];
    const bytes = new TextEncoder().encode(ascii);
    const bitLen = bytes.length * 8;
    const hash = [
      0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a,
      0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
    ];
    const k = [
      0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
      0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
      0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
      0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
      0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
      0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
      0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
      0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
    ];

    for (let i = 0; i < bytes.length; i++) {
      words[i >> 2] |= bytes[i] << ((3 - (i % 4)) * 8);
    }
    words[bytes.length >> 2] |= 0x80 << ((3 - (bytes.length % 4)) * 8);
    const totalWords = (((bytes.length + 8) >> 6) + 1) * 16;
    while (words.length < totalWords - 2) words.push(0);
    words.push(Math.floor(bitLen / maxWord));
    words.push(bitLen >>> 0);

    const w = new Array(64);
    for (let j = 0; j < words.length; j += 16) {
      let [a, b, c, d, e, f, g, h] = hash;
      for (let i = 0; i < 64; i++) {
        if (i < 16) {
          w[i] = words[j + i] | 0;
        } else {
          const s0 = rightRotate(w[i - 15], 7) ^ rightRotate(w[i - 15], 18) ^ (w[i - 15] >>> 3);
          const s1 = rightRotate(w[i - 2], 17) ^ rightRotate(w[i - 2], 19) ^ (w[i - 2] >>> 10);
          w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0;
        }
        const S1 = rightRotate(e, 6) ^ rightRotate(e, 11) ^ rightRotate(e, 25);
        const ch = (e & f) ^ (~e & g);
        const temp1 = (h + S1 + ch + k[i] + w[i]) | 0;
        const S0 = rightRotate(a, 2) ^ rightRotate(a, 13) ^ rightRotate(a, 22);
        const maj = (a & b) ^ (a & c) ^ (b & c);
        const temp2 = (S0 + maj) | 0;
        h = g;
        g = f;
        f = e;
        e = (d + temp1) | 0;
        d = c;
        c = b;
        b = a;
        a = (temp1 + temp2) | 0;
      }
      hash[0] = (hash[0] + a) | 0;
      hash[1] = (hash[1] + b) | 0;
      hash[2] = (hash[2] + c) | 0;
      hash[3] = (hash[3] + d) | 0;
      hash[4] = (hash[4] + e) | 0;
      hash[5] = (hash[5] + f) | 0;
      hash[6] = (hash[6] + g) | 0;
      hash[7] = (hash[7] + h) | 0;
    }
    return hash.map((v) => (v >>> 0).toString(16).padStart(8, "0")).join("");
  }

  async function hashPasscode(plain) {
    const input = PASSCODE_SALT + String(plain || "");
    if (window.crypto && window.crypto.subtle) {
      try {
        const digest = await window.crypto.subtle.digest("SHA-256", new TextEncoder().encode(input));
        return Array.from(new Uint8Array(digest))
          .map((b) => b.toString(16).padStart(2, "0"))
          .join("");
      } catch {
        // fallback below
      }
    }
    return sha256Fallback(input);
  }

  function getActivePasscodeHash() {
    return (cfg.access && cfg.access.passcodeHash) || "";
  }

  function getSessionAuthHash() {
    try {
      return sessionStorage.getItem(GLOBAL_KEYS.sessionAuth) || "";
    } catch {
      return "";
    }
  }

  function isAdminAuthorized() {
    const expected = getActivePasscodeHash();
    if (!expected) return true;
    return getSessionAuthHash() === expected;
  }

  function markAdminAuthorized(hash) {
    try {
      sessionStorage.setItem(GLOBAL_KEYS.sessionAuth, hash);
      sessionStorage.removeItem(GLOBAL_KEYS.lockout);
    } catch {
      // ignore
    }
  }

  function clearAdminAuthorization() {
    try {
      sessionStorage.removeItem(GLOBAL_KEYS.sessionAuth);
    } catch {
      // ignore
    }
  }

  function getLockoutState() {
    try {
      const raw = sessionStorage.getItem(GLOBAL_KEYS.lockout);
      const st = raw ? JSON.parse(raw) : { failed: 0, lockedUntil: 0 };
      if (st.lockedUntil && Date.now() >= st.lockedUntil) {
        return { failed: 0, lockedUntil: 0 };
      }
      return st;
    } catch {
      return { failed: 0, lockedUntil: 0 };
    }
  }

  function saveLockoutState(st) {
    try {
      sessionStorage.setItem(GLOBAL_KEYS.lockout, JSON.stringify(st));
    } catch {
      // ignore
    }
  }

  function renderEditButtonVisibility() {
    const hideBtn = Boolean(cfg.access && cfg.access.hideEditButton) && !state.editMode && !isAdminAuthorized();
    el.editModeBtn.hidden = hideBtn;
  }

  function openUnlockModal() {
    const lockSt = getLockoutState();
    const lockedSec = lockSt.lockedUntil ? Math.ceil((lockSt.lockedUntil - Date.now()) / 1000) : 0;

    openModal({
      title: "🔒 Organiser Access Required",
      saveLabel: "Unlock Edit Mode",
      html: `
        <p class="muted" style="margin-bottom:12px;">
          Enter the organiser passcode to unlock Edit Mode, edit page segments, and manage registrations.
        </p>
        <form id="unlockForm" novalidate>
          <div class="field" style="margin-bottom:6px;">
            <label class="fieldLabel" for="unlockPassInput">Organiser passcode</label>
            <div class="pwWrap">
              <input id="unlockPassInput" type="password" autocomplete="current-password" placeholder="Enter passcode" required />
              <button type="button" class="btn compact" id="togglePwVisBtn" aria-label="Show passcode">Show</button>
            </div>
          </div>
          <p id="unlockErr" class="modalError" ${lockedSec > 0 ? "" : "hidden"}>
            ${lockedSec > 0 ? `Too many failed attempts. Please wait ${lockedSec}s and try again.` : ""}
          </p>
        </form>
      `,
      onMount: (body) => {
        const inp = body.querySelector("#unlockPassInput");
        const toggleBtn = body.querySelector("#togglePwVisBtn");
        const form = body.querySelector("#unlockForm");
        toggleBtn.addEventListener("click", () => {
          const showing = inp.type === "text";
          inp.type = showing ? "password" : "text";
          toggleBtn.textContent = showing ? "Show" : "Hide";
          inp.focus();
        });
        form.addEventListener("submit", (e) => {
          e.preventDefault();
          el.saveModalBtn.click();
        });
        window.setTimeout(() => inp.focus(), 30);
      },
      onSave: async (body) => {
        const errBox = body.querySelector("#unlockErr");
        const inp = body.querySelector("#unlockPassInput");
        const st = getLockoutState();
        if (st.lockedUntil && Date.now() < st.lockedUntil) {
          const secs = Math.ceil((st.lockedUntil - Date.now()) / 1000);
          errBox.textContent = `Too many failed attempts. Please wait ${secs}s and try again.`;
          errBox.hidden = false;
          return;
        }

        const entered = inp.value;
        if (!entered) {
          errBox.textContent = "Please enter the organiser passcode.";
          errBox.hidden = false;
          inp.focus();
          return;
        }

        const enteredHash = await hashPasscode(entered);
        const expectedHash = getActivePasscodeHash();
        if (enteredHash === expectedHash) {
          markAdminAuthorized(expectedHash);
          closeModal();
          setEditMode(true);
          showAlert("Edit Mode unlocked for this session.", { busy: true, autoClearMs: 2600 });
          return;
        }

        const nextFailed = (st.failed || 0) + 1;
        if (nextFailed >= MAX_FAILED_ATTEMPTS) {
          saveLockoutState({ failed: nextFailed, lockedUntil: Date.now() + LOCKOUT_MS });
          errBox.textContent = `Too many failed attempts. Locked for ${Math.round(LOCKOUT_MS / 1000)} seconds.`;
        } else {
          const rem = MAX_FAILED_ATTEMPTS - nextFailed;
          saveLockoutState({ failed: nextFailed, lockedUntil: 0 });
          errBox.textContent = `Incorrect passcode. ${rem} attempt${rem === 1 ? "" : "s"} remaining.`;
        }
        errBox.hidden = false;
        inp.value = "";
        inp.focus();
      },
    });
  }

  function openAccessSettingsModal() {
    if (!isAdminAuthorized()) {
      openUnlockModal();
      return;
    }

    openModal({
      title: "🔒 Edit Mode Access Control",
      saveLabel: "Save access settings",
      html: `
        <p class="muted" style="margin-bottom:12px;">
          Protect Edit Mode with your organiser passcode. Only the salted SHA-256 hash is stored in <code>data/registrations.xlsx</code> — never the plain passcode.
        </p>

        <div class="cardBox" style="background:var(--input-bg); margin-bottom:12px;">
          <p class="eyebrow">CHANGE PASSCODE (OPTIONAL)</p>
          <div class="field">
            <label class="fieldLabel" for="accCurrentPw">Current passcode</label>
            <input id="accCurrentPw" type="password" autocomplete="current-password" placeholder="Required only when changing passcode" />
          </div>
          <div class="grid2">
            <div class="field">
              <label class="fieldLabel" for="accNewPw">New passcode (min 4 chars)</label>
              <input id="accNewPw" type="password" autocomplete="new-password" placeholder="New passcode" />
            </div>
            <div class="field">
              <label class="fieldLabel" for="accConfirmPw">Confirm new passcode</label>
              <input id="accConfirmPw" type="password" autocomplete="new-password" placeholder="Re-enter passcode" />
            </div>
          </div>
        </div>

        <label class="checkRow" style="margin-bottom:12px;">
          <input id="accHideBtn" type="checkbox" ${cfg.access && cfg.access.hideEditButton ? "checked" : ""} />
          <span>Hide <strong>✎ Edit</strong> button from public visitors (unlock anytime with <code>?admin=1</code> in URL or <code>Ctrl+Shift+E</code>)</span>
        </label>

        <p id="accErr" class="modalError" hidden></p>

        <button type="button" class="btn full danger" id="accLockNowBtn" style="margin-top:12px;">
          🔒 Lock Session &amp; Exit Edit Mode
        </button>
      `,
      onMount: (body) => {
        body.querySelector("#accLockNowBtn").addEventListener("click", () => {
          closeModal();
          lockAndExitEditMode();
        });
      },
      onSave: async (body) => {
        const errBox = body.querySelector("#accErr");
        const curPw = body.querySelector("#accCurrentPw").value;
        const newPw = body.querySelector("#accNewPw").value;
        const confirmPw = body.querySelector("#accConfirmPw").value;
        const hideEditButton = body.querySelector("#accHideBtn").checked;

        let nextHash = getActivePasscodeHash();
        if (newPw || confirmPw) {
          if (!curPw) {
            errBox.textContent = "Enter your current passcode to set a new passcode.";
            errBox.hidden = false;
            return;
          }
          const curHash = await hashPasscode(curPw);
          if (curHash !== nextHash) {
            errBox.textContent = "Current passcode is incorrect.";
            errBox.hidden = false;
            return;
          }
          if (newPw.length < 4) {
            errBox.textContent = "New passcode must be at least 4 characters.";
            errBox.hidden = false;
            return;
          }
          if (newPw !== confirmPw) {
            errBox.textContent = "New passcode and confirmation do not match.";
            errBox.hidden = false;
            return;
          }
          nextHash = await hashPasscode(newPw);
          markAdminAuthorized(nextHash);
        }

        await saveSegmentConfig("access", {
          passcodeHash: nextHash,
          hideEditButton,
        });
        closeModal();
      },
    });
  }

  function lockAndExitEditMode() {
    clearAdminAuthorization();
    setEditMode(false);
    renderEditButtonVisibility();
    showAlert("Edit Mode locked. Passcode required to re-enter.", { busy: true, autoClearMs: 3000 });
  }

  /* ============================================
   * Entry Pass Email Delivery (EmailJS / Webhook / Mailto)
   * ============================================ */

  function buildEntryPassEmailPayload(entry) {
    const ev = cfg.event;
    const subject = `Entry Pass — ${ev.title} (#${entry.raceNumber} · ${entry.code})`;
    const pageUrl = window.location.href.split("?")[0].split("#")[0];
    const lines = [
      `${cfg.brand.title} — ${ev.title}`,
      `${ev.dateText} · ${ev.venue}`,
      ``,
      `YOUR ENTRY PASS`,
      `----------------------------------------`,
      `Race Number   : #${entry.raceNumber}`,
      `${isTeam() ? "Team Name     " : "Driver Name   "}: ${entry.name}`,
      ...(isTeam() && Array.isArray(entry.members) && entry.members.length
        ? [`Team Members  : ${entry.members.join(", ")}`]
        : []),
      `Private Code  : ${entry.code}`,
      `Status        : ${entry.status}`,
      `Payment       : ${entry.paymentMethod} (${entry.paymentStatus})`,
      `WhatsApp      : ${entry.phone}`,
      `Email         : ${entry.email || "-"}`,
      `----------------------------------------`,
      `Keep your private pass code safe. Show this pass at event check-in.`,
      `Event page: ${pageUrl}`,
    ];
    const text = lines.join("\n");
    const html = `
      <div style="font-family:system-ui,-apple-system,sans-serif;max-width:520px;margin:0 auto;background:#131316;color:#f8f7f4;padding:24px;border-radius:14px;border:1px solid #35322a;border-top:4px solid #f7ce16;">
        <p style="margin:0 0 4px;color:#f7ce16;font-size:12px;font-weight:800;letter-spacing:1px;text-transform:uppercase;">${escapeHtml(cfg.brand.title)} · ENTRY PASS</p>
        <h2 style="margin:0 0 4px;color:#f8f7f4;">${escapeHtml(ev.title)}</h2>
        <p style="margin:0 0 16px;color:#b6b2a6;font-size:14px;">${escapeHtml(ev.dateText)} · ${escapeHtml(ev.venue)}</p>
        <div style="background:#111114;border:1px solid #464236;border-radius:10px;padding:12px 14px;margin-bottom:16px;">
          <div style="font-size:12px;color:#b6b2a6;">Private Pass Code</div>
          <div style="font-family:monospace;font-size:20px;font-weight:800;color:#f7ce16;letter-spacing:2px;">${escapeHtml(entry.code)}</div>
        </div>
        <table style="width:100%;border-collapse:collapse;font-size:14px;">
          <tr><td style="padding:6px 0;color:#b6b2a6;">Race Number</td><td style="padding:6px 0;text-align:right;font-weight:700;color:#f7ce16;">#${escapeHtml(entry.raceNumber)}</td></tr>
          <tr><td style="padding:6px 0;color:#b6b2a6;">${isTeam() ? "Team Name" : "Driver Name"}</td><td style="padding:6px 0;text-align:right;font-weight:700;">${escapeHtml(entry.name)}</td></tr>
          <tr><td style="padding:6px 0;color:#b6b2a6;">Status</td><td style="padding:6px 0;text-align:right;font-weight:700;">${escapeHtml(entry.status)}</td></tr>
          <tr><td style="padding:6px 0;color:#b6b2a6;">Payment</td><td style="padding:6px 0;text-align:right;font-weight:700;">${escapeHtml(entry.paymentMethod)} (${escapeHtml(entry.paymentStatus)})</td></tr>
          <tr><td style="padding:6px 0;color:#b6b2a6;">WhatsApp</td><td style="padding:6px 0;text-align:right;font-weight:700;">${escapeHtml(entry.phone)}</td></tr>
        </table>
        <p style="margin:16px 0 0;font-size:12.5px;color:#b6b2a6;">Show this entry pass at check-in. <a href="${escapeHtml(pageUrl)}" style="color:#ffd94a;">Open event page</a></p>
      </div>`;
    return { subject, text, html, pageUrl };
  }

  function openMailtoForEntry(entry) {
    if (!entry || !entry.email) return;
    const { subject, text } = buildEntryPassEmailPayload(entry);
    const mailtoUrl = `mailto:${encodeURIComponent(entry.email)}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(text)}`;
    window.location.href = mailtoUrl;
  }

  async function sendEntryPassEmail(entry, { triggerManualMailto = false } = {}) {
    if (!entry || !entry.email) {
      return { sent: false, mode: "none", message: "No email address on this entry." };
    }

    const em = cfg.email || {};
    const payload = buildEntryPassEmailPayload(entry);

    if (em.provider === "emailjs" && em.emailjsServiceId && em.emailjsTemplateId && em.emailjsPublicKey) {
      try {
        const resp = await fetch("https://api.emailjs.com/api/v1.0/email/send", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            service_id: em.emailjsServiceId,
            template_id: em.emailjsTemplateId,
            user_id: em.emailjsPublicKey,
            template_params: {
              to_email: entry.email,
              to_name: entry.name,
              from_name: em.fromName || cfg.brand.title,
              reply_to: em.replyTo || "",
              subject: payload.subject,
              event_title: cfg.event.title,
              event_date: cfg.event.dateText,
              event_venue: cfg.event.venue,
              race_number: `#${entry.raceNumber}`,
              pass_code: entry.code,
              status: entry.status,
              payment_method: entry.paymentMethod,
              payment_status: entry.paymentStatus,
              whatsapp: entry.phone,
              message: payload.text,
            },
          }),
        });
        if (!resp.ok) {
          const errText = await resp.text().catch(() => `HTTP ${resp.status}`);
          throw new Error(errText || `HTTP ${resp.status}`);
        }
        return { sent: true, mode: "emailjs", sentAt: Date.now() };
      } catch (err) {
        return { sent: false, mode: "emailjs", error: err.message };
      }
    }

    if (em.provider === "webhook" && em.webhookUrl) {
      try {
        const resp = await fetch(em.webhookUrl, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            to: entry.email,
            toName: entry.name,
            fromName: em.fromName || cfg.brand.title,
            replyTo: em.replyTo || "",
            subject: payload.subject,
            text: payload.text,
            html: payload.html,
            entry,
          }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        return { sent: true, mode: "webhook", sentAt: Date.now() };
      } catch (err) {
        return { sent: false, mode: "webhook", error: err.message };
      }
    }

    // No automated provider configured -> open pre-filled email composer if requested
    if (triggerManualMailto) {
      openMailtoForEntry(entry);
      return { sent: true, mode: "mailto", sentAt: Date.now() };
    }
    return { sent: false, mode: "mailto_ready" };
  }

  function openEmailSettingsModal() {
    if (!isAdminAuthorized()) {
      openUnlockModal();
      return;
    }
    const em = cfg.email || {};
    openModal({
      title: "✉ Entry Pass Email Delivery",
      saveLabel: "Save email settings",
      html: `
        <p class="muted" style="margin-bottom:12px;">
          Configure automatic Entry Pass email delivery when a driver submits registration. Because GitHub Pages is static hosting, choose <strong>EmailJS</strong> (free 200 emails/month, no server needed) or a <strong>Custom Webhook</strong> for automatic sending — otherwise drivers get a 1-click pre-filled email button.
        </p>

        <div class="field">
          <label class="fieldLabel" for="emProvider">Email delivery method</label>
          <select id="emProvider">
            <option value="none" ${em.provider === "none" ? "selected" : ""}>Pre-filled Email Button (No setup)</option>
            <option value="emailjs" ${em.provider === "emailjs" ? "selected" : ""}>EmailJS (Automatic · Free for GitHub Pages)</option>
            <option value="webhook" ${em.provider === "webhook" ? "selected" : ""}>Custom Webhook URL (Automatic)</option>
          </select>
        </div>

        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="emFromName">Sender name</label>
            <input id="emFromName" type="text" value="${escapeHtml(em.fromName || cfg.brand.title)}" placeholder="CRAZY CRAWLER" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="emReplyTo">Reply-to email (optional)</label>
            <input id="emReplyTo" type="email" value="${escapeHtml(em.replyTo || "")}" placeholder="organiser@example.com" />
          </div>
        </div>

        <div id="emailjsFields" class="cardBox" style="background:var(--input-bg); margin-bottom:12px;" ${em.provider === "emailjs" ? "" : "hidden"}>
          <p class="eyebrow">EMAILJS CONFIGURATION</p>
          <div class="field">
            <label class="fieldLabel" for="emServiceId">Service ID</label>
            <input id="emServiceId" type="text" value="${escapeHtml(em.emailjsServiceId || "")}" placeholder="service_xxxxxxx" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="emTemplateId">Template ID</label>
            <input id="emTemplateId" type="text" value="${escapeHtml(em.emailjsTemplateId || "")}" placeholder="template_xxxxxxx" />
          </div>
          <div class="field" style="margin-bottom:6px;">
            <label class="fieldLabel" for="emPublicKey">Public Key</label>
            <input id="emPublicKey" type="text" value="${escapeHtml(em.emailjsPublicKey || "")}" placeholder="xxxxxxxxxxxxxxxxx" />
          </div>
          <p class="muted" style="font-size:12px; margin-top:6px;">
            Template variables sent automatically: <code>{{to_email}}</code>, <code>{{to_name}}</code>, <code>{{subject}}</code>, <code>{{event_title}}</code>, <code>{{race_number}}</code>, <code>{{pass_code}}</code>, <code>{{status}}</code>, <code>{{payment_status}}</code>, <code>{{message}}</code>.
          </p>
        </div>

        <div id="webhookFields" class="cardBox" style="background:var(--input-bg); margin-bottom:12px;" ${em.provider === "webhook" ? "" : "hidden"}>
          <p class="eyebrow">CUSTOM WEBHOOK URL</p>
          <div class="field" style="margin-bottom:6px;">
            <label class="fieldLabel" for="emWebhookUrl">Webhook POST URL (Make / Zapier / Apps Script / Worker)</label>
            <input id="emWebhookUrl" type="text" value="${escapeHtml(em.webhookUrl || "")}" placeholder="https://..." />
          </div>
          <p class="muted" style="font-size:12px; margin-top:6px;">
            Receives JSON: <code>{ to, toName, fromName, replyTo, subject, text, html, entry }</code>.
          </p>
        </div>
      `,
      onMount: (body) => {
        const prov = body.querySelector("#emProvider");
        const ejsBox = body.querySelector("#emailjsFields");
        const whBox = body.querySelector("#webhookFields");
        const syncVis = () => {
          ejsBox.hidden = prov.value !== "emailjs";
          whBox.hidden = prov.value !== "webhook";
        };
        prov.addEventListener("change", syncVis);
        syncVis();
      },
      onSave: async (body) => {
        await saveSegmentConfig("email", {
          provider: body.querySelector("#emProvider").value,
          fromName: body.querySelector("#emFromName").value.trim() || cfg.brand.title,
          replyTo: body.querySelector("#emReplyTo").value.trim(),
          emailjsServiceId: body.querySelector("#emServiceId").value.trim(),
          emailjsTemplateId: body.querySelector("#emTemplateId").value.trim(),
          emailjsPublicKey: body.querySelector("#emPublicKey").value.trim(),
          webhookUrl: body.querySelector("#emWebhookUrl").value.trim(),
        });
        closeModal();
      },
    });
  }

  function getCloudApiUrl() {
    try {
      const localUrl = (localStorage.getItem(GLOBAL_KEYS.cloudApiUrl) || "").trim();
      if (localUrl) return localUrl;
    } catch {
      // ignore
    }
    return String(cfg.cloudApiUrl || baseCfg.cloudApiUrl || "").trim();
  }

  function setCloudApiUrl(url) {
    try {
      const clean = String(url || "").trim();
      if (clean) localStorage.setItem(GLOBAL_KEYS.cloudApiUrl, clean);
      else localStorage.removeItem(GLOBAL_KEYS.cloudApiUrl);
    } catch {
      // ignore
    }
  }

  async function cloudCall(action, body = {}) {
    const url = getCloudApiUrl();
    if (!url) throw new Error("Live Cloud Sync URL is not configured.");
    let superHash = "";
    try {
      superHash = sessionStorage.getItem(GLOBAL_KEYS.superSessionAuth) || "";
    } catch {}
    const resp = await fetch(url, {
      method: "POST",
      cache: "no-store",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({
        action,
        event: REQUESTED_EVENT_SLUG || "",
        authHash: getSessionAuthHash(),
        superAuthHash: superHash,
        pageUrl: window.location.href.split("#")[0],
        ...body,
      }),
    });
    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    const data = await resp.json();
    if (!data || data.ok === false) {
      throw new Error((data && data.error) || "Live sync request failed.");
    }
    return data;
  }

  function applyConfigObjectToCfg(remoteCfg) {
    if (!remoteCfg || typeof remoteCfg !== "object") return;
    if (remoteCfg.brand) cfg.brand = { ...cfg.brand, ...remoteCfg.brand };
    if (remoteCfg.event) cfg.event = { ...cfg.event, ...remoteCfg.event };
    if (remoteCfg.banner) cfg.event = { ...cfg.event, ...remoteCfg.banner };
    if (Array.isArray(remoteCfg.stages)) cfg.stages = remoteCfg.stages;
    if (remoteCfg.rules) cfg.rules = { ...cfg.rules, ...remoteCfg.rules };
    if (remoteCfg.access) cfg.access = { ...cfg.access, ...remoteCfg.access };
    if (remoteCfg.email) cfg.email = { ...cfg.email, ...remoteCfg.email };
  }

  function readCloudCache() {
    const snap = readJson(GLOBAL_KEYS.cloudCache, null);
    if (!snap || typeof snap !== "object") return null;
    if (snap.apiUrl && snap.apiUrl !== getCloudApiUrl()) return null;
    return snap;
  }

  function writeCloudCache() {
    writeJson(GLOBAL_KEYS.cloudCache, {
      apiUrl: getCloudApiUrl(),
      config: getAllEditableSegmentsPayload(),
      roster: Array.isArray(state.cloudRoster) ? state.cloudRoster : [],
      activeHolds: state.cloudActiveHolds || 0,
      sheetUrl: state.cloudSheetUrl || "",
      cachedAt: Date.now(),
    });
  }

  function applyCloudCacheOnBoot() {
    if (!getCloudApiUrl()) return false;
    const snap = readCloudCache();
    if (!snap || !snap.config) return false;
    applyConfigObjectToCfg(snap.config);
    state.cloudConnected = true;
    state.excelSource = "cloud_live";
    state.cloudRoster = Array.isArray(snap.roster) ? snap.roster : [];
    state.cloudActiveHolds = Number(snap.activeHolds) || 0;
    if (snap.sheetUrl) state.cloudSheetUrl = snap.sheetUrl;
    return true;
  }

  function setBootLoading(loading) {
    if (el.liveBootLoader) el.liveBootLoader.hidden = !loading;
    if (loading) {
      el.viewOverview.hidden = true;
    } else if (state.view === "overview") {
      el.viewOverview.hidden = false;
    }
  }

  async function syncFromCloud({ silent = true } = {}) {
    const url = getCloudApiUrl();
    if (!url) {
      setBootLoading(false);
      state.cloudConnected = false;
      state.cloudRoster = null;
      state.cloudActiveHolds = 0;
      return loadFromRepoExcel({ silent });
    }

    if (!silent) showAlert("Syncing live data across devices…", { busy: true });
    try {
      const data = await cloudCall("view");
      if (el.eventErrorCard) el.eventErrorCard.hidden = true;
      if (data.eventId) {
        state.resolvedEventId = data.eventId;
        cfg.event.id = data.eventId;
      }
      if (data.config && Object.keys(data.config).length > 0) {
        applyConfigObjectToCfg(data.config);
        localStorage.removeItem(GLOBAL_KEYS.overrides);
      }
      state.cloudConnected = true;
      state.excelSource = "cloud_live";
      state.cloudRoster = Array.isArray(data.roster) ? data.roster : [];
      state.cloudActiveHolds = Number(data.activeHolds) || 0;
      if (data.sheetUrl) state.cloudSheetUrl = data.sheetUrl;
      state.lastSavedAt = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
      writeCloudCache();
      setBootLoading(false);
      renderAllContent();
      if (!silent) {
        showAlert(`Live Sync connected (${state.cloudRoster.length} registered).`, {
          busy: true,
          autoClearMs: 3000,
        });
      }
      return { connected: true, count: state.cloudRoster.length };
    } catch (err) {
      setBootLoading(false);
      state.cloudConnected = false;
      if (REQUESTED_EVENT_SLUG && /not found|archived/i.test(err.message || "")) {
        el.viewOverview.hidden = true;
        if (el.eventErrorCard) {
          el.eventErrorTitle.textContent = /archived/i.test(err.message) ? "Event archived" : "Event not found";
          el.eventErrorMsg.textContent = err.message;
          el.eventErrorCard.hidden = false;
        }
        return { connected: false, error: err.message };
      }
      renderAllContent();
      if (!silent) showAlert(`Live Sync failed: ${err.message}`);
      return { connected: false, error: err.message };
    }
  }

  function openCloudSyncModal() {
    if (!isAdminAuthorized()) {
      openUnlockModal();
      return;
    }
    const currentUrl = getCloudApiUrl();
    openModal({
      title: "⚡ Live Multi-Device Sync (Google Apps Script)",
      saveLabel: "Save & Connect Live Sync",
      html: `
        <p class="muted" style="margin-bottom:12px;">
          Connect your free <strong>Google Apps Script Web App URL</strong> (<code>backend/Code.gs</code>) so edits made by any organiser on any device and registrations submitted by drivers on any phone immediately reflect for everyone — plus free automatic Entry Pass emails via Gmail!
        </p>

        <div class="field">
          <label class="fieldLabel" for="cloudUrlInput">Google Apps Script Web App URL (ends with /exec)</label>
          <input id="cloudUrlInput" type="text" value="${escapeHtml(currentUrl)}" placeholder="https://script.google.com/macros/s/.../exec" />
        </div>

        <div class="editorBarActions" style="margin-bottom:10px;">
          <a class="btn mini" href="${escapeHtml(state.cloudSheetUrl)}" target="_blank" rel="noopener noreferrer">Open Event Sheet ↗</a>
          <a class="btn mini" href="admin.html">⚡ Super-Admin Portal</a>
          <button type="button" class="btn mini" id="pushAllCloudBtn">↑ Push all segments to Cloud</button>
          ${currentUrl ? `<button type="button" class="btn mini danger" id="clearCloudUrlBtn">Disconnect</button>` : ""}
        </div>

        <div class="setupStepsBox">
          <strong style="color:var(--ink);">3-Step Setup (Makes ALL Devices Sync Automatically):</strong>
          <ol>
            <li>Open your <a href="${escapeHtml(state.cloudSheetUrl)}" target="_blank" rel="noopener noreferrer">CRAZY CRAWLER - Registration Sheet ↗</a> → <strong>Extensions → Apps Script</strong>.</li>
            <li>Paste <code>backend/Code.gs</code>, click <strong>Deploy → New deployment → Web app</strong> (<em>Execute as: Me</em>, <em>Who has access: Anyone</em>), authorize Sheets/Drive/Gmail, and copy the <code>/exec</code> URL.</li>
            <li>Paste the <code>/exec</code> URL above to test now — and send/paste that same URL into <code>cloudApiUrl</code> in <code>js/config.js</code> (pushed to GitHub once) so <strong>every visitor &amp; every device</strong> connects automatically!</li>
          </ol>
        </div>
      `,
      onMount: (body) => {
        const urlInp = body.querySelector("#cloudUrlInput");
        const clearBtn = body.querySelector("#clearCloudUrlBtn");
        if (clearBtn) {
          clearBtn.addEventListener("click", async () => {
            urlInp.value = "";
            setCloudApiUrl("");
            await syncFromCloud({ silent: true });
            closeModal();
            showAlert("Disconnected Live Sync (reverted to local/repo files).", { busy: true, autoClearMs: 3000 });
          });
        }
        body.querySelector("#pushAllCloudBtn").addEventListener("click", async () => {
          const val = urlInp.value.trim();
          if (!val) {
            showAlert("Enter your /exec Web App URL first.");
            return;
          }
          setCloudApiUrl(val);
          try {
            showAlert("Pushing all segments to Google Sheet…", { busy: true });
            const res = await cloudCall("saveAllConfig", { segments: getAllEditableSegmentsPayload() });
            if (res.config) applyConfigObjectToCfg(res.config);
            await syncFromCloud({ silent: true });
            closeModal();
            showAlert("All editable segments pushed to Live Cloud Sync!", { busy: true, autoClearMs: 3600 });
          } catch (err) {
            showAlert(`Push failed: ${err.message}`);
          }
        });
      },
      onSave: async (body) => {
        const val = body.querySelector("#cloudUrlInput").value.trim();
        setCloudApiUrl(val);
        const res = await syncFromCloud({ silent: false });
        if (res.connected || !val) closeModal();
      },
    });
  }

  /* ============================================
   * Local Excel (.xlsx) Workbook Build & Sync
   * ============================================ */

  function getAllEditableSegmentsPayload() {
    return {
      brand: cfg.brand,
      banner: {
        bannerUrl: cfg.event.bannerUrl,
        bannerAlt: cfg.event.bannerAlt,
      },
      event: cfg.event,
      stages: cfg.stages,
      rules: cfg.rules,
      access: cfg.access,
      email: cfg.email,
    };
  }

  function persistLocalOverrides() {
    return writeJson(GLOBAL_KEYS.overrides, {
      ...getAllEditableSegmentsPayload(),
      updatedAt: new Date().toISOString(),
    });
  }

  function buildReadableSegmentRows(nowIso) {
    const rows = [["Segment", "Field", "Value", "Updated At"]];
    const push = (s, f, v) => rows.push([s, f, v == null ? "" : String(v), nowIso]);

    push("Brand", "Title", cfg.brand.title);
    push("Brand", "Subtitle", cfg.brand.subtitle);
    push("Brand", "Logo URL", cfg.brand.badgeUrl);

    push("Banner", "Banner URL", cfg.event.bannerUrl);
    push("Banner", "Banner Alt", cfg.event.bannerAlt);

    const ev = cfg.event;
    push("Event", "Event ID", ev.id);
    push("Event", "Status", ev.status);
    push("Event", "Title", ev.title);
    push("Event", "Date", ev.dateText);
    push("Event", "Venue", ev.venue);
    push("Event", "Registration Deadline", ev.deadlineText);
    push("Event", "Team Size", ev.teamSize);
    push("Event", "Max Slots", ev.maxSlots);
    push("Event", "Hold Minutes", ev.holdMinutes);
    push("Event", "Currency", ev.currency);
    push("Event", "Entry Fee", ev.feeAmount);
    push("Event", "Payment Mode", ev.paymentMode);
    push("Event", "Payment Recipient", ev.paymentRecipient);
    push("Event", "Payment QR URL", ev.paymentQrUrl);
    push("Event", "Show Roster", ev.showRoster);
    push("Event", "Event Rules PDF URL", ev.eventPdfUrl);

    (cfg.stages || []).forEach((s) => {
      push("Special Stages", s.code, `${s.gates} gates · ${s.timeLimitMin} min`);
    });

    const r = cfg.rules || {};
    push("Rules", "Live Banner", r.liveBanner);
    push("Rules", "Scoring Format", r.scoringFormatName);
    push("Rules", "Scoring Description", r.scoringFormatDesc);
    (r.penalties || []).forEach((p) => {
      push("Rules · Penalty", p.type, p.value);
    });
    push("Rules", "Penalty Footnote", r.penaltyFootnote);
    (r.howScoringWorks || []).forEach((item, idx) => {
      push("Rules · Scoring", `Rule ${idx + 1}`, item);
    });
    (r.importantRules || []).forEach((item, idx) => {
      push("Rules · Important", `Rule ${idx + 1}`, item);
    });

    const acc = cfg.access || {};
    push("Access Control", "Passcode Protection", acc.passcodeHash ? "Enabled (SHA-256 hash stored)" : "Disabled");
    push("Access Control", "Hide Edit Button For Public", Boolean(acc.hideEditButton));

    const em = cfg.email || {};
    push("Email Delivery", "Provider", em.provider || "none");
    push("Email Delivery", "Sender Name", em.fromName || cfg.brand.title);
    push("Email Delivery", "Reply-To Email", em.replyTo || "");

    return rows;
  }

  function buildCurrentWorkbookBytes(customEntriesList) {
    if (!window.ExcelStore) {
      throw new Error("ExcelStore engine failed to load.");
    }
    const nowIso = new Date().toISOString();
    const entries = (Array.isArray(customEntriesList) ? customEntriesList : Object.values(getStoredEntries())).sort(
      (a, b) => (a.raceNumber || 0) - (b.raceNumber || 0)
    );

    const regRows = [REG_HEADERS];
    entries.forEach((e) => {
      regRows.push([
        e.createdAt ? new Date(e.createdAt).toISOString() : nowIso,
        e.code || "",
        Number(e.raceNumber) || 0,
        e.name || "",
        JSON.stringify(e.members || []),
        e.phone || "",
        e.email || "",
        e.paymentMethod || "",
        e.paymentStatus || "",
        e.status || "Confirmed",
        Boolean(e.checkedIn),
        (e.receipt && e.receipt.name) || e.receiptName || "",
        e.updatedAt ? new Date(e.updatedAt).toISOString() : nowIso,
      ]);
    });

    const segmentsPayload = getAllEditableSegmentsPayload();
    const configRows = [
      ["Segment", "Value JSON", "Updated At"],
      ["brand", JSON.stringify(segmentsPayload.brand), nowIso],
      ["banner", JSON.stringify(segmentsPayload.banner), nowIso],
      ["event", JSON.stringify(segmentsPayload.event), nowIso],
      ["stages", JSON.stringify(segmentsPayload.stages), nowIso],
      ["rules", JSON.stringify(segmentsPayload.rules), nowIso],
      ["access", JSON.stringify(segmentsPayload.access), nowIso],
      ["email", JSON.stringify(segmentsPayload.email), nowIso],
    ];

    const readableSegmentRows = buildReadableSegmentRows(nowIso);

    return window.ExcelStore.buildWorkbook([
      { name: "Registrations", rows: regRows },
      { name: "Segments", rows: readableSegmentRows },
      { name: "Config", rows: configRows },
    ]);
  }

  async function writeToLinkedExcelFile({ silent = false } = {}) {
    if (!state.excelFileHandle) return false;
    try {
      const bytes = buildCurrentWorkbookBytes();
      const writable = await state.excelFileHandle.createWritable();
      await writable.write(bytes);
      await writable.close();
      state.lastSavedAt = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
      renderSyncBadges();
      if (!silent) {
        showAlert(`Saved to ${state.excelFileName} on local drive!`, {
          busy: true,
          autoClearMs: 3000,
        });
      }
      return true;
    } catch (err) {
      showAlert(`Could not auto-save to ${state.excelFileName}: ${err.message}`);
      return false;
    }
  }

  async function fetchEntriesForExcelExport() {
    if (getCloudApiUrl()) {
      try {
        showAlert("Fetching latest live registrations for Excel export…", { busy: true });
        const res = await cloudCall("adminList");
        if (Array.isArray(res.entries)) return res.entries;
      } catch (err) {
        showAlert(`Using cached entries (cloud fetch failed: ${err.message})`);
      }
    }
    return null;
  }

  async function downloadExcelWorkbook(customFileName) {
    if (!state.editMode || !isAdminAuthorized()) {
      openUnlockModal();
      showAlert("Exporting the registration Excel file is only allowed in Edit Mode.");
      return false;
    }
    try {
      const cloudEntries = await fetchEntriesForExcelExport();
      const bytes = buildCurrentWorkbookBytes(cloudEntries);
      const blob = new Blob([bytes], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = customFileName || state.excelFileName || "registrations.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
      state.lastSavedAt = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
      renderSyncBadges();
      showAlert(`Exported ${a.download} (3 sheets: Registrations, Segments, Config).`, {
        busy: true,
        autoClearMs: 3500,
      });
      return true;
    } catch (err) {
      showAlert(`Excel export failed: ${err.message}`);
      return false;
    }
  }

  async function saveToExcelNow() {
    if (!state.editMode || !isAdminAuthorized()) {
      openUnlockModal();
      showAlert("Exporting the registration Excel file is only allowed in Edit Mode.");
      return false;
    }
    if (state.excelFileHandle) {
      const cloudEntries = await fetchEntriesForExcelExport();
      try {
        const bytes = buildCurrentWorkbookBytes(cloudEntries);
        const writable = await state.excelFileHandle.createWritable();
        await writable.write(bytes);
        await writable.close();
        state.lastSavedAt = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
        renderSyncBadges();
        showAlert(`Saved live data to ${state.excelFileName}!`, { busy: true, autoClearMs: 3000 });
        return true;
      } catch (err) {
        showAlert(`Could not save to ${state.excelFileName}: ${err.message}`);
        return false;
      }
    }
    return downloadExcelWorkbook();
  }

  async function applyWorkbookBuffer(arrayBuffer, { source = "imported_xlsx", fileName = "", preserveLocalIfEmpty = false } = {}) {
    const sheets = await window.ExcelStore.readWorkbook(arrayBuffer);

    // 1. Parse Config sheet (all 5 editable segments)
    const configRows = sheets.Config || [];
    let loadedConfigSegments = 0;
    if (configRows.length >= 2) {
      for (let i = 1; i < configRows.length; i++) {
        const key = String(configRows[i][0] || "").trim();
        const raw = configRows[i][1];
        if (!key || !raw) continue;
        try {
          const val = JSON.parse(raw);
          if (key === "brand") cfg.brand = { ...cfg.brand, ...val };
          else if (key === "event") cfg.event = { ...cfg.event, ...val };
          else if (key === "banner") cfg.event = { ...cfg.event, ...val };
          else if (key === "stages" && Array.isArray(val)) cfg.stages = val;
          else if (key === "rules") cfg.rules = { ...cfg.rules, ...val };
          else if (key === "access") cfg.access = { ...cfg.access, ...val };
          else if (key === "email") cfg.email = { ...cfg.email, ...val };
          loadedConfigSegments++;
        } catch {
          // skip malformed JSON
        }
      }
      if (loadedConfigSegments > 0 && source !== "repo_xlsx") {
        persistLocalOverrides();
      }
    }

    // 2. Parse Registrations sheet (fallback to first sheet if renamed)
    const regSheetName = sheets.Registrations
      ? "Registrations"
      : Object.keys(sheets).find((n) => n !== "Config" && n !== "Segments") || "Registrations";
    const regRows = sheets[regSheetName] || [];
    const parsedEntries = {};

    if (regRows.length >= 2) {
      const headers = regRows[0].map((h) => String(h || "").trim().toLowerCase());
      const findCol = (preds) => headers.findIndex((h) => preds.some((p) => h.includes(p)));

      const idxTs = findCol(["timestamp", "created"]);
      const idxCode = findCol(["pass code", "code"]);
      const idxNum = findCol(["race", "num", "#"]);
      const idxName = findCol(["name", "driver", "team"]);
      const idxMembers = findCol(["member"]);
      const idxPhone = findCol(["whatsapp", "phone", "tel"]);
      const idxEmail = findCol(["email", "e-mail"]);
      const idxMethod = findCol(["payment method", "method"]);
      const idxPayStatus = findCol(["payment status"]);
      const idxStatus = headers.findIndex((h) => h === "status" || h === "approval");
      const idxChecked = findCol(["checked in", "checkin"]);
      const idxReceipt = findCol(["receipt"]);
      const idxUpdated = findCol(["updated"]);

      for (let i = 1; i < regRows.length; i++) {
        const r = regRows[i];
        const name = idxName >= 0 ? String(r[idxName] || "").trim().toUpperCase() : "";
        if (!name) continue;

        const code =
          idxCode >= 0 && String(r[idxCode] || "").trim()
            ? String(r[idxCode]).trim().toUpperCase()
            : generatePassCode();
        const rawNum = idxNum >= 0 ? String(r[idxNum] || "").replace(/[^\d]/g, "") : "";
        const raceNumber = rawNum ? Number(rawNum) : (Number(cfg.event.nextStartNumber) || 101) + i - 1;

        let members = [];
        if (idxMembers >= 0 && r[idxMembers]) {
          try {
            members = JSON.parse(String(r[idxMembers]));
          } catch {
            members = String(r[idxMembers])
              .split(",")
              .map((s) => s.trim())
              .filter(Boolean);
          }
        }

        const status = idxStatus >= 0 && r[idxStatus] ? String(r[idxStatus]).trim() : "Confirmed";
        const checkedRaw = idxChecked >= 0 ? r[idxChecked] : false;
        const checkedIn = checkedRaw === true || String(checkedRaw).toUpperCase() === "TRUE";

        parsedEntries[code] = {
          code,
          eventId: cfg.event.id,
          raceNumber,
          name,
          members,
          phone: idxPhone >= 0 ? String(r[idxPhone] || "") : "",
          email: idxEmail >= 0 ? String(r[idxEmail] || "").trim() : "",
          paymentMethod: idxMethod >= 0 && r[idxMethod] ? String(r[idxMethod]) : "Cash",
          paymentStatus: idxPayStatus >= 0 ? String(r[idxPayStatus] || "") : "",
          status,
          checkedIn,
          receiptName: idxReceipt >= 0 ? String(r[idxReceipt] || "") : "",
          createdAt: idxTs >= 0 && r[idxTs] ? Date.parse(String(r[idxTs])) || Date.now() : Date.now(),
          updatedAt: idxUpdated >= 0 && r[idxUpdated] ? Date.parse(String(r[idxUpdated])) || Date.now() : Date.now(),
        };
      }
    }

    const parsedCount = Object.keys(parsedEntries).length;
    if (!preserveLocalIfEmpty || parsedCount > 0) {
      replaceAllStoredEntries(parsedEntries);
    }

    state.excelSource = source;
    if (fileName) state.excelFileName = fileName;
    renderAllContent();
    return { count: parsedCount, configSegments: loadedConfigSegments };
  }

  async function loadFromRepoExcel({ silent = true } = {}) {
    let remoteSettingsTs = 0;
    const localOv = readJson(GLOBAL_KEYS.overrides, null);
    const localOvTs = localOv && localOv.updatedAt ? Date.parse(localOv.updatedAt) || 0 : 0;

    // 1. Load published data/settings.json from repo first (fastest & authoritative for all visitors)
    if (cfg.settingsDataUrl) {
      try {
        const sResp = await fetch(`${cfg.settingsDataUrl}?t=${Date.now()}`);
        if (sResp.ok) {
          const sData = await sResp.json();
          remoteSettingsTs = Date.parse(sData.updatedAt || "") || 1;
          if (!localOv || remoteSettingsTs >= localOvTs) {
            if (sData.brand) cfg.brand = { ...cfg.brand, ...sData.brand };
            if (sData.event) cfg.event = { ...cfg.event, ...sData.event };
            if (sData.banner) cfg.event = { ...cfg.event, ...sData.banner };
            if (Array.isArray(sData.stages)) cfg.stages = sData.stages;
            if (sData.rules) cfg.rules = { ...cfg.rules, ...sData.rules };
            if (sData.access) cfg.access = { ...cfg.access, ...sData.access };
            if (sData.email) cfg.email = { ...cfg.email, ...sData.email };
            if (localOv && remoteSettingsTs >= localOvTs) {
              localStorage.removeItem(GLOBAL_KEYS.overrides);
            }
          }
        }
      } catch {
        // continue to Excel workbook
      }
    }

    // 2. Load published data/registrations.xlsx from repo
    if (!cfg.excelDataUrl || !window.ExcelStore) {
      renderAllContent();
      return { loaded: remoteSettingsTs > 0 };
    }
    try {
      const resp = await fetch(`${cfg.excelDataUrl}?t=${Date.now()}`);
      if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
      const buf = await resp.arrayBuffer();
      const hasLocalEntries = Object.keys(getStoredEntries()).length > 0;

      const result = await applyWorkbookBuffer(buf, {
        source: "repo_xlsx",
        fileName: cfg.excelFileName || "registrations.xlsx",
        preserveLocalIfEmpty: hasLocalEntries,
      });

      // Re-apply newer local unsaved segment edits only if they are newer than published GitHub settings.json
      const freshLocalOv = readJson(GLOBAL_KEYS.overrides, null);
      if (freshLocalOv && (!remoteSettingsTs || (Date.parse(freshLocalOv.updatedAt || "") || 0) > remoteSettingsTs)) {
        loadLocalOverridesIntoCfg();
        renderAllContent();
      } else {
        renderAllContent();
      }

      if (!silent) {
        showAlert(`Loaded ${cfg.settingsDataUrl} & ${cfg.excelDataUrl} (${result.count} registered).`, {
          busy: true,
          autoClearMs: 3000,
        });
      }
      return { loaded: true, ...result };
    } catch (err) {
      renderAllContent();
      if (!silent) {
        showAlert(`Could not load ${cfg.excelDataUrl}: ${err.message}`);
      }
      return { loaded: remoteSettingsTs > 0 };
    }
  }

  async function linkNewOrSaveLocalExcelFile() {
    if (typeof window.showSaveFilePicker !== "function") {
      downloadExcelWorkbook();
      return false;
    }
    try {
      const handle = await window.showSaveFilePicker({
        suggestedName: state.excelFileName || "registrations.xlsx",
        types: [
          {
            description: "Excel Workbook (.xlsx)",
            accept: {
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
            },
          },
        ],
      });
      state.excelFileHandle = handle;
      state.excelFileName = handle.name || "registrations.xlsx";
      state.excelSource = "linked_file";
      await writeToLinkedExcelFile({ silent: false });
      renderSyncBadges();
      return true;
    } catch (err) {
      if (err && err.name === "AbortError") return false;
      showAlert(`Could not link Excel file: ${err.message}`);
      return false;
    }
  }

  async function openExistingLocalExcelFile() {
    if (typeof window.showOpenFilePicker === "function") {
      try {
        const [handle] = await window.showOpenFilePicker({
          multiple: false,
          types: [
            {
              description: "Excel Workbook (.xlsx)",
              accept: {
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
              },
            },
          ],
        });
        const file = await handle.getFile();
        const buf = await file.arrayBuffer();
        state.excelFileHandle = handle;
        const result = await applyWorkbookBuffer(buf, {
          source: "linked_file",
          fileName: handle.name || file.name,
        });
        showAlert(
          `Opened & linked ${state.excelFileName} (${result.count} drivers). All edits now auto-save to this Excel file!`,
          { busy: true, autoClearMs: 4200 }
        );
        return true;
      } catch (err) {
        if (err && err.name === "AbortError") return false;
        showAlert(`Could not open Excel file: ${err.message}`);
        return false;
      }
    }

    // Fallback for browsers without File System Access API
    return new Promise((resolve) => {
      const inp = document.createElement("input");
      inp.type = "file";
      inp.accept = ".xlsx";
      inp.onchange = async () => {
        const file = inp.files && inp.files[0];
        if (!file) return resolve(false);
        try {
          const buf = await file.arrayBuffer();
          const result = await applyWorkbookBuffer(buf, {
            source: "imported_xlsx",
            fileName: file.name,
          });
          showAlert(`Imported ${file.name} (${result.count} drivers).`, {
            busy: true,
            autoClearMs: 3600,
          });
          resolve(true);
        } catch (err) {
          showAlert(`Excel import failed: ${err.message}`);
          resolve(false);
        }
      };
      inp.click();
    });
  }

  async function saveSegmentConfig(segmentKey, segmentData) {
    if (segmentKey === "brand") cfg.brand = { ...cfg.brand, ...segmentData };
    else if (segmentKey === "banner") cfg.event = { ...cfg.event, ...segmentData };
    else if (segmentKey === "event") cfg.event = { ...cfg.event, ...segmentData };
    else if (segmentKey === "stages") cfg.stages = segmentData;
    else if (segmentKey === "rules") cfg.rules = { ...cfg.rules, ...segmentData };
    else if (segmentKey === "access") cfg.access = { ...cfg.access, ...segmentData };
    else if (segmentKey === "email") cfg.email = { ...cfg.email, ...segmentData };

    const savedLocally = persistLocalOverrides();
    renderAllContent();

    if (state.excelFileHandle) {
      await writeToLinkedExcelFile({ silent: true });
    }

    if (getCloudApiUrl()) {
      showAlert("Saving segment to Live Sync (all devices)…", { busy: true });
      try {
        const dataToSave =
          segmentKey === "banner"
            ? { bannerUrl: cfg.event.bannerUrl, bannerAlt: cfg.event.bannerAlt }
            : segmentKey === "stages"
            ? cfg.stages
            : cfg[segmentKey];
        const res = await cloudCall("saveConfig", { segment: segmentKey, data: dataToSave });
        if (res.config) {
          applyConfigObjectToCfg(res.config);
          localStorage.removeItem(GLOBAL_KEYS.overrides);
          writeCloudCache();
          renderAllContent();
        }
        state.lastSavedAt = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
        renderSyncBadges();
        showAlert("Saved! All other devices will see this update immediately.", {
          busy: true,
          autoClearMs: 3600,
        });
        return true;
      } catch (err) {
        showAlert(`Saved locally, but Live Sync failed: ${err.message}`);
        return false;
      }
    }

    if (state.excelFileHandle) {
      showAlert(`Saved to ${state.excelFileName}! Connect ⚡ Live Sync so all devices see edits immediately.`, {
        busy: true,
        autoClearMs: 4200,
      });
      return true;
    }

    if (!savedLocally) {
      showAlert("Updated for this session — connect ⚡ Live Sync or click '↓ Export .xlsx'.");
    } else {
      showAlert("Saved locally! Connect ⚡ Live Sync (in Edit Mode) so edits reflect on every device.", {
        busy: true,
        autoClearMs: 4500,
      });
    }
    return true;
  }

  /* ============================================
   * Roster & Capacity Calculations
   * ============================================ */

  function getCombinedRoster() {
    if (state.cloudConnected && Array.isArray(state.cloudRoster)) {
      return state.cloudRoster;
    }
    const base = (cfg.initialRoster || []).map((item) => ({
      number: item.number,
      name: item.name,
      pending: false,
      isInitial: true,
    }));
    const localEntries = Object.values(getStoredEntries())
      .filter((e) => !/^(cancelled|rejected)$/i.test(e.status || ""))
      .sort((a, b) => (a.raceNumber || 0) - (b.raceNumber || 0));

    localEntries.forEach((entry) => {
      base.push({
        number: entry.raceNumber,
        name: entry.name,
        pending: /awaiting|pending/i.test(entry.status || ""),
        code: entry.code,
      });
    });
    return base;
  }

  function getCapacityStats() {
    const roster = getCombinedRoster();
    let heldExtra = 0;
    if (state.cloudConnected) {
      heldExtra = state.cloudActiveHolds;
    } else {
      const hold = getActiveLocalHold();
      heldExtra = hold && hold.mode === "new" ? 1 : 0;
    }
    const maxSlots = Math.max(1, Number(cfg.event.maxSlots) || 60);
    const taken = roster.length + heldExtra;
    const available = Math.max(0, maxSlots - taken);
    return { total: maxSlots, taken, available, roster };
  }

  /* ============================================
   * Rendering
   * ============================================ */

  function renderSyncBadges() {
    const savedNote = state.lastSavedAt ? ` · Synced ${state.lastSavedAt}` : "";
    if (state.cloudConnected) {
      el.excelSyncPill.textContent = `Live Multi-Device Sync ON${savedNote}`;
      el.excelSyncPill.className = "syncPill connected";
      el.rosterSourcePill.textContent = `Live multi-device sync · All devices`;
      el.rosterSourcePill.className = "syncPill connected";
    } else if (getCloudApiUrl()) {
      el.excelSyncPill.textContent = `Live Sync offline · Tap Reload`;
      el.excelSyncPill.className = "syncPill";
      el.rosterSourcePill.textContent = `Live Sync unreachable · Tap Reload`;
      el.rosterSourcePill.className = "syncPill";
    } else if (state.excelFileHandle) {
      el.excelSyncPill.textContent = `Local Excel: ${state.excelFileName}${savedNote}`;
      el.excelSyncPill.className = "syncPill connected";
      el.rosterSourcePill.textContent = `Excel linked · ${state.excelFileName}`;
      el.rosterSourcePill.className = "syncPill connected";
    } else if (state.excelSource === "repo_xlsx") {
      el.excelSyncPill.textContent = `Static repo mode · Connect ⚡ Live Sync`;
      el.excelSyncPill.className = "syncPill";
      el.rosterSourcePill.textContent = `Static workbook · ${cfg.excelDataUrl}`;
      el.rosterSourcePill.className = "syncPill";
    } else {
      el.excelSyncPill.textContent = `Connect ⚡ Live Sync for multi-device`;
      el.excelSyncPill.className = "syncPill";
      el.rosterSourcePill.textContent = `Local preview (${state.excelFileName})`;
      el.rosterSourcePill.className = "syncPill";
    }
  }

  function renderStaticBrandingAndRules() {
    const ev = cfg.event;
    document.title = `${ev.title} — ${cfg.brand.title}`;
    el.brandTitle.textContent = cfg.brand.title;
    el.brandSubtitle.textContent = cfg.brand.subtitle;
    el.brandBadge.src = cfg.brand.badgeUrl;

    el.heroBanner.src = ev.bannerUrl;
    el.heroBanner.alt = ev.bannerAlt || "Event banner";
    el.eventTitle.textContent = ev.title;
    el.eventPlace.textContent = `${ev.dateText} · ${ev.venue}`;
    el.statFormat.textContent = isTeam() ? `Team of ${ev.teamSize}` : "Solo driver";
    el.statFee.textContent = formatFeeShort();
    el.deadlineText.textContent = `Registration deadline · ${ev.deadlineText}`;

    const ctaLabel = `Register ${unitLabel()} →`;
    el.topRegisterBtn.textContent = ctaLabel;
    el.bottomRegisterBtn.textContent = ctaLabel;

    el.formEyebrow.textContent = ev.title;
    el.formHeading.textContent = `${unitCap()} registration`;
    el.paymentFeeNote.textContent = formatFeePer();
    el.paymentQrImg.src = ev.paymentQrUrl;
    el.paymentQrLink.href = ev.paymentQrUrl;

    if (ev.eventPdfUrl) {
      el.eventPdfWrap.hidden = false;
      el.eventPdfLink.href = ev.eventPdfUrl;
    } else {
      el.eventPdfWrap.hidden = true;
    }

    // Scope rules.html links to the active ?event=... slug
    const rulesHref = REQUESTED_EVENT_SLUG
      ? `rules.html?event=${encodeURIComponent(REQUESTED_EVENT_SLUG)}`
      : "rules.html";
    document.querySelectorAll('a.rulesFooterLink').forEach((a) => {
      a.setAttribute("href", rulesHref);
    });

    el.stagesBody.innerHTML = (cfg.stages || [])
      .map(
        (s) =>
          `<tr><td>${escapeHtml(s.code)}</td><td>${escapeHtml(s.gates)} gates</td><td>${escapeHtml(s.timeLimitMin)} min</td></tr>`
      )
      .join("");

    el.rulesLiveBanner.textContent = cfg.rules.liveBanner;
    el.scoringFormatName.textContent = cfg.rules.scoringFormatName;
    el.scoringFormatDesc.textContent = cfg.rules.scoringFormatDesc;
    el.penaltyFootnote.textContent = cfg.rules.penaltyFootnote;

    el.penaltiesBody.innerHTML = (cfg.rules.penalties || [])
      .map(
        (p) =>
          `<tr><td>${escapeHtml(p.type)}</td><td class="penaltyVal">${escapeHtml(p.value)}</td></tr>`
      )
      .join("");

    el.scoringWorksList.innerHTML = (cfg.rules.howScoringWorks || [])
      .map((line) => `<li>${escapeHtml(line)}</li>`)
      .join("");

    el.importantRulesList.innerHTML = (cfg.rules.importantRules || [])
      .map((line) => `<li>${escapeHtml(line)}</li>`)
      .join("");

    buildIdentityFields();
    buildPaymentMethodOptions();
  }

  function renderOverviewDynamic() {
    const { total, taken, available, roster } = getCapacityStats();
    const isClosed = cfg.event.status !== "open";
    const isFull = available <= 0;

    if (isClosed) {
      el.statusTag.textContent = "Registration closed";
      el.statusTag.className = "tag";
    } else if (isFull) {
      el.statusTag.textContent = "Fully booked";
      el.statusTag.className = "tag";
    } else {
      el.statusTag.textContent = "Registration open";
      el.statusTag.className = "tag live";
    }

    el.availText.textContent = `${available} of ${total} available`;
    el.takenText.textContent = `${taken} taken or held`;
    el.capacityBar.max = total;
    el.capacityBar.value = Math.min(taken, total);

    const disableReg = isClosed || isFull;
    el.topRegisterBtn.disabled = disableReg;
    el.bottomRegisterBtn.disabled = disableReg;

    const savedCode = getSavedPassCode();
    const entries = getStoredEntries();
    el.openSavedBtn.hidden = !(savedCode && (entries[savedCode] || state.cloudConnected));

    el.rosterSection.hidden = !cfg.event.showRoster;
    el.rosterHeading.textContent = `Registered ${unitCap()} (${roster.length})`;
    if (!roster.length) {
      el.rosterList.innerHTML = `<li class="rosterEmpty">No registered ${unitLabel()}s in the Excel workbook yet.</li>`;
      el.rosterPagination.hidden = true;
    } else {
      const totalPages = Math.max(1, Math.ceil(roster.length / ROSTER_PAGE_SIZE));
      if (state.rosterPage > totalPages) state.rosterPage = totalPages;
      if (state.rosterPage < 1) state.rosterPage = 1;

      const startIdx = (state.rosterPage - 1) * ROSTER_PAGE_SIZE;
      const endIdx = Math.min(roster.length, startIdx + ROSTER_PAGE_SIZE);
      const pageItems = roster.slice(startIdx, endIdx);

      el.rosterList.innerHTML = pageItems
        .map((r) => {
          const badge = r.pending ? `<span class="pendingBadge">Review</span>` : "";
          return `<li><span class="raceNum">#${escapeHtml(r.number)}</span><span class="driverName">${escapeHtml(r.name)}</span>${badge}</li>`;
        })
        .join("");

      if (totalPages > 1) {
        el.rosterPagination.hidden = false;
        el.rosterPageMeta.textContent = `Showing ${startIdx + 1}–${endIdx} of ${roster.length}`;
        el.rosterPrevBtn.disabled = state.rosterPage <= 1;
        el.rosterNextBtn.disabled = state.rosterPage >= totalPages;

        const pages = [];
        for (let p = 1; p <= totalPages; p++) {
          if (
            p === 1 ||
            p === totalPages ||
            (p >= state.rosterPage - 1 && p <= state.rosterPage + 1)
          ) {
            pages.push(p);
          } else if (pages[pages.length - 1] !== "…") {
            pages.push("…");
          }
        }
        el.rosterPageNumbers.innerHTML = pages
          .map((p) => {
            if (p === "…") return `<span class="pageEllipsis">…</span>`;
            const activeCls = p === state.rosterPage ? " active" : "";
            return `<button type="button" class="pageNumBtn${activeCls}" data-roster-page="${p}" aria-current="${p === state.rosterPage ? "page" : "false"}">${p}</button>`;
          })
          .join("");
      } else {
        el.rosterPagination.hidden = true;
      }
    }
  }

  function renderAllContent() {
    renderStaticBrandingAndRules();
    renderSyncBadges();
    renderEditButtonVisibility();
    renderOverviewDynamic();
  }

  function buildIdentityFields() {
    let html = "";
    if (isTeam()) {
      html += `
        <div class="field">
          <label class="fieldLabel" for="primaryNameInput">Team name · max 80 characters</label>
          <input id="primaryNameInput" name="name" type="text" required maxlength="80" autocomplete="organization" autocapitalize="characters" placeholder="e.g. BORNEO TRAILERS" />
        </div>`;
      for (let i = 1; i <= Number(cfg.event.teamSize); i++) {
        const label = i === 1 ? "Captain (driver 1)" : `Driver ${i}`;
        html += `
          <div class="field">
            <label class="fieldLabel" for="memberInput_${i}">${label}</label>
            <input id="memberInput_${i}" name="member" type="text" required maxlength="80" autocomplete="name" autocapitalize="characters" placeholder="FULL NAME" />
          </div>`;
      }
    } else {
      html += `
        <div class="field">
          <label class="fieldLabel" for="primaryNameInput">Driver name · max 80 characters</label>
          <input id="primaryNameInput" name="name" type="text" required maxlength="80" autocomplete="name" autocapitalize="characters" placeholder="e.g. AHMAD FAZLI" />
        </div>`;
    }
    el.identityFields.innerHTML = html;

    el.identityFields.querySelectorAll('input[type="text"]').forEach((input) => {
      input.addEventListener("input", () => {
        const start = input.selectionStart;
        const end = input.selectionEnd;
        const cleaned = input.value.replace(/[<>]/g, "").toUpperCase();
        if (cleaned !== input.value) {
          input.value = cleaned;
          try {
            input.setSelectionRange(start, end);
          } catch {
            // ignore
          }
        }
      });
    });
  }

  function buildPaymentMethodOptions() {
    const mode = cfg.event.paymentMode;
    const options = [];
    if (mode === "Free" || Number(cfg.event.feeAmount) <= 0) {
      options.push({ value: "Free", label: "Free entry" });
    } else if (mode === "QR") {
      options.push({ value: "QR", label: "QR transfer" });
    } else if (mode === "Cash") {
      options.push({ value: "Cash", label: "Cash at event" });
    } else {
      options.push({ value: "QR", label: "QR transfer" });
      options.push({ value: "Cash", label: "Cash at event" });
    }

    el.paymentMethod.innerHTML = options
      .map((o) => `<option value="${escapeHtml(o.value)}">${escapeHtml(o.label)}</option>`)
      .join("");
    updatePaymentUI();
  }

  /* ============================================
   * View Switching & Registration Flow
   * ============================================ */

  function setView(nextView) {
    state.view = nextView;
    el.viewOverview.hidden = nextView !== "overview";
    el.entryForm.hidden = nextView !== "register";
    el.passLookup.hidden = nextView !== "lookup";
    el.passTicket.hidden = nextView !== "ticket";

    el.headerActionBtn.textContent = nextView === "overview" ? "Entry pass" : "Event";
    showAlert("");

    if (nextView === "overview") {
      renderOverviewDynamic();
    } else if (nextView === "lookup") {
      const saved = getSavedPassCode();
      if (saved && !el.passCodeInput.value) {
        el.passCodeInput.value = saved;
      }
    }

    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function confirmLeaveFormIfNeeded() {
    if (state.view === "register") {
      const ok = window.confirm("Leave registration? Unsent details will be lost.");
      if (!ok) return false;
      clearHold(true);
      state.editingCode = null;
      renderOverviewDynamic();
    }
    return true;
  }

  function startHoldCountdown(mode, editCode = null, customExpiresAt = null) {
    const durationMs = (Number(cfg.event.holdMinutes) || 30) * 60 * 1000;
    const expiresAt = customExpiresAt || Date.now() + durationMs;
    writeJson(storageKeys().hold, { expiresAt, mode, editCode });
    state.holdExpired = false;

    el.holdLabel.textContent = mode === "edit" ? "Correction time" : "Place held";
    el.holdBanner.classList.remove("expired");
    el.nextStep.disabled = false;
    el.submitRegBtn.disabled = false;

    const tick = () => {
      const remaining = expiresAt - Date.now();
      if (remaining <= 0) {
        state.holdExpired = true;
        el.holdClock.textContent = "00:00:00 left";
        el.holdBanner.classList.add("expired");
        el.nextStep.disabled = true;
        el.submitRegBtn.disabled = true;
        showAlert("Reservation expired. Return to Event to check availability.");
        clearInterval(state.holdTimerId);
        state.holdTimerId = null;
        return;
      }
      el.holdClock.textContent = `${formatDuration(remaining)} left`;
    };

    if (state.holdTimerId) clearInterval(state.holdTimerId);
    tick();
    state.holdTimerId = window.setInterval(tick, 1000);
  }

  function setStep(stepNum) {
    state.step = stepNum;
    const isStep1 = stepNum === 1;
    el.identity.hidden = !isStep1;
    el.review.hidden = isStep1;

    el.tabStep1.classList.toggle("active", isStep1);
    el.tabStep1.setAttribute("aria-selected", String(isStep1));
    el.tabStep2.classList.toggle("active", !isStep1);
    el.tabStep2.setAttribute("aria-selected", String(!isStep1));
    showAlert("");

    if (!isStep1) {
      populateRecap();
      updatePaymentUI();
    }
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function validateStep1() {
    if (state.holdExpired) {
      showAlert("Reservation expired. Return to Event to check availability.");
      return false;
    }
    const nameInput = $("primaryNameInput");
    const primaryName = nameInput.value.trim();
    if (!primaryName) {
      showAlert(`Please enter your ${unitLabel()} name.`);
      nameInput.focus();
      return false;
    }
    if (/[<>]/.test(primaryName)) {
      showAlert("Names cannot contain < or > characters.");
      nameInput.focus();
      return false;
    }
    if (isTeam()) {
      const memberInputs = Array.from(el.identityFields.querySelectorAll('input[name="member"]'));
      for (let i = 0; i < memberInputs.length; i++) {
        if (!memberInputs[i].value.trim()) {
          const label = i === 0 ? "Captain (driver 1)" : `Driver ${i + 1}`;
          showAlert(`Please enter a name for ${label}.`);
          memberInputs[i].focus();
          return false;
        }
      }
    }
    const phone = el.phoneInput.value.trim();
    const digitsOnly = phone.replace(/\D/g, "");
    if (!phone || !/^\+?[\d -]+$/.test(phone) || digitsOnly.length < 8 || digitsOnly.length > 15) {
      showAlert("Please enter a valid WhatsApp number (8 to 15 digits, e.g. +60 12 345 6789).");
      el.phoneInput.focus();
      return false;
    }
    const email = el.emailInput.value.trim();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) {
      showAlert("Please enter a valid email address so your entry pass can be sent to you.");
      el.emailInput.focus();
      return false;
    }
    showAlert("");
    return true;
  }

  function collectFormIdentity() {
    const primaryName = $("primaryNameInput").value.trim().toUpperCase();
    const members = isTeam()
      ? Array.from(el.identityFields.querySelectorAll('input[name="member"]')).map((i) =>
          i.value.trim().toUpperCase()
        )
      : [];
    const phone = el.phoneInput.value.trim();
    const email = el.emailInput.value.trim().toLowerCase();
    return { name: primaryName, members, phone, email };
  }

  function populateRecap() {
    const data = collectFormIdentity();
    const rows = [{ label: isTeam() ? "Team name" : "Driver name", value: data.name }];
    if (isTeam()) {
      data.members.forEach((m, idx) => {
        rows.push({ label: idx === 0 ? "Captain (driver 1)" : `Driver ${idx + 1}`, value: m });
      });
    }
    rows.push(
      { label: "WhatsApp number", value: data.phone },
      { label: "Email address", value: data.email }
    );

    el.recapRows.innerHTML = rows
      .map((r) => `<div class="recapRow"><span>${escapeHtml(r.label)}</span><strong>${escapeHtml(r.value)}</strong></div>`)
      .join("");
  }

  function updatePaymentUI() {
    const method = el.paymentMethod.value;
    const feePer = formatFeePer();
    const feeVal = formatMoney(cfg.event.feeAmount);

    if (method === "QR") {
      el.proofSection.hidden = false;
      el.receiptFile.disabled = false;
      el.paymentInstructions.textContent =
        `QR · Scan the QR or save it to Photos and select it in your banking app. Check the recipient (${cfg.event.paymentRecipient}) and pay ${feePer}. Use your ${unitLabel()} name as the reference. Attach your receipt below. Your entry is confirmed after the organiser verifies payment.`;
      el.dueSummary.textContent = "Attach proof of payment for organiser review.";
    } else if (method === "Cash") {
      el.proofSection.hidden = true;
      el.receiptFile.disabled = true;
      el.paymentInstructions.textContent =
        `Cash · Pay ${feePer} in cash at check-in. Show your entry pass to the organiser.`;
      el.dueSummary.textContent = `${feeVal} due at check-in`;
    } else {
      el.proofSection.hidden = true;
      el.receiptFile.disabled = true;
      el.paymentInstructions.textContent =
        "Free entry · No payment is required. Submit your registration to receive your entry pass.";
      el.dueSummary.textContent = `${cfg.event.currency || "RM"}0.00 due`;
    }
  }

  async function resetFormForNewRegistration() {
    el.entryForm.reset();
    state.editingCode = null;
    state.selectedReceipt = null;
    el.filePreview.hidden = true;
    el.filePreviewName.textContent = "";
    el.submitRegBtn.textContent = "Submit registration";
    updatePaymentUI();

    let remoteExpiresAt = null;
    if (getCloudApiUrl()) {
      try {
        showAlert("Reserving your slot…", { busy: true });
        const res = await cloudCall("reserve", {
          maxSlots: cfg.event.maxSlots,
          holdMinutes: cfg.event.holdMinutes,
        });
        state.remoteHoldId = res.holdId || null;
        remoteExpiresAt = res.expiresAt || null;
      } catch (err) {
        showAlert(err.message);
        return;
      }
    }

    startHoldCountdown("new", null, remoteExpiresAt);
    setStep(1);
    setView("register");
  }

  function startEditRegistration(entry) {
    el.entryForm.reset();
    state.editingCode = entry.code;
    state.selectedReceipt = entry.receipt || (entry.receiptName ? { name: entry.receiptName, existing: true } : null);

    $("primaryNameInput").value = entry.name || "";
    if (isTeam() && Array.isArray(entry.members)) {
      const inputs = el.identityFields.querySelectorAll('input[name="member"]');
      inputs.forEach((inp, idx) => {
        inp.value = entry.members[idx] || "";
      });
    }
    el.phoneInput.value = entry.phone || "";
    el.emailInput.value = entry.email || "";
    el.paymentMethod.value = entry.paymentMethod || el.paymentMethod.options[0].value;
    el.acceptRules.checked = true;

    if (state.selectedReceipt && state.selectedReceipt.name) {
      el.filePreview.hidden = false;
      el.filePreviewName.textContent = `Attached: ${state.selectedReceipt.name}`;
    } else {
      el.filePreview.hidden = true;
      el.filePreviewName.textContent = "";
    }

    el.submitRegBtn.textContent = "Save changes";
    updatePaymentUI();
    startHoldCountdown("edit", entry.code);
    setStep(1);
    setView("register");
  }

  async function handleReceiptChange() {
    const file = el.receiptFile.files && el.receiptFile.files[0];
    if (!file) return;

    const validTypes = ["image/jpeg", "image/png", "application/pdf"];
    if (!validTypes.includes(file.type)) {
      showAlert("Unsupported file format. Please attach a JPG, PNG, or PDF receipt.");
      el.receiptFile.value = "";
      return;
    }
    if (file.size > MAX_RECEIPT_BYTES) {
      showAlert("Receipt file is larger than 3 MB. Please compress or resize it and try again.");
      el.receiptFile.value = "";
      return;
    }

    showAlert("Reading receipt…", { busy: true });
    try {
      const dataUrl = await readFileAsDataUrl(file);
      state.selectedReceipt = {
        name: file.name,
        size: file.size,
        type: file.type,
        dataUrl,
      };
      const kb = Math.max(1, Math.round(file.size / 1024));
      el.filePreviewName.textContent = `${file.name} (${kb} KB)`;
      el.filePreview.hidden = false;
      showAlert("");
    } catch (err) {
      showAlert(err.message);
    }
  }

  function computeNextRaceNumber(entriesMap) {
    const baseStart = Number(cfg.event.nextStartNumber) || 101;
    const maxInit = (cfg.initialRoster || []).reduce((m, r) => Math.max(m, Number(r.number) || 0), baseStart - 1);
    const maxLocal = Object.values(entriesMap).reduce((m, r) => Math.max(m, Number(r.raceNumber) || 0), maxInit);
    return Math.max(baseStart, maxLocal + 1);
  }

  async function handleFormSubmit(e) {
    e.preventDefault();
    if (!validateStep1()) {
      setStep(1);
      return;
    }

    const method = el.paymentMethod.value;
    if (method === "QR" && !state.selectedReceipt) {
      showAlert("Please attach your payment receipt (JPG, PNG, or PDF up to 3 MB).");
      el.receiptFile.focus();
      return;
    }
    if (!el.acceptRules.checked) {
      showAlert("Please agree to the event rules before submitting.");
      el.acceptRules.focus();
      return;
    }

    const identity = collectFormIdentity();
    const paymentStatus =
      method === "QR"
        ? "Receipt submitted · Pending review"
        : method === "Cash"
        ? `${formatMoney(cfg.event.feeAmount)} due at check-in`
        : "Free entry";

    // Live Multi-Device Cloud Backend submission (saves to Sheet + Drive + emails Entry Pass via Gmail!)
    if (getCloudApiUrl()) {
      try {
        showAlert(`Saving registration & emailing entry pass to ${identity.email}…`, { busy: true });
        el.submitRegBtn.disabled = true;
        const res = await cloudCall("submit", {
          holdId: state.remoteHoldId,
          sendEmail: true,
          entry: {
            code: state.editingCode || undefined,
            name: identity.name,
            members: identity.members,
            phone: identity.phone,
            email: identity.email,
            paymentMethod: method,
            paymentStatus,
            receipt: method === "QR" && state.selectedReceipt && state.selectedReceipt.dataUrl ? state.selectedReceipt : null,
          },
        });
        if (Array.isArray(res.roster)) {
          state.cloudRoster = res.roster;
          state.cloudConnected = true;
          state.excelSource = "cloud_live";
          writeCloudCache();
        }
        const savedEntry = res.entry;
        saveStoredEntry(savedEntry);
        clearHold(false);
        state.editingCode = null;
        renderTicketFromEntry(savedEntry);
        if (savedEntry.emailDelivery && savedEntry.emailDelivery.sent) {
          showAlert(`Registration saved & entry pass emailed to ${savedEntry.email}!`, {
            busy: true,
            autoClearMs: 5500,
          });
        } else {
          showAlert(`Registration saved! Use '✉ Email pass' below if you did not receive the email.`, {
            busy: true,
            autoClearMs: 5000,
          });
        }
        return;
      } catch (err) {
        showAlert(`Registration failed: ${err.message}`);
        return;
      } finally {
        el.submitRegBtn.disabled = false;
      }
    }

    const entries = getStoredEntries();
    const existing = state.editingCode ? entries[state.editingCode] : null;
    const nextRaceNumber = existing ? existing.raceNumber : computeNextRaceNumber(entries);

    const status =
      method === "QR"
        ? "Awaiting review"
        : existing && existing.checkedIn
        ? "Checked in"
        : "Confirmed";

    const entryRecord = {
      code: existing ? existing.code : generatePassCode(),
      eventId: cfg.event.id,
      raceNumber: nextRaceNumber,
      name: identity.name,
      members: identity.members,
      phone: identity.phone,
      email: identity.email,
      paymentMethod: method,
      paymentStatus,
      receipt: method === "QR" ? state.selectedReceipt : null,
      receiptName: method === "QR" && state.selectedReceipt ? state.selectedReceipt.name : "",
      status,
      checkedIn: existing ? Boolean(existing.checkedIn) : false,
      emailDelivery: existing ? existing.emailDelivery || null : null,
      createdAt: existing ? existing.createdAt : Date.now(),
      updatedAt: Date.now(),
    };

    saveStoredEntry(entryRecord);
    clearHold();
    state.editingCode = null;
    renderTicketFromEntry(entryRecord);

    if (state.excelFileHandle) {
      await writeToLinkedExcelFile({ silent: true });
    }

    // Automatically email entry pass if an email provider (EmailJS / Webhook) is configured
    const emCfg = cfg.email || {};
    if (entryRecord.email && (emCfg.provider === "emailjs" || emCfg.provider === "webhook")) {
      showAlert(`Emailing entry pass to ${entryRecord.email}…`, { busy: true });
      const emailRes = await sendEntryPassEmail(entryRecord, { triggerManualMailto: false });
      entryRecord.emailDelivery = emailRes;
      saveStoredEntry(entryRecord);
      renderTicketFromEntry(entryRecord);
      if (emailRes.sent) {
        showAlert(`Registration saved & entry pass emailed to ${entryRecord.email}!`, {
          busy: true,
          autoClearMs: 5000,
        });
      } else {
        showAlert(`Registration saved, but auto-email failed (${emailRes.error || "check Email settings"}). Use '✉ Email pass' below.`);
      }
    } else if (state.excelFileHandle) {
      showAlert(`Registration saved to ${state.excelFileName}! Tap '✉ Send Entry Pass' to email ${entryRecord.email}.`, {
        busy: true,
        autoClearMs: 5000,
      });
    } else {
      showAlert(`Registration saved! Tap '✉ Send Entry Pass' to email ${entryRecord.email}.`, {
        busy: true,
        autoClearMs: 5000,
      });
    }
  }

  /* ============================================
   * Entry Pass Lookup & Ticket View
   * ============================================ */

  async function lookupAndOpenTicket(code) {
    const cleanCode = String(code || "").trim().toUpperCase();
    if (!cleanCode) {
      showAlert("Please enter your private pass code.");
      return;
    }
    if (getCloudApiUrl()) {
      try {
        showAlert("Looking up your entry pass…", { busy: true });
        const res = await cloudCall("track", { code: cleanCode });
        saveStoredEntry(res.entry);
        renderTicketFromEntry(res.entry);
        showAlert("");
        return;
      } catch (err) {
        showAlert(err.message);
        return;
      }
    }
    const entries = getStoredEntries();
    const entry = entries[cleanCode];
    if (!entry) {
      showAlert("Pass code not found. Please check the code and try again.");
      return;
    }
    renderTicketFromEntry(entry);
  }

  function renderTicketFromEntry(entry) {
    state.activeTicketCode = entry.code;
    state.activeTicketEntry = entry;
    localStorage.setItem(storageKeys().savedCode, entry.code);

    el.ticketEventTitle.textContent = cfg.event.title;
    el.ticketPrimaryName.textContent = entry.name;
    el.ticketSubMeta.textContent = `${cfg.event.dateText} · ${cfg.event.venue}`;
    el.ticketPassCode.textContent = entry.code;

    if (entry.checkedIn || /checked in/i.test(entry.status || "")) {
      el.ticketStatusTag.textContent = `Checked in · #${entry.raceNumber}`;
      el.ticketStatusTag.className = "tag live";
      el.confirmAttendanceBtn.textContent = "Attendance confirmed ✓";
      el.confirmAttendanceBtn.disabled = true;
    } else if (/confirmed|approved/i.test(entry.status || "")) {
      el.ticketStatusTag.textContent = `Approved · #${entry.raceNumber}`;
      el.ticketStatusTag.className = "tag live";
      el.confirmAttendanceBtn.textContent = "Confirm attendance";
      el.confirmAttendanceBtn.disabled = false;
    } else {
      el.ticketStatusTag.textContent = entry.status || "Awaiting review";
      el.ticketStatusTag.className = "tag";
      el.confirmAttendanceBtn.textContent = "Confirm attendance";
      el.confirmAttendanceBtn.disabled = false;
    }

    const rows = [
      { label: "Race number", value: `#${entry.raceNumber}` },
      { label: isTeam() ? "Team name" : "Driver name", value: entry.name },
    ];
    if (isTeam() && Array.isArray(entry.members)) {
      entry.members.forEach((m, idx) => {
        rows.push({ label: idx === 0 ? "Captain (driver 1)" : `Driver ${idx + 1}`, value: m });
      });
    }
    rows.push(
      { label: "WhatsApp", value: entry.phone },
      ...(entry.email ? [{ label: "Email", value: entry.email }] : []),
      {
        label: "Payment method",
        value:
          entry.paymentMethod === "QR"
            ? "QR transfer"
            : entry.paymentMethod === "Cash"
            ? "Cash at event"
            : "Free entry",
      },
      { label: "Payment status", value: entry.paymentStatus }
    );
    const rName = (entry.receipt && entry.receipt.name) || entry.receiptName;
    if (rName) {
      rows.push({ label: "Attached receipt", value: rName });
    }

    el.ticketMetaRows.innerHTML = rows
      .map((r) => `<div class="recapRow"><span>${escapeHtml(r.label)}</span><strong>${escapeHtml(r.value)}</strong></div>`)
      .join("");

    // Render Entry Pass email status banner
    if (entry.email) {
      el.ticketEmailBanner.hidden = false;
      const d = entry.emailDelivery;
      const hasAutoProvider =
        Boolean(getCloudApiUrl()) ||
        (cfg.email && (cfg.email.provider === "emailjs" || cfg.email.provider === "webhook"));
      if (d && d.sent && (d.mode === "gmail" || d.mode === "emailjs" || d.mode === "webhook")) {
        el.ticketEmailBanner.className = "emailStatusBanner noPrint";
        el.ticketEmailStatusText.textContent = `✓ Entry pass emailed to ${entry.email}`;
        el.resendEmailBtn.textContent = "↻ Resend email";
      } else if (d && d.error) {
        el.ticketEmailBanner.className = "emailStatusBanner pending noPrint";
        el.ticketEmailStatusText.textContent = `Auto-email failed for ${entry.email} — retry or send manually`;
        el.resendEmailBtn.textContent = "✉ Email pass";
      } else if (hasAutoProvider) {
        el.ticketEmailBanner.className = "emailStatusBanner pending noPrint";
        el.ticketEmailStatusText.textContent = `Ready to email entry pass to ${entry.email}`;
        el.resendEmailBtn.textContent = "✉ Email pass now";
      } else {
        el.ticketEmailBanner.className = "emailStatusBanner pending noPrint";
        el.ticketEmailStatusText.textContent = `Email entry pass to ${entry.email}`;
        el.resendEmailBtn.textContent = "✉ Send Entry Pass";
      }
    } else {
      el.ticketEmailBanner.hidden = true;
    }

    setView("ticket");
  }

  /* ============================================
   * Per-Segment Edit Mode & Editor Modals
   * ============================================ */

  function setEditMode(enabled) {
    if (enabled && !isAdminAuthorized()) {
      openUnlockModal();
      return;
    }
    state.editMode = enabled;
    document.body.classList.toggle("edit-mode", enabled);
    el.editorBar.hidden = !enabled;
    if (el.downloadRosterXlsxBtn) el.downloadRosterXlsxBtn.hidden = !enabled;
    el.editModeBtn.classList.toggle("active", enabled);
    el.editModeBtn.textContent = enabled ? "✓ Done" : "✎ Edit";
    renderEditButtonVisibility();
    if (enabled && state.view !== "overview") {
      if (!confirmLeaveFormIfNeeded()) {
        setEditMode(false);
        return;
      }
      setView("overview");
    }
  }

  function openModal({ title, html, saveLabel = "Save changes", hideFooterSave = false, onMount, onSave }) {
    el.modalTitle.textContent = title;
    el.modalBody.innerHTML = html;
    el.saveModalBtn.textContent = saveLabel;
    el.saveModalBtn.hidden = hideFooterSave;
    el.cancelModalBtn.textContent = hideFooterSave ? "Close" : "Cancel";
    state.activeModalSave = onSave || null;
    el.editorModal.hidden = false;
    document.body.style.overflow = "hidden";
    if (typeof onMount === "function") onMount(el.modalBody);
  }

  function closeModal() {
    el.editorModal.hidden = true;
    el.modalBody.innerHTML = "";
    state.activeModalSave = null;
    document.body.style.overflow = "";
  }

  function bindImageUploadControl(container, { fileInputId, urlInputId, previewImgId }) {
    const fileInput = container.querySelector(`#${fileInputId}`);
    const urlInput = container.querySelector(`#${urlInputId}`);
    const previewImg = container.querySelector(`#${previewImgId}`);

    urlInput.addEventListener("input", () => {
      if (urlInput.value.trim()) previewImg.src = urlInput.value.trim();
    });

    fileInput.addEventListener("change", async () => {
      const file = fileInput.files && fileInput.files[0];
      if (!file) return;
      if (file.size > MAX_ASSET_BYTES) {
        showAlert("Image is larger than 4 MB. Please pick a smaller image.");
        fileInput.value = "";
        return;
      }
      try {
        const dataUrl = await readFileAsDataUrl(file);
        urlInput.value = dataUrl;
        previewImg.src = dataUrl;
      } catch (err) {
        showAlert(err.message);
      }
    });
  }

  function openBrandEditor() {
    openModal({
      title: "Edit Brand & Logo",
      html: `
        <div class="field">
          <label class="fieldLabel" for="edBrandTitle">Brand title</label>
          <input id="edBrandTitle" type="text" value="${escapeHtml(cfg.brand.title)}" maxlength="40" />
        </div>
        <div class="field">
          <label class="fieldLabel" for="edBrandSub">Subtitle</label>
          <input id="edBrandSub" type="text" value="${escapeHtml(cfg.brand.subtitle)}" maxlength="60" />
        </div>
        <div class="field">
          <label class="fieldLabel">Logo image</label>
          <div class="imgEditPreview">
            <img id="edLogoPreview" src="${escapeHtml(cfg.brand.badgeUrl)}" alt="Logo preview" />
            <div style="flex:1; min-width:0;">
              <input id="edLogoFile" type="file" accept="image/*" />
            </div>
          </div>
          <label class="fieldLabel" for="edLogoUrl" style="font-size:12.5px; color:var(--muted);">Or paste image path / URL (e.g. assets/logo.jpeg)</label>
          <input id="edLogoUrl" type="text" value="${escapeHtml(cfg.brand.badgeUrl)}" />
        </div>
      `,
      onMount: (body) =>
        bindImageUploadControl(body, {
          fileInputId: "edLogoFile",
          urlInputId: "edLogoUrl",
          previewImgId: "edLogoPreview",
        }),
      onSave: async (body) => {
        await saveSegmentConfig("brand", {
          title: body.querySelector("#edBrandTitle").value.trim() || cfg.brand.title,
          subtitle: body.querySelector("#edBrandSub").value.trim(),
          badgeUrl: body.querySelector("#edLogoUrl").value.trim() || cfg.brand.badgeUrl,
        });
        closeModal();
      },
    });
  }

  function openBannerEditor() {
    openModal({
      title: "Edit Hero Banner",
      html: `
        <div class="field">
          <label class="fieldLabel">Upload new banner image</label>
          <div class="imgEditPreview">
            <img id="edBannerPreview" src="${escapeHtml(cfg.event.bannerUrl)}" alt="Banner preview" style="width:92px; height:92px;" />
            <div style="flex:1; min-width:0;">
              <input id="edBannerFile" type="file" accept="image/*" />
            </div>
          </div>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edBannerUrl">Or paste banner path / URL (e.g. assets/image.jpeg)</label>
          <input id="edBannerUrl" type="text" value="${escapeHtml(cfg.event.bannerUrl)}" />
        </div>
        <div class="field">
          <label class="fieldLabel" for="edBannerAlt">Banner alt description</label>
          <input id="edBannerAlt" type="text" value="${escapeHtml(cfg.event.bannerAlt || "")}" />
        </div>
      `,
      onMount: (body) =>
        bindImageUploadControl(body, {
          fileInputId: "edBannerFile",
          urlInputId: "edBannerUrl",
          previewImgId: "edBannerPreview",
        }),
      onSave: async (body) => {
        await saveSegmentConfig("banner", {
          bannerUrl: body.querySelector("#edBannerUrl").value.trim() || cfg.event.bannerUrl,
          bannerAlt: body.querySelector("#edBannerAlt").value.trim(),
        });
        closeModal();
      },
    });
  }

  function openEventEditor() {
    const ev = cfg.event;
    openModal({
      title: "Edit Event Summary & Payment",
      html: `
        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="edEvStatus">Registration status</label>
            <select id="edEvStatus">
              <option value="open" ${ev.status === "open" ? "selected" : ""}>Registration open</option>
              <option value="closed" ${ev.status !== "open" ? "selected" : ""}>Registration closed</option>
            </select>
          </div>
          <div class="field">
            <label class="fieldLabel" for="edEvTeamSize">Format (drivers per entry)</label>
            <input id="edEvTeamSize" type="text" inputmode="numeric" value="${escapeHtml(ev.teamSize)}" />
          </div>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edEvTitle">Event title</label>
          <input id="edEvTitle" type="text" value="${escapeHtml(ev.title)}" />
        </div>
        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="edEvDate">Event date</label>
            <input id="edEvDate" type="text" value="${escapeHtml(ev.dateText)}" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="edEvVenue">Venue / location</label>
            <input id="edEvVenue" type="text" value="${escapeHtml(ev.venue)}" />
          </div>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edEvDeadline">Registration deadline</label>
          <input id="edEvDeadline" type="text" value="${escapeHtml(ev.deadlineText)}" />
        </div>
        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="edEvMaxSlots">Total slots</label>
            <input id="edEvMaxSlots" type="text" inputmode="numeric" value="${escapeHtml(ev.maxSlots)}" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="edEvHoldMin">Hold timer (minutes)</label>
            <input id="edEvHoldMin" type="text" inputmode="numeric" value="${escapeHtml(ev.holdMinutes)}" />
          </div>
        </div>
        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="edEvCurrency">Currency</label>
            <input id="edEvCurrency" type="text" value="${escapeHtml(ev.currency)}" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="edEvFee">Entry fee amount</label>
            <input id="edEvFee" type="text" inputmode="decimal" value="${escapeHtml(ev.feeAmount)}" />
          </div>
        </div>
        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="edEvPayMode">Payment mode</label>
            <select id="edEvPayMode">
              <option value="Both" ${ev.paymentMode === "Both" ? "selected" : ""}>QR transfer + Cash</option>
              <option value="QR" ${ev.paymentMode === "QR" ? "selected" : ""}>QR transfer only</option>
              <option value="Cash" ${ev.paymentMode === "Cash" ? "selected" : ""}>Cash at event only</option>
              <option value="Free" ${ev.paymentMode === "Free" ? "selected" : ""}>Free entry</option>
            </select>
          </div>
          <div class="field">
            <label class="fieldLabel" for="edEvRecipient">Payment recipient name</label>
            <input id="edEvRecipient" type="text" value="${escapeHtml(ev.paymentRecipient || "")}" />
          </div>
        </div>
        <div class="field">
          <label class="fieldLabel">Payment QR code image</label>
          <div class="imgEditPreview">
            <img id="edQrPreview" src="${escapeHtml(ev.paymentQrUrl)}" alt="Payment QR preview" />
            <div style="flex:1; min-width:0;">
              <input id="edQrFile" type="file" accept="image/*" />
            </div>
          </div>
          <input id="edQrUrl" type="text" value="${escapeHtml(ev.paymentQrUrl)}" placeholder="QR image path / URL" />
        </div>
        <label class="checkRow" style="margin-top:4px;">
          <input id="edEvShowRoster" type="checkbox" ${ev.showRoster ? "checked" : ""} />
          <span>Show Registered Driver list on event page</span>
        </label>
      `,
      onMount: (body) =>
        bindImageUploadControl(body, {
          fileInputId: "edQrFile",
          urlInputId: "edQrUrl",
          previewImgId: "edQrPreview",
        }),
      onSave: async (body) => {
        await saveSegmentConfig("event", {
          status: body.querySelector("#edEvStatus").value,
          teamSize: Math.max(1, parseInt(body.querySelector("#edEvTeamSize").value, 10) || 1),
          title: body.querySelector("#edEvTitle").value.trim() || ev.title,
          dateText: body.querySelector("#edEvDate").value.trim(),
          venue: body.querySelector("#edEvVenue").value.trim(),
          deadlineText: body.querySelector("#edEvDeadline").value.trim(),
          maxSlots: Math.max(1, parseInt(body.querySelector("#edEvMaxSlots").value, 10) || 60),
          holdMinutes: Math.max(1, parseInt(body.querySelector("#edEvHoldMin").value, 10) || 30),
          currency: body.querySelector("#edEvCurrency").value.trim() || "RM",
          feeAmount: Math.max(0, parseFloat(body.querySelector("#edEvFee").value) || 0),
          paymentMode: body.querySelector("#edEvPayMode").value,
          paymentRecipient: body.querySelector("#edEvRecipient").value.trim(),
          paymentQrUrl: body.querySelector("#edQrUrl").value.trim() || ev.paymentQrUrl,
          showRoster: body.querySelector("#edEvShowRoster").checked,
        });
        closeModal();
      },
    });
  }

  function openStagesEditor() {
    const renderRowsHtml = (stages) =>
      stages
        .map(
          (s) => `
          <div class="dynRow stageRow">
            <input type="text" class="stCode" value="${escapeHtml(s.code)}" placeholder="SS1" />
            <input type="text" class="stGates" inputmode="numeric" value="${escapeHtml(s.gates)}" placeholder="Gates" />
            <input type="text" class="stTime" inputmode="numeric" value="${escapeHtml(s.timeLimitMin)}" placeholder="Min" />
            <button type="button" class="iconRemoveBtn" title="Remove stage">×</button>
          </div>`
        )
        .join("");

    openModal({
      title: "Edit Special Stages",
      html: `
        <div class="dynRow stageRow" style="margin-bottom:4px; font-size:12px; color:var(--muted); font-weight:700;">
          <span>Stage</span><span>Gates</span><span>Time (min)</span><span></span>
        </div>
        <div id="stagesEditorRows">${renderRowsHtml(cfg.stages || [])}</div>
        <button type="button" class="btn full" id="addStageRowBtn" style="margin-top:8px;">+ Add stage</button>
      `,
      onMount: (body) => {
        const container = body.querySelector("#stagesEditorRows");
        container.addEventListener("click", (e) => {
          if (e.target.classList.contains("iconRemoveBtn")) {
            e.target.closest(".dynRow").remove();
          }
        });
        body.querySelector("#addStageRowBtn").addEventListener("click", () => {
          const count = container.querySelectorAll(".dynRow").length + 1;
          const wrap = document.createElement("div");
          wrap.className = "dynRow stageRow";
          wrap.innerHTML = `
            <input type="text" class="stCode" value="SS${count}" placeholder="SS${count}" />
            <input type="text" class="stGates" inputmode="numeric" value="10" placeholder="Gates" />
            <input type="text" class="stTime" inputmode="numeric" value="10" placeholder="Min" />
            <button type="button" class="iconRemoveBtn" title="Remove stage">×</button>`;
          container.appendChild(wrap);
        });
      },
      onSave: async (body) => {
        const rows = Array.from(body.querySelectorAll("#stagesEditorRows .dynRow"));
        const nextStages = rows
          .map((r) => ({
            code: r.querySelector(".stCode").value.trim(),
            gates: Math.max(1, parseInt(r.querySelector(".stGates").value, 10) || 10),
            timeLimitMin: Math.max(1, parseInt(r.querySelector(".stTime").value, 10) || 10),
          }))
          .filter((s) => s.code);
        await saveSegmentConfig("stages", nextStages);
        closeModal();
      },
    });
  }

  function openRulesEditor() {
    const r = cfg.rules;
    const renderPenalties = (penalties) =>
      penalties
        .map(
          (p) => `
          <div class="dynRow penaltyRow">
            <input type="text" class="penType" value="${escapeHtml(p.type)}" placeholder="Penalty type" />
            <input type="text" class="penVal" value="${escapeHtml(p.value)}" placeholder="-10 pts / tap" />
            <button type="button" class="iconRemoveBtn" title="Remove penalty">×</button>
          </div>`
        )
        .join("");

    openModal({
      title: "Edit Event Rules & Scoring",
      html: `
        <div class="field">
          <label class="fieldLabel" for="edRulesBanner">Live settings banner text</label>
          <input id="edRulesBanner" type="text" value="${escapeHtml(r.liveBanner)}" />
        </div>
        <div class="field">
          <label class="fieldLabel" for="edFormatName">Scoring format name</label>
          <input id="edFormatName" type="text" value="${escapeHtml(r.scoringFormatName)}" />
        </div>
        <div class="field">
          <label class="fieldLabel" for="edFormatDesc">Scoring format description</label>
          <textarea id="edFormatDesc" rows="2">${escapeHtml(r.scoringFormatDesc)}</textarea>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edPdfUrl">Optional Event Rules PDF URL</label>
          <input id="edPdfUrl" type="text" value="${escapeHtml(cfg.event.eventPdfUrl || "")}" placeholder="https://..." />
        </div>
        <div class="field">
          <label class="fieldLabel">Penalty settings</label>
          <div id="penaltyEditorRows">${renderPenalties(r.penalties || [])}</div>
          <button type="button" class="btn full" id="addPenaltyRowBtn" style="margin-top:6px;">+ Add penalty</button>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edPenaltyFoot">Penalty footnote</label>
          <textarea id="edPenaltyFoot" rows="2">${escapeHtml(r.penaltyFootnote)}</textarea>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edScoringWorks">How scoring works (one bullet per line)</label>
          <textarea id="edScoringWorks" rows="5">${escapeHtml((r.howScoringWorks || []).join("\n"))}</textarea>
        </div>
        <div class="field">
          <label class="fieldLabel" for="edImportantRules">Important rules (one bullet per line)</label>
          <textarea id="edImportantRules" rows="4">${escapeHtml((r.importantRules || []).join("\n"))}</textarea>
        </div>
      `,
      onMount: (body) => {
        const container = body.querySelector("#penaltyEditorRows");
        container.addEventListener("click", (e) => {
          if (e.target.classList.contains("iconRemoveBtn")) {
            e.target.closest(".dynRow").remove();
          }
        });
        body.querySelector("#addPenaltyRowBtn").addEventListener("click", () => {
          const wrap = document.createElement("div");
          wrap.className = "dynRow penaltyRow";
          wrap.innerHTML = `
            <input type="text" class="penType" value="" placeholder="NEW PENALTY" />
            <input type="text" class="penVal" value="-10 pts / tap" placeholder="-10 pts / tap" />
            <button type="button" class="iconRemoveBtn" title="Remove penalty">×</button>`;
          container.appendChild(wrap);
        });
      },
      onSave: async (body) => {
        const penRows = Array.from(body.querySelectorAll("#penaltyEditorRows .dynRow"));
        const penalties = penRows
          .map((row) => ({
            type: row.querySelector(".penType").value.trim(),
            value: row.querySelector(".penVal").value.trim(),
          }))
          .filter((p) => p.type);

        const splitLines = (txt) =>
          String(txt || "")
            .split(/\r?\n/)
            .map((l) => l.trim())
            .filter(Boolean);

        const pdfUrl = body.querySelector("#edPdfUrl").value.trim();
        if (pdfUrl !== (cfg.event.eventPdfUrl || "")) {
          cfg.event.eventPdfUrl = pdfUrl;
        }

        await saveSegmentConfig("rules", {
          liveBanner: body.querySelector("#edRulesBanner").value.trim(),
          scoringFormatName: body.querySelector("#edFormatName").value.trim(),
          scoringFormatDesc: body.querySelector("#edFormatDesc").value.trim(),
          penalties,
          penaltyFootnote: body.querySelector("#edPenaltyFoot").value.trim(),
          howScoringWorks: splitLines(body.querySelector("#edScoringWorks").value),
          importantRules: splitLines(body.querySelector("#edImportantRules").value),
        });
        closeModal();
      },
    });
  }

  function openRosterManager() {
    const isCloud = Boolean(getCloudApiUrl());
    openModal({
      title: isCloud ? "Manage Live Registered Drivers (All Devices)" : "Manage Registered Drivers (Local Excel)",
      hideFooterSave: true,
      html: `<p class="muted">Loading registered drivers…</p>`,
      onMount: async (body) => {
        const renderManager = async () => {
          let entries = [];
          if (isCloud) {
            try {
              const res = await cloudCall("adminList");
              entries = (res.entries || []).sort((a, b) => (a.raceNumber || 0) - (b.raceNumber || 0));
              if (res.sheetUrl) state.cloudSheetUrl = res.sheetUrl;
            } catch (err) {
              body.innerHTML = `<p class="muted">Could not load live registrations: ${escapeHtml(err.message)}</p>`;
              return;
            }
          } else {
            const localMap = getStoredEntries();
            entries = Object.values(localMap).sort((a, b) => (a.raceNumber || 0) - (b.raceNumber || 0));
          }

          const topActionsHtml = `
            <div class="editorBarActions" style="margin-bottom:12px;">
              <button type="button" class="btn mini" id="mgrSaveExcelBtn">↓ Export Excel (.xlsx)</button>
              ${isCloud ? `<a class="btn mini" href="${escapeHtml(state.cloudSheetUrl)}" target="_blank" rel="noopener noreferrer">Open Google Sheet ↗</a>` : `<button type="button" class="btn mini" id="mgrImportExcelBtn">↑ Load .xlsx</button>`}
              ${entries.length ? `<button type="button" class="btn mini danger" id="clearLocalEntriesBtn">Clear all entries</button>` : ""}
            </div>
          `;

          const cardsHtml = entries.length
            ? entries
                .map((e) => {
                  const receiptLink = e.receiptUrl
                    ? `<a href="${escapeHtml(e.receiptUrl)}" target="_blank" rel="noopener noreferrer">View receipt (${escapeHtml(e.receiptName || "file")}) ↗</a>`
                    : e.receipt && e.receipt.dataUrl
                    ? `<a href="${escapeHtml(e.receipt.dataUrl)}" download="${escapeHtml(e.receipt.name || "receipt")}">Download receipt (${escapeHtml(e.receipt.name || "file")})</a>`
                    : e.receiptName
                    ? `<span class="muted">Receipt: ${escapeHtml(e.receiptName)}</span>`
                    : "";
                  return `
                  <div class="adminEntryCard" data-code="${escapeHtml(e.code)}">
                    <div class="adminEntryTop">
                      <div>
                        <span class="raceNum">#${escapeHtml(e.raceNumber)}</span>
                        <strong>${escapeHtml(e.name)}</strong>
                      </div>
                      <span class="muted" style="font-size:12px;">${escapeHtml(e.code)}</span>
                    </div>
                    <div class="muted" style="font-size:13px;">
                      WhatsApp: ${escapeHtml(e.phone || "-")} ${e.email ? `· Email: ${escapeHtml(e.email)}` : ""} · ${escapeHtml(e.paymentMethod || "")} (${escapeHtml(e.paymentStatus || "")})
                    </div>
                    ${receiptLink ? `<div class="driveLinks">${receiptLink}</div>` : ""}
                    <div class="adminEntryControls">
                      <select class="entryStatusSelect">
                        ${["Confirmed", "Approved", "Awaiting review", "Checked in", "Cancelled"]
                          .map((st) => `<option value="${st}" ${e.status === st ? "selected" : ""}>${st}</option>`)
                          .join("")}
                      </select>
                      <button type="button" class="btn mini saveEntryBtn">Update</button>
                      <button type="button" class="btn mini danger delEntryBtn">Delete</button>
                    </div>
                  </div>`;
                })
                .join("")
            : `<p class="muted" style="margin-bottom:14px;">No registered drivers yet.</p>`;

          body.innerHTML = `
            ${topActionsHtml}
            <div class="cardBox" style="background:var(--input-bg); margin-bottom:14px;">
              <p class="eyebrow">ADD DRIVER MANUALLY</p>
              <div class="grid2" style="margin-bottom:8px;">
                <input id="addDrvName" type="text" placeholder="DRIVER NAME" />
                <input id="addDrvPhone" type="tel" placeholder="+60 12 345 6789" />
              </div>
              <input id="addDrvEmail" type="email" placeholder="driver@example.com (optional)" />
              <button type="button" class="go" id="addManualDrvBtn" style="margin-top:10px; min-height:42px;">
                + Add to ${isCloud ? "Live Roster" : "Roster"}
              </button>
            </div>
            <div>${cardsHtml}</div>
          `;

          body.querySelector("#mgrSaveExcelBtn").addEventListener("click", () => saveToExcelNow());
          const impBtn = body.querySelector("#mgrImportExcelBtn");
          if (impBtn) {
            impBtn.addEventListener("click", async () => {
              const ok = await openExistingLocalExcelFile();
              if (ok) await renderManager();
            });
          }

          const clearBtn = body.querySelector("#clearLocalEntriesBtn");
          if (clearBtn) {
            clearBtn.addEventListener("click", async () => {
              if (!window.confirm("Clear all registered driver entries?")) return;
              if (isCloud) {
                try {
                  showAlert("Clearing entries in cloud…", { busy: true });
                  const res = await cloudCall("adminClearEntries");
                  state.cloudRoster = res.roster || [];
                  renderOverviewDynamic();
                  showAlert("All entries cleared across all devices.", { busy: true, autoClearMs: 2800 });
                  await renderManager();
                } catch (err) {
                  showAlert(err.message);
                }
                return;
              }
              const keys = storageKeys();
              localStorage.removeItem(keys.entries);
              localStorage.removeItem(keys.savedCode);
              clearHold();
              renderOverviewDynamic();
              if (state.excelFileHandle) await writeToLinkedExcelFile({ silent: true });
              showAlert("Cleared registered entries.", { busy: true, autoClearMs: 2500 });
              await renderManager();
            });
          }

          body.querySelector("#addManualDrvBtn").addEventListener("click", async () => {
            const nameInp = body.querySelector("#addDrvName");
            const phoneInp = body.querySelector("#addDrvPhone");
            const emailInp = body.querySelector("#addDrvEmail");
            const name = nameInp.value.trim().toUpperCase();
            const phone = phoneInp.value.trim() || "-";
            const email = emailInp ? emailInp.value.trim().toLowerCase() : "";
            if (!name) return;
            if (isCloud) {
              try {
                showAlert("Adding driver to Live Roster…", { busy: true });
                const res = await cloudCall("adminAddEntry", { name, phone, email });
                if (Array.isArray(res.roster)) state.cloudRoster = res.roster;
                renderOverviewDynamic();
                showAlert(`Added ${name} to Live Roster!`, { busy: true, autoClearMs: 2800 });
                await renderManager();
              } catch (err) {
                showAlert(err.message);
              }
              return;
            }
            const currentMap = getStoredEntries();
            saveStoredEntry({
              code: generatePassCode(),
              eventId: cfg.event.id,
              raceNumber: computeNextRaceNumber(currentMap),
              name,
              members: [],
              phone,
              email,
              paymentMethod: "Cash",
              paymentStatus: "Added by organiser",
              status: "Approved",
              checkedIn: false,
              createdAt: Date.now(),
              updatedAt: Date.now(),
            });
            renderOverviewDynamic();
            if (state.excelFileHandle) await writeToLinkedExcelFile({ silent: true });
            await renderManager();
          });

          body.querySelectorAll(".saveEntryBtn").forEach((btn) => {
            btn.addEventListener("click", async () => {
              const card = btn.closest(".adminEntryCard");
              const code = card.dataset.code;
              const status = card.querySelector(".entryStatusSelect").value;
              if (isCloud) {
                try {
                  showAlert("Updating status…", { busy: true });
                  const res = await cloudCall("adminUpdateEntry", { code, status });
                  if (Array.isArray(res.roster)) state.cloudRoster = res.roster;
                  renderOverviewDynamic();
                  showAlert("Status updated across all devices!", { busy: true, autoClearMs: 2500 });
                } catch (err) {
                  showAlert(err.message);
                }
                return;
              }
              const currentMap = getStoredEntries();
              if (currentMap[code]) {
                currentMap[code].status = status;
                currentMap[code].checkedIn = status === "Checked in";
                currentMap[code].updatedAt = Date.now();
                saveStoredEntry(currentMap[code]);
                renderOverviewDynamic();
                if (state.excelFileHandle) await writeToLinkedExcelFile({ silent: true });
                showAlert("Entry status updated.", { busy: true, autoClearMs: 2000 });
              }
            });
          });

          body.querySelectorAll(".delEntryBtn").forEach((btn) => {
            btn.addEventListener("click", async () => {
              const card = btn.closest(".adminEntryCard");
              const code = card.dataset.code;
              if (!window.confirm(`Delete registration ${code}?`)) return;
              if (isCloud) {
                try {
                  showAlert("Deleting entry…", { busy: true });
                  const res = await cloudCall("adminDeleteEntry", { code });
                  if (Array.isArray(res.roster)) state.cloudRoster = res.roster;
                  renderOverviewDynamic();
                  showAlert("Entry deleted.", { busy: true, autoClearMs: 2500 });
                  await renderManager();
                } catch (err) {
                  showAlert(err.message);
                }
                return;
              }
              deleteLocalEntry(code);
              renderOverviewDynamic();
              if (state.excelFileHandle) await writeToLinkedExcelFile({ silent: true });
              await renderManager();
            });
          });
        };

        await renderManager();
      },
    });
  }

  function openExcelStorageModal() {
    const supportsFsAccess = typeof window.showSaveFilePicker === "function";
    openModal({
      title: "Local Excel (.xlsx) Storage",
      hideFooterSave: true,
      html: `
        <p class="muted" style="margin-bottom:12px;">
          All registered drivers and all 5 editable segments (<strong>Brand</strong>, <strong>Banner</strong>, <strong>Event</strong>, <strong>Special Stages</strong>, and <strong>Rules</strong>) are stored in a real multi-sheet Excel workbook (<code>.xlsx</code>) with 3 tabs: <code>Registrations</code>, <code>Segments</code>, and <code>Config</code>.
        </p>

        <div class="cardBox" style="background:var(--input-bg); margin-bottom:12px;">
          <div class="space" style="margin-bottom:10px;">
            <strong style="font-size:14px;">Current Excel status</strong>
            <span class="syncPill ${state.excelFileHandle || state.excelSource === "repo_xlsx" ? "connected" : ""}" id="modalExcelStatus">
              ${state.excelFileHandle ? `Auto-saving to ${escapeHtml(state.excelFileName)}` : escapeHtml(el.excelSyncPill.textContent)}
            </span>
          </div>

          <div class="btnStack">
            ${
              supportsFsAccess
                ? `<button type="button" class="go" id="linkSaveExcelBtn">Link / Create Local Excel (.xlsx) · Auto-Save</button>`
                : ""
            }
            <button type="button" class="btn full" id="openExistingExcelBtn">
              ↑ Open Existing Excel (.xlsx) from Local Drive
            </button>
            <button type="button" class="btn full" id="downloadExcelBtn">
              ↓ Export Excel Workbook (${escapeHtml(state.excelFileName)})
            </button>
            <button type="button" class="btn full" id="reloadRepoExcelBtn">
              ↻ Reload Live Data
            </button>
          </div>
        </div>

        <div class="setupStepsBox">
          <strong style="color:var(--ink);">Deploying to GitHub Pages</strong>
          <ol>
            <li>Click <strong>Link / Create Local Excel (.xlsx)</strong> and select <code>data/registrations.xlsx</code> inside your project folder (or download <code>registrations.xlsx</code> and move it into <code>data/</code>).</li>
            <li>Every segment edit and registration automatically updates all 3 Excel tabs (<code>Registrations</code>, <code>Segments</code>, <code>Config</code>) right on your local drive.</li>
            <li>Commit and push your project folder (including <code>data/registrations.xlsx</code>) to GitHub and enable <strong>GitHub Pages</strong> — visitors automatically load the latest drivers &amp; segments from <code>data/registrations.xlsx</code>!</li>
          </ol>
        </div>
      `,
      onMount: (body) => {
        const linkBtn = body.querySelector("#linkSaveExcelBtn");
        if (linkBtn) {
          linkBtn.addEventListener("click", async () => {
            const ok = await linkNewOrSaveLocalExcelFile();
            if (ok) closeModal();
          });
        }
        body.querySelector("#openExistingExcelBtn").addEventListener("click", async () => {
          const ok = await openExistingLocalExcelFile();
          if (ok) closeModal();
        });
        body.querySelector("#downloadExcelBtn").addEventListener("click", () => {
          downloadExcelWorkbook();
        });
        body.querySelector("#reloadRepoExcelBtn").addEventListener("click", async () => {
          await syncFromCloud({ silent: false });
          closeModal();
        });
      },
    });
  }

  /* ============================================
   * Event Listeners
   * ============================================ */

  function bindEvents() {
    el.editModeBtn.addEventListener("click", () => {
      if (state.editMode) setEditMode(false);
      else setEditMode(true);
    });
    el.doneEditingBtn.addEventListener("click", () => setEditMode(false));
    el.lockEditBtn.addEventListener("click", () => lockAndExitEditMode());
    el.openCloudSyncBtn.addEventListener("click", () => openCloudSyncModal());
    el.openEmailSettingsBtn.addEventListener("click", () => openEmailSettingsModal());
    el.openAccessModalBtn.addEventListener("click", () => openAccessSettingsModal());
    el.openExcelStorageBtn.addEventListener("click", openExcelStorageModal);
    el.saveExcelNowBtn.addEventListener("click", () => saveToExcelNow());
    el.downloadRosterXlsxBtn.addEventListener("click", () => saveToExcelNow());

    // Keyboard shortcut (Ctrl+Shift+E) to open Organiser Access even when Edit button is hidden
    document.addEventListener("keydown", (e) => {
      if (e.ctrlKey && e.shiftKey && e.key.toLowerCase() === "e") {
        e.preventDefault();
        if (state.editMode) setEditMode(false);
        else setEditMode(true);
      }
    });

    el.resetDefaultsBtn.addEventListener("click", async () => {
      if (!window.confirm("Reset all edited segments back to config.js defaults?")) return;
      localStorage.removeItem(GLOBAL_KEYS.overrides);
      loadLocalOverridesIntoCfg();
      renderAllContent();
      if (state.excelFileHandle) {
        await writeToLinkedExcelFile({ silent: false });
      } else {
        showAlert("Restored default segment values.", { busy: true, autoClearMs: 2500 });
      }
    });

    document.querySelectorAll("[data-edit-segment]").forEach((btn) => {
      btn.addEventListener("click", () => {
        if (!isAdminAuthorized()) {
          openUnlockModal();
          return;
        }
        const seg = btn.dataset.editSegment;
        if (seg === "brand") openBrandEditor();
        else if (seg === "banner") openBannerEditor();
        else if (seg === "event") openEventEditor();
        else if (seg === "roster") openRosterManager();
        else if (seg === "stages") openStagesEditor();
        else if (seg === "rules") openRulesEditor();
      });
    });

    el.refreshRosterBtn.addEventListener("click", async () => {
      if (getCloudApiUrl()) {
        await syncFromCloud({ silent: false });
        return;
      }
      if (state.excelFileHandle) {
        try {
          const file = await state.excelFileHandle.getFile();
          const res = await applyWorkbookBuffer(await file.arrayBuffer(), {
            source: "linked_file",
            fileName: state.excelFileName,
          });
          showAlert(`Reloaded ${state.excelFileName} (${res.count} registered).`, {
            busy: true,
            autoClearMs: 3000,
          });
          return;
        } catch (err) {
          showAlert(`Could not reload ${state.excelFileName}: ${err.message}`);
          return;
        }
      }
      await loadFromRepoExcel({ silent: false });
    });

    // Roster pagination controls (15 per page)
    el.rosterPrevBtn.addEventListener("click", () => {
      if (state.rosterPage > 1) {
        state.rosterPage -= 1;
        renderOverviewDynamic();
      }
    });
    el.rosterNextBtn.addEventListener("click", () => {
      const totalPages = Math.max(1, Math.ceil(getCombinedRoster().length / ROSTER_PAGE_SIZE));
      if (state.rosterPage < totalPages) {
        state.rosterPage += 1;
        renderOverviewDynamic();
      }
    });
    el.rosterPageNumbers.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-roster-page]");
      if (!btn) return;
      const targetPage = parseInt(btn.dataset.rosterPage, 10);
      if (Number.isFinite(targetPage)) {
        state.rosterPage = targetPage;
        renderOverviewDynamic();
      }
    });

    // Modal controls
    el.closeModalBtn.addEventListener("click", closeModal);
    el.cancelModalBtn.addEventListener("click", closeModal);
    el.editorModal.addEventListener("click", (e) => {
      if (e.target === el.editorModal) closeModal();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !el.editorModal.hidden) closeModal();
    });
    el.saveModalBtn.addEventListener("click", async () => {
      if (typeof state.activeModalSave === "function") {
        el.saveModalBtn.disabled = true;
        try {
          await state.activeModalSave(el.modalBody);
        } finally {
          el.saveModalBtn.disabled = false;
        }
      }
    });

    // Registration Start
    const startRegistrationFlow = () => {
      if (state.editMode) setEditMode(false);
      const { available } = getCapacityStats();
      if (cfg.event.status !== "open" || available <= 0) {
        showAlert("Registration is currently unavailable.");
        return;
      }
      const savedCode = getSavedPassCode();
      const entries = getStoredEntries();
      if (savedCode && entries[savedCode]) {
        const proceed = window.confirm(
          "You already have a saved entry pass on this device. Start a new registration anyway?"
        );
        if (!proceed) return;
      }
      resetFormForNewRegistration();
    };

    el.topRegisterBtn.addEventListener("click", startRegistrationFlow);
    el.bottomRegisterBtn.addEventListener("click", startRegistrationFlow);

    el.openSavedBtn.addEventListener("click", () => {
      const saved = getSavedPassCode();
      if (saved) lookupAndOpenTicket(saved);
    });

    el.headerActionBtn.addEventListener("click", () => {
      if (state.view === "overview") {
        if (state.editMode) setEditMode(false);
        setView("lookup");
      } else {
        if (!confirmLeaveFormIfNeeded()) return;
        setView("overview");
      }
    });

    el.brandHomeLink.addEventListener("click", (e) => {
      e.preventDefault();
      if (state.editMode) {
        openBrandEditor();
        return;
      }
      if (state.view === "overview") return;
      if (!confirmLeaveFormIfNeeded()) return;
      setView("overview");
    });

    el.tabStep1.addEventListener("click", () => {
      if (state.step !== 1) setStep(1);
    });
    el.tabStep2.addEventListener("click", () => {
      if (state.step !== 2 && validateStep1()) setStep(2);
    });
    el.nextStep.addEventListener("click", () => {
      if (validateStep1()) setStep(2);
    });
    el.editDetails.addEventListener("click", () => setStep(1));

    el.paymentMethod.addEventListener("change", updatePaymentUI);
    el.receiptFile.addEventListener("change", handleReceiptChange);
    el.clearFileBtn.addEventListener("click", () => {
      state.selectedReceipt = null;
      el.receiptFile.value = "";
      el.filePreview.hidden = true;
      el.filePreviewName.textContent = "";
    });

    el.entryForm.addEventListener("submit", handleFormSubmit);

    // Lookup
    el.passCodeInput.addEventListener("input", () => {
      el.passCodeInput.value = el.passCodeInput.value.toUpperCase();
    });
    el.lookupForm.addEventListener("submit", (e) => {
      e.preventDefault();
      lookupAndOpenTicket(el.passCodeInput.value);
    });

    // Ticket actions
    el.copyCodeBtn.addEventListener("click", async () => {
      const code = el.ticketPassCode.textContent;
      try {
        await navigator.clipboard.writeText(code);
        el.copyCodeBtn.textContent = "Copied!";
        window.setTimeout(() => {
          el.copyCodeBtn.textContent = "Copy private code";
        }, 1800);
      } catch {
        showAlert(`Private pass code: ${code}`, { busy: true, autoClearMs: 3500 });
      }
    });

    el.resendEmailBtn.addEventListener("click", async () => {
      const entry = state.activeTicketEntry || getStoredEntries()[state.activeTicketCode];
      if (!entry || !entry.email) return;
      if (getCloudApiUrl()) {
        showAlert(`Sending entry pass email to ${entry.email} via Gmail…`, { busy: true });
        el.resendEmailBtn.disabled = true;
        try {
          const res = await cloudCall("resendEmail", { code: entry.code });
          entry.emailDelivery = res.emailDelivery || { sent: true, mode: "gmail", sentAt: Date.now() };
          saveStoredEntry(entry);
          renderTicketFromEntry(entry);
          showAlert(`Entry pass emailed to ${entry.email}!`, { busy: true, autoClearMs: 4000 });
        } catch (err) {
          showAlert(`Auto-email failed (${err.message}). Opening email app instead…`);
          openMailtoForEntry(entry);
        } finally {
          el.resendEmailBtn.disabled = false;
        }
        return;
      }
      const emCfg = cfg.email || {};
      if (emCfg.provider === "emailjs" || emCfg.provider === "webhook") {
        showAlert(`Sending entry pass email to ${entry.email}…`, { busy: true });
        el.resendEmailBtn.disabled = true;
        try {
          const res = await sendEntryPassEmail(entry, { triggerManualMailto: false });
          entry.emailDelivery = res;
          saveStoredEntry(entry);
          renderTicketFromEntry(entry);
          if (res.sent) {
            showAlert(`Entry pass emailed to ${entry.email}!`, { busy: true, autoClearMs: 4000 });
          } else {
            showAlert(`Auto-email failed (${res.error || "check Email settings"}). Opening email app instead…`);
            openMailtoForEntry(entry);
          }
        } finally {
          el.resendEmailBtn.disabled = false;
        }
      } else {
        openMailtoForEntry(entry);
        showAlert(`Opened email draft for ${entry.email}. Configure ✉ Email in Edit Mode for automatic sending.`, {
          busy: true,
          autoClearMs: 4500,
        });
      }
    });

    el.editRegBtn.addEventListener("click", () => {
      const entry = state.activeTicketEntry || getStoredEntries()[state.activeTicketCode];
      if (entry) startEditRegistration(entry);
    });

    el.confirmAttendanceBtn.addEventListener("click", async () => {
      const code = state.activeTicketCode;
      if (!code) return;
      if (getCloudApiUrl()) {
        try {
          showAlert("Confirming attendance…", { busy: true });
          const res = await cloudCall("checkin", { code });
          saveStoredEntry(res.entry);
          renderTicketFromEntry(res.entry);
          showAlert("Attendance confirmed across all devices!", { busy: true, autoClearMs: 4000 });
        } catch (err) {
          showAlert(err.message);
        }
        return;
      }
      const entries = getStoredEntries();
      const entry = entries[code];
      if (!entry) return;
      entry.checkedIn = true;
      entry.status = "Checked in";
      entry.updatedAt = Date.now();
      saveStoredEntry(entry);
      renderTicketFromEntry(entry);
      if (state.excelFileHandle) {
        await writeToLinkedExcelFile({ silent: false });
      } else {
        showAlert("Attendance confirmed! Show this pass at check-in.", {
          busy: true,
          autoClearMs: 4000,
        });
      }
    });

    el.refreshStatusBtn.addEventListener("click", async () => {
      if (!state.activeTicketCode) return;
      await lookupAndOpenTicket(state.activeTicketCode);
      showAlert("Status is up to date.", { busy: true, autoClearMs: 2500 });
    });

    el.printPassBtn.addEventListener("click", () => window.print());
    el.ticketBackEventBtn.addEventListener("click", () => {
      setView("overview");
      if (getCloudApiUrl()) syncFromCloud({ silent: true });
    });
  }

  // Initialize — hydrate instant cloud cache if present; otherwise show clean loader on first visit
  const hasBootCache = applyCloudCacheOnBoot();
  if (getCloudApiUrl() && !hasBootCache) {
    setBootLoading(true);
  } else {
    setBootLoading(false);
    renderAllContent();
  }
  bindEvents();
  syncFromCloud({ silent: true }).then(() => {
    // Support ?admin=1 URL shortcut to prompt for Organiser Access even if Edit button is hidden
    try {
      const params = new URLSearchParams(window.location.search);
      if (params.get("admin") === "1") {
        setEditMode(true);
      }
    } catch {
      // ignore
    }
  });

  // Live auto-refresh across devices: re-sync when returning to the tab and every 15s on Overview
  let lastAutoSyncMs = 0;
  let autoSyncInFlight = false;
  async function maybeAutoSyncFromCloud() {
    if (!getCloudApiUrl()) return;
    if (document.hidden) return;
    if (state.view !== "overview") return;
    if (!el.editorModal.hidden) return;
    if (autoSyncInFlight) return;
    const now = Date.now();
    if (now - lastAutoSyncMs < 4000) return;
    lastAutoSyncMs = now;
    autoSyncInFlight = true;
    try {
      await syncFromCloud({ silent: true });
    } finally {
      autoSyncInFlight = false;
    }
  }

  document.addEventListener("visibilitychange", () => {
    if (!document.hidden) maybeAutoSyncFromCloud();
  });
  window.addEventListener("focus", () => maybeAutoSyncFromCloud());
  window.setInterval(() => maybeAutoSyncFromCloud(), 15000);
})();
