(function () {
  "use strict";

  const cfg = window.EVENT_CONFIG;
  if (!cfg) return;

  const SUPER_SALT = "ccw-super-v1:";
  const EVENT_SALT = "ccw-admin-v1:";
  const SESSION_KEY = "ccw-super-admin-hash";

  const $ = (id) => document.getElementById(id);
  const el = {
    superLoginCard: $("superLoginCard"),
    superLoginForm: $("superLoginForm"),
    superPassInput: $("superPassInput"),
    toggleSuperPwBtn: $("toggleSuperPwBtn"),
    superLoginErr: $("superLoginErr"),
    superLoginBtn: $("superLoginBtn"),

    superDashboard: $("superDashboard"),
    eventsCountPill: $("eventsCountPill"),
    openCreateEventBtn: $("openCreateEventBtn"),
    refreshEventsBtn: $("refreshEventsBtn"),
    openMasterSheetLink: $("openMasterSheetLink"),
    changeMasterPwBtn: $("changeMasterPwBtn"),
    superLogoutBtn: $("superLogoutBtn"),
    eventsListWrap: $("eventsListWrap"),
    alertBar: $("alertBar"),

    adminModal: $("adminModal"),
    adminModalTitle: $("adminModalTitle"),
    adminModalBody: $("adminModalBody"),
    closeAdminModalBtn: $("closeAdminModalBtn"),
    cancelAdminModalBtn: $("cancelAdminModalBtn"),
    saveAdminModalBtn: $("saveAdminModalBtn"),
  };

  let activeModalSave = null;
  let cachedEvents = [];

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showAlert(message, { busy = false, autoClearMs = 0 } = {}) {
    el.alertBar.textContent = message || "";
    if (busy) el.alertBar.setAttribute("aria-busy", "true");
    else el.alertBar.removeAttribute("aria-busy");
    if (autoClearMs > 0 && message) {
      window.setTimeout(() => {
        if (el.alertBar.textContent === message) {
          el.alertBar.textContent = "";
          el.alertBar.removeAttribute("aria-busy");
        }
      }, autoClearMs);
    }
  }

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
    for (let i = 0; i < bytes.length; i++) words[i >> 2] |= bytes[i] << ((3 - (i % 4)) * 8);
    words[bytes.length >> 2] |= 0x80 << ((3 - (bytes.length % 4)) * 8);
    const totalWords = (((bytes.length + 8) >> 6) + 1) * 16;
    while (words.length < totalWords - 2) words.push(0);
    words.push(Math.floor(bitLen / maxWord));
    words.push(bitLen >>> 0);
    const w = new Array(64);
    for (let j = 0; j < words.length; j += 16) {
      let [a, b, c, d, e, f, g, h] = hash;
      for (let i = 0; i < 64; i++) {
        if (i < 16) w[i] = words[j + i] | 0;
        else {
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
        h = g; g = f; f = e; e = (d + temp1) | 0;
        d = c; c = b; b = a; a = (temp1 + temp2) | 0;
      }
      hash[0] = (hash[0] + a) | 0; hash[1] = (hash[1] + b) | 0;
      hash[2] = (hash[2] + c) | 0; hash[3] = (hash[3] + d) | 0;
      hash[4] = (hash[4] + e) | 0; hash[5] = (hash[5] + f) | 0;
      hash[6] = (hash[6] + g) | 0; hash[7] = (hash[7] + h) | 0;
    }
    return hash.map((v) => (v >>> 0).toString(16).padStart(8, "0")).join("");
  }

  async function sha256(salt, plain) {
    const input = salt + String(plain || "");
    if (window.crypto && window.crypto.subtle) {
      try {
        const digest = await window.crypto.subtle.digest("SHA-256", new TextEncoder().encode(input));
        return Array.from(new Uint8Array(digest))
          .map((b) => b.toString(16).padStart(2, "0"))
          .join("");
      } catch {}
    }
    return sha256Fallback(input);
  }

  function getApiUrl() {
    try {
      const saved = (localStorage.getItem("ccw-cloud-api-url") || "").trim();
      if (saved) return saved;
    } catch {}
    return String(cfg.cloudApiUrl || "").trim();
  }

  function getSuperHash() {
    try {
      return sessionStorage.getItem(SESSION_KEY) || "";
    } catch {
      return "";
    }
  }

  function setSuperHash(hash) {
    try {
      if (hash) sessionStorage.setItem(SESSION_KEY, hash);
      else sessionStorage.removeItem(SESSION_KEY);
    } catch {}
  }

  async function apiCall(action, body = {}) {
    const url = getApiUrl();
    if (!url) throw new Error("cloudApiUrl is not configured in js/config.js.");
    const resp = await fetch(url, {
      method: "POST",
      cache: "no-store",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({
        action,
        superAuthHash: getSuperHash(),
        ...body,
      }),
    });
    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    const data = await resp.json();
    if (!data || data.ok === false) {
      throw new Error((data && data.error) || "Request failed.");
    }
    return data;
  }

  function buildEventShareUrl(eventId) {
    const base = window.location.href.replace(/admin\.html.*$/i, "index.html");
    return `${base}?event=${encodeURIComponent(eventId)}`;
  }

  function generateRandomPasscode() {
    const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
    return Array.from({ length: 8 }, () => chars[Math.floor(Math.random() * chars.length)]).join("");
  }

  /* Modal Helpers */
  function openModal({ title, html, saveLabel = "Save", hideFooterSave = false, onMount, onSave }) {
    el.adminModalTitle.textContent = title;
    el.adminModalBody.innerHTML = html;
    el.saveAdminModalBtn.textContent = saveLabel;
    el.saveAdminModalBtn.hidden = hideFooterSave;
    el.cancelAdminModalBtn.textContent = hideFooterSave ? "Close" : "Cancel";
    activeModalSave = onSave || null;
    el.adminModal.hidden = false;
    document.body.style.overflow = "hidden";
    if (typeof onMount === "function") onMount(el.adminModalBody);
  }

  function closeModal() {
    el.adminModal.hidden = true;
    el.adminModalBody.innerHTML = "";
    activeModalSave = null;
    document.body.style.overflow = "";
  }

  /* Render Events List */
  function renderEventsList(events) {
    cachedEvents = events || [];
    el.eventsCountPill.textContent = `${cachedEvents.length} event${cachedEvents.length === 1 ? "" : "s"}`;

    if (!cachedEvents.length) {
      el.eventsListWrap.innerHTML = `<div class="cardBox"><p class="muted" style="margin:0;">No events found yet. Click "+ Create New Race Event" above to assign your first organizer.</p></div>`;
      return;
    }

    el.eventsListWrap.innerHTML = cachedEvents
      .map((ev) => {
        const shareUrl = buildEventShareUrl(ev.eventId);
        const isArchived = String(ev.status || "").toLowerCase() === "archived";
        return `
        <section class="cardBox" data-event-id="${escapeHtml(ev.eventId)}">
          <div class="space" style="margin-bottom:8px;">
            <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
              <span class="tag ${isArchived ? "" : "live"}">${escapeHtml(ev.status || "Active")}</span>
              ${ev.isDefault ? `<span class="syncPill connected">★ DEFAULT</span>` : ""}
              <span class="muted" style="font-size:12px; font-family:monospace;">?event=${escapeHtml(ev.eventId)}</span>
            </div>
            <span class="muted" style="font-size:13px; font-weight:700;">${escapeHtml(ev.registeredCount)} / ${escapeHtml(ev.maxSlots)} drivers</span>
          </div>

          <h2 style="margin:4px 0 4px;">${escapeHtml(ev.eventTitle)}</h2>
          <p class="muted" style="margin:0 0 12px;">
            Organizer: <strong style="color:var(--ink);">${escapeHtml(ev.organizerName || ev.brandTitle)}</strong>
            ${ev.organizerEmail ? ` · ${escapeHtml(ev.organizerEmail)}` : ""}
          </p>

          <div class="editorBarActions">
            <a class="btn mini" href="${escapeHtml(shareUrl)}" target="_blank" rel="noopener noreferrer">Open Page ↗</a>
            <button type="button" class="btn mini copyLinkBtn" data-url="${escapeHtml(shareUrl)}">Copy Link</button>
            ${ev.sheetUrl ? `<a class="btn mini" href="${escapeHtml(ev.sheetUrl)}" target="_blank" rel="noopener noreferrer">Google Sheet ↗</a>` : ""}
            ${ev.driveFolderUrl ? `<a class="btn mini" href="${escapeHtml(ev.driveFolderUrl)}" target="_blank" rel="noopener noreferrer">Drive Folder ↗</a>` : ""}
            <button type="button" class="btn mini manageEvBtn" data-id="${escapeHtml(ev.eventId)}">⚙ Manage</button>
          </div>
        </section>`;
      })
      .join("");

    el.eventsListWrap.querySelectorAll(".copyLinkBtn").forEach((btn) => {
      btn.addEventListener("click", async () => {
        try {
          await navigator.clipboard.writeText(btn.dataset.url);
          btn.textContent = "Copied!";
          window.setTimeout(() => (btn.textContent = "Copy Link"), 1800);
        } catch {
          showAlert(btn.dataset.url, { busy: true, autoClearMs: 4000 });
        }
      });
    });

    el.eventsListWrap.querySelectorAll(".manageEvBtn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const found = cachedEvents.find((e) => e.eventId === btn.dataset.id);
        if (found) openManageEventModal(found);
      });
    });
  }

  async function loadEvents({ silent = false } = {}) {
    if (!silent) showAlert("Loading events from Master Registry…", { busy: true });
    try {
      const res = await apiCall("superListEvents");
      if (res.masterSheetUrl) el.openMasterSheetLink.href = res.masterSheetUrl;
      renderEventsList(res.events || []);
      if (!silent) showAlert("");
    } catch (err) {
      if (/unauthorized|passcode/i.test(err.message)) {
        setSuperHash("");
        showLoginView();
      }
      showAlert(`Failed to load events: ${err.message}`);
    }
  }

  function openCreateEventModal() {
    const initialPass = generateRandomPasscode();
    openModal({
      title: "+ Create New Race Event",
      saveLabel: "Create Event & Auto-Create Sheet",
      html: `
        <p class="muted" style="margin-bottom:12px;">
          This automatically creates an isolated <strong>Google Sheet</strong> and <strong>Google Drive folder</strong> for this organizer and generates their dedicated registration link.
        </p>

        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="ceSlug">Event ID (URL slug)</label>
            <input id="ceSlug" type="text" placeholder="e.g. TAWAU-SAFARI-2027" required />
          </div>
          <div class="field">
            <label class="fieldLabel" for="ceOrgName">Organizer / Club name</label>
            <input id="ceOrgName" type="text" placeholder="e.g. TAWAU RC CLUB" required />
          </div>
        </div>

        <div class="field">
          <label class="fieldLabel" for="ceTitle">Event title</label>
          <input id="ceTitle" type="text" placeholder="e.g. TAWAU RC SAFARI 2027" required />
        </div>

        <div class="field">
          <label class="fieldLabel" for="ceOrgEmail">Organizer Gmail (optional — auto-shares their dedicated Google Sheet)</label>
          <input id="ceOrgEmail" type="email" placeholder="organizer@gmail.com" />
        </div>

        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="ceDate">Event date</label>
            <input id="ceDate" type="text" placeholder="e.g. 15–16 May 2027" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="ceVenue">Venue</label>
            <input id="ceVenue" type="text" placeholder="e.g. Tawau, Sabah" />
          </div>
        </div>

        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="ceFee">Entry fee (RM)</label>
            <input id="ceFee" type="text" inputmode="decimal" value="50" />
          </div>
          <div class="field">
            <label class="fieldLabel" for="ceSlots">Max slots</label>
            <input id="ceSlots" type="text" inputmode="numeric" value="60" />
          </div>
        </div>

        <div class="field">
          <label class="fieldLabel" for="cePasscode">Assigned Organizer Edit Mode Passcode</label>
          <div class="pwWrap">
            <input id="cePasscode" type="text" value="${escapeHtml(initialPass)}" required />
            <button type="button" class="btn compact" id="ceGenPassBtn">Random</button>
          </div>
        </div>

        <label class="checkRow">
          <input id="ceDefault" type="checkbox" />
          <span>Set as Default Event (opens when visiting root URL without <code>?event=...</code>)</span>
        </label>

        <p id="ceErr" class="modalError" hidden></p>
      `,
      onMount: (body) => {
        const slugInp = body.querySelector("#ceSlug");
        slugInp.addEventListener("input", () => {
          slugInp.value = slugInp.value.toUpperCase().replace(/[^A-Z0-9_-]/g, "-");
        });
        body.querySelector("#ceGenPassBtn").addEventListener("click", () => {
          body.querySelector("#cePasscode").value = generateRandomPasscode();
        });
      },
      onSave: async (body) => {
        const errBox = body.querySelector("#ceErr");
        const eventId = body.querySelector("#ceSlug").value.trim().toUpperCase();
        const organizerName = body.querySelector("#ceOrgName").value.trim();
        const eventTitle = body.querySelector("#ceTitle").value.trim();
        const organizerEmail = body.querySelector("#ceOrgEmail").value.trim();
        const dateText = body.querySelector("#ceDate").value.trim() || "TBA";
        const venue = body.querySelector("#ceVenue").value.trim() || "Sabah";
        const feeAmount = parseFloat(body.querySelector("#ceFee").value) || 0;
        const maxSlots = parseInt(body.querySelector("#ceSlots").value, 10) || 60;
        const plainPasscode = body.querySelector("#cePasscode").value.trim();
        const isDefault = body.querySelector("#ceDefault").checked;

        if (!eventId || eventId.length < 3) {
          errBox.textContent = "Enter an Event ID slug (at least 3 characters, e.g. TAWAU-2027).";
          errBox.hidden = false;
          return;
        }
        if (!organizerName || !eventTitle) {
          errBox.textContent = "Enter both Organizer name and Event title.";
          errBox.hidden = false;
          return;
        }
        if (plainPasscode.length < 4) {
          errBox.textContent = "Organizer passcode must be at least 4 characters.";
          errBox.hidden = false;
          return;
        }

        errBox.hidden = true;
        showAlert("Creating dedicated Google Sheet & Drive folder for this organizer…", { busy: true });
        try {
          const passcodeHash = await sha256(EVENT_SALT, plainPasscode);
          const res = await apiCall("superCreateEvent", {
            eventId,
            organizerName,
            brandTitle: organizerName,
            organizerEmail,
            eventTitle,
            dateText,
            venue,
            feeAmount,
            maxSlots,
            passcodeHash,
            isDefault,
          });
          showAlert("");
          await loadEvents({ silent: true });

          const shareUrl = buildEventShareUrl(res.event.eventId);
          openModal({
            title: "✓ Event Created & Ready to Assign",
            hideFooterSave: true,
            html: `
              <p class="muted" style="margin-bottom:12px;">
                Share these details with <strong>${escapeHtml(res.event.organizerName)}</strong>. They can immediately unlock Edit Mode on their link and customize their logo, banner, payment QR, stages, and rules!
              </p>
              ${res.warning ? `<p class="modalError" style="margin-bottom:12px;">${escapeHtml(res.warning)}</p>` : ""}
              <div class="passCodeBox">
                <div style="min-width:0; flex:1;">
                  <small class="muted" style="display:block;">Registration Link</small>
                  <code style="font-size:13px; word-break:break-all;">${escapeHtml(shareUrl)}</code>
                </div>
                <button type="button" class="btn compact" id="copyNewUrlBtn">Copy</button>
              </div>
              <div class="passCodeBox">
                <div>
                  <small class="muted" style="display:block;">Organizer Edit Mode Passcode</small>
                  <code>${escapeHtml(plainPasscode)}</code>
                </div>
                <button type="button" class="btn compact" id="copyNewPassBtn">Copy</button>
              </div>
              <div class="editorBarActions" style="margin-top:12px;">
                <a class="btn mini" href="${escapeHtml(shareUrl)}" target="_blank" rel="noopener noreferrer">Open Event Page ↗</a>
                <a class="btn mini" href="${escapeHtml(res.event.sheetUrl)}" target="_blank" rel="noopener noreferrer">Open Dedicated Sheet ↗</a>
                <a class="btn mini" href="${escapeHtml(res.event.driveFolderUrl)}" target="_blank" rel="noopener noreferrer">Open Drive Folder ↗</a>
              </div>
            `,
            onMount: (b) => {
              b.querySelector("#copyNewUrlBtn").addEventListener("click", async () => {
                await navigator.clipboard.writeText(shareUrl);
                b.querySelector("#copyNewUrlBtn").textContent = "Copied!";
              });
              b.querySelector("#copyNewPassBtn").addEventListener("click", async () => {
                await navigator.clipboard.writeText(plainPasscode);
                b.querySelector("#copyNewPassBtn").textContent = "Copied!";
              });
            },
          });
        } catch (err) {
          showAlert("");
          errBox.textContent = err.message;
          errBox.hidden = false;
        }
      },
    });
  }

  function openManageEventModal(ev) {
    openModal({
      title: `⚙ Manage ${ev.eventId}`,
      saveLabel: "Save changes",
      html: `
        <div class="field">
          <label class="fieldLabel" for="mgOrgName">Organizer name</label>
          <input id="mgOrgName" type="text" value="${escapeHtml(ev.organizerName)}" />
        </div>
        <div class="field">
          <label class="fieldLabel" for="mgOrgEmail">Organizer Gmail (auto-shares their Sheet when changed)</label>
          <input id="mgOrgEmail" type="email" value="${escapeHtml(ev.organizerEmail || "")}" placeholder="organizer@gmail.com" />
        </div>
        <div class="field">
          <label class="fieldLabel" for="mgStatus">Event status</label>
          <select id="mgStatus">
            <option value="Active" ${ev.status !== "Archived" ? "selected" : ""}>Active</option>
            <option value="Archived" ${ev.status === "Archived" ? "selected" : ""}>Archived (hidden from public)</option>
          </select>
        </div>
        <div class="field">
          <label class="fieldLabel" for="mgResetPass">Reset Organizer Edit Mode Passcode (leave blank to keep current)</label>
          <div class="pwWrap">
            <input id="mgResetPass" type="text" placeholder="Optional new passcode (min 4 chars)" />
            <button type="button" class="btn compact" id="mgGenPassBtn">Random</button>
          </div>
        </div>
        <label class="checkRow">
          <input id="mgDefault" type="checkbox" ${ev.isDefault ? "checked disabled" : ""} />
          <span>${ev.isDefault ? "Currently the Default Event" : "Set as Default Event (shown on root URL)"}</span>
        </label>
        <p id="mgErr" class="modalError" hidden></p>
      `,
      onMount: (body) => {
        body.querySelector("#mgGenPassBtn").addEventListener("click", () => {
          body.querySelector("#mgResetPass").value = generateRandomPasscode();
        });
      },
      onSave: async (body) => {
        const errBox = body.querySelector("#mgErr");
        const organizerName = body.querySelector("#mgOrgName").value.trim();
        const organizerEmail = body.querySelector("#mgOrgEmail").value.trim();
        const status = body.querySelector("#mgStatus").value;
        const resetPass = body.querySelector("#mgResetPass").value.trim();
        const isDefault = body.querySelector("#mgDefault").checked;

        if (resetPass && resetPass.length < 4) {
          errBox.textContent = "New organizer passcode must be at least 4 characters.";
          errBox.hidden = false;
          return;
        }
        try {
          showAlert("Updating event settings…", { busy: true });
          const payload = { eventId: ev.eventId, organizerName, organizerEmail, status };
          if (isDefault && !ev.isDefault) payload.isDefault = true;
          if (resetPass) payload.newPasscodeHash = await sha256(EVENT_SALT, resetPass);
          await apiCall("superUpdateEvent", payload);
          closeModal();
          await loadEvents({ silent: true });
          showAlert(`Updated ${ev.eventId}!`, { busy: true, autoClearMs: 3000 });
        } catch (err) {
          showAlert("");
          errBox.textContent = err.message;
          errBox.hidden = false;
        }
      },
    });
  }

  function openChangeMasterPasscodeModal() {
    openModal({
      title: "🔒 Change Super-Admin Master Passcode",
      saveLabel: "Update Master Passcode",
      html: `
        <div class="field">
          <label class="fieldLabel" for="mpCurrent">Current master passcode</label>
          <input id="mpCurrent" type="password" required />
        </div>
        <div class="grid2">
          <div class="field">
            <label class="fieldLabel" for="mpNew">New passcode (min 4 chars)</label>
            <input id="mpNew" type="password" required />
          </div>
          <div class="field">
            <label class="fieldLabel" for="mpConfirm">Confirm new passcode</label>
            <input id="mpConfirm" type="password" required />
          </div>
        </div>
        <p id="mpErr" class="modalError" hidden></p>
      `,
      onSave: async (body) => {
        const errBox = body.querySelector("#mpErr");
        const cur = body.querySelector("#mpCurrent").value;
        const next = body.querySelector("#mpNew").value;
        const conf = body.querySelector("#mpConfirm").value;
        if (!cur || !next || next.length < 4 || next !== conf) {
          errBox.textContent = "Check current passcode and ensure new passcode (min 4 chars) matches confirmation.";
          errBox.hidden = false;
          return;
        }
        try {
          const curHash = await sha256(SUPER_SALT, cur);
          const newHash = await sha256(SUPER_SALT, next);
          await apiCall("superChangeMasterPasscode", {
            superAuthHash: curHash,
            newSuperAuthHash: newHash,
          });
          setSuperHash(newHash);
          closeModal();
          showAlert("Super-Admin master passcode updated!", { busy: true, autoClearMs: 3200 });
        } catch (err) {
          errBox.textContent = err.message;
          errBox.hidden = false;
        }
      },
    });
  }

  function showLoginView() {
    el.superLoginCard.hidden = false;
    el.superDashboard.hidden = true;
    el.superPassInput.value = "";
    el.superPassInput.focus();
  }

  function showDashboardView() {
    el.superLoginCard.hidden = true;
    el.superDashboard.hidden = false;
    loadEvents({ silent: false });
  }

  /* Bind Events */
  el.toggleSuperPwBtn.addEventListener("click", () => {
    const showing = el.superPassInput.type === "text";
    el.superPassInput.type = showing ? "password" : "text";
    el.toggleSuperPwBtn.textContent = showing ? "Show" : "Hide";
  });

  el.superLoginForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const pw = el.superPassInput.value;
    if (!pw) {
      el.superLoginErr.textContent = "Enter your Super-Admin master passcode.";
      el.superLoginErr.hidden = false;
      return;
    }
    el.superLoginErr.hidden = true;
    el.superLoginBtn.disabled = true;
    try {
      const hash = await sha256(SUPER_SALT, pw);
      setSuperHash(hash);
      await apiCall("superVerify", { superAuthHash: hash });
      showDashboardView();
    } catch (err) {
      setSuperHash("");
      el.superLoginErr.textContent = err.message;
      el.superLoginErr.hidden = false;
      el.superPassInput.value = "";
      el.superPassInput.focus();
    } finally {
      el.superLoginBtn.disabled = false;
    }
  });

  el.openCreateEventBtn.addEventListener("click", openCreateEventModal);
  el.refreshEventsBtn.addEventListener("click", () => loadEvents({ silent: false }));
  el.changeMasterPwBtn.addEventListener("click", openChangeMasterPasscodeModal);
  el.superLogoutBtn.addEventListener("click", () => {
    setSuperHash("");
    showLoginView();
    showAlert("Super-Admin session locked.", { busy: true, autoClearMs: 2500 });
  });

  el.closeAdminModalBtn.addEventListener("click", closeModal);
  el.cancelAdminModalBtn.addEventListener("click", closeModal);
  el.adminModal.addEventListener("click", (e) => {
    if (e.target === el.adminModal) closeModal();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !el.adminModal.hidden) closeModal();
  });
  el.saveAdminModalBtn.addEventListener("click", async () => {
    if (typeof activeModalSave === "function") {
      el.saveAdminModalBtn.disabled = true;
      try {
        await activeModalSave(el.adminModalBody);
      } finally {
        el.saveAdminModalBtn.disabled = false;
      }
    }
  });

  // Boot
  if (getSuperHash()) {
    showDashboardView();
  } else {
    showLoginView();
  }
})();
