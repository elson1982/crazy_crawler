/**
 * Event Configuration — Single Source of Truth
 * All editable segments and registered drivers are stored in a local Excel (.xlsx) workbook
 * (default: data/registrations.xlsx) so the site works locally and deploys cleanly to GitHub Pages.
 */
window.EVENT_CONFIG = {
  // Live Multi-Device Cloud Backend (Google Apps Script Web App URL)
  // Paste your deployed https://script.google.com/macros/s/.../exec URL here and push to GitHub
  // so edits & registrations from ANY device sync immediately for everyone + auto-email Entry Passes via Gmail!
  cloudApiUrl: "https://script.google.com/macros/s/AKfycbxh7Z28ohsJGpD0CyrZRKXou1pLs4WMvsHFzsV3uRAFyQBoSgqaZW41f2rc2nuqXTfP/exec",

  // Static fallback files inside this GitHub repository (used before cloudApiUrl is set).
  settingsDataUrl: "data/settings.json",
  excelDataUrl: "data/registrations.xlsx",
  excelFileName: "registrations.xlsx",

  // Default GitHub repository target for Edit Mode "Publish to GitHub"
  // (Organiser token is stored ONLY in browser localStorage — never committed to GitHub.)
  github: {
    owner: "elson1982",
    repo: "crazy_crawler",
    branch: "main",
    settingsPath: "data/settings.json",
    excelPath: "data/registrations.xlsx",
  },

  // Edit Mode Access Control (salted SHA-256 hash — default passcode: "CRAZY2027")
  // You can change your passcode anytime inside Edit Mode -> "🔒 Access".
  access: {
    passcodeHash: "6d0c8f703b273c3ed78e963ff905ea74cea8cb4d2735e7b69535e52821d8aa4b",
    hideEditButton: false,
  },

  // Entry Pass Email Delivery (configure inside Edit Mode -> "✉ Email" for automatic sending)
  // Supports free EmailJS (works directly on GitHub Pages) or a custom Webhook URL.
  email: {
    provider: "none", // "none" | "emailjs" | "webhook"
    fromName: "CRAZY CRAWLER",
    replyTo: "",
    emailjsServiceId: "",
    emailjsTemplateId: "",
    emailjsPublicKey: "",
    webhookUrl: "",
  },

  brand: {
    title: "CRAZY CRAWLER",
    subtitle: "RC CRAWLER · REGISTRATION",
    badgeUrl: "assets/logo.jpeg",
  },

  event: {
    id: "BORNEO-RC-SAFARI-2027",
    title: "BORNEO RC SAFARI",
    dateText: "30–31 Jan 2027",
    venue: "Kiulu, Sabah",
    deadlineText: "28 Jan 2027, 12:00 pm",
    status: "open", // "open" | "closed"
    bannerUrl: "assets/image.jpeg",
    bannerAlt: "Khai Thomas RC Garage event banner",

    // Team configuration: 1 = Solo driver, >1 = Team of N
    teamSize: 1,

    // Entry capacity
    maxSlots: 60,
    holdMinutes: 30,

    // Pricing & payment modes: "Both" | "QR" | "Cash" | "Free"
    currency: "RM",
    feeAmount: 50,
    paymentMode: "Both",
    paymentQrUrl: "assets/demo-qr.svg",
    paymentRecipient: "CRAZY CRAWLER ORGANISER",

    // Display options
    showRoster: true,
    nextStartNumber: 101,
    eventPdfUrl: "",
  },

  // Keep empty so only real registered drivers (from Excel workbook or new submissions) appear
  initialRoster: [],

  // Special Stages schedule
  stages: [
    { code: "SS1", gates: 10, timeLimitMin: 10 },
    { code: "SS2", gates: 10, timeLimitMin: 10 },
    { code: "SS3", gates: 10, timeLimitMin: 10 },
    { code: "SS4", gates: 10, timeLimitMin: 10 },
    { code: "SS5", gates: 10, timeLimitMin: 10 },
    { code: "SS6", gates: 10, timeLimitMin: 10 },
    { code: "SS7", gates: 10, timeLimitMin: 10 },
    { code: "SS8", gates: 10, timeLimitMin: 10 },
    { code: "SS9", gates: 10, timeLimitMin: 10 },
    { code: "SS10", gates: 10, timeLimitMin: 10 },
  ],

  // Live scoring & penalty settings (shared between index.html and rules.html)
  rules: {
    liveBanner: "LIVE EVENT SETTINGS · CLASSIC BS",
    scoringFormatName: "Classic BS",
    scoringFormatDesc:
      "Highest total points wins. Penalty values below are deducted from stage points.",
    penalties: [
      { type: "POLE / MARKER", value: "-15 pts / tap" },
      { type: "OUTRACK", value: "-5 pts / tap" },
      { type: "ROLL OVER", value: "-10 pts / tap" },
      { type: "STARTING BOX", value: "-20 pts / tap" },
    ],
    penaltyFootnote:
      "Live values from Main Control. Changes to saved settings appear here automatically; already recorded penalty taps keep their saved values.",
    howScoringWorks: [
      "FINISH: position points minus the recorded penalty deductions. The stage score cannot be lower than 21 points.",
      "DNF: fixed at 20 points.",
      "DNS: 0 points.",
      "Overall ranking: highest total points wins. Ties are decided by more FINISH results, then lower total raw time, then lower race number.",
    ],
    importantRules: [
      "Jump Gate is recorded as DNF.",
      "Penalty values apply consistently across all Special Stages (SS).",
      "Drivers must complete check-in and vehicle scrutineering before Stage SS1 begins.",
    ],
  },
};
