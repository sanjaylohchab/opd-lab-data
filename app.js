// ============================================================
// OPD LAB SAMPLE REGISTER v8 — FAST ENTRY EDITION
// New in v8: Stats at the very bottom of Monthly tab, bigger keypad
// without C/Prev, every save returns to S, undo reopens last list in edit mode.
// v7: App-only Advance Stats in Monthly tab (weekday pattern,
// date-wise graph, top 5 heavy days, month comparison, tube-wise load).
// Calculated from existing entries; exports and Firebase data unchanged.
// v6:
// 1. Entry Screen Order: Row 1 (S, E, H, P) | Row 2 (R, F, G, Clear)
//    (Excel, PDF, Monthly Table & Google Sheets stay 100% UNCHANGED!)
// 2. Auto-Hiding Top Header + Slim 1-Line Sticky Entry Bar
//    (Shows Firebase Live dot, NCI/OUT tag, List #, List Total & Day Total)
// 3. Native iOS-Style Docked Bottom Fast Keypad with Next -> & Save
//    (Only opens when typing; auto-scrolls all 7 boxes cleanly above keypad)
// 4. 1-Tap Switch between Fast App Keypad & Phone System Keyboard anytime!
// ============================================================

(function () {
  // ENTRY_ORDER: App UI fast entry order (S, E, H, P on Row 1; R, F, G on Row 2)
  const ENTRY_ORDER = ["S", "E", "H", "P", "R", "F", "G"];
  // DAILY_SHEET_ORDER: Kept identical to user's existing Daily Excel & Google Sheet!
  const DAILY_SHEET_ORDER = ["S", "E", "R", "P", "H", "F", "G"];
  // MONTHLY_ORDER: Kept identical to user's existing Monthly Excel, PDF & Google Sheet!
  const MONTHLY_ORDER = ["S", "E", "R", "F", "G", "H", "P"];

  const FIELD_META = {
    S: { label: "S • Serum", color: "#eab308", id: "inS" },
    E: { label: "E • EDTA", color: "#a855f7", id: "inE" },
    H: { label: "H • HbA1c", color: "#a855f7", id: "inH" },
    P: { label: "P • PT/INR", color: "#38bdf8", id: "inP" },
    R: { label: "R • Random Sugar", color: "#64748b", id: "inR" },
    F: { label: "F • Fasting Sugar", color: "#64748b", id: "inF" },
    G: { label: "G • PP Sugar", color: "#64748b", id: "inG" },
    patient: { label: "Total Patient", color: "#2563eb", id: "dayPatientInput" }
  };

  const MONTH_NAMES = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];
  const WEEKDAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

  const LS_DATA_KEYS = {
    nci: "opd_lab_days_v1",
    outreach: "opd_lab_days_outreach_v1"
  };
  const LS_SETTINGS_KEY = "opd_lab_settings_v4";
  const LS_LEGACY_SETTINGS_KEY = "opd_lab_settings_v1";

  const OPD_META = {
    nci: {
      label: "NCI OPD",
      shortTag: "NCI",
      icon: "🏥",
      themeColor: "#0f766e",
      defaultRoom: window.DEFAULT_LAB_ROOM || "opd-lab-register",
      defaultSuffix: "NCI OPD",
      defaultSheetUrl: window.DEFAULT_SHEET_WEBHOOK_URL || ""
    },
    outreach: {
      label: "OUTREACH OPD",
      shortTag: "OUT",
      icon: "🚐",
      themeColor: "#1d4ed8",
      defaultRoom: window.DEFAULT_OUTREACH_ROOM || "opd-lab-register-outreach",
      defaultSuffix: "OUTREACH OPD",
      defaultSheetUrl: window.DEFAULT_OUTREACH_SHEET_WEBHOOK_URL || ""
    }
  };

  // App State
  let stores = { nci: {}, outreach: {} };
  let activeOpd = "nci";

  let settings = {
    activeOpd: "nci",
    labName: "OPD Sample Register",
    firebaseConfigJson: "",
    exportIncludeEH: true,
    exportIncludeRFG: true,
    useCustomKeypad: true,
    opds: {
      nci: {
        registerSuffix: OPD_META.nci.defaultSuffix,
        roomId: OPD_META.nci.defaultRoom,
        sheetWebhookUrl: OPD_META.nci.defaultSheetUrl,
        autoSyncSheet: !!OPD_META.nci.defaultSheetUrl
      },
      outreach: {
        registerSuffix: OPD_META.outreach.defaultSuffix,
        roomId: OPD_META.outreach.defaultRoom,
        sheetWebhookUrl: OPD_META.outreach.defaultSheetUrl,
        autoSyncSheet: !!OPD_META.outreach.defaultSheetUrl
      }
    }
  };

  let currentDate = getTodayISO();
  let currentMonthYM = currentDate.slice(0, 7);
  let editingListId = null;
  let dailyListViewMode = "cards";
  let activeExportType = "pdf";
  let highestDayISO = null;
  let outreachDirty = false;
  let ptDebounce = null;
  let activeTabId = "tab-daily";
  let advanceRange = "month"; // month | 3m | all
  let advanceSelectedISO = null;
  let lastSavedList = null; // { opd, date, listId, name } for undo-into-edit
  let undoEditTimer = null;
  let kpBackHoldTimer = null;
  let kpBackHoldFired = false;

  // Custom Keypad State
  let keypadOpen = false;
  let activeKpField = null; // 'S'|'E'|'H'|'P'|'R'|'F'|'G'|'patient'|null

  // Firebase Handles
  let db = null;
  let firestoreUnsubs = { nci: null, outreach: null };
  let firebaseConnected = false;

  // ==================== HELPERS ====================
  function getActiveStore() { return stores[activeOpd]; }
  function getActiveOpdSettings() { return settings.opds[activeOpd]; }

  function getTodayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function parseISO(iso) {
    const [y, m, d] = iso.split("-").map(Number);
    return new Date(y, m - 1, d);
  }

  function formatDisplayDate(iso) {
    const [y, m, d] = iso.split("-").map(Number);
    return `${d}-${m}-${y}`;
  }

  function shiftDate(iso, deltaDays) {
    const dt = parseISO(iso);
    dt.setDate(dt.getDate() + deltaDays);
    const y = dt.getFullYear();
    const m = String(dt.getMonth() + 1).padStart(2, "0");
    const d = String(dt.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function shiftMonth(ym, deltaMonths) {
    const [y, m] = ym.split("-").map(Number);
    const dt = new Date(y, m - 1 + deltaMonths, 1);
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, "0")}`;
  }

  function getDaysInMonth(ym) {
    const [y, m] = ym.split("-").map(Number);
    return new Date(y, m, 0).getDate();
  }

  function getMonthTitle(ym) {
    const [y, m] = ym.split("-").map(Number);
    const suffix = (getActiveOpdSettings().registerSuffix || OPD_META[activeOpd].defaultSuffix).trim();
    return `${MONTH_NAMES[m - 1]} ${y}${suffix ? " " + suffix : ""}`;
  }

  function num(val) {
    const clean = String(val || "").replace(/[^0-9]/g, "");
    const n = parseInt(clean, 10);
    return isNaN(n) || n < 0 ? 0 : n;
  }

  function escapeHtml(str) {
    return String(str || "").replace(/[&<>"']/g, (ch) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    }[ch]));
  }

  let toastTimer = null;
  function showToast(msg) {
    const el = document.getElementById("toast");
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove("show"), 2300);
  }

  function getOrInitDay(iso, opdKey = activeOpd) {
    const st = stores[opdKey];
    if (st[iso]) return st[iso];
    const dt = parseISO(iso);
    const isSun = dt.getDay() === 0;
    return {
      date: iso,
      status: isSun ? "sunday" : "working",
      offLabel: isSun ? "Sunday" : "",
      patients: 0,
      lists: [],
      updatedAt: 0
    };
  }

  function computeDayTotals(dayObj) {
    const t = { S: 0, E: 0, R: 0, F: 0, G: 0, H: 0, P: 0 };
    if (dayObj && Array.isArray(dayObj.lists)) {
      dayObj.lists.forEach((lst) => {
        MONTHLY_ORDER.forEach((k) => {
          t[k] += num(lst[k]);
        });
      });
    }
    const vacutainer = t.S + t.E + t.R + t.F + t.G + t.H + t.P;
    const eh = t.E + t.H;
    const rfg = t.R + t.F + t.G;
    const patients = dayObj ? num(dayObj.patients) : 0;
    return { ...t, vacutainer, patients, eh, rfg };
  }

  // ==================== SLIM MINI-BAR VISIBILITY ====================
  function updateMiniStickyBar() {
    const bar = document.getElementById("miniStickyBar");
    const hdr = document.getElementById("appHeader");
    if (!bar || !hdr) return;

    const headerRect = hdr.getBoundingClientRect();
    const headerScrolledOut = headerRect.bottom <= 10;
    const shouldShow = (activeTabId === "tab-daily" && (headerScrolledOut || keypadOpen)) || headerScrolledOut;
    bar.classList.toggle("visible", shouldShow);
  }

  function refreshMiniBarNumbers() {
    const dayObj = getOrInitDay(currentDate);
    const totals = computeDayTotals(dayObj);
    const liveSum = ENTRY_ORDER.reduce((acc, k) => acc + num(document.getElementById("in" + k).value), 0);

    document.getElementById("miniOpdTag").textContent = OPD_META[activeOpd].shortTag;
    if (activeOpd === "outreach") {
      document.getElementById("miniListLabel").textContent = formatDisplayDate(currentDate);
      document.getElementById("miniListTotal").textContent = liveSum;
      document.getElementById("miniDayTotal").textContent = totals.vacutainer;
    } else {
      const badgeTxt = document.getElementById("formListBadge").textContent || "List #1";
      document.getElementById("miniListLabel").textContent = badgeTxt;
      document.getElementById("miniListTotal").textContent = liveSum;
      document.getElementById("miniDayTotal").textContent = totals.vacutainer;
    }
  }

  // ==================== FAST APP KEYPAD ENGINE ====================
  function applyKeypadInputAttributes() {
    const useCustom = settings.useCustomKeypad !== false;
    document.querySelectorAll(".kp-target").forEach((inp) => {
      if (useCustom) {
        inp.setAttribute("readonly", "readonly");
        inp.setAttribute("inputmode", "none");
      } else {
        inp.removeAttribute("readonly");
        inp.setAttribute("inputmode", "numeric");
      }
    });
    const chk = document.getElementById("setUseCustomKeypad");
    if (chk) chk.checked = useCustom;
  }

  function highlightActiveField(fieldKey) {
    document.querySelectorAll(".tube-field").forEach((box) => {
      box.classList.toggle("kp-active-box", box.dataset.fieldBox === fieldKey);
    });
    document.querySelectorAll(".kp-target").forEach((inp) => {
      inp.classList.toggle("kp-active-input", inp.dataset.kpField === fieldKey);
    });

    const meta = FIELD_META[fieldKey];
    if (meta) {
      const inp = document.getElementById(meta.id);
      const val = inp && inp.value ? inp.value : "0";
      document.getElementById("kpActiveLabel").textContent = `${meta.label} • ${val}`;
      document.getElementById("kpActiveDot").style.background = meta.color;
    }

    const nextBtn = document.getElementById("kpNextBtn");
    if (nextBtn) {
      const saveOnNext = fieldKey === "G" &&
        (activeOpd !== "outreach" || num(document.getElementById("dayPatientInput").value) > 0);
      nextBtn.textContent = saveOnNext ? (editingListId ? "✓ Update" : "✓ Save") : "Next →";
      nextBtn.classList.toggle("kp-next-save", saveOnNext);
    }

    const saveBtn = document.getElementById("kpSaveBtn");
    if (fieldKey === "patient") {
      saveBtn.textContent = "✓ Patient Save";
    } else if (activeOpd === "outreach") {
      saveBtn.textContent = "✓ Save Day";
    } else if (editingListId) {
      saveBtn.textContent = "✓ Update";
    } else {
      saveBtn.textContent = "✓ Save List";
    }
  }

  function scrollEntryCardAboveKeypad(fieldKey) {
    setTimeout(() => {
      if (fieldKey === "patient") {
        const box = document.getElementById("kpiPatientBox");
        if (box) box.scrollIntoView({ behavior: "smooth", block: "center" });
        return;
      }
      const card = document.getElementById("entryFormCard");
      if (!card) return;
      const rect = card.getBoundingClientRect();
      const targetTop = 48; // sits right below the 40px slim mini-bar!
      const delta = rect.top - targetTop;
      if (Math.abs(delta) > 12) {
        window.scrollBy({ top: delta, behavior: "smooth" });
      }
    }, 45);
  }

  function openFastKeypad(fieldKey) {
    if (settings.useCustomKeypad === false) return;
    activeKpField = fieldKey;
    keypadOpen = true;
    document.body.classList.add("keypad-open");
    const kp = document.getElementById("fastKeypad");
    kp.classList.add("open");
    kp.setAttribute("aria-hidden", "false");
    highlightActiveField(fieldKey);
    updateMiniStickyBar();
    scrollEntryCardAboveKeypad(fieldKey);
  }

  function closeFastKeypad() {
    keypadOpen = false;
    activeKpField = null;
    document.body.classList.remove("keypad-open");
    const kp = document.getElementById("fastKeypad");
    kp.classList.remove("open");
    kp.setAttribute("aria-hidden", "true");
    document.querySelectorAll(".tube-field").forEach((b) => b.classList.remove("kp-active-box"));
    document.querySelectorAll(".kp-target").forEach((i) => i.classList.remove("kp-active-input"));
    updateMiniStickyBar();
  }

  // After any save, the next list starts at S with entry ready.
  function readyForNextList() {
    if (settings.useCustomKeypad !== false) {
      openFastKeypad("S");
    } else {
      const inp = document.getElementById("inS");
      if (inp) inp.focus();
    }
  }

  function hideUndoEdit() {
    lastSavedList = null;
    if (undoEditTimer) { clearTimeout(undoEditTimer); undoEditTimer = null; }
    const btn = document.getElementById("btnUndoEdit");
    if (btn) btn.style.display = "none";
  }

  // Undo never deletes: it reopens the just-saved list in edit mode.
  function showUndoEdit(listId, name) {
    lastSavedList = { opd: activeOpd, date: currentDate, listId, name };
    const btn = document.getElementById("btnUndoEdit");
    if (!btn) return;
    btn.textContent = `↩ ${name} edit karo`;
    btn.style.display = "inline-flex";
    if (undoEditTimer) clearTimeout(undoEditTimer);
    undoEditTimer = setTimeout(hideUndoEdit, 12000);
  }

  function getActiveFieldInput() {
    if (!activeKpField || !FIELD_META[activeKpField]) return null;
    return document.getElementById(FIELD_META[activeKpField].id);
  }

  function triggerFieldValueChanged(fieldKey, valStr) {
    if (fieldKey === "patient") {
      schedulePatientSave(num(valStr));
      return;
    }
    if (activeOpd === "outreach") {
      outreachDirty = true;
      const savedTag = document.getElementById("outreachSavedTag");
      savedTag.textContent = "Unsaved";
      savedTag.className = "saved-tag unsaved";
      savedTag.style.display = "inline-block";
      document.getElementById("btnSaveList").textContent = "✓ Save Evening Entry";
    }
    updateLiveListTotal();
  }

  function handleKeypadPress(key) {
    if (!activeKpField) return;
    const inp = getActiveFieldInput();
    if (!inp) return;

    if (/^[0-9]$/.test(key)) {
      let cur = String(inp.value || "").replace(/[^0-9]/g, "");
      if (cur === "0") cur = "";
      if (cur.length >= 4) return;
      cur += key;
      inp.value = cur;
      if (!editingListId && activeKpField !== "patient") hideUndoEdit();
      triggerFieldValueChanged(activeKpField, cur);
      highlightActiveField(activeKpField);
      return;
    }

    if (key === "back") {
      let cur = String(inp.value || "").replace(/[^0-9]/g, "");
      cur = cur.slice(0, -1);
      inp.value = cur;
      triggerFieldValueChanged(activeKpField, cur);
      highlightActiveField(activeKpField);
      return;
    }

    if (key === "next") {
      if (activeKpField === "patient") {
        openFastKeypad("S");
        return;
      }
      const idx = ENTRY_ORDER.indexOf(activeKpField);
      if (idx >= 0 && idx < ENTRY_ORDER.length - 1) {
        activeKpField = ENTRY_ORDER[idx + 1];
        highlightActiveField(activeKpField);
      } else {
        // Last tube 'G': Next itself is Save, except Outreach still needs patients first.
        if (activeOpd === "outreach" && num(document.getElementById("dayPatientInput").value) === 0) {
          openFastKeypad("patient");
          showToast("Ab Total Patient daal kar Save karein");
        } else {
          saveCurrentList(true);
        }
      }
      return;
    }

    if (key === "save") {
      if (activeKpField === "patient") {
        savePatientImmediate(num(inp.value));
        showToast("Total Patient saved!");
        readyForNextList();
      } else {
        saveCurrentList(true);
      }
    }
  }

  // ==================== MISTAKE CHECK ENGINE ====================
  function getDayMistakes(dayObj, totals) {
    const issues = [];
    if (!dayObj || dayObj.status === "sunday" || dayObj.status === "off") return issues;

    if (totals.vacutainer > 0 && totals.patients === 0) {
      issues.push({
        severity: "warn",
        short: "Patient count missing",
        message: "⚠️ Total Patient abhi 0 hai — is din ke total patients bharna na bhoolein."
      });
    }
    if (totals.vacutainer > 0 && totals.patients > totals.vacutainer) {
      issues.push({
        severity: "severe",
        short: `Patient (${totals.patients}) > Tubes (${totals.vacutainer})`,
        message: `⚠️ Mistake Alert: Total Patient (${totals.patients}) Total Vacutainer (${totals.vacutainer}) se zyada hai — please numbers check karein!`
      });
    }
    if (totals.patients > 0 && totals.vacutainer === 0) {
      issues.push({
        severity: "warn",
        short: "Tube entry missing",
        message: `⚠️ Total Patient (${totals.patients}) dala hai, par abhi koi tube entry save nahi hui hai.`
      });
    }
    return issues;
  }

  // ==================== STORAGE & MIGRATION ====================
  function loadLocal() {
    try {
      const nciData = localStorage.getItem(LS_DATA_KEYS.nci);
      if (nciData) stores.nci = JSON.parse(nciData) || {};
      const outData = localStorage.getItem(LS_DATA_KEYS.outreach);
      if (outData) stores.outreach = JSON.parse(outData) || {};

      const savedV4 = localStorage.getItem(LS_SETTINGS_KEY);
      if (savedV4) {
        const parsed = JSON.parse(savedV4) || {};
        settings = {
          ...settings,
          ...parsed,
          opds: {
            nci: { ...settings.opds.nci, ...(parsed.opds && parsed.opds.nci ? parsed.opds.nci : {}) },
            outreach: { ...settings.opds.outreach, ...(parsed.opds && parsed.opds.outreach ? parsed.opds.outreach : {}) }
          }
        };
      } else {
        const legacy = localStorage.getItem(LS_LEGACY_SETTINGS_KEY);
        if (legacy) {
          const lp = JSON.parse(legacy) || {};
          if (lp.labName) settings.labName = lp.labName;
          if (lp.firebaseConfigJson) settings.firebaseConfigJson = lp.firebaseConfigJson;
          if (typeof lp.exportIncludeEH === "boolean") settings.exportIncludeEH = lp.exportIncludeEH;
          if (typeof lp.exportIncludeRFG === "boolean") settings.exportIncludeRFG = lp.exportIncludeRFG;
          if (lp.roomId) settings.opds.nci.roomId = lp.roomId;
          if (lp.sheetWebhookUrl) settings.opds.nci.sheetWebhookUrl = lp.sheetWebhookUrl;
          if (typeof lp.autoSyncSheet === "boolean") settings.opds.nci.autoSyncSheet = lp.autoSyncSheet;
        }
      }

      if (typeof settings.useCustomKeypad !== "boolean") {
        settings.useCustomKeypad = true;
      }

      if (!settings.opds.nci.sheetWebhookUrl && window.DEFAULT_SHEET_WEBHOOK_URL) {
        settings.opds.nci.sheetWebhookUrl = window.DEFAULT_SHEET_WEBHOOK_URL;
        settings.opds.nci.autoSyncSheet = true;
      }
      if (!settings.opds.outreach.sheetWebhookUrl && window.DEFAULT_OUTREACH_SHEET_WEBHOOK_URL) {
        settings.opds.outreach.sheetWebhookUrl = window.DEFAULT_OUTREACH_SHEET_WEBHOOK_URL;
        settings.opds.outreach.autoSyncSheet = true;
      }

      activeOpd = settings.activeOpd === "outreach" ? "outreach" : "nci";
    } catch (e) {
      console.error("Local load error:", e);
    }
  }

  function saveLocal() {
    try {
      localStorage.setItem(LS_DATA_KEYS.nci, JSON.stringify(stores.nci));
      localStorage.setItem(LS_DATA_KEYS.outreach, JSON.stringify(stores.outreach));
      settings.activeOpd = activeOpd;
      localStorage.setItem(LS_SETTINGS_KEY, JSON.stringify(settings));
    } catch (e) {
      console.error("Local save error:", e);
    }
  }

  // ==================== OPD SWITCHING ====================
  function applyOpdTheme() {
    const isOutreach = activeOpd === "outreach";
    document.body.classList.toggle("mode-nci", !isOutreach);
    document.body.classList.toggle("mode-outreach", isOutreach);
    document.getElementById("btnOpdNci").classList.toggle("active", !isOutreach);
    document.getElementById("btnOpdOutreach").classList.toggle("active", isOutreach);
    document.getElementById("brandIcon").textContent = OPD_META[activeOpd].icon;
    const meta = document.getElementById("themeColorMeta");
    if (meta) meta.setAttribute("content", OPD_META[activeOpd].themeColor);
  }

  function resetFormBoxes() {
    clearTimeout(ptDebounce);
    ENTRY_ORDER.forEach((k) => {
      const el = document.getElementById("in" + k);
      if (el) el.value = "";
    });
    updateLiveListTotal();
  }

  function switchOpd(newOpd) {
    if (newOpd !== "nci" && newOpd !== "outreach") return;
    if (newOpd === activeOpd) return;

    closeFastKeypad();
    resetFormBoxes();
    activeOpd = newOpd;
    editingListId = null;
    outreachDirty = false;
    saveLocal();
    applyOpdTheme();
    loadSettingsUI();
    renderDailyView();
    renderMonthlyView();
    showToast(`Switched to ${OPD_META[activeOpd].label}`);
  }

  // ==================== FIREBASE REAL-TIME SYNC ====================
  function updateSyncBadge(mode, label) {
    const mainDot = document.getElementById("mainSyncDot");
    const miniDot = document.getElementById("miniSyncDot");
    const txt = document.getElementById("syncStatusText");
    if (mainDot) mainDot.className = "dot " + mode;
    if (miniDot) miniDot.className = "dot " + mode;
    if (txt) txt.textContent = label;
  }

  function getEffectiveFirebaseConfig() {
    if (settings.firebaseConfigJson && settings.firebaseConfigJson.trim().startsWith("{")) {
      try {
        const parsed = JSON.parse(settings.firebaseConfigJson);
        if (parsed.apiKey && parsed.projectId) return parsed;
      } catch (e) {}
    }
    const cfg = window.APP_FIREBASE_CONFIG;
    if (cfg && cfg.apiKey && cfg.projectId) return cfg;
    return null;
  }

  function attachFirestoreListener(opdKey) {
    if (!db) return;
    if (firestoreUnsubs[opdKey]) {
      firestoreUnsubs[opdKey]();
      firestoreUnsubs[opdKey] = null;
    }
    const room = (settings.opds[opdKey].roomId || OPD_META[opdKey].defaultRoom).trim();
    firestoreUnsubs[opdKey] = db
      .collection("lab_rooms")
      .doc(room)
      .collection("days")
      .onSnapshot(
        (snap) => {
          snap.forEach((doc) => {
            const d = doc.data();
            if (d && d.date) {
              const localDay = stores[opdKey][d.date];
              if (!localDay || (d.updatedAt || 0) >= (localDay.updatedAt || 0)) {
                stores[opdKey][d.date] = d;
              }
            }
          });
          saveLocal();
          if (opdKey === activeOpd) {
            renderDailyView();
            renderMonthlyView();
          }
        },
        (err) => {
          console.error(`Firestore listen error (${opdKey}):`, err);
          updateSyncBadge("offline", "Firebase Rule / Network Issue");
        }
      );
  }

  function initFirebase() {
    const cfg = getEffectiveFirebaseConfig();
    if (!cfg || typeof firebase === "undefined") {
      firebaseConnected = false;
      updateSyncBadge("offline", "Local Mode (Offline Ready)");
      return;
    }

    try {
      if (!firebase.apps.length) {
        firebase.initializeApp(cfg);
      }
      db = firebase.firestore();
      firebaseConnected = true;
      updateSyncBadge("online", "Firebase Live Sync");

      attachFirestoreListener("nci");
      attachFirestoreListener("outreach");
    } catch (e) {
      console.error("Firebase init failed:", e);
      firebaseConnected = false;
      updateSyncBadge("offline", "Local Mode");
    }
  }

  async function persistDay(dayObj, triggerSheetAutoSync = false) {
    const opdKey = activeOpd;
    dayObj.updatedAt = Date.now();
    stores[opdKey][dayObj.date] = dayObj;
    saveLocal();

    if (firebaseConnected && db) {
      try {
        const room = (settings.opds[opdKey].roomId || OPD_META[opdKey].defaultRoom).trim();
        await db.collection("lab_rooms").doc(room).collection("days").doc(dayObj.date).set(dayObj);
      } catch (e) {
        console.error("Firestore save error:", e);
        showToast("Local saved (Cloud sync failed)");
      }
    }

    const opdSet = settings.opds[opdKey];
    if (triggerSheetAutoSync && opdSet.autoSyncSheet && opdSet.sheetWebhookUrl) {
      syncMonthToGoogleSheet(dayObj.date.slice(0, 7), true);
    }
  }

  function savePatientImmediate(val) {
    clearTimeout(ptDebounce);
    const dayObj = getOrInitDay(currentDate, activeOpd);
    dayObj.status = "working";
    dayObj.patients = val;
    persistDay(dayObj, true);
    renderDailyView();
    renderMonthlyView();
  }

  function schedulePatientSave(val) {
    clearTimeout(ptDebounce);
    const targetOpd = activeOpd;
    const targetDate = currentDate;
    ptDebounce = setTimeout(() => {
      if (activeOpd !== targetOpd || currentDate !== targetDate) return;
      const dayObj = getOrInitDay(targetDate, targetOpd);
      dayObj.status = "working";
      dayObj.patients = val;
      persistDay(dayObj, true);
      renderDailyView();
      renderMonthlyView();
    }, 350);
  }

  // ==================== DAILY VIEW RENDERING ====================
  function renderDailyView() {
    const dt = parseISO(currentDate);
    document.getElementById("dailyDateInput").value = currentDate;
    document.getElementById("dailyDateDisplay").textContent = formatDisplayDate(currentDate);
    document.getElementById("dailyWeekdayDisplay").textContent = WEEKDAYS[dt.getDay()];

    const dayObj = getOrInitDay(currentDate);

    document.querySelectorAll(".status-pill").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.status === dayObj.status);
    });

    const isOff = dayObj.status === "sunday" || dayObj.status === "off";
    document.getElementById("offDayBanner").style.display = isOff ? "block" : "none";
    document.getElementById("workingDayWorkspace").style.display = isOff ? "none" : "block";

    const alertEl = document.getElementById("dailyMistakeAlert");
    const ptBox = document.getElementById("kpiPatientBox");

    if (isOff) {
      alertEl.style.display = "none";
      closeFastKeypad();
      const lbl = dayObj.status === "sunday" ? "Sunday" : (dayObj.offLabel || "OFF");
      document.getElementById("offBannerTitle").textContent = lbl;
      document.getElementById("offBannerLabelText").textContent = lbl;
      document.getElementById("offLabelEditWrap").style.display = dayObj.status === "off" ? "flex" : "none";
      document.getElementById("customOffLabel").value = dayObj.offLabel || "OFF";
      refreshMiniBarNumbers();
      return;
    }

    const totals = computeDayTotals(dayObj);
    document.getElementById("dayTotalVac").textContent = totals.vacutainer;
    document.getElementById("dayTotalEH").textContent = totals.eh;
    document.getElementById("dayTotalRFG").textContent = totals.rfg;

    const ptInput = document.getElementById("dayPatientInput");
    if (document.activeElement !== ptInput && activeKpField !== "patient") {
      ptInput.value = dayObj.patients ? dayObj.patients : "";
    }

    MONTHLY_ORDER.forEach((k) => {
      document.getElementById("sum" + k).textContent = totals[k];
    });

    // Mistake Alert Check
    const mistakes = getDayMistakes(dayObj, totals);
    if (mistakes.length) {
      const hasSevere = mistakes.some((m) => m.severity === "severe");
      alertEl.className = "mistake-banner" + (hasSevere ? " mistake-severe" : "");
      alertEl.innerHTML = mistakes.map((m) => `<div>${escapeHtml(m.message)}</div>`).join("");
      alertEl.style.display = "block";
      ptBox.classList.add("warn-ring");
    } else {
      alertEl.style.display = "none";
      ptBox.classList.remove("warn-ring");
    }

    const nciListsSection = document.getElementById("nciListsSection");
    const clearOutreachBtn = document.getElementById("btnClearOutreachDay");
    const savedTag = document.getElementById("outreachSavedTag");

    if (activeOpd === "outreach") {
      nciListsSection.style.display = "none";
      document.getElementById("editingTag").style.display = "none";
      document.getElementById("btnCancelEdit").style.display = "none";
      document.getElementById("formListBadge").textContent = "Evening Count";
      document.getElementById("liveTotalLabel").textContent = "Day Total:";

      const hasSaved = totals.vacutainer > 0;
      clearOutreachBtn.style.display = hasSaved || dayObj.patients > 0 ? "inline-flex" : "none";

      if (!outreachDirty) {
        ENTRY_ORDER.forEach((k) => {
          const inp = document.getElementById("in" + k);
          if (document.activeElement !== inp && activeKpField !== k) {
            inp.value = totals[k] > 0 ? totals[k] : "";
          }
        });
        updateLiveListTotal();
      }

      if (outreachDirty) {
        savedTag.textContent = "Unsaved";
        savedTag.className = "saved-tag unsaved";
        savedTag.style.display = "inline-block";
        document.getElementById("btnSaveList").textContent = "✓ Save Evening Entry";
      } else if (hasSaved) {
        savedTag.textContent = "Saved ✓";
        savedTag.className = "saved-tag";
        savedTag.style.display = "inline-block";
        document.getElementById("btnSaveList").textContent = "✓ Update Evening Entry";
      } else {
        savedTag.style.display = "none";
        document.getElementById("btnSaveList").textContent = "✓ Save Evening Entry";
      }
      refreshMiniBarNumbers();
      return;
    }

    // NCI OPD MODE
    nciListsSection.style.display = "block";
    clearOutreachBtn.style.display = "none";
    savedTag.style.display = "none";
    document.getElementById("liveTotalLabel").textContent = "List Total:";

    const lists = dayObj.lists || [];
    document.getElementById("listCountBadge").textContent = lists.length;

    if (!editingListId) {
      const nextNum = lists.length + 1;
      document.getElementById("formListBadge").textContent = `List #${nextNum}`;
      document.getElementById("btnSaveList").textContent = `+ Save List #${nextNum}`;
      document.getElementById("editingTag").style.display = "none";
      document.getElementById("btnCancelEdit").style.display = "none";
    }

    refreshMiniBarNumbers();

    const emptyEl = document.getElementById("emptyListsState");
    const cardsEl = document.getElementById("listsCardContainer");
    const gridEl = document.getElementById("listsGridContainer");

    if (!lists.length) {
      emptyEl.style.display = "block";
      cardsEl.style.display = "none";
      gridEl.style.display = "none";
      return;
    }

    emptyEl.style.display = "none";
    if (dailyListViewMode === "cards") {
      cardsEl.style.display = "flex";
      gridEl.style.display = "none";
      renderListCards(lists);
    } else {
      cardsEl.style.display = "none";
      gridEl.style.display = "block";
      renderListGrid(lists, totals);
    }
  }

  function renderListCards(lists) {
    const container = document.getElementById("listsCardContainer");
    container.innerHTML = "";
    [...lists].reverse().forEach((lst, revIdx) => {
      const idx = lists.length - revIdx;
      const lstTotal = ENTRY_ORDER.reduce((acc, k) => acc + num(lst[k]), 0);
      const card = document.createElement("div");
      card.className = "saved-list-item";

      const numsHtml = ENTRY_ORDER.map((k) => {
        const v = num(lst[k]);
        return `<div class="mini-cell ${v === 0 ? "zero" : ""}"><span>${k}</span><b>${v}</b></div>`;
      }).join("");

      card.innerHTML = `
        <div class="saved-list-top">
          <span class="saved-list-title">${escapeHtml(lst.name || "List #" + idx)}</span>
          <span class="saved-list-total-pill">Total: ${lstTotal}</span>
        </div>
        <div class="saved-list-nums">${numsHtml}</div>
        <div class="saved-list-btns">
          <button class="btn-mini-edit" data-edit="${lst.id}">✎ Edit</button>
          <button class="btn-mini-del" data-del="${lst.id}">🗑 Delete</button>
        </div>
      `;
      container.appendChild(card);
    });

    container.querySelectorAll("[data-edit]").forEach((btn) => {
      btn.addEventListener("click", () => startEditList(btn.dataset.edit));
    });
    container.querySelectorAll("[data-del]").forEach((btn) => {
      btn.addEventListener("click", () => deleteList(btn.dataset.del));
    });
  }

  function renderListGrid(lists, totals) {
    const container = document.getElementById("listsGridContainer");
    let ths = `<th class="sticky-col">Tube</th>`;
    lists.forEach((_, i) => {
      ths += `<th>L${i + 1}</th>`;
    });
    ths += `<th>Total</th>`;

    let rows = "";
    DAILY_SHEET_ORDER.forEach((k) => {
      let tds = `<td class="sticky-col">${k}</td>`;
      lists.forEach((lst) => {
        const v = num(lst[k]);
        tds += `<td>${v === 0 ? "" : v}</td>`;
      });
      tds += `<td class="col-highlight">${totals[k]}</td>`;
      rows += `<tr>${tds}</tr>`;
    });

    let footTds = `<td class="sticky-col">Total</td>`;
    lists.forEach((lst) => {
      const lt = DAILY_SHEET_ORDER.reduce((a, k) => a + num(lst[k]), 0);
      footTds += `<td>${lt}</td>`;
    });
    footTds += `<td>${totals.vacutainer}</td>`;

    container.innerHTML = `
      <table class="daily-grid-table">
        <thead><tr>${ths}</tr></thead>
        <tbody>${rows}</tbody>
        <tfoot><tr>${footTds}</tr></tfoot>
      </table>
    `;
  }

  function updateLiveListTotal() {
    let sum = 0;
    ENTRY_ORDER.forEach((k) => {
      sum += num(document.getElementById("in" + k).value);
    });
    document.getElementById("liveListTotal").textContent = sum;
    refreshMiniBarNumbers();
  }

  function clearEntryForm() {
    ENTRY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = "";
    });
    editingListId = null;
    if (activeOpd === "outreach") {
      outreachDirty = true;
    }
    updateLiveListTotal();
    renderDailyView();
    readyForNextList();
  }

  function resetOutreachDay() {
    if (!confirm("Is date ka Outreach OPD data clear karna hai?")) return;
    closeFastKeypad();
    const dayObj = getOrInitDay(currentDate);
    dayObj.lists = [];
    dayObj.patients = 0;
    outreachDirty = false;
    ENTRY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = "";
    });
    updateLiveListTotal();
    persistDay(dayObj, true);
    renderDailyView();
    renderMonthlyView();
    showToast("Day entry cleared");
  }

  function startEditList(listId) {
    hideUndoEdit();
    const dayObj = getOrInitDay(currentDate);
    const idx = dayObj.lists.findIndex((x) => x.id === listId);
    if (idx === -1) return;
    const lst = dayObj.lists[idx];
    editingListId = listId;

    ENTRY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = num(lst[k]) || "";
    });
    updateLiveListTotal();
    document.getElementById("formListBadge").textContent = lst.name || `List #${idx + 1}`;
    document.getElementById("btnSaveList").textContent = `✓ Update List #${idx + 1}`;
    document.getElementById("editingTag").style.display = "inline-block";
    document.getElementById("btnCancelEdit").style.display = "inline-flex";
    refreshMiniBarNumbers();

    if (settings.useCustomKeypad !== false) {
      openFastKeypad("S");
    } else {
      document.getElementById("entryFormCard").scrollIntoView({ behavior: "smooth", block: "start" });
      document.getElementById("inS").focus();
    }
  }

  function deleteList(listId) {
    if (!confirm("Is list ko delete karna hai?")) return;
    const dayObj = getOrInitDay(currentDate);
    dayObj.lists = dayObj.lists.filter((x) => x.id !== listId);
    dayObj.lists.forEach((l, i) => {
      if (!l.name || l.name.startsWith("List #")) {
        l.name = `List #${i + 1}`;
      }
    });
    if (editingListId === listId) editingListId = null;
    if (lastSavedList && lastSavedList.listId === listId) hideUndoEdit();
    persistDay(dayObj, true);
    renderDailyView();
    renderMonthlyView();
    showToast("List deleted");
  }

  function saveCurrentList(fromKeypad = false) {
    const vals = {};
    let total = 0;
    ENTRY_ORDER.forEach((k) => {
      vals[k] = num(document.getElementById("in" + k).value);
      total += vals[k];
    });

    const dayObj = getOrInitDay(currentDate);
    dayObj.status = "working";
    const ptVal = num(document.getElementById("dayPatientInput").value);
    if (ptVal > 0 || activeOpd === "outreach") {
      dayObj.patients = ptVal;
    }

    if (activeOpd === "outreach") {
      if (total === 0 && dayObj.patients === 0) {
        showToast("Kam se kam 1 number daalein");
        return;
      }
      dayObj.lists = total > 0
        ? [{ id: "outreach_daily", name: "Evening Count", ...vals, ts: Date.now() }]
        : [];
      outreachDirty = false;
      persistDay(dayObj, true);
      closeFastKeypad();
      renderDailyView();
      renderMonthlyView();
      showToast(`Outreach saved (${total} tubes)`);
      return;
    }

    // NCI OPD Multi-List Save
    if (total === 0) {
      showToast("Kam se kam 1 tube number daalein");
      return;
    }
    if (!Array.isArray(dayObj.lists)) dayObj.lists = [];

    let savedListId = null;
    let savedListName = "";
    if (editingListId) {
      const idx = dayObj.lists.findIndex((x) => x.id === editingListId);
      if (idx !== -1) {
        dayObj.lists[idx] = { ...dayObj.lists[idx], ...vals };
        savedListId = dayObj.lists[idx].id;
        savedListName = dayObj.lists[idx].name || `List #${idx + 1}`;
      }
      showToast("List updated!");
    } else {
      const nextIdx = dayObj.lists.length + 1;
      savedListId = "lst_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
      savedListName = `List #${nextIdx}`;
      dayObj.lists.push({
        id: savedListId,
        name: savedListName,
        ...vals,
        ts: Date.now()
      });
      showToast(`List #${nextIdx} saved (${total} tubes)`);
    }

    editingListId = null;
    ENTRY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = "";
    });
    updateLiveListTotal();
    persistDay(dayObj, true);
    renderDailyView();
    renderMonthlyView();

    // Ready instantly for the next list, whichever Save button was used.
    if (savedListId) showUndoEdit(savedListId, savedListName);
    readyForNextList();
  }

  // ==================== MONTHLY VIEW RENDERING ====================
  function buildMonthDataset(ym) {
    const [year, month] = ym.split("-").map(Number);
    const totalDays = getDaysInMonth(ym);
    const rows = [];
    const grand = {
      S: 0, E: 0, R: 0, F: 0, G: 0, H: 0, P: 0,
      vacutainer: 0, patients: 0, eh: 0, rfg: 0,
      workingDays: 0
    };

    let highestRow = null;
    let lastFilledDayNum = 0;

    for (let d = 1; d <= totalDays; d++) {
      const iso = `${year}-${String(month).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
      const dayObj = getOrInitDay(iso);
      const t = computeDayTotals(dayObj);
      const hasData = t.vacutainer > 0 || t.patients > 0;

      if (dayObj.status === "sunday" && !hasData) {
        rows.push({ iso, dayNum: d, dateLabel: `${d}-${month}-${year}`, type: "sunday", label: "Sunday", mistakes: [] });
      } else if (dayObj.status === "off" && !hasData) {
        rows.push({ iso, dayNum: d, dateLabel: `${d}-${month}-${year}`, type: "off", label: dayObj.offLabel || "OFF", mistakes: [] });
      } else {
        const mistakes = getDayMistakes(dayObj, t);
        const rowItem = {
          iso,
          dayNum: d,
          dateLabel: `${d}-${month}-${year}`,
          type: "working",
          hasData,
          mistakes,
          ...t
        };
        rows.push(rowItem);

        if (hasData) {
          grand.workingDays++;
          lastFilledDayNum = d;
          if (
            !highestRow ||
            t.vacutainer > highestRow.vacutainer ||
            (t.vacutainer === highestRow.vacutainer && t.patients > highestRow.patients)
          ) {
            highestRow = rowItem;
          }
        }
        MONTHLY_ORDER.forEach((k) => (grand[k] += t[k]));
        grand.vacutainer += t.vacutainer;
        grand.patients += t.patients;
        grand.eh += t.eh;
        grand.rfg += t.rfg;
      }
    }

    const monthAlerts = [];
    rows.forEach((r) => {
      if (r.type === "working") {
        if (r.mistakes && r.mistakes.length) {
          r.mistakes.forEach((m) => {
            monthAlerts.push({
              iso: r.iso,
              dateLabel: r.dateLabel,
              severity: m.severity,
              text: `${r.dateLabel}: ${m.short}`
            });
          });
        } else if (!r.hasData && lastFilledDayNum > 0 && r.dayNum < lastFilledDayNum) {
          monthAlerts.push({
            iso: r.iso,
            dateLabel: r.dateLabel,
            severity: "warn",
            text: `${r.dateLabel}: Blank (Data ya OFF?)`
          });
        }
      }
    });

    const avgPatients = grand.workingDays > 0 ? Math.round(grand.patients / grand.workingDays) : 0;
    const avgVacutainers = grand.workingDays > 0 ? Math.round(grand.vacutainer / grand.workingDays) : 0;

    return {
      title: getMonthTitle(ym),
      ym,
      rows,
      grand,
      personalStats: { avgPatients, avgVacutainers, highestRow },
      monthAlerts
    };
  }

  // ==================== ADVANCE STATS (APP-ONLY, READ-ONLY) ====================
  // Calculated on the phone from existing date-wise entries.
  // No new stored data, no extra Firebase reads/writes, never exported.
  function advFmt1(v) {
    if (v === null || v === undefined || !isFinite(v)) return "—";
    const r = Math.round(v * 10) / 10;
    return Number.isInteger(r) ? String(r) : r.toFixed(1);
  }

  function advPctChange(cur, prev) {
    if (!prev) return null;
    return ((cur - prev) / prev) * 100;
  }

  function advPctHtml(cur, prev) {
    const pct = advPctChange(cur, prev);
    if (pct === null) return '<span class="adv-pct adv-pct-na">—</span>';
    const cls = pct > 0.05 ? "adv-pct-up" : pct < -0.05 ? "adv-pct-down" : "adv-pct-flat";
    const arrow = pct > 0.05 ? "▲" : pct < -0.05 ? "▼" : "•";
    const sign = pct > 0.05 ? "+" : "";
    return `<span class="adv-pct ${cls}">${arrow} ${sign}${advFmt1(pct)}%</span>`;
  }

  function advDayRecord(iso) {
    const stored = getActiveStore()[iso] || null;
    const dayObj = stored || getOrInitDay(iso);
    const t = computeDayTotals(dayObj);
    const dt = parseISO(iso);
    return {
      iso,
      ym: iso.slice(0, 7),
      dayNum: dt.getDate(),
      weekday: dt.getDay(),
      status: dayObj.status || (dt.getDay() === 0 ? "sunday" : "working"),
      offLabel: dayObj.offLabel || "",
      hasData: t.vacutainer > 0 || t.patients > 0,
      ...t
    };
  }

  // Entered days only: Sunday / OFF / blank dates carry no data and are excluded.
  // A Sunday or OFF date with data entered counts, matching the monthly totals.
  function advEnteredDays(ymFrom, ymTo) {
    return Object.keys(getActiveStore())
      .filter((iso) => /^\d{4}-\d{2}-\d{2}$/.test(iso))
      .filter((iso) => {
        const ym = iso.slice(0, 7);
        return (!ymFrom || ym >= ymFrom) && (!ymTo || ym <= ymTo);
      })
      .map(advDayRecord)
      .filter((d) => d.hasData)
      .sort((a, b) => (a.iso < b.iso ? -1 : a.iso > b.iso ? 1 : 0));
  }

  function advSummarize(days) {
    const s = {
      days: days.length,
      patients: 0, vacutainer: 0, eh: 0, rfg: 0,
      patientDays: 0, tubeDays: 0, completeDays: 0, incompleteDays: 0,
      completePatients: 0, completeTubes: 0,
      tubes: { S: 0, E: 0, R: 0, F: 0, G: 0, H: 0, P: 0 }
    };
    days.forEach((d) => {
      s.patients += d.patients;
      s.vacutainer += d.vacutainer;
      s.eh += d.eh;
      s.rfg += d.rfg;
      MONTHLY_ORDER.forEach((k) => { s.tubes[k] += d[k]; });
      if (d.patients > 0) s.patientDays++;
      if (d.vacutainer > 0) s.tubeDays++;
      if (d.patients > 0 && d.vacutainer > 0) {
        s.completeDays++;
        s.completePatients += d.patients;
        s.completeTubes += d.vacutainer;
      } else {
        s.incompleteDays++;
      }
    });
    s.avgPatients = s.patientDays ? s.patients / s.patientDays : null;
    s.avgTubes = s.tubeDays ? s.vacutainer / s.tubeDays : null;
    s.tubesPerPatient = s.completePatients ? s.completeTubes / s.completePatients : null;
    return s;
  }

  function buildAdvanceStats() {
    const ymTo = currentMonthYM;
    const ymFrom = advanceRange === "month" ? ymTo
      : advanceRange === "3m" ? shiftMonth(ymTo, -2)
      : null;
    const rangeDays = advEnteredDays(ymFrom, ymTo);
    const summary = advSummarize(rangeDays);

    // Weekday pattern (Monday..Saturday, Sunday only when it has data)
    const weekdayOrder = [1, 2, 3, 4, 5, 6];
    if (rangeDays.some((d) => d.weekday === 0)) weekdayOrder.push(0);
    const weekdays = weekdayOrder.map((wd) => {
      const days = rangeDays.filter((d) => d.weekday === wd);
      const s = advSummarize(days);
      return { weekday: wd, name: WEEKDAYS[wd], days: days.length, avgPatients: s.avgPatients, avgTubes: s.avgTubes };
    });
    let heaviestWeekday = null;
    weekdays.forEach((w) => {
      if (w.avgTubes === null) return;
      if (!heaviestWeekday || w.avgTubes > heaviestWeekday.avgTubes ||
          (w.avgTubes === heaviestWeekday.avgTubes && (w.avgPatients || 0) > (heaviestWeekday.avgPatients || 0))) {
        heaviestWeekday = w;
      }
    });

    // Top 5 heavy days + lightest entered working day (tubes must be entered)
    const tubeDays = rangeDays.filter((d) => d.vacutainer > 0);
    const topDays = [...tubeDays]
      .sort((a, b) => b.vacutainer - a.vacutainer || b.patients - a.patients || (a.iso < b.iso ? -1 : 1))
      .slice(0, 5);
    const lightestDay = tubeDays.length
      ? [...tubeDays].sort((a, b) => a.vacutainer - b.vacutainer || a.patients - b.patients || (a.iso < b.iso ? -1 : 1))[0]
      : null;

    // Fair month comparison: selected month vs previous month up to the same date number.
    const curMonthDays = advEnteredDays(ymTo, ymTo);
    const cutoffDay = curMonthDays.length ? Math.max(...curMonthDays.map((d) => d.dayNum)) : 0;
    const prevYM = shiftMonth(ymTo, -1);
    const prevCutoff = Math.min(cutoffDay, getDaysInMonth(prevYM));
    const curCutoffDays = curMonthDays.filter((d) => d.dayNum <= cutoffDay);
    const prevCutoffDays = cutoffDay
      ? advEnteredDays(prevYM, prevYM).filter((d) => d.dayNum <= prevCutoff)
      : [];
    const curCompare = advSummarize(curCutoffDays);
    const prevCompare = advSummarize(prevCutoffDays);

    // Tube-wise load for the range; growth is this month vs previous month (same date number).
    const tubes = MONTHLY_ORDER.map((k) => {
      const total = summary.tubes[k];
      return {
        key: k,
        name: { S: "Serum", E: "EDTA", R: "Random", F: "Fasting", G: "PP", H: "HbA1c", P: "PT/INR" }[k],
        total,
        share: summary.vacutainer ? (total / summary.vacutainer) * 100 : null,
        avgPerDay: summary.tubeDays ? total / summary.tubeDays : null,
        curMonth: curCompare.tubes[k],
        prevMonth: prevCompare.tubes[k],
        growth: advPctChange(curCompare.tubes[k], prevCompare.tubes[k])
      };
    });
    let fastestTube = null;
    tubes.forEach((t) => {
      if (t.growth === null || t.growth <= 0 || t.curMonth === 0) return;
      if (!fastestTube || t.growth > fastestTube.growth) fastestTube = t;
    });

    // Month-end estimate from this month's daily averages.
    const monthSummary = advSummarize(curMonthDays);

    // Graph rows: every calendar date of the selected month.
    const totalDays = getDaysInMonth(ymTo);
    const graphRows = [];
    for (let d = 1; d <= totalDays; d++) {
      graphRows.push(advDayRecord(`${ymTo}-${String(d).padStart(2, "0")}`));
    }

    const expectedWorkingDays = graphRows.filter((d) => d.hasData || d.status === "working").length;
    const monthEndEstimate = {
      expectedWorkingDays,
      patients: monthSummary.avgPatients === null ? null : monthSummary.avgPatients * expectedWorkingDays,
      tubes: monthSummary.avgTubes === null ? null : monthSummary.avgTubes * expectedWorkingDays
    };

    return {
      ymFrom, ymTo, prevYM, cutoffDay, prevCutoff, monthEndEstimate,
      rangeDays, summary, weekdays, heaviestWeekday,
      topDays, lightestDay, curCompare, prevCompare,
      tubes, fastestTube, graphRows
    };
  }

  function advRangeLabel(stats) {
    const monthName = (ym) => {
      const [y, m] = ym.split("-").map(Number);
      return `${MONTH_NAMES[m - 1]} ${y}`;
    };
    if (advanceRange === "month") return monthName(stats.ymTo);
    if (advanceRange === "3m") return `${monthName(stats.ymFrom)} – ${monthName(stats.ymTo)}`;
    return `${monthName(stats.ymTo)} tak ka saara data`;
  }

  function renderAdvanceStats() {
    const card = document.getElementById("advanceStatsCard");
    if (!card) return;
    const stats = buildAdvanceStats();
    const s = stats.summary;

    document.getElementById("advOpdLabel").textContent = OPD_META[activeOpd].label;
    card.querySelectorAll("[data-adv-range]").forEach((btn) => {
      btn.classList.toggle("active", btn.dataset.advRange === advanceRange);
    });

    const notes = [`${advRangeLabel(stats)} • ${s.days} entered working day${s.days === 1 ? "" : "s"}`];
    if (s.days > 0 && s.days < 3) notes.push("abhi data kam hai, pattern pakka nahi");
    if (s.incompleteDays > 0) notes.push(`${s.incompleteDays} din incomplete (patient ya sample missing)`);
    document.getElementById("advNote").textContent = notes.join(" • ");

    const peak = stats.topDays[0] || null;
    const peakRatio = peak && peak.patients > 0 ? peak.vacutainer / peak.patients : null;
    document.getElementById("advSummary").innerHTML = `
      <div class="adv-tile"><span>Working Days</span><strong>${s.days}</strong><small>entered</small></div>
      <div class="adv-tile"><span>Tubes / Patient</span><strong>${advFmt1(s.tubesPerPatient)}</strong><small>${s.completeDays} complete din</small></div>
      <div class="adv-tile"><span>Heavy Day Ratio</span><strong>${advFmt1(peakRatio)}</strong><small>${peak ? formatDisplayDate(peak.iso) : "data nahi"}</small></div>`;

    // Weekday pattern
    const maxAvgTubes = Math.max(0, ...stats.weekdays.map((w) => w.avgTubes || 0));
    document.getElementById("advWeekday").innerHTML = s.days === 0
      ? '<div class="adv-empty">Is range mein abhi koi entry nahi hai.</div>'
      : stats.weekdays.map((w) => `
        <div class="adv-week-row${stats.heaviestWeekday && w.weekday === stats.heaviestWeekday.weekday ? " adv-week-heavy" : ""}">
          <span class="adv-week-name">${w.name.slice(0, 3)}${stats.heaviestWeekday && w.weekday === stats.heaviestWeekday.weekday ? " 🏆" : ""}</span>
          <span class="adv-bar-track"><span class="adv-bar-fill" style="width:${maxAvgTubes && w.avgTubes ? Math.max(4, (w.avgTubes / maxAvgTubes) * 100) : 0}%"></span></span>
          <span class="adv-week-nums">${w.days ? `${advFmt1(w.avgPatients)} Pt • ${advFmt1(w.avgTubes)} Tubes` : "—"}<small>${w.days} din</small></span>
        </div>`).join("");

    // Date-wise graph (plain SVG, no library)
    if (!advanceSelectedISO || advanceSelectedISO.slice(0, 7) !== currentMonthYM) {
      const entered = stats.graphRows.filter((d) => d.hasData);
      const heaviest = entered.length
        ? [...entered].sort((a, b) => b.vacutainer - a.vacutainer || b.patients - a.patients)[0]
        : null;
      advanceSelectedISO = heaviest ? heaviest.iso : null;
    }
    const W = 340, H = 158, plotX = 30, plotW = W - plotX - 6, plotY = 14, plotH = 108;
    const maxVal = Math.max(1, ...stats.graphRows.map((d) => Math.max(d.vacutainer, d.patients)));
    const slot = plotW / stats.graphRows.length;
    const yFor = (v) => plotY + plotH - (v / maxVal) * plotH;
    let svg = `<svg class="adv-graph" viewBox="0 0 ${W} ${H}" role="img" aria-label="Date-wise patient and sample graph">`;
    [0, 0.5, 1].forEach((f) => {
      const y = yFor(maxVal * f);
      svg += `<line x1="${plotX}" y1="${y}" x2="${plotX + plotW}" y2="${y}" class="adv-grid-line"></line>`;
      svg += `<text x="${plotX - 4}" y="${y + 3}" text-anchor="end" class="adv-axis-text">${Math.round(maxVal * f)}</text>`;
    });
    stats.graphRows.forEach((d, i) => {
      const x = plotX + i * slot;
      const barW = Math.max(2, slot * 0.62);
      const barX = x + (slot - barW) / 2;
      if (d.vacutainer > 0) {
        svg += `<rect x="${barX.toFixed(1)}" y="${yFor(d.vacutainer).toFixed(1)}" width="${barW.toFixed(1)}" height="${(plotY + plotH - yFor(d.vacutainer)).toFixed(1)}" rx="1.5" class="adv-bar${d.iso === advanceSelectedISO ? " adv-bar-selected" : ""}"></rect>`;
      }
      if ([1, 5, 10, 15, 20, 25, stats.graphRows.length].includes(d.dayNum)) {
        svg += `<text x="${(x + slot / 2).toFixed(1)}" y="${plotY + plotH + 16}" text-anchor="middle" class="adv-axis-text">${d.dayNum}</text>`;
      }
    });
    const ptPoints = stats.graphRows
      .map((d, i) => ({ d, x: plotX + i * slot + slot / 2 }))
      .filter((p) => p.d.patients > 0);
    if (ptPoints.length > 1) {
      svg += `<polyline points="${ptPoints.map((p) => `${p.x.toFixed(1)},${yFor(p.d.patients).toFixed(1)}`).join(" ")}" class="adv-pt-line"></polyline>`;
    }
    ptPoints.forEach((p) => {
      svg += `<circle cx="${p.x.toFixed(1)}" cy="${yFor(p.d.patients).toFixed(1)}" r="2.4" class="adv-pt-dot"></circle>`;
    });
    stats.graphRows.forEach((d, i) => {
      svg += `<rect x="${(plotX + i * slot).toFixed(1)}" y="${plotY}" width="${slot.toFixed(1)}" height="${plotH + 8}" fill="transparent" data-graph-iso="${d.iso}"></rect>`;
    });
    svg += "</svg>";
    document.getElementById("advGraph").innerHTML = svg;

    const sel = advanceSelectedISO ? advDayRecord(advanceSelectedISO) : null;
    document.getElementById("advGraphDetail").innerHTML = sel
      ? `<div class="adv-graph-detail">
           <span><strong>${formatDisplayDate(sel.iso)}</strong> (${WEEKDAYS[sel.weekday]}) • ${sel.patients} Patient • ${sel.vacutainer} Sample${sel.hasData ? "" : ` • ${escapeHtml(sel.status === "off" ? (sel.offLabel || "OFF") : sel.status === "sunday" ? "Sunday" : "Blank")}`}</span>
           <button type="button" class="adv-open-btn" data-open-iso="${sel.iso}">Din kholo</button>
         </div>`
      : '<div class="adv-empty">Is mahine abhi koi entry nahi hai.</div>';

    // Top 5 + lightest
    const dayRow = (d, rank) => `
      <button type="button" class="adv-day-row" data-open-iso="${d.iso}">
        <span class="adv-rank">${rank}</span>
        <span class="adv-day-main"><strong>${formatDisplayDate(d.iso)}</strong><small>${WEEKDAYS[d.weekday]}</small></span>
        <span class="adv-day-nums">${d.patients} Pt • ${d.vacutainer} Tubes<small>${d.patients > 0 ? advFmt1(d.vacutainer / d.patients) + " tubes/patient" : "patient missing"}</small></span>
      </button>`;
    document.getElementById("advTopDays").innerHTML = stats.topDays.length
      ? stats.topDays.map((d, i) => dayRow(d, i + 1)).join("")
      : '<div class="adv-empty">Sample wali entry abhi nahi hai.</div>';
    document.getElementById("advLightest").innerHTML = stats.lightestDay
      ? `<div class="adv-lightest"><span>🌿 Sabse halka working day</span>${dayRow(stats.lightestDay, "•")}</div>`
      : "";

    // Previous-month comparison
    const cur = stats.curCompare, prev = stats.prevCompare;
    const compareTile = (label, curVal, prevVal, fmt) => `
      <div class="adv-compare-tile">
        <span>${label}</span>
        <strong>${fmt(curVal)}</strong>
        <small>pichhla: ${fmt(prevVal)}</small>
        ${advPctHtml(curVal || 0, prevVal || 0)}
      </div>`;
    document.getElementById("advCompare").innerHTML = stats.cutoffDay === 0
      ? '<div class="adv-empty">Is mahine entry hogi tabhi compare hoga.</div>'
      : `<div class="adv-compare-note">Is mahina ${stats.cutoffDay} date tak (${cur.days} din) vs pichhla mahina ${stats.prevCutoff} date tak (${prev.days} din)</div>
         <div class="adv-compare-grid">
           ${compareTile("Total Patient", cur.patients, prev.patients, (v) => String(v))}
           ${compareTile("Total Sample", cur.vacutainer, prev.vacutainer, (v) => String(v))}
           ${compareTile("Avg Patient / Din", cur.avgPatients, prev.avgPatients, advFmt1)}
           ${compareTile("Avg Sample / Din", cur.avgTubes, prev.avgTubes, advFmt1)}
         </div>
         <div class="adv-estimate">
           <span>Mahine ke end ka andaz (${stats.monthEndEstimate.expectedWorkingDays} working din)</span>
           <strong>${stats.monthEndEstimate.patients === null ? "—" : Math.round(stats.monthEndEstimate.patients)} Patient • ${stats.monthEndEstimate.tubes === null ? "—" : Math.round(stats.monthEndEstimate.tubes)} Sample</strong>
           <small>Roz ke average se andaz hai, chhutti badlegi to andaz bhi badlega</small>
         </div>`;

    // Tube-wise load
    document.getElementById("advTubes").innerHTML = s.vacutainer === 0
      ? '<div class="adv-empty">Is range mein sample entry abhi nahi hai.</div>'
      : stats.tubes.map((t) => `
        <div class="adv-tube-row${stats.fastestTube && t.key === stats.fastestTube.key ? " adv-tube-fast" : ""}">
          <span class="adv-tube-name"><strong>${t.key}</strong><small>${escapeHtml(t.name)}${stats.fastestTube && t.key === stats.fastestTube.key ? " 🚀" : ""}</small></span>
          <span class="adv-bar-track"><span class="adv-bar-fill adv-bar-tube" style="width:${t.share ? Math.max(3, t.share) : 0}%"></span></span>
          <span class="adv-tube-nums">${t.total} • ${advFmt1(t.share)}%<small>${advFmt1(t.avgPerDay)}/din</small></span>
          ${advPctHtml(t.curMonth, t.prevMonth)}
        </div>`).join("");
    document.getElementById("advTubeSummary").textContent = s.vacutainer
      ? `E+H: ${s.eh} (${advFmt1((s.eh / s.vacutainer) * 100)}%) • R+F+G: ${s.rfg} (${advFmt1((s.rfg / s.vacutainer) * 100)}%) • Badlav is mahina vs pichhla mahina, utni hi date tak`
      : "";
  }

  function renderMonthlyView() {
    const data = buildMonthDataset(currentMonthYM);
    document.getElementById("monthlyTitleDisplay").textContent = data.title;
    document.getElementById("monthlyWorkingDaysInfo").textContent = `${data.grand.workingDays} Working Days Entered`;

    document.getElementById("mTotalVac").textContent = data.grand.vacutainer;
    document.getElementById("mTotalPt").textContent = data.grand.patients;
    document.getElementById("mTotalEH").textContent = data.grand.eh;
    document.getElementById("mTotalRFG").textContent = data.grand.rfg;

    const ps = data.personalStats;
    document.getElementById("statAvgPt").textContent = data.grand.workingDays > 0 ? ps.avgPatients : "—";
    document.getElementById("statAvgVac").textContent = data.grand.workingDays > 0 ? ps.avgVacutainers : "—";
    if (ps.highestRow) {
      highestDayISO = ps.highestRow.iso;
      document.getElementById("statHighDate").textContent = ps.highestRow.dateLabel;
      document.getElementById("statHighMeta").textContent = `${ps.highestRow.patients} Pt • ${ps.highestRow.vacutainer} Tubes`;
    } else {
      highestDayISO = null;
      document.getElementById("statHighDate").textContent = "—";
      document.getElementById("statHighMeta").textContent = "No data yet";
    }

    renderAdvanceStats();

    const alertsCard = document.getElementById("monthlyAlertsCard");
    const alertsList = document.getElementById("monthlyAlertsList");
    if (data.monthAlerts.length) {
      document.getElementById("monthlyAlertCount").textContent = data.monthAlerts.length;
      alertsList.innerHTML = "";
      data.monthAlerts.forEach((a) => {
        const chip = document.createElement("button");
        chip.type = "button";
        chip.className = "alert-chip" + (a.severity === "severe" ? " severe" : "");
        chip.textContent = a.text + " →";
        chip.addEventListener("click", () => {
          currentDate = a.iso;
          outreachDirty = false;
          switchTab("tab-daily");
          renderDailyView();
        });
        alertsList.appendChild(chip);
      });
      alertsCard.style.display = "block";
    } else {
      alertsCard.style.display = "none";
    }

    const alertIsoSet = new Set(data.monthAlerts.map((a) => a.iso));
    const tbody = document.getElementById("monthlyTableBody");
    tbody.innerHTML = "";

    data.rows.forEach((r) => {
      const tr = document.createElement("tr");
      tr.classList.add("clickable-row");
      if (r.type === "sunday") {
        tr.classList.add("row-sunday");
        tr.innerHTML = `<td class="sticky-col">${r.dateLabel}</td><td colspan="11" class="off-merged-cell"><span class="off-sticky-label">${escapeHtml(r.label)}</span></td>`;
      } else if (r.type === "off") {
        tr.classList.add("row-off");
        tr.innerHTML = `<td class="sticky-col">${r.dateLabel}</td><td colspan="11" class="off-merged-cell"><span class="off-sticky-label">${escapeHtml(r.label)}</span></td>`;
      } else {
        const showVal = (v) => (r.hasData ? v : "");
        const warnMark = alertIsoSet.has(r.iso) ? `<span class="warn-dot">⚠️</span>` : "";
        tr.innerHTML = `
          <td class="sticky-col">${r.dateLabel}${warnMark}</td>
          <td>${showVal(r.S)}</td>
          <td>${showVal(r.E)}</td>
          <td>${showVal(r.R)}</td>
          <td>${showVal(r.F)}</td>
          <td>${showVal(r.G)}</td>
          <td>${showVal(r.H)}</td>
          <td>${showVal(r.P)}</td>
          <td class="col-highlight">${showVal(r.vacutainer)}</td>
          <td class="col-highlight">${showVal(r.patients)}</td>
          <td class="col-highlight">${showVal(r.eh)}</td>
          <td class="col-highlight">${showVal(r.rfg)}</td>
        `;
      }

      tr.addEventListener("click", () => {
        currentDate = r.iso;
        outreachDirty = false;
        switchTab("tab-daily");
        renderDailyView();
        showToast(`Opened ${r.dateLabel}`);
      });
      tbody.appendChild(tr);
    });

    const g = data.grand;
    document.getElementById("monthlyTableFoot").innerHTML = `
      <tr>
        <td class="sticky-col">Total</td>
        <td>${g.S}</td>
        <td>${g.E}</td>
        <td>${g.R}</td>
        <td>${g.F}</td>
        <td>${g.G}</td>
        <td>${g.H}</td>
        <td>${g.P}</td>
        <td>${g.vacutainer}</td>
        <td>${g.patients}</td>
        <td>${g.eh}</td>
        <td>${g.rfg}</td>
      </tr>
    `;
  }

  // ==================== EXPORT OPTIONS MODAL ====================
  function openExportModal(type) {
    closeFastKeypad();
    activeExportType = type;
    const title = getMonthTitle(currentMonthYM);
    document.getElementById("exportModalTitle").textContent =
      type === "pdf" ? "PDF Report Options" : "Excel (.xlsx) Options";
    document.getElementById("exportModalSub").textContent = title;

    document.getElementById("optIncludeEH").checked = settings.exportIncludeEH !== false;
    document.getElementById("optIncludeRFG").checked = settings.exportIncludeRFG !== false;

    const dlBtn = document.getElementById("btnModalDownload");
    dlBtn.textContent = type === "pdf" ? "⬇️ Download PDF" : "⬇️ Download Excel (.xlsx)";
    dlBtn.className = "btn btn-lg btn-block " + (type === "pdf" ? "btn-pdf" : "btn-excel");

    const shareBtn = document.getElementById("btnModalShare");
    shareBtn.textContent = type === "pdf" ? "📤 Share PDF (WhatsApp)" : "📤 Share Excel (WhatsApp)";

    updateExportPreviewText();
    document.getElementById("exportModalBackdrop").style.display = "flex";
  }

  function closeExportModal() {
    document.getElementById("exportModalBackdrop").style.display = "none";
  }

  function getExportOptions() {
    const includeEH = document.getElementById("optIncludeEH").checked;
    const includeRFG = document.getElementById("optIncludeRFG").checked;
    settings.exportIncludeEH = includeEH;
    settings.exportIncludeRFG = includeRFG;
    saveLocal();
    return { includeEH, includeRFG };
  }

  function updateExportPreviewText() {
    const incEH = document.getElementById("optIncludeEH").checked;
    const incRFG = document.getElementById("optIncludeRFG").checked;
    const cols = ["Date", "S", "E", "R", "F", "G", "H", "P", "Total Vacutainer", "Total Patient"];
    if (incEH) cols.push("E+H");
    if (incRFG) cols.push("R+F+G");
    document.getElementById("exportColsPreview").textContent = `Columns (${cols.length}): ${cols.join(" • ")}`;
  }

  async function shareOrDownloadBlob(blob, filename, mimeType, preferShare) {
    if (preferShare && navigator.share) {
      try {
        const file = new File([blob], filename, { type: mimeType });
        if (!navigator.canShare || navigator.canShare({ files: [file] })) {
          await navigator.share({
            files: [file],
            title: filename.replace(/\.[^.]+$/, ""),
            text: `${getMonthTitle(currentMonthYM)} Report`
          });
          showToast("Share menu opened!");
          return;
        }
      } catch (err) {
        if (err && err.name === "AbortError") return;
        console.warn("Web Share fallback to download:", err);
      }
    }
    downloadBlob(blob, filename);
    showToast(`Downloaded: ${filename}`);
  }

  // ==================== EXCEL (.xlsx) EXPORT (EXACT ORIGINAL ORDER!) ====================
  async function generateExcel(preferShare = false) {
    if (typeof ExcelJS === "undefined") {
      showToast("Excel library loading, internet check karein");
      return;
    }

    const opts = getExportOptions();
    const data = buildMonthDataset(currentMonthYM);
    const activeStore = getActiveStore();
    const wb = new ExcelJS.Workbook();
    wb.creator = settings.labName || "OPD Lab Register";
    wb.created = new Date();

    const headers = ["Date", "S", "E", "R", "F", "G", "H", "P", "Total Vacutainer", "Total Patient"];
    const colWidths = [13, 8, 8, 8, 8, 8, 8, 8, 16, 14];
    if (opts.includeEH) { headers.push("E+H"); colWidths.push(10); }
    if (opts.includeRFG) { headers.push("R+F+G"); colWidths.push(10); }
    const totalCols = headers.length;
    const lastColLetter = colToLetter(totalCols);
    const accentArgb = activeOpd === "outreach" ? "FF1D4ED8" : "FF0F766E";

    const ws = wb.addWorksheet("Monthly Summary", {
      pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
    });

    ws.mergeCells(`A1:${lastColLetter}1`);
    const titleCell = ws.getCell("A1");
    titleCell.value = data.title;
    titleCell.font = { name: "Calibri", size: 15, bold: true, color: { argb: "FFFFFFFF" } };
    titleCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: accentArgb } };
    titleCell.alignment = { horizontal: "center", vertical: "middle" };
    ws.getRow(1).height = 28;

    const headerRow = ws.addRow(headers);
    headerRow.height = 22;
    headerRow.eachCell((cell) => {
      cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E293B" } };
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = thinBorder();
    });

    const firstDataRow = 3;
    data.rows.forEach((r, idx) => {
      const excelRowNum = firstDataRow + idx;
      const isGrey = idx % 2 === 1;
      const rowFill = { type: "pattern", pattern: "solid", fgColor: { argb: isGrey ? "FFF1F5F9" : "FFFFFFFF" } };

      if (r.type === "sunday" || r.type === "off") {
        const row = ws.addRow([r.dateLabel, r.label]);
        ws.mergeCells(`B${excelRowNum}:${lastColLetter}${excelRowNum}`);
        row.height = 20;
        const fillArgb = r.type === "sunday" ? "FFFEF3C7" : "FFFEE2E2";
        const fontArgb = r.type === "sunday" ? "FF92400E" : "FF991B1B";
        for (let c = 1; c <= totalCols; c++) {
          const cell = row.getCell(c);
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillArgb } };
          cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: fontArgb } };
          cell.alignment = { horizontal: "center", vertical: "middle" };
          cell.border = thinBorder();
        }
      } else {
        const rowVals = [
          r.dateLabel,
          r.hasData ? r.S : null,
          r.hasData ? r.E : null,
          r.hasData ? r.R : null,
          r.hasData ? r.F : null,
          r.hasData ? r.G : null,
          r.hasData ? r.H : null,
          r.hasData ? r.P : null,
          {
            formula: `IF(COUNTA(B${excelRowNum}:H${excelRowNum})=0,"",SUM(B${excelRowNum}:H${excelRowNum}))`,
            result: r.hasData ? r.vacutainer : ""
          },
          r.hasData ? r.patients : null
        ];
        if (opts.includeEH) {
          rowVals.push({
            formula: `IF(COUNTA(C${excelRowNum},G${excelRowNum})=0,"",SUM(C${excelRowNum},G${excelRowNum}))`,
            result: r.hasData ? r.eh : ""
          });
        }
        if (opts.includeRFG) {
          rowVals.push({
            formula: `IF(COUNTA(D${excelRowNum},E${excelRowNum},F${excelRowNum})=0,"",SUM(D${excelRowNum},E${excelRowNum},F${excelRowNum}))`,
            result: r.hasData ? r.rfg : ""
          });
        }

        const row = ws.addRow(rowVals);
        row.height = 20;
        row.eachCell({ includeEmpty: true }, (cell, colNum) => {
          cell.fill = rowFill;
          cell.font = { name: "Calibri", size: 11, bold: colNum === 1 || colNum >= 9 };
          cell.alignment = { horizontal: "center", vertical: "middle" };
          cell.border = thinBorder();
        });
      }
    });

    const lastDataRow = firstDataRow + data.rows.length - 1;
    const totalVals = [
      "Total",
      { formula: `SUM(B${firstDataRow}:B${lastDataRow})`, result: data.grand.S },
      { formula: `SUM(C${firstDataRow}:C${lastDataRow})`, result: data.grand.E },
      { formula: `SUM(D${firstDataRow}:D${lastDataRow})`, result: data.grand.R },
      { formula: `SUM(E${firstDataRow}:E${lastDataRow})`, result: data.grand.F },
      { formula: `SUM(F${firstDataRow}:F${lastDataRow})`, result: data.grand.G },
      { formula: `SUM(G${firstDataRow}:G${lastDataRow})`, result: data.grand.H },
      { formula: `SUM(H${firstDataRow}:H${lastDataRow})`, result: data.grand.P },
      { formula: `SUM(I${firstDataRow}:I${lastDataRow})`, result: data.grand.vacutainer },
      { formula: `SUM(J${firstDataRow}:J${lastDataRow})`, result: data.grand.patients }
    ];
    let extraColIdx = 11;
    if (opts.includeEH) {
      const colL = colToLetter(extraColIdx++);
      totalVals.push({ formula: `SUM(${colL}${firstDataRow}:${colL}${lastDataRow})`, result: data.grand.eh });
    }
    if (opts.includeRFG) {
      const colL = colToLetter(extraColIdx++);
      totalVals.push({ formula: `SUM(${colL}${firstDataRow}:${colL}${lastDataRow})`, result: data.grand.rfg });
    }

    const totalRow = ws.addRow(totalVals);
    totalRow.height = 24;
    totalRow.eachCell((cell) => {
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: accentArgb } };
      cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = thinBorder();
    });

    ws.columns = colWidths.map((w) => ({ width: w }));

    if (activeOpd === "nci") {
      const wsDaily = wb.addWorksheet("Daily Lists");
      let curRow = 1;
      data.rows.forEach((r) => {
        if (r.type !== "working") return;
        const dayObj = activeStore[r.iso];
        if (!dayObj || !dayObj.lists || !dayObj.lists.length) return;

        const listCount = dayObj.lists.length;
        const dateTitleRow = wsDaily.getRow(curRow++);
        dateTitleRow.getCell(1).value = r.dateLabel;
        dateTitleRow.getCell(1).font = { bold: true, size: 11, color: { argb: "FFFFFFFF" } };
        dateTitleRow.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E293B" } };
        for (let i = 0; i < listCount; i++) {
          const c = dateTitleRow.getCell(2 + i);
          c.value = `L${i + 1}`;
          c.font = { bold: true, color: { argb: "FFFFFFFF" } };
          c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF334155" } };
          c.alignment = { horizontal: "center" };
        }
        const totHdr = dateTitleRow.getCell(2 + listCount);
        totHdr.value = "Total";
        totHdr.font = { bold: true, color: { argb: "FFFFFFFF" } };
        totHdr.fill = { type: "pattern", pattern: "solid", fgColor: { argb: accentArgb } };
        totHdr.alignment = { horizontal: "center" };

        const ptHdr = dateTitleRow.getCell(3 + listCount);
        ptHdr.value = "Patients";
        ptHdr.font = { bold: true, color: { argb: "FFFFFFFF" } };
        ptHdr.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1D4ED8" } };
        ptHdr.alignment = { horizontal: "center" };

        const blockStart = curRow;
        DAILY_SHEET_ORDER.forEach((tube, tIdx) => {
          const rr = wsDaily.getRow(curRow++);
          rr.getCell(1).value = tube;
          rr.getCell(1).font = { bold: true };
          rr.getCell(1).alignment = { horizontal: "center" };
          let tubeSum = 0;
          dayObj.lists.forEach((lst, lIdx) => {
            const val = num(lst[tube]);
            tubeSum += val;
            const cell = rr.getCell(2 + lIdx);
            cell.value = val || null;
            cell.alignment = { horizontal: "center" };
            cell.border = thinBorder();
          });
          const endColLetter = colToLetter(1 + listCount);
          const sumCell = rr.getCell(2 + listCount);
          sumCell.value = { formula: `SUM(B${blockStart + tIdx}:${endColLetter}${blockStart + tIdx})`, result: tubeSum };
          sumCell.font = { bold: true };
          sumCell.alignment = { horizontal: "center" };
          sumCell.border = thinBorder();

          if (tIdx === 0) {
            const ptCell = rr.getCell(3 + listCount);
            ptCell.value = num(dayObj.patients);
            ptCell.font = { bold: true, color: { argb: "FF1D4ED8" } };
            ptCell.alignment = { horizontal: "center" };
            ptCell.border = thinBorder();
          }
          rr.getCell(1).border = thinBorder();
        });

        const blockEnd = curRow - 1;
        const sumRow = wsDaily.getRow(curRow++);
        sumRow.getCell(1).value = "Total";
        sumRow.getCell(1).font = { bold: true };
        sumRow.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2E8F0" } };
        sumRow.getCell(1).border = thinBorder();

        for (let i = 0; i <= listCount; i++) {
          const colL = colToLetter(2 + i);
          const c = sumRow.getCell(2 + i);
          c.value = { formula: `SUM(${colL}${blockStart}:${colL}${blockEnd})` };
          c.font = { bold: true };
          c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE2E8F0" } };
          c.alignment = { horizontal: "center" };
          c.border = thinBorder();
        }
        curRow++;
      });
    }

    const buf = await wb.xlsx.writeBuffer();
    const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    const blob = new Blob([buf], { type: mime });
    const filename = `${data.title.replace(/\s+/g, "_")}.xlsx`;
    closeExportModal();
    await shareOrDownloadBlob(blob, filename, mime, preferShare);
  }

  function thinBorder() {
    return {
      top: { style: "thin", color: { argb: "FFCBD5E1" } },
      left: { style: "thin", color: { argb: "FFCBD5E1" } },
      bottom: { style: "thin", color: { argb: "FFCBD5E1" } },
      right: { style: "thin", color: { argb: "FFCBD5E1" } }
    };
  }

  function colToLetter(colNum) {
    let temp = "";
    let n = colNum;
    while (n > 0) {
      let rem = (n - 1) % 26;
      temp = String.fromCharCode(65 + rem) + temp;
      n = Math.floor((n - 1) / 26);
    }
    return temp;
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 250);
  }

  // ==================== CRISP 1-PAGE A4 PDF EXPORT (EXACT ORIGINAL ORDER!) ====================
  async function generatePDF(preferShare = false) {
    if (typeof window.jspdf === "undefined") {
      showToast("PDF library loading, internet check karein");
      return;
    }

    const opts = getExportOptions();
    const data = buildMonthDataset(currentMonthYM);
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
    const accentRgb = activeOpd === "outreach" ? [29, 78, 216] : [15, 118, 110];

    doc.setFont("helvetica", "bold");
    doc.setFontSize(14);
    doc.setTextColor(accentRgb[0], accentRgb[1], accentRgb[2]);
    doc.text(data.title, 105, 12, { align: "center" });

    if (settings.labName && settings.labName.trim()) {
      doc.setFont("helvetica", "normal");
      doc.setFontSize(9);
      doc.setTextColor(100, 116, 139);
      doc.text(settings.labName.trim(), 105, 17, { align: "center" });
    }

    const headRow = ["Date", "S", "E", "R", "F", "G", "H", "P", "Total\nVacutainer", "Total\nPatient"];
    if (opts.includeEH) headRow.push("E+H");
    if (opts.includeRFG) headRow.push("R+F+G");
    const totalCols = headRow.length;

    const body = data.rows.map((r) => {
      if (r.type === "sunday" || r.type === "off") {
        return [
          { content: r.dateLabel, styles: { fontStyle: "bold" } },
          {
            content: r.label,
            colSpan: totalCols - 1,
            styles: {
              halign: "center",
              fontStyle: "bold",
              fillColor: r.type === "sunday" ? [254, 243, 199] : [254, 226, 226],
              textColor: r.type === "sunday" ? [146, 64, 14] : [153, 27, 27]
            }
          }
        ];
      }
      const row = [
        r.dateLabel,
        r.hasData ? String(r.S) : "",
        r.hasData ? String(r.E) : "",
        r.hasData ? String(r.R) : "",
        r.hasData ? String(r.F) : "",
        r.hasData ? String(r.G) : "",
        r.hasData ? String(r.H) : "",
        r.hasData ? String(r.P) : "",
        r.hasData ? String(r.vacutainer) : "",
        r.hasData ? String(r.patients) : ""
      ];
      if (opts.includeEH) row.push(r.hasData ? String(r.eh) : "");
      if (opts.includeRFG) row.push(r.hasData ? String(r.rfg) : "");
      return row;
    });

    const g = data.grand;
    const footRow = [
      "Total",
      String(g.S), String(g.E), String(g.R), String(g.F), String(g.G), String(g.H), String(g.P),
      String(g.vacutainer), String(g.patients)
    ];
    if (opts.includeEH) footRow.push(String(g.eh));
    if (opts.includeRFG) footRow.push(String(g.rfg));

    const columnStyles = {
      0: { cellWidth: 23, fontStyle: "bold" },
      8: { fontStyle: "bold" },
      9: { fontStyle: "bold" }
    };
    if (totalCols >= 11) columnStyles[10] = { fontStyle: "bold" };
    if (totalCols >= 12) columnStyles[11] = { fontStyle: "bold" };

    const fontSize = totalCols <= 10 ? 9.2 : 8.5;

    doc.autoTable({
      startY: 21,
      head: [headRow],
      body,
      foot: [footRow],
      theme: "grid",
      margin: { left: 8, right: 8, bottom: 8 },
      styles: {
        fontSize,
        cellPadding: 1.75,
        halign: "center",
        valign: "middle",
        lineColor: [203, 213, 225],
        lineWidth: 0.2,
        textColor: [15, 23, 42]
      },
      headStyles: {
        fillColor: [30, 41, 59],
        textColor: [255, 255, 255],
        fontStyle: "bold",
        fontSize
      },
      alternateRowStyles: { fillColor: [241, 245, 249] },
      bodyStyles: { fillColor: [255, 255, 255] },
      footStyles: {
        fillColor: accentRgb,
        textColor: [255, 255, 255],
        fontStyle: "bold",
        fontSize: fontSize + 0.4
      },
      columnStyles
    });

    const filename = `${data.title.replace(/\s+/g, "_")}.pdf`;
    const blob = doc.output("blob");
    closeExportModal();
    await shareOrDownloadBlob(blob, filename, "application/pdf", preferShare);
  }

  // ==================== DIRECT GOOGLE SHEETS SYNC (EXACT ORIGINAL ORDER!) ====================
  async function syncMonthToGoogleSheet(ym, silent = false) {
    const opdSet = getActiveOpdSettings();
    const url = (opdSet.sheetWebhookUrl || "").trim();
    if (!url) {
      if (!silent) {
        showToast(`${OPD_META[activeOpd].label} ke liye Settings mein Sheet URL daalein`);
        switchTab("tab-settings");
      }
      return;
    }

    const data = buildMonthDataset(ym);
    const activeStore = getActiveStore();
    const dailyPayload = [];
    if (activeOpd === "nci") {
      data.rows.forEach((r) => {
        if (r.type === "working" && activeStore[r.iso] && activeStore[r.iso].lists && activeStore[r.iso].lists.length) {
          dailyPayload.push({
            dateLabel: r.dateLabel,
            patients: activeStore[r.iso].patients || 0,
            lists: activeStore[r.iso].lists
          });
        }
      });
    }

    const payload = {
      title: data.title,
      opd: activeOpd,
      themeColor: OPD_META[activeOpd].themeColor,
      ym: activeOpd === "outreach" ? `${data.ym} Outreach` : data.ym,
      monthlyRows: data.rows.map(({ mistakes, dayNum, ...clean }) => clean),
      grand: data.grand,
      dailyBlocks: dailyPayload
    };

    try {
      if (!silent) showToast("Google Sheet update ho rahi hai...");
      updateSyncBadge("syncing", "Syncing Sheet...");
      await fetch(url, {
        method: "POST",
        mode: "no-cors",
        headers: { "Content-Type": "text/plain" },
        body: JSON.stringify(payload)
      });
      updateSyncBadge(firebaseConnected ? "online" : "offline", firebaseConnected ? "Firebase Live Sync" : "Local Mode");
      if (!silent) showToast("Google Sheet updated successfully!");
    } catch (e) {
      console.error("Sheet sync error:", e);
      updateSyncBadge(firebaseConnected ? "online" : "offline", firebaseConnected ? "Firebase Live Sync" : "Local Mode");
      if (!silent) showToast("Sheet sync error! URL check karein.");
    }
  }

  // ==================== SETTINGS & BACKUP ====================
  function loadSettingsUI() {
    const opdLabel = OPD_META[activeOpd].label;
    const opdSet = getActiveOpdSettings();

    const baseLab = (settings.labName || "OPD Sample Register").trim();
    document.getElementById("headerTitle").textContent =
      baseLab === "OPD Sample Register" ? `${opdLabel} Register` : `${baseLab} • ${opdLabel}`;
    document.getElementById("settingsOpdName").textContent = opdLabel;
    document.getElementById("lblSuffixOpd").textContent = opdLabel;
    document.getElementById("lblRoomOpd").textContent = opdLabel;
    document.getElementById("lblSheetOpd").textContent = opdLabel;
    document.getElementById("lblBackupOpd").textContent = opdLabel;

    document.getElementById("setLabName").value = settings.labName || "";
    document.getElementById("setSuffix").value = opdSet.registerSuffix || OPD_META[activeOpd].defaultSuffix;
    document.getElementById("setRoomId").value = opdSet.roomId || OPD_META[activeOpd].defaultRoom;
    document.getElementById("setFirebaseJson").value = settings.firebaseConfigJson || "";
    document.getElementById("setSheetUrl").value = opdSet.sheetWebhookUrl || "";
    document.getElementById("setAutoSyncSheet").checked = !!opdSet.autoSyncSheet;
    document.getElementById("btnQuickSyncSheet").style.display = opdSet.sheetWebhookUrl ? "inline-flex" : "none";
    applyKeypadInputAttributes();
  }

  function exportJsonBackup() {
    const backup = {
      app: "OPD_LAB_REGISTER",
      version: 6,
      opd: activeOpd,
      exportedAt: new Date().toISOString(),
      settings: {
        labName: settings.labName,
        registerSuffix: getActiveOpdSettings().registerSuffix
      },
      days: getActiveStore()
    };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
    downloadBlob(blob, `${OPD_META[activeOpd].label.replace(/\s+/g, "_")}_Backup_${getTodayISO()}.json`);
    showToast("JSON Backup downloaded");
  }

  function importJsonBackup(file) {
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const parsed = JSON.parse(e.target.result);
        const importedDays = parsed.days || parsed;
        if (typeof importedDays !== "object") throw new Error("Invalid file");

        const targetStore = getActiveStore();
        let count = 0;
        for (const [k, v] of Object.entries(importedDays)) {
          if (/^\d{4}-\d{2}-\d{2}$/.test(k) && v) {
            targetStore[k] = { ...v, date: k, updatedAt: Date.now() };
            count++;
          }
        }
        saveLocal();

        if (firebaseConnected && db) {
          const room = (getActiveOpdSettings().roomId || OPD_META[activeOpd].defaultRoom).trim();
          const batch = db.batch();
          for (const [k, v] of Object.entries(importedDays)) {
            if (/^\d{4}-\d{2}-\d{2}$/.test(k) && v) {
              const ref = db.collection("lab_rooms").doc(room).collection("days").doc(k);
              batch.set(ref, targetStore[k]);
            }
          }
          await batch.commit();
        }

        outreachDirty = false;
        renderDailyView();
        renderMonthlyView();
        showToast(`${count} days imported into ${OPD_META[activeOpd].label}!`);
      } catch (err) {
        console.error(err);
        showToast("Invalid JSON backup file");
      }
    };
    reader.readAsText(file);
  }

  async function pushAllLocalToCloud() {
    if (!firebaseConnected || !db) {
      showToast("Pehle Firebase connect karein");
      return;
    }
    const entries = Object.entries(getActiveStore());
    if (!entries.length) {
      showToast("Upload karne ke liye koi local data nahi hai");
      return;
    }
    try {
      const room = (getActiveOpdSettings().roomId || OPD_META[activeOpd].defaultRoom).trim();
      const batch = db.batch();
      entries.forEach(([k, v]) => {
        const ref = db.collection("lab_rooms").doc(room).collection("days").doc(k);
        batch.set(ref, { ...v, updatedAt: Date.now() });
      });
      await batch.commit();
      showToast(`${entries.length} days uploaded to Firebase (${OPD_META[activeOpd].label})!`);
    } catch (e) {
      console.error(e);
      showToast("Upload failed — Firestore rules check karein");
    }
  }

  // ==================== NAVIGATION & EVENTS ====================
  function switchTab(tabId) {
    closeFastKeypad();
    activeTabId = tabId;
    document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === tabId));
    document.querySelectorAll(".nav-item").forEach((n) => n.classList.toggle("active", n.dataset.tab === tabId));
    if (tabId === "tab-monthly") {
      currentMonthYM = currentDate.slice(0, 7);
      renderMonthlyView();
    }
    window.scrollTo({ top: 0, behavior: "instant" });
    updateMiniStickyBar();
  }

  function bindEvents() {
    // Scroll listener for slim mini sticky bar
    window.addEventListener("scroll", updateMiniStickyBar, { passive: true });

    // Top-bar OPD Switcher
    document.getElementById("btnOpdNci").addEventListener("click", () => switchOpd("nci"));
    document.getElementById("btnOpdOutreach").addEventListener("click", () => switchOpd("outreach"));

    // Bottom Nav
    document.querySelectorAll(".nav-item").forEach((btn) => {
      btn.addEventListener("click", () => switchTab(btn.dataset.tab));
    });

    // Today Jump
    document.getElementById("btnTodayJump").addEventListener("click", () => {
      closeFastKeypad();
      resetFormBoxes();
      currentDate = getTodayISO();
      currentMonthYM = currentDate.slice(0, 7);
      editingListId = null;
      outreachDirty = false;
      renderDailyView();
      renderMonthlyView();
      showToast("Jumped to Today");
    });

    // Quick Sync Header Button
    document.getElementById("btnQuickSyncSheet").addEventListener("click", () => {
      syncMonthToGoogleSheet(currentDate.slice(0, 7), false);
    });

    // Daily Date Navigation
    document.getElementById("btnPrevDay").addEventListener("click", () => {
      closeFastKeypad();
      resetFormBoxes();
      currentDate = shiftDate(currentDate, -1);
      editingListId = null;
      outreachDirty = false;
      renderDailyView();
    });
    document.getElementById("btnNextDay").addEventListener("click", () => {
      closeFastKeypad();
      resetFormBoxes();
      currentDate = shiftDate(currentDate, 1);
      editingListId = null;
      outreachDirty = false;
      renderDailyView();
    });
    document.getElementById("dailyDateInput").addEventListener("change", (e) => {
      if (e.target.value) {
        closeFastKeypad();
        resetFormBoxes();
        currentDate = e.target.value;
        editingListId = null;
        outreachDirty = false;
        renderDailyView();
      }
    });

    // Day Status Pills
    document.querySelectorAll(".status-pill").forEach((pill) => {
      pill.addEventListener("click", () => {
        closeFastKeypad();
        const st = pill.dataset.status;
        const dayObj = getOrInitDay(currentDate);
        dayObj.status = st;
        if (st === "sunday") dayObj.offLabel = "Sunday";
        if (st === "off" && (!dayObj.offLabel || dayObj.offLabel === "Sunday")) dayObj.offLabel = "OFF";
        outreachDirty = false;
        persistDay(dayObj, true);
        renderDailyView();
        renderMonthlyView();
      });
    });

    document.getElementById("btnSwitchWorking").addEventListener("click", () => {
      const dayObj = getOrInitDay(currentDate);
      dayObj.status = "working";
      outreachDirty = false;
      persistDay(dayObj, true);
      renderDailyView();
      renderMonthlyView();
    });

    document.getElementById("btnSaveOffLabel").addEventListener("click", () => {
      const dayObj = getOrInitDay(currentDate);
      dayObj.offLabel = document.getElementById("customOffLabel").value.trim() || "OFF";
      persistDay(dayObj, true);
      renderDailyView();
      renderMonthlyView();
      showToast("Label updated");
    });

    // ==================== FAST KEYPAD + PHONE KEYBOARD BINDINGS ====================
    // Tapping anywhere on a tube box OR input opens Fast Keypad (when enabled)
    document.querySelectorAll(".tube-field[data-field-box]").forEach((box) => {
      box.addEventListener("click", (e) => {
        const fKey = box.dataset.fieldBox;
        if (settings.useCustomKeypad !== false) {
          e.preventDefault();
          openFastKeypad(fKey);
        } else {
          document.getElementById(FIELD_META[fKey].id).focus();
        }
      });
    });

    document.getElementById("dayPatientInput").addEventListener("click", (e) => {
      if (settings.useCustomKeypad !== false) {
        e.preventDefault();
        openFastKeypad("patient");
      }
    });

    // Phone Keyboard fallback events (when Fast Keypad is OFF)
    document.getElementById("dayPatientInput").addEventListener("input", (e) => {
      e.target.value = String(e.target.value || "").replace(/[^0-9]/g, "");
      schedulePatientSave(num(e.target.value));
    });

    ENTRY_ORDER.forEach((k, idx) => {
      const input = document.getElementById("in" + k);
      input.addEventListener("input", (e) => {
        e.target.value = String(e.target.value || "").replace(/[^0-9]/g, "");
        if (!editingListId && e.target.value) hideUndoEdit();
        triggerFieldValueChanged(k, e.target.value);
      });
      input.addEventListener("keydown", (e) => {
        if (settings.useCustomKeypad !== false) return; // handled by global physical kb below
        if (e.key === "Enter") {
          e.preventDefault();
          if (idx < ENTRY_ORDER.length - 1) {
            document.getElementById("in" + ENTRY_ORDER[idx + 1]).focus();
          } else {
            saveCurrentList(false);
          }
        }
      });
    });

    // Keypad buttons (use pointerdown / click cleanly without double firing)
    document.querySelectorAll(".kp-key[data-kp]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        e.preventDefault();
        handleKeypadPress(btn.dataset.kp);
      });
    });

    // Undo = reopen the just-saved list in edit mode (never deletes it)
    document.getElementById("btnUndoEdit").addEventListener("click", () => {
      if (!lastSavedList) return;
      if (lastSavedList.opd !== activeOpd || lastSavedList.date !== currentDate) {
        hideUndoEdit();
        return;
      }
      const listId = lastSavedList.listId;
      startEditList(listId);
      showToast("List delete nahi hui — edit mode mein khul gayi");
    });

    // Hold backspace to clear the whole field (replaces the old C key)
    const kpBackBtn = document.getElementById("kpBackBtn");
    kpBackBtn.addEventListener("pointerdown", () => {
      kpBackHoldFired = false;
      kpBackHoldTimer = setTimeout(() => {
        kpBackHoldFired = true;
        const inp = getActiveFieldInput();
        if (inp && activeKpField) {
          inp.value = "";
          triggerFieldValueChanged(activeKpField, "");
          highlightActiveField(activeKpField);
          showToast("Number saaf ho gaya");
        }
      }, 550);
    });
    ["pointerup", "pointerleave", "pointercancel"].forEach((ev) => {
      kpBackBtn.addEventListener(ev, () => {
        if (kpBackHoldTimer) { clearTimeout(kpBackHoldTimer); kpBackHoldTimer = null; }
      });
    });
    kpBackBtn.addEventListener("click", (e) => {
      if (kpBackHoldFired) {
        e.preventDefault();
        e.stopImmediatePropagation();
        kpBackHoldFired = false;
      }
    }, true);

    document.getElementById("btnCloseKeypad").addEventListener("click", closeFastKeypad);

    // 1-Tap switch from Fast Keypad straight to Phone Keyboard
    document.getElementById("btnSwitchPhoneKb").addEventListener("click", () => {
      const targetId = activeKpField && FIELD_META[activeKpField] ? FIELD_META[activeKpField].id : "inS";
      settings.useCustomKeypad = false;
      saveLocal();
      closeFastKeypad();
      applyKeypadInputAttributes();
      const el = document.getElementById(targetId);
      if (el) el.focus();
      showToast("Phone keyboard ON (Settings se wapas badal sakte hain)");
    });

    // Settings toggle for Fast App Keypad
    document.getElementById("setUseCustomKeypad").addEventListener("change", (e) => {
      settings.useCustomKeypad = e.target.checked;
      saveLocal();
      if (!settings.useCustomKeypad) closeFastKeypad();
      applyKeypadInputAttributes();
      showToast(settings.useCustomKeypad ? "Fast App Keypad ON" : "Phone Keyboard ON");
    });

    // Physical Laptop Keyboard support when Fast Keypad is open!
    document.addEventListener("keydown", (e) => {
      if (!keypadOpen || !activeKpField) return;
      if (e.key >= "0" && e.key <= "9") {
        e.preventDefault();
        handleKeypadPress(e.key);
      } else if (e.key === "Backspace") {
        e.preventDefault();
        handleKeypadPress("back");
      } else if (e.key === "Enter" || e.key === "Tab") {
        e.preventDefault();
        handleKeypadPress("next");
      } else if (e.key === "Escape") {
        e.preventDefault();
        closeFastKeypad();
      }
    });

    document.getElementById("btnSaveList").addEventListener("click", () => saveCurrentList(false));
    document.getElementById("btnClearForm").addEventListener("click", clearEntryForm);
    document.getElementById("btnCancelEdit").addEventListener("click", clearEntryForm);
    document.getElementById("btnClearOutreachDay").addEventListener("click", resetOutreachDay);

    // View toggle (Cards vs Sheet Grid in NCI OPD)
    document.getElementById("btnViewCards").addEventListener("click", () => {
      dailyListViewMode = "cards";
      document.getElementById("btnViewCards").classList.add("active");
      document.getElementById("btnViewGrid").classList.remove("active");
      renderDailyView();
    });
    document.getElementById("btnViewGrid").addEventListener("click", () => {
      dailyListViewMode = "grid";
      document.getElementById("btnViewGrid").classList.add("active");
      document.getElementById("btnViewCards").classList.remove("active");
      renderDailyView();
    });

    // Highest Day Tile Click
    document.getElementById("statHighestTile").addEventListener("click", () => {
      if (!highestDayISO) return;
      currentDate = highestDayISO;
      outreachDirty = false;
      switchTab("tab-daily");
      renderDailyView();
      showToast(`Highest day: ${formatDisplayDate(highestDayISO)}`);
    });

    // Advance Stats: range switch, graph date tap, open-a-day (one delegated listener)
    document.getElementById("advanceStatsCard").addEventListener("click", (e) => {
      const rangeBtn = e.target.closest("[data-adv-range]");
      if (rangeBtn) {
        advanceRange = rangeBtn.dataset.advRange;
        renderMonthlyView();
        return;
      }
      const graphRect = e.target.closest("[data-graph-iso]");
      if (graphRect) {
        advanceSelectedISO = graphRect.dataset.graphIso;
        renderMonthlyView();
        return;
      }
      const openBtn = e.target.closest("[data-open-iso]");
      if (openBtn) {
        currentDate = openBtn.dataset.openIso;
        outreachDirty = false;
        switchTab("tab-daily");
        renderDailyView();
        showToast(`Opened ${formatDisplayDate(currentDate)}`);
      }
    });

    // Monthly Navigation & Export Modals
    document.getElementById("btnPrevMonth").addEventListener("click", () => {
      currentMonthYM = shiftMonth(currentMonthYM, -1);
      renderMonthlyView();
    });
    document.getElementById("btnNextMonth").addEventListener("click", () => {
      currentMonthYM = shiftMonth(currentMonthYM, 1);
      renderMonthlyView();
    });
    document.getElementById("btnExportExcel").addEventListener("click", () => openExportModal("excel"));
    document.getElementById("btnExportPDF").addEventListener("click", () => openExportModal("pdf"));
    document.getElementById("btnSyncGoogleSheet").addEventListener("click", () => {
      syncMonthToGoogleSheet(currentMonthYM, false);
    });

    // Export Modal Controls
    document.getElementById("btnCloseExportModal").addEventListener("click", closeExportModal);
    document.getElementById("exportModalBackdrop").addEventListener("click", (e) => {
      if (e.target.id === "exportModalBackdrop") closeExportModal();
    });
    document.getElementById("optIncludeEH").addEventListener("change", updateExportPreviewText);
    document.getElementById("optIncludeRFG").addEventListener("change", updateExportPreviewText);
    document.getElementById("btnModalShare").addEventListener("click", () => {
      if (activeExportType === "pdf") generatePDF(true);
      else generateExcel(true);
    });
    document.getElementById("btnModalDownload").addEventListener("click", () => {
      if (activeExportType === "pdf") generatePDF(false);
      else generateExcel(false);
    });

    // Settings
    document.getElementById("btnSaveGeneralSettings").addEventListener("click", () => {
      settings.labName = document.getElementById("setLabName").value.trim() || "OPD Sample Register";
      getActiveOpdSettings().registerSuffix =
        document.getElementById("setSuffix").value.trim() || OPD_META[activeOpd].defaultSuffix;
      saveLocal();
      loadSettingsUI();
      renderMonthlyView();
      showToast("Header settings saved");
    });

    document.getElementById("btnSaveFirebase").addEventListener("click", () => {
      getActiveOpdSettings().roomId =
        document.getElementById("setRoomId").value.trim() || OPD_META[activeOpd].defaultRoom;
      settings.firebaseConfigJson = document.getElementById("setFirebaseJson").value.trim();
      saveLocal();
      initFirebase();
      showToast("Firebase settings applied");
    });

    document.getElementById("btnPushLocalToCloud").addEventListener("click", pushAllLocalToCloud);

    document.getElementById("btnSaveSheetSettings").addEventListener("click", () => {
      const opdSet = getActiveOpdSettings();
      opdSet.sheetWebhookUrl = document.getElementById("setSheetUrl").value.trim();
      opdSet.autoSyncSheet = document.getElementById("setAutoSyncSheet").checked;
      saveLocal();
      loadSettingsUI();
      showToast(`${OPD_META[activeOpd].label} Sheet sync saved`);
    });

    document.getElementById("btnTestSheetSync").addEventListener("click", () => {
      getActiveOpdSettings().sheetWebhookUrl = document.getElementById("setSheetUrl").value.trim();
      saveLocal();
      syncMonthToGoogleSheet(currentMonthYM, false);
    });

    document.getElementById("btnExportJson").addEventListener("click", exportJsonBackup);
    document.getElementById("importJsonInput").addEventListener("change", (e) => {
      if (e.target.files && e.target.files[0]) {
        importJsonBackup(e.target.files[0]);
        e.target.value = "";
      }
    });
  }

  // ==================== INIT ====================
  loadLocal();
  applyOpdTheme();
  loadSettingsUI();
  bindEvents();
  initFirebase();
  renderDailyView();
  renderMonthlyView();
  updateMiniStickyBar();
})();
