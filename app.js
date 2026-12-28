// ============================================================
// OPD LAB SAMPLE REGISTER v2 — COMPLETE APP LOGIC
// New in v2:
// 1. Export Options Popup before PDF & Excel (toggle E+H and R+F+G)
// 2. Direct WhatsApp / iOS Share Sheet for PDF & Excel
// 3. Sticky Header Row (Date, S, E, R...) + Sticky Date Col + Sticky Total Row
// 4. Sunday / OFF label always visible next to Date on side scroll
// 5. Blank cells instead of 0 on unfilled/upcoming dates (App, PDF & Excel)
// 6. Pre-configured Firebase + Google Sheet Webhook fallback
// ============================================================

(function () {
  const DAILY_ORDER = ["S", "E", "R", "P", "H", "F", "G"];
  const MONTHLY_ORDER = ["S", "E", "R", "F", "G", "H", "P"];
  const MONTH_NAMES = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];
  const WEEKDAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

  const LS_DATA_KEY = "opd_lab_days_v1";
  const LS_SETTINGS_KEY = "opd_lab_settings_v1";

  // App State
  let daysStore = {};
  let settings = {
    labName: "OPD Sample Register",
    registerSuffix: "OPD",
    roomId: window.DEFAULT_LAB_ROOM || "opd-lab-register",
    firebaseConfigJson: "",
    sheetWebhookUrl: window.DEFAULT_SHEET_WEBHOOK_URL || "",
    autoSyncSheet: !!(window.DEFAULT_SHEET_WEBHOOK_URL),
    exportIncludeEH: true,
    exportIncludeRFG: true
  };

  let currentDate = getTodayISO();
  let currentMonthYM = currentDate.slice(0, 7); // YYYY-MM
  let editingListId = null;
  let dailyListViewMode = "cards"; // 'cards' | 'grid'
  let activeExportType = "pdf"; // 'pdf' | 'excel'

  // Firebase Handles
  let db = null;
  let firestoreUnsub = null;
  let firebaseConnected = false;

  // ==================== UTILITIES ====================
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
    const suffix = (settings.registerSuffix || "OPD").trim();
    return `${MONTH_NAMES[m - 1]} ${y}${suffix ? " " + suffix : ""}`;
  }

  function num(val) {
    const n = parseInt(val, 10);
    return isNaN(n) || n < 0 ? 0 : n;
  }

  let toastTimer = null;
  function showToast(msg) {
    const el = document.getElementById("toast");
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove("show"), 2600);
  }

  function getOrInitDay(iso) {
    if (daysStore[iso]) return daysStore[iso];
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

  // ==================== STORAGE & FIREBASE ====================
  function loadLocal() {
    try {
      const savedData = localStorage.getItem(LS_DATA_KEY);
      if (savedData) daysStore = JSON.parse(savedData) || {};
      const savedSet = localStorage.getItem(LS_SETTINGS_KEY);
      if (savedSet) {
        const parsed = JSON.parse(savedSet) || {};
        settings = { ...settings, ...parsed };
        if (!settings.sheetWebhookUrl && window.DEFAULT_SHEET_WEBHOOK_URL) {
          settings.sheetWebhookUrl = window.DEFAULT_SHEET_WEBHOOK_URL;
        }
      }
    } catch (e) {
      console.error("Local load error:", e);
    }
  }

  function saveLocal() {
    try {
      localStorage.setItem(LS_DATA_KEY, JSON.stringify(daysStore));
      localStorage.setItem(LS_SETTINGS_KEY, JSON.stringify(settings));
    } catch (e) {
      console.error("Local save error:", e);
    }
  }

  function updateSyncBadge(mode, label) {
    const dot = document.querySelector("#syncStatusBadge .dot");
    const txt = document.getElementById("syncStatusText");
    dot.className = "dot " + mode;
    txt.textContent = label;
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

      if (firestoreUnsub) firestoreUnsub();
      const room = (settings.roomId || "opd-lab-register").trim();
      firestoreUnsub = db
        .collection("lab_rooms")
        .doc(room)
        .collection("days")
        .onSnapshot(
          (snap) => {
            snap.forEach((doc) => {
              const d = doc.data();
              if (d && d.date) {
                const localDay = daysStore[d.date];
                if (!localDay || (d.updatedAt || 0) >= (localDay.updatedAt || 0)) {
                  daysStore[d.date] = d;
                }
              }
            });
            saveLocal();
            renderDailyView();
            renderMonthlyView();
          },
          (err) => {
            console.error("Firestore listen error:", err);
            updateSyncBadge("offline", "Firebase Rule / Network Issue");
          }
        );
    } catch (e) {
      console.error("Firebase init failed:", e);
      firebaseConnected = false;
      updateSyncBadge("offline", "Local Mode");
    }
  }

  async function persistDay(dayObj, triggerSheetAutoSync = false) {
    dayObj.updatedAt = Date.now();
    daysStore[dayObj.date] = dayObj;
    saveLocal();

    if (firebaseConnected && db) {
      try {
        const room = (settings.roomId || "opd-lab-register").trim();
        await db.collection("lab_rooms").doc(room).collection("days").doc(dayObj.date).set(dayObj);
      } catch (e) {
        console.error("Firestore save error:", e);
        showToast("Local saved (Cloud sync failed)");
      }
    }

    if (triggerSheetAutoSync && settings.autoSyncSheet && settings.sheetWebhookUrl) {
      syncMonthToGoogleSheet(dayObj.date.slice(0, 7), true);
    }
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

    if (isOff) {
      const lbl = dayObj.status === "sunday" ? "Sunday" : (dayObj.offLabel || "OFF");
      document.getElementById("offBannerTitle").textContent = lbl;
      document.getElementById("offBannerLabelText").textContent = lbl;
      document.getElementById("offLabelEditWrap").style.display = dayObj.status === "off" ? "flex" : "none";
      document.getElementById("customOffLabel").value = dayObj.offLabel || "OFF";
      return;
    }

    const totals = computeDayTotals(dayObj);
    document.getElementById("dayTotalVac").textContent = totals.vacutainer;
    document.getElementById("dayTotalEH").textContent = totals.eh;
    document.getElementById("dayTotalRFG").textContent = totals.rfg;

    const ptInput = document.getElementById("dayPatientInput");
    if (document.activeElement !== ptInput) {
      ptInput.value = dayObj.patients ? dayObj.patients : "";
    }

    MONTHLY_ORDER.forEach((k) => {
      document.getElementById("sum" + k).textContent = totals[k];
    });

    const lists = dayObj.lists || [];
    document.getElementById("listCountBadge").textContent = lists.length;

    if (!editingListId) {
      const nextNum = lists.length + 1;
      document.getElementById("formListBadge").textContent = `List #${nextNum}`;
      document.getElementById("btnSaveList").textContent = `+ Save List #${nextNum}`;
      document.getElementById("editingTag").style.display = "none";
      document.getElementById("btnCancelEdit").style.display = "none";
    }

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
      const lstTotal = DAILY_ORDER.reduce((acc, k) => acc + num(lst[k]), 0);
      const card = document.createElement("div");
      card.className = "saved-list-item";

      const numsHtml = DAILY_ORDER.map((k) => {
        const v = num(lst[k]);
        return `<div class="mini-cell ${v === 0 ? "zero" : ""}"><span>${k}</span><b>${v}</b></div>`;
      }).join("");

      card.innerHTML = `
        <div class="saved-list-top">
          <span class="saved-list-title">${lst.name || "List #" + idx}</span>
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
    DAILY_ORDER.forEach((k) => {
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
      const lt = DAILY_ORDER.reduce((a, k) => a + num(lst[k]), 0);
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
    DAILY_ORDER.forEach((k) => {
      sum += num(document.getElementById("in" + k).value);
    });
    document.getElementById("liveListTotal").textContent = sum;
  }

  function clearEntryForm() {
    DAILY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = "";
    });
    editingListId = null;
    updateLiveListTotal();
    renderDailyView();
  }

  function startEditList(listId) {
    const dayObj = getOrInitDay(currentDate);
    const idx = dayObj.lists.findIndex((x) => x.id === listId);
    if (idx === -1) return;
    const lst = dayObj.lists[idx];
    editingListId = listId;

    DAILY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = num(lst[k]) || "";
    });
    updateLiveListTotal();
    document.getElementById("formListBadge").textContent = lst.name || `List #${idx + 1}`;
    document.getElementById("btnSaveList").textContent = `✓ Update List #${idx + 1}`;
    document.getElementById("editingTag").style.display = "inline-block";
    document.getElementById("btnCancelEdit").style.display = "inline-flex";
    window.scrollTo({ top: 180, behavior: "smooth" });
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
    persistDay(dayObj, true);
    renderDailyView();
    renderMonthlyView();
    showToast("List deleted");
  }

  function saveCurrentList() {
    const vals = {};
    let total = 0;
    DAILY_ORDER.forEach((k) => {
      vals[k] = num(document.getElementById("in" + k).value);
      total += vals[k];
    });

    if (total === 0) {
      showToast("Kam se kam 1 tube number daalein");
      return;
    }

    const dayObj = getOrInitDay(currentDate);
    dayObj.status = "working";
    if (!Array.isArray(dayObj.lists)) dayObj.lists = [];

    if (editingListId) {
      const idx = dayObj.lists.findIndex((x) => x.id === editingListId);
      if (idx !== -1) {
        dayObj.lists[idx] = { ...dayObj.lists[idx], ...vals };
      }
      showToast("List updated!");
    } else {
      const nextIdx = dayObj.lists.length + 1;
      dayObj.lists.push({
        id: "lst_" + Date.now() + "_" + Math.floor(Math.random() * 1000),
        name: `List #${nextIdx}`,
        ...vals,
        ts: Date.now()
      });
      showToast(`List #${nextIdx} saved (${total} tubes)`);
    }

    editingListId = null;
    DAILY_ORDER.forEach((k) => {
      document.getElementById("in" + k).value = "";
    });
    updateLiveListTotal();
    persistDay(dayObj, true);
    renderDailyView();
    renderMonthlyView();
    document.getElementById("inS").focus();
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

    for (let d = 1; d <= totalDays; d++) {
      const iso = `${year}-${String(month).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
      const dayObj = getOrInitDay(iso);
      const t = computeDayTotals(dayObj);
      const hasData = t.vacutainer > 0 || t.patients > 0;

      if (dayObj.status === "sunday" && !hasData) {
        rows.push({ iso, dateLabel: `${d}-${month}-${year}`, type: "sunday", label: "Sunday" });
      } else if (dayObj.status === "off" && !hasData) {
        rows.push({ iso, dateLabel: `${d}-${month}-${year}`, type: "off", label: dayObj.offLabel || "OFF" });
      } else {
        rows.push({
          iso,
          dateLabel: `${d}-${month}-${year}`,
          type: "working",
          hasData,
          ...t
        });
        if (hasData) grand.workingDays++;
        MONTHLY_ORDER.forEach((k) => (grand[k] += t[k]));
        grand.vacutainer += t.vacutainer;
        grand.patients += t.patients;
        grand.eh += t.eh;
        grand.rfg += t.rfg;
      }
    }

    return { title: getMonthTitle(ym), ym, rows, grand };
  }

  function renderMonthlyView() {
    const data = buildMonthDataset(currentMonthYM);
    document.getElementById("monthlyTitleDisplay").textContent = data.title;
    document.getElementById("monthlyWorkingDaysInfo").textContent = `${data.grand.workingDays} Working Days Entered`;

    document.getElementById("mTotalVac").textContent = data.grand.vacutainer;
    document.getElementById("mTotalPt").textContent = data.grand.patients;
    document.getElementById("mTotalEH").textContent = data.grand.eh;
    document.getElementById("mTotalRFG").textContent = data.grand.rfg;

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
        tr.innerHTML = `
          <td class="sticky-col">${r.dateLabel}</td>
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

  function escapeHtml(str) {
    return String(str || "").replace(/[&<>"']/g, (ch) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    }[ch]));
  }

  // ==================== EXPORT OPTIONS MODAL ====================
  function openExportModal(type) {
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
        if (err && err.name === "AbortError") {
          return; // user cancelled share sheet
        }
        console.warn("Web Share fallback to download:", err);
      }
    }
    downloadBlob(blob, filename);
    showToast(`Downloaded: ${filename}`);
  }

  // ==================== EXCEL (.xlsx) EXPORT WITH DYNAMIC COLUMNS & FORMULAS ====================
  async function generateExcel(preferShare = false) {
    if (typeof ExcelJS === "undefined") {
      showToast("Excel library loading, internet check karein");
      return;
    }

    const opts = getExportOptions();
    const data = buildMonthDataset(currentMonthYM);
    const wb = new ExcelJS.Workbook();
    wb.creator = settings.labName || "OPD Lab Register";
    wb.created = new Date();

    const headers = ["Date", "S", "E", "R", "F", "G", "H", "P", "Total Vacutainer", "Total Patient"];
    const colWidths = [13, 8, 8, 8, 8, 8, 8, 8, 16, 14];
    if (opts.includeEH) {
      headers.push("E+H");
      colWidths.push(10);
    }
    if (opts.includeRFG) {
      headers.push("R+F+G");
      colWidths.push(10);
    }
    const totalCols = headers.length;
    const lastColLetter = colToLetter(totalCols);

    // --- TAB 1: MONTHLY SUMMARY ---
    const ws = wb.addWorksheet("Monthly Summary", {
      pageSetup: { paperSize: 9, orientation: "portrait", fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
    });

    ws.mergeCells(`A1:${lastColLetter}1`);
    const titleCell = ws.getCell("A1");
    titleCell.value = data.title;
    titleCell.font = { name: "Calibri", size: 15, bold: true, color: { argb: "FFFFFFFF" } };
    titleCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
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
          cell.font = {
            name: "Calibri",
            size: 11,
            bold: colNum === 1 || colNum >= 9
          };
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
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
      cell.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = thinBorder();
    });

    ws.columns = colWidths.map((w) => ({ width: w }));

    // --- TAB 2: DAILY LISTS BREAKDOWN ---
    const wsDaily = wb.addWorksheet("Daily Lists");
    let curRow = 1;
    data.rows.forEach((r) => {
      if (r.type !== "working") return;
      const dayObj = daysStore[r.iso];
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
      totHdr.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F766E" } };
      totHdr.alignment = { horizontal: "center" };

      const ptHdr = dateTitleRow.getCell(3 + listCount);
      ptHdr.value = "Patients";
      ptHdr.font = { bold: true, color: { argb: "FFFFFFFF" } };
      ptHdr.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1D4ED8" } };
      ptHdr.alignment = { horizontal: "center" };

      const blockStart = curRow;
      DAILY_ORDER.forEach((tube, tIdx) => {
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

  // ==================== CRISP 1-PAGE A4 PDF EXPORT WITH COLUMN TOGGLES & WHATSAPP SHARE ====================
  async function generatePDF(preferShare = false) {
    if (typeof window.jspdf === "undefined") {
      showToast("PDF library loading, internet check karein");
      return;
    }

    const opts = getExportOptions();
    const data = buildMonthDataset(currentMonthYM);
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });

    // Top Header
    doc.setFont("helvetica", "bold");
    doc.setFontSize(14);
    doc.setTextColor(15, 118, 110);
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
      alternateRowStyles: {
        fillColor: [241, 245, 249]
      },
      bodyStyles: {
        fillColor: [255, 255, 255]
      },
      footStyles: {
        fillColor: [15, 118, 110],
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

  // ==================== DIRECT GOOGLE SHEETS SYNC ====================
  async function syncMonthToGoogleSheet(ym, silent = false) {
    const url = (settings.sheetWebhookUrl || "").trim();
    if (!url) {
      if (!silent) {
        showToast("Pehle Settings mein Google Sheet URL daalein");
        switchTab("tab-settings");
      }
      return;
    }

    const data = buildMonthDataset(ym);
    const dailyPayload = [];
    data.rows.forEach((r) => {
      if (r.type === "working" && daysStore[r.iso] && daysStore[r.iso].lists && daysStore[r.iso].lists.length) {
        dailyPayload.push({
          dateLabel: r.dateLabel,
          patients: daysStore[r.iso].patients || 0,
          lists: daysStore[r.iso].lists
        });
      }
    });

    const payload = {
      title: data.title,
      ym: data.ym,
      monthlyRows: data.rows,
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
    document.getElementById("headerTitle").textContent = settings.labName || "OPD Sample Register";
    document.getElementById("setLabName").value = settings.labName || "";
    document.getElementById("setSuffix").value = settings.registerSuffix || "OPD";
    document.getElementById("setRoomId").value = settings.roomId || "opd-lab-register";
    document.getElementById("setFirebaseJson").value = settings.firebaseConfigJson || "";
    document.getElementById("setSheetUrl").value = settings.sheetWebhookUrl || "";
    document.getElementById("setAutoSyncSheet").checked = !!settings.autoSyncSheet;
    document.getElementById("btnQuickSyncSheet").style.display = settings.sheetWebhookUrl ? "inline-flex" : "none";
  }

  function exportJsonBackup() {
    const backup = {
      app: "OPD_LAB_REGISTER",
      version: 2,
      exportedAt: new Date().toISOString(),
      settings: {
        labName: settings.labName,
        registerSuffix: settings.registerSuffix
      },
      days: daysStore
    };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
    downloadBlob(blob, `OPD_Lab_Backup_${getTodayISO()}.json`);
    showToast("JSON Backup downloaded");
  }

  function importJsonBackup(file) {
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const parsed = JSON.parse(e.target.result);
        const importedDays = parsed.days || parsed;
        if (typeof importedDays !== "object") throw new Error("Invalid file");

        let count = 0;
        for (const [k, v] of Object.entries(importedDays)) {
          if (/^\d{4}-\d{2}-\d{2}$/.test(k) && v) {
            daysStore[k] = { ...v, date: k, updatedAt: Date.now() };
            count++;
          }
        }
        saveLocal();

        if (firebaseConnected && db) {
          const room = (settings.roomId || "opd-lab-register").trim();
          const batch = db.batch();
          for (const [k, v] of Object.entries(importedDays)) {
            if (/^\d{4}-\d{2}-\d{2}$/.test(k) && v) {
              const ref = db.collection("lab_rooms").doc(room).collection("days").doc(k);
              batch.set(ref, daysStore[k]);
            }
          }
          await batch.commit();
        }

        renderDailyView();
        renderMonthlyView();
        showToast(`${count} days imported successfully!`);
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
    const entries = Object.entries(daysStore);
    if (!entries.length) {
      showToast("Upload karne ke liye koi local data nahi hai");
      return;
    }
    try {
      const room = (settings.roomId || "opd-lab-register").trim();
      const batch = db.batch();
      entries.forEach(([k, v]) => {
        const ref = db.collection("lab_rooms").doc(room).collection("days").doc(k);
        batch.set(ref, { ...v, updatedAt: Date.now() });
      });
      await batch.commit();
      showToast(`${entries.length} days uploaded to Firebase!`);
    } catch (e) {
      console.error(e);
      showToast("Upload failed — Firestore rules check karein");
    }
  }

  // ==================== NAVIGATION & EVENTS ====================
  function switchTab(tabId) {
    document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === tabId));
    document.querySelectorAll(".nav-item").forEach((n) => n.classList.toggle("active", n.dataset.tab === tabId));
    if (tabId === "tab-monthly") {
      currentMonthYM = currentDate.slice(0, 7);
      renderMonthlyView();
    }
  }

  function bindEvents() {
    // Bottom Nav
    document.querySelectorAll(".nav-item").forEach((btn) => {
      btn.addEventListener("click", () => switchTab(btn.dataset.tab));
    });

    // Today Jump
    document.getElementById("btnTodayJump").addEventListener("click", () => {
      currentDate = getTodayISO();
      currentMonthYM = currentDate.slice(0, 7);
      editingListId = null;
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
      currentDate = shiftDate(currentDate, -1);
      editingListId = null;
      renderDailyView();
    });
    document.getElementById("btnNextDay").addEventListener("click", () => {
      currentDate = shiftDate(currentDate, 1);
      editingListId = null;
      renderDailyView();
    });
    document.getElementById("dailyDateInput").addEventListener("change", (e) => {
      if (e.target.value) {
        currentDate = e.target.value;
        editingListId = null;
        renderDailyView();
      }
    });

    // Day Status Pills
    document.querySelectorAll(".status-pill").forEach((pill) => {
      pill.addEventListener("click", () => {
        const st = pill.dataset.status;
        const dayObj = getOrInitDay(currentDate);
        dayObj.status = st;
        if (st === "sunday") dayObj.offLabel = "Sunday";
        if (st === "off" && (!dayObj.offLabel || dayObj.offLabel === "Sunday")) dayObj.offLabel = "OFF";
        persistDay(dayObj, true);
        renderDailyView();
        renderMonthlyView();
      });
    });

    document.getElementById("btnSwitchWorking").addEventListener("click", () => {
      const dayObj = getOrInitDay(currentDate);
      dayObj.status = "working";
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

    // Total Patient live save
    let ptDebounce = null;
    document.getElementById("dayPatientInput").addEventListener("input", (e) => {
      const val = num(e.target.value);
      clearTimeout(ptDebounce);
      ptDebounce = setTimeout(() => {
        const dayObj = getOrInitDay(currentDate);
        dayObj.status = "working";
        dayObj.patients = val;
        persistDay(dayObj, true);
        renderMonthlyView();
      }, 350);
    });

    // Tube inputs live total + Enter key navigation
    DAILY_ORDER.forEach((k, idx) => {
      const input = document.getElementById("in" + k);
      input.addEventListener("input", updateLiveListTotal);
      input.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          if (idx < DAILY_ORDER.length - 1) {
            document.getElementById("in" + DAILY_ORDER[idx + 1]).focus();
          } else {
            saveCurrentList();
          }
        }
      });
    });

    document.getElementById("btnSaveList").addEventListener("click", saveCurrentList);
    document.getElementById("btnClearForm").addEventListener("click", clearEntryForm);
    document.getElementById("btnCancelEdit").addEventListener("click", clearEntryForm);

    // View toggle (Cards vs Sheet Grid)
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
      settings.registerSuffix = document.getElementById("setSuffix").value.trim() || "OPD";
      saveLocal();
      loadSettingsUI();
      renderMonthlyView();
      showToast("Header settings saved");
    });

    document.getElementById("btnSaveFirebase").addEventListener("click", () => {
      settings.roomId = document.getElementById("setRoomId").value.trim() || "opd-lab-register";
      settings.firebaseConfigJson = document.getElementById("setFirebaseJson").value.trim();
      saveLocal();
      initFirebase();
      showToast("Firebase settings applied");
    });

    document.getElementById("btnPushLocalToCloud").addEventListener("click", pushAllLocalToCloud);

    document.getElementById("btnSaveSheetSettings").addEventListener("click", () => {
      settings.sheetWebhookUrl = document.getElementById("setSheetUrl").value.trim();
      settings.autoSyncSheet = document.getElementById("setAutoSyncSheet").checked;
      saveLocal();
      loadSettingsUI();
      showToast("Google Sheet sync saved");
    });

    document.getElementById("btnTestSheetSync").addEventListener("click", () => {
      settings.sheetWebhookUrl = document.getElementById("setSheetUrl").value.trim();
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
  loadSettingsUI();
  bindEvents();
  initFirebase();
  renderDailyView();
  renderMonthlyView();
})();
