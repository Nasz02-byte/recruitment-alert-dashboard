// =========================================================================
// 1. STORAGE KEYS & SAMPLE FALLBACK DATA
// =========================================================================
const STORAGE_KEY_CANDIDATES = "recruitment_dashboard_candidates_v2";
const STORAGE_KEY_MOD_ALERTS = "recruitment_dashboard_mod_alerts_v2";
const STORAGE_KEY_DISMISSED_ALERTS = "recruitment_dashboard_dismissed_v1";
const STORAGE_KEY_THEME = "recruitment_dashboard_theme_v1";

const DEFAULT_JSON_FILENAME = "table2_data.json";
const DEFAULT_EXCEL_FILENAME = "Recruitment Center Data.xlsx";
const AUTO_SYNC_INTERVAL_MS = 30000; // Sync automatically every 30 seconds

const DEFAULT_CANDIDATES = [
  {
    ID: 3168,
    nJEID: "LGD02362",
    nJName: "MUHAMMAD KHALISH HARITH BIN KHAIRUL IZAM",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2026-12-21",
    Created: "2026-12-09",
    nJAssetRequest: "Access Card, Desktop, Email",
    isModified: false
  },
  {
    ID: 3167,
    nJEID: "",
    nJName: "GOO MAY SHYN",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2027-01-04",
    Created: "2026-12-08",
    nJAssetRequest: "Access Card, Email, Laptop",
    isModified: false
  },
  {
    ID: 3166,
    nJEID: "LGD02361",
    nJName: "SITI QAISARAH BINTI ZAIDI",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2026-12-21",
    Created: "2026-12-04",
    nJAssetRequest: "Desktop, Email",
    isModified: false
  },
  {
    ID: 3165,
    nJEID: "LGD02360",
    nJName: "NORFARZILAH BINTI MOHD AMIN",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2026-12-07",
    Created: "2026-12-03",
    nJAssetRequest: "Email, Laptop",
    isModified: false
  }
];

let candidates = [];
let modificationAlerts = [];
let dismissedAlertIds = [];
let activeKpiId = null;
let filterMissingOnly = false;
let analyticsVisible = true;
let weeklyTrendChart = null;
let assetBreakdownChart = null;

// UI Filter & Sort State
let currentAlertTab = "ALL";
let sortColumn = "ID";
let sortDirection = "desc";
let syncTimerId = null;

// =========================================================================
// 2. LOCAL STORAGE PERSISTENCE
// =========================================================================
function loadCandidatesFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_CANDIDATES);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return parsed;
      }
    }
  } catch (err) {
    console.warn("Could not read candidates from localStorage:", err);
  }
  return DEFAULT_CANDIDATES.map(item => ({ ...item }));
}

function saveCandidatesToStorage() {
  try {
    localStorage.setItem(STORAGE_KEY_CANDIDATES, JSON.stringify(candidates));
  } catch (err) {
    console.warn("Could not save candidates to localStorage:", err);
  }
}

function loadModAlertsFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_MOD_ALERTS);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (err) {
    console.warn("Could not read modification alerts from localStorage:", err);
  }
  return [];
}

function saveModAlertsToStorage() {
  try {
    localStorage.setItem(STORAGE_KEY_MOD_ALERTS, JSON.stringify(modificationAlerts));
  } catch (err) {
    console.warn("Could not save modification alerts to localStorage:", err);
  }
}

function loadDismissedAlertsFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_DISMISSED_ALERTS);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed)) return parsed;
    }
  } catch (err) {
    console.warn("Could not read dismissed alerts from localStorage:", err);
  }
  return [];
}

function saveDismissedAlertsToStorage() {
  try {
    localStorage.setItem(STORAGE_KEY_DISMISSED_ALERTS, JSON.stringify(dismissedAlertIds));
  } catch (err) {
    console.warn("Could not save dismissed alerts to localStorage:", err);
  }
}

// =========================================================================
// 2B. DARK MODE / LIGHT MODE THEME MANAGEMENT
// =========================================================================
function isDarkModeActive() {
  return document.documentElement.classList.contains("dark");
}

function updateThemeToggleUI(isDark) {
  const btn = document.getElementById("theme-toggle-btn");
  const icon = document.getElementById("theme-toggle-icon");
  const label = document.getElementById("theme-toggle-label");
  if (!btn || !icon || !label) return;

  if (isDark) {
    btn.className = "inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-medium bg-amber-400/15 text-amber-200 border border-amber-300/30 hover:bg-amber-400/25 backdrop-blur-xs transition cursor-pointer";
    icon.setAttribute("data-lucide", "sun");
    label.textContent = "Light Mode";
  } else {
    btn.className = "inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-medium bg-white/10 text-indigo-100 border border-white/15 hover:bg-white/20 backdrop-blur-xs transition cursor-pointer";
    icon.setAttribute("data-lucide", "moon");
    label.textContent = "Dark Mode";
  }
  if (window.lucide) window.lucide.createIcons();
}

function applyTheme(isDark) {
  document.documentElement.classList.toggle("dark", isDark);
  try {
    localStorage.setItem(STORAGE_KEY_THEME, isDark ? "dark" : "light");
  } catch (err) {
    console.warn("Could not persist theme preference:", err);
  }
  updateThemeToggleUI(isDark);
  if (analyticsVisible) renderCharts();
}

function toggleDarkMode() {
  const nextIsDark = !isDarkModeActive();
  applyTheme(nextIsDark);
  showToast(nextIsDark ? "Switched to Dark Mode" : "Switched to Light Mode", "info");
}

// =========================================================================
// 3. DATE, TIMEFRAME & BUSINESS LOGIC HELPERS (LIVE SYSTEM DATE)
// =========================================================================
function getTodayISO() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const d = String(now.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function parseLocalDate(isoStr) {
  if (!isoStr || typeof isoStr !== "string") return null;
  const clean = isoStr.split("T")[0].trim();
  const parts = clean.split("-");
  if (parts.length !== 3) return null;
  const y = parseInt(parts[0], 10);
  const m = parseInt(parts[1], 10) - 1;
  const d = parseInt(parts[2], 10);
  const dt = new Date(y, m, d);
  return isNaN(dt.getTime()) ? null : dt;
}

function normalizeDateValue(val) {
  if (val === null || val === undefined || val === "") return "";
  if (typeof val === "number") {
    const utcDays = Math.floor(val - 25569);
    const dateObj = new Date(utcDays * 86400 * 1000);
    if (!isNaN(dateObj.getTime())) {
      return dateObj.toISOString().split("T")[0];
    }
  }
  const str = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.split("T")[0];
  }
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return parsed.toISOString().split("T")[0];
  }
  return str;
}

function getCurrentWeekBounds() {
  const today = parseLocalDate(getTodayISO());
  const dayOfWeek = today.getDay(); // 0 = Sun, 1 = Mon ...
  const diffToMonday = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;
  const monday = new Date(today.getFullYear(), today.getMonth(), today.getDate() + diffToMonday);
  const sunday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 6);
  return { monday, sunday, today };
}

function isInThisWeek(dateStr) {
  const dt = parseLocalDate(dateStr);
  if (!dt) return false;
  const { monday, sunday } = getCurrentWeekBounds();
  return dt >= monday && dt <= sunday;
}

function isInThisMonth(dateStr) {
  const dt = parseLocalDate(dateStr);
  if (!dt) return false;
  const today = parseLocalDate(getTodayISO());
  return dt.getFullYear() === today.getFullYear() && dt.getMonth() === today.getMonth();
}

function updatePeriodLabels() {
  const { monday, sunday, today } = getCurrentWeekBounds();
  const fmtOpts = { month: "short", day: "numeric" };
  const weekText = `${monday.toLocaleDateString("en-US", fmtOpts)} – ${sunday.toLocaleDateString("en-US", fmtOpts)}, ${sunday.getFullYear()}`;
  const monthText = today.toLocaleDateString("en-US", { month: "short", year: "numeric" });

  const weekEl = document.getElementById("label-week-range");
  const monthEl = document.getElementById("label-month-range");
  if (weekEl) weekEl.textContent = weekText;
  if (monthEl) monthEl.textContent = monthText;
}

function getDayName(isoStr) {
  const dt = parseLocalDate(isoStr);
  if (!dt) return "";
  return dt.toLocaleDateString("en-US", { weekday: "long" });
}

function evaluateEntryStatus(row) {
  const created = parseLocalDate(row.Created);
  const joinDate = parseLocalDate(row.nJDate);
  if (!created) return { isLate: false, isThuFri: false, dayName: "" };

  const isLate = joinDate ? created >= joinDate : false;
  const dayNum = created.getDay(); // 4 = Thursday, 5 = Friday
  const isThuFri = !isLate && (dayNum === 4 || dayNum === 5);
  return {
    isLate,
    isThuFri,
    dayName: getDayName(row.Created)
  };
}

function hasAsset(row, keyword) {
  if (!row || !row.nJAssetRequest) return false;
  return String(row.nJAssetRequest).toLowerCase().includes(keyword.toLowerCase());
}

function getOnboardingSlaBadge(nJDateStr) {
  const joinDt = parseLocalDate(nJDateStr);
  if (!joinDt) {
    return `<span class="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-semibold bg-rose-50 dark:bg-rose-950/70 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-800/60">Missing Date</span>`;
  }
  const todayDt = parseLocalDate(getTodayISO());
  const msPerDay = 86400000;
  const diffDays = Math.round((joinDt.getTime() - todayDt.getTime()) / msPerDay);

  if (diffDays < 0) {
    const ago = Math.abs(diffDays);
    return `<span class="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-medium bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300">Joined ${ago}d ago</span>`;
  }
  if (diffDays === 0) {
    return `<span class="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold bg-rose-100 dark:bg-rose-950/80 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-800/60">Joining Today</span>`;
  }
  if (diffDays <= 2) {
    return `<span class="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-bold bg-amber-100 dark:bg-amber-950/80 text-amber-800 dark:text-amber-300 border border-amber-200 dark:border-amber-800/60">Urgent: In ${diffDays}d</span>`;
  }
  if (diffDays <= 7) {
    return `<span class="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-semibold bg-indigo-50 dark:bg-indigo-950/70 text-indigo-700 dark:text-indigo-300 border border-indigo-200 dark:border-indigo-800/60">In ${diffDays}d</span>`;
  }
  return `<span class="inline-flex items-center px-1.5 py-0.5 rounded text-[10px] font-medium bg-emerald-50 dark:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300">In ${diffDays}d</span>`;
}

function getInitials(name) {
  if (!name) return "?";
  const parts = String(name).trim().split(/\s+/);
  if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
  return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
}

function formatAssetPills(assetStr) {
  if (!assetStr || String(assetStr).trim() === "" || String(assetStr).trim().toLowerCase() === "none") {
    return `<span class="inline-flex items-center px-2 py-0.5 rounded-md text-[11px] font-medium bg-slate-100 dark:bg-slate-800 text-slate-500 dark:text-slate-400">None</span>`;
  }
  const items = String(assetStr).split(",").map(s => s.trim()).filter(Boolean);
  return `<div class="flex flex-wrap gap-1">` + items.map(item => {
    const low = item.toLowerCase();
    let cls = "bg-slate-100 dark:bg-slate-800 text-slate-700 dark:text-slate-300 border-slate-200/80 dark:border-slate-700";
    let icon = "package";
    if (low.includes("laptop")) {
      cls = "bg-emerald-50 dark:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300 border-emerald-200/80 dark:border-emerald-800/60";
      icon = "laptop";
    } else if (low.includes("desktop")) {
      cls = "bg-indigo-50 dark:bg-indigo-950/70 text-indigo-700 dark:text-indigo-300 border-indigo-200/80 dark:border-indigo-800/60";
      icon = "monitor";
    } else if (low.includes("email")) {
      cls = "bg-sky-50 dark:bg-sky-950/70 text-sky-700 dark:text-sky-300 border-sky-200/80 dark:border-sky-800/60";
      icon = "mail";
    } else if (low.includes("access")) {
      cls = "bg-amber-50 dark:bg-amber-950/70 text-amber-800 dark:text-amber-300 border-amber-200/80 dark:border-amber-800/60";
      icon = "key-round";
    }
    return `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium border ${cls}"><i data-lucide="${icon}" class="w-3 h-3"></i>${escapeHtml(item)}</span>`;
  }).join("") + `</div>`;
}

function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

// =========================================================================
// 4. TOAST NOTIFICATION HELPER
// =========================================================================
function showToast(message, type = "info") {
  const container = document.getElementById("toast-container");
  if (!container) return;

  const styles = {
    success: "bg-emerald-900 text-white border-emerald-700",
    warning: "bg-amber-900 text-white border-amber-700",
    danger: "bg-rose-900 text-white border-rose-700",
    info: "bg-slate-900 text-white border-slate-700"
  };

  const toast = document.createElement("div");
  toast.className = `pointer-events-auto px-4 py-3 rounded-xl shadow-lg border text-xs sm:text-sm font-medium flex items-center justify-between gap-3 animate-slide-in ${styles[type] || styles.info}`;
  toast.innerHTML = `
    <span>${escapeHtml(message)}</span>
    <button onclick="this.parentElement.remove()" class="text-white/70 hover:text-white shrink-0 cursor-pointer">&times;</button>
  `;
  container.appendChild(toast);

  setTimeout(() => {
    if (toast.parentElement) toast.remove();
  }, 4500);
}

// =========================================================================
// 5. AUTOMATIC LIVE SYNC (TABLE2_DATA.JSON + EXCEL WORKBOOK FALLBACK)
// =========================================================================
function normalizeIncomingRows(rawRows) {
  const todayStr = getTodayISO();
  return rawRows.map((row, idx) => {
    const normDate = normalizeDateValue(row.nJDate || row.JoiningDate || "");
    const normCreated = normalizeDateValue(row.Created || row.CreatedDate || normDate || todayStr);
    let assetVal = row.nJAssetRequest ?? row.AssetRequest ?? "";
    if (Array.isArray(assetVal)) {
      assetVal = assetVal.map(a => (typeof a === "object" && a !== null ? (a.Value || "") : String(a))).filter(Boolean).join(", ");
    }
    return {
      ID: Number(row.ID || row.Id || (idx + 1)),
      nJEID: String(row.nJEID || row.EmployeeID || ""),
      nJName: String(row.nJName || row.CandidateName || ""),
      nJPosition: String(row.nJPosition || row.Position || ""),
      nJCompanyList: String(row.nJCompanyList || row.Company || ""),
      nJDate: normDate,
      Created: normCreated,
      nJAssetRequest: String(assetVal),
      isModified: false
    };
  });
}

function updateSyncBadge(labelText, isLive) {
  const badge = document.getElementById("sync-status-badge");
  if (!badge) return;
  if (isLive) {
    badge.className = "inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-xs font-medium bg-emerald-500/15 text-emerald-300 border border-emerald-400/30";
    badge.innerHTML = `<span class="w-1.5 h-1.5 rounded-full bg-emerald-400 animate-pulse"></span> ${escapeHtml(labelText)}`;
  } else {
    badge.className = "inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-xs font-medium bg-indigo-500/20 text-indigo-200 border border-indigo-400/30";
    badge.innerHTML = `<span class="w-1.5 h-1.5 rounded-full bg-indigo-400"></span> ${escapeHtml(labelText)}`;
  }
}

async function tryFetchTable2Json() {
  try {
    const cacheBuster = `?t=${Date.now()}`;
    const response = await fetch(`./${DEFAULT_JSON_FILENAME}${cacheBuster}`, { cache: "no-store" });
    if (!response.ok) return { ok: false, reason: "missing" };
    const payload = await response.json();

    let rowsArray = null;
    if (Array.isArray(payload)) {
      rowsArray = payload;
    } else if (payload && Array.isArray(payload.rows)) {
      rowsArray = payload.rows;
    } else if (payload && Array.isArray(payload.value)) {
      rowsArray = payload.value;
    } else if (payload && payload.body && Array.isArray(payload.body.value)) {
      rowsArray = payload.body.value;
    }

    if (!rowsArray || rowsArray.length === 0) {
      return { ok: false, reason: "empty" };
    }

    const parsed = normalizeIncomingRows(rowsArray);
    const localSimulations = candidates.filter(c => c.isSimulated === true);
    candidates = [...localSimulations, ...parsed];
    saveCandidatesToStorage();

    const nowTime = new Date().toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
    document.getElementById("kpi-file-label").textContent = `Power Automate Live Sync (${nowTime})`;
    updateSyncBadge(`Auto-Synced • ${nowTime}`, true);
    renderAll();
    return { ok: true, count: parsed.length };
  } catch (err) {
    return { ok: false, reason: "error" };
  }
}

async function tryFetchLocalExcel() {
  try {
    const cacheBuster = `?t=${Date.now()}`;
    const response = await fetch(`./${encodeURIComponent(DEFAULT_EXCEL_FILENAME)}${cacheBuster}`, { cache: "no-store" });
    if (!response.ok) return { ok: false, reason: "missing" };
    const arrayBuffer = await response.arrayBuffer();
    const data = new Uint8Array(arrayBuffer);
    const workbook = XLSX.read(data, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
    if (!jsonRows || jsonRows.length === 0) return { ok: false, reason: "empty" };

    const parsed = normalizeIncomingRows(jsonRows);
    const localSimulations = candidates.filter(c => c.isSimulated === true);
    candidates = [...localSimulations, ...parsed];
    saveCandidatesToStorage();

    const nowTime = new Date().toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
    document.getElementById("kpi-file-label").textContent = `${DEFAULT_EXCEL_FILENAME} (${nowTime})`;
    updateSyncBadge(`Excel Synced • ${nowTime}`, true);
    renderAll();
    return { ok: true, count: parsed.length };
  } catch (err) {
    return { ok: false, reason: "error" };
  }
}

async function autoSyncDashboardData(silent = true) {
  const jsonResult = await tryFetchTable2Json();
  if (jsonResult.ok) {
    if (!silent) showToast(`Synced ${jsonResult.count} live records from Power Automate!`, "success");
    return true;
  }

  const excelResult = await tryFetchLocalExcel();
  if (excelResult.ok) {
    if (!silent) showToast(`Synced ${excelResult.count} records from ${DEFAULT_EXCEL_FILENAME}!`, "success");
    return true;
  }

  const labelEl = document.getElementById("kpi-file-label");
  if (labelEl && labelEl.textContent === "Auto-Syncing...") {
    labelEl.textContent = "Awaiting First Flow Sync / Excel Upload";
  }

  if (!silent) {
    if (jsonResult.reason === "empty") {
      showToast("table2_data.json is currently empty (0 rows). Trigger a Power Automate run or use 'Upload Excel (.xlsx)'.", "warning");
    } else {
      showToast("No live table2_data.json or local Excel found yet. Trigger Power Automate or click 'Upload Excel (.xlsx)'.", "info");
    }
  }
  return false;
}

function startAutomaticSyncLoop() {
  if (syncTimerId) clearInterval(syncTimerId);
  syncTimerId = setInterval(() => {
    autoSyncDashboardData(true);
  }, AUTO_SYNC_INTERVAL_MS);
}

// =========================================================================
// 6. KPI DRILL-DOWN & DATA HEALTH GUARDRAILS
// =========================================================================
function updateKpiBoxHighlights() {
  document.querySelectorAll(".kpi-drill-box").forEach(box => {
    if (box.id === activeKpiId) {
      box.classList.add("ring-2", "ring-indigo-600", "shadow-sm");
    } else {
      box.classList.remove("ring-2", "ring-indigo-600", "shadow-sm");
    }
  });
}

function applyKpiDrilldown(boxId, timeframe, status, asset, specialMode) {
  if (activeKpiId === boxId) {
    resetAllFilters();
    return;
  }

  activeKpiId = boxId;
  filterMissingOnly = false;
  document.getElementById("search-input").value = "";
  document.getElementById("timeframe-filter").value = timeframe || "ALL";
  document.getElementById("status-filter").value = status || "ALL";
  document.getElementById("asset-filter").value = asset || "ALL";

  if (specialMode === "MODIFIED") {
    setAlertTab("MODIFIED");
    showToast("Filtered Alert Feed to Data Modified Alerts.", "info");
  }

  updateKpiBoxHighlights();
  renderTable();
}

function resetAllFilters() {
  activeKpiId = null;
  filterMissingOnly = false;
  document.getElementById("search-input").value = "";
  document.getElementById("timeframe-filter").value = "ALL";
  document.getElementById("asset-filter").value = "ALL";
  document.getElementById("status-filter").value = "ALL";
  updateKpiBoxHighlights();
  renderTable();
}

function filterMissingData() {
  activeKpiId = null;
  filterMissingOnly = !filterMissingOnly;
  updateKpiBoxHighlights();
  renderTable();
}

function evaluateDataHealth() {
  const banner = document.getElementById("data-health-banner");
  const msgEl = document.getElementById("data-health-message");
  const dedupBtn = document.getElementById("btn-deduplicate");
  const missingBtn = document.getElementById("btn-filter-missing");
  if (!banner || !msgEl) return;

  const seenIds = new Set();
  const duplicateIds = new Set();
  let missingFieldsCount = 0;

  candidates.forEach(c => {
    const idKey = String(c.ID).trim();
    if (seenIds.has(idKey)) duplicateIds.add(idKey);
    else seenIds.add(idKey);

    if (!c.nJDate || !c.nJEID) {
      missingFieldsCount++;
    }
  });

  if (duplicateIds.size === 0 && missingFieldsCount === 0) {
    banner.classList.add("hidden");
    return;
  }

  banner.classList.remove("hidden");
  const parts = [];
  if (duplicateIds.size > 0) {
    parts.push(`${duplicateIds.size} duplicate ID(s) found in Table2 (#${Array.from(duplicateIds).slice(0, 5).join(", #")})`);
    dedupBtn.classList.remove("hidden");
  } else {
    dedupBtn.classList.add("hidden");
  }

  if (missingFieldsCount > 0) {
    parts.push(`${missingFieldsCount} record(s) missing nJDate or nJEID`);
    missingBtn.classList.remove("hidden");
  } else {
    missingBtn.classList.add("hidden");
  }

  msgEl.textContent = parts.join(" • ") + ".";
}

function deduplicateCandidates() {
  const mapById = new Map();
  candidates.forEach(c => {
    const key = String(c.ID).trim();
    mapById.set(key, c);
  });
  const beforeCount = candidates.length;
  candidates = Array.from(mapById.values());
  const removed = beforeCount - candidates.length;
  saveCandidatesToStorage();
  renderAll();
  showToast(`Removed ${removed} duplicate row(s) from Table2 view (kept latest records).`, "success");
}

function dismissSingleAlert(alertId) {
  if (!dismissedAlertIds.includes(alertId)) {
    dismissedAlertIds.push(alertId);
    saveDismissedAlertsToStorage();
  }
  modificationAlerts = modificationAlerts.filter(m => m.id !== alertId);
  saveModAlertsToStorage();
  renderAll();
  showToast("Alert dismissed from feed.", "info");
}

// =========================================================================
// 7. RENDER KPIS, SPOTLIGHT RADAR, CHARTS, TABLE & ALERT FEED
// =========================================================================
function renderKPIs() {
  let lateWeek = 0, lateMonth = 0;
  let thuFriWeek = 0, thuFriMonth = 0;
  let modifiedWeek = 0, modifiedMonth = 0;
  let laptopWeek = 0, laptopMonth = 0;
  let desktopWeek = 0, desktopMonth = 0;

  candidates.forEach(row => {
    const { isLate, isThuFri } = evaluateEntryStatus(row);
    const activityDate = row.Created || row.nJDate;
    const inWeek = isInThisWeek(activityDate);
    const inMonth = isInThisMonth(activityDate);

    if (isLate) {
      if (inWeek) lateWeek++;
      if (inMonth) lateMonth++;
    } else if (isThuFri) {
      if (inWeek) thuFriWeek++;
      if (inMonth) thuFriMonth++;
    }

    if (hasAsset(row, "laptop")) {
      if (inWeek) laptopWeek++;
      if (inMonth) laptopMonth++;
    }

    if (hasAsset(row, "desktop")) {
      if (inWeek) desktopWeek++;
      if (inMonth) desktopMonth++;
    }
  });

  modificationAlerts.forEach(alert => {
    const modDate = alert.modifiedDate || (alert.timestamp ? alert.timestamp.split(" ")[0] : getTodayISO());
    if (isInThisWeek(modDate)) modifiedWeek++;
    if (isInThisMonth(modDate)) modifiedMonth++;
  });

  document.getElementById("kpi-late-week").textContent = lateWeek;
  document.getElementById("kpi-late-month").textContent = lateMonth;

  document.getElementById("kpi-thufri-week").textContent = thuFriWeek;
  document.getElementById("kpi-thufri-month").textContent = thuFriMonth;

  document.getElementById("kpi-modified-week").textContent = modifiedWeek;
  document.getElementById("kpi-modified-month").textContent = modifiedMonth;

  document.getElementById("kpi-laptop-week").textContent = laptopWeek;
  document.getElementById("kpi-laptop-month").textContent = laptopMonth;

  document.getElementById("kpi-desktop-week").textContent = desktopWeek;
  document.getElementById("kpi-desktop-month").textContent = desktopMonth;

  const totalCount = candidates.length;
  const lateTotal = candidates.filter(r => evaluateEntryStatus(r).isLate).length;
  const thuFriTotal = candidates.filter(r => evaluateEntryStatus(r).isThuFri).length;
  const onTimeTotal = Math.max(0, totalCount - lateTotal - thuFriTotal);
  const onTimePct = totalCount > 0 ? Math.round((onTimeTotal / totalCount) * 100) : 100;

  document.getElementById("strip-total-records").textContent = totalCount;
  document.getElementById("strip-combined-week").textContent = lateWeek + thuFriWeek;
  document.getElementById("strip-combined-month").textContent = lateMonth + thuFriMonth;
  document.getElementById("strip-modified-count").textContent = modificationAlerts.length;

  const rateEl = document.getElementById("strip-ontime-rate");
  if (rateEl) rateEl.textContent = `${onTimePct}%`;

  const barOnTime = document.getElementById("sla-bar-ontime");
  const barThuFri = document.getElementById("sla-bar-thufri");
  const barLate = document.getElementById("sla-bar-late");
  if (barOnTime && barThuFri && barLate) {
    if (totalCount === 0) {
      barOnTime.style.width = "100%";
      barThuFri.style.width = "0%";
      barLate.style.width = "0%";
    } else {
      barOnTime.style.width = `${(onTimeTotal / totalCount) * 100}%`;
      barThuFri.style.width = `${(thuFriTotal / totalCount) * 100}%`;
      barLate.style.width = `${(lateTotal / totalCount) * 100}%`;
    }
  }

  const countOnTimeEl = document.getElementById("sla-count-ontime");
  const countThuFriEl = document.getElementById("sla-count-thufri");
  const countLateEl = document.getElementById("sla-count-late");
  if (countOnTimeEl) countOnTimeEl.textContent = onTimeTotal;
  if (countThuFriEl) countThuFriEl.textContent = thuFriTotal;
  if (countLateEl) countLateEl.textContent = lateTotal;
}

function renderUpcomingSpotlight() {
  const rowEl = document.getElementById("upcoming-cards-row");
  const pillEl = document.getElementById("upcoming-count-pill");
  if (!rowEl || !pillEl) return;

  const todayDt = parseLocalDate(getTodayISO());
  const msPerDay = 86400000;

  const upcoming = candidates
    .map(c => {
      const jDt = parseLocalDate(c.nJDate);
      if (!jDt || !todayDt) return null;
      const diffDays = Math.round((jDt.getTime() - todayDt.getTime()) / msPerDay);
      if (diffDays < 0 || diffDays > 14) return null;
      return { ...c, diffDays };
    })
    .filter(Boolean)
    .sort((a, b) => a.diffDays - b.diffDays);

  pillEl.textContent = `${upcoming.length} Upcoming`;

  if (upcoming.length === 0) {
    rowEl.innerHTML = `
      <div class="col-span-full bg-white/5 border border-white/10 rounded-xl px-4 py-3 text-xs text-indigo-200">
        No candidates scheduled to join within the next 14 days.
      </div>
    `;
    return;
  }

  rowEl.innerHTML = upcoming.slice(0, 4).map(c => {
    const { isLate } = evaluateEntryStatus(c);
    const dayTag = c.diffDays === 0
      ? `<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-rose-500 text-white">JOINING TODAY</span>`
      : c.diffDays <= 3
        ? `<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-amber-400 text-slate-950">IN ${c.diffDays}D</span>`
        : `<span class="px-2 py-0.5 rounded-full text-[10px] font-semibold bg-emerald-400/20 text-emerald-300 border border-emerald-400/30">IN ${c.diffDays}D</span>`;

    return `
      <button type="button" onclick="openCandidateDrawer(${Number(c.ID)})" class="text-left bg-white/10 hover:bg-white/15 border border-white/15 rounded-xl p-3.5 transition cursor-pointer flex flex-col justify-between gap-2 group">
        <div class="flex items-center justify-between gap-2">
          <span class="text-[11px] font-mono text-indigo-300">${escapeHtml(c.nJEID || "#" + c.ID)}</span>
          ${dayTag}
        </div>
        <div>
          <p class="text-xs sm:text-sm font-bold text-white truncate group-hover:text-indigo-200 transition">${escapeHtml(c.nJName)}</p>
          <p class="text-[11px] text-indigo-200/80 mt-0.5">Join: <strong class="text-white">${escapeHtml(c.nJDate)}</strong> ${isLate ? "• 🚨 Late" : ""}</p>
        </div>
        <div class="text-[11px] text-indigo-200/90 truncate pt-1.5 border-t border-white/10">
          ${escapeHtml(c.nJAssetRequest || "No assets requested")}
        </div>
      </button>
    `;
  }).join("");
}

function openCandidateDrawer(id) {
  const record = candidates.find(c => Number(c.ID) === Number(id));
  if (!record) return;

  const drawer = document.getElementById("candidate-drawer");
  const avatarEl = document.getElementById("drawer-avatar");
  const idBadgeEl = document.getElementById("drawer-id-badge");
  const nameEl = document.getElementById("drawer-name");
  const eidEl = document.getElementById("drawer-eid");
  const bodyEl = document.getElementById("drawer-body");
  const editBtn = document.getElementById("drawer-edit-btn");

  if (!drawer || !bodyEl) return;

  avatarEl.textContent = getInitials(record.nJName);
  idBadgeEl.textContent = `SharePoint #${record.ID}`;
  nameEl.textContent = record.nJName || "Unnamed Candidate";
  eidEl.textContent = `Employee ID: ${record.nJEID || "Not Assigned"}`;

  const { isLate, isThuFri, dayName } = evaluateEntryStatus(record);
  const joinDt = parseLocalDate(record.nJDate);
  const createdDt = parseLocalDate(record.Created);
  let leadTimeSummary = "Unknown";
  if (joinDt && createdDt) {
    const diff = Math.round((joinDt.getTime() - createdDt.getTime()) / 86400000);
    if (diff < 0) leadTimeSummary = `${Math.abs(diff)} day(s) AFTER joining date (Late)`;
    else if (diff === 0) leadTimeSummary = "Same day as joining date (Late)";
    else leadTimeSummary = `${diff} day(s) before joining date`;
  }

  const recordMods = modificationAlerts.filter(m => Number(m.recordId) === Number(record.ID));
  const modHistoryHtml = recordMods.length > 0
    ? recordMods.map(m => `
        <div class="bg-violet-50/70 dark:bg-violet-950/40 border border-violet-200 dark:border-violet-800/60 rounded-xl p-3 text-xs space-y-1.5">
          <div class="flex items-center justify-between text-[11px] text-violet-700 dark:text-violet-300 font-semibold">
            <span>Modified by ${escapeHtml(m.modifiedBy)}</span>
            <span>${escapeHtml(m.timestamp)}</span>
          </div>
          ${(m.changes || []).map(ch => `
            <div class="bg-white dark:bg-slate-800 rounded-lg p-2 border border-violet-100 dark:border-slate-700">
              <span class="font-bold text-slate-700 dark:text-slate-200">${escapeHtml(ch.field)}:</span>
              <span class="text-rose-600 dark:text-rose-400 line-through">${escapeHtml(ch.before || "(empty)")}</span>
              <span class="text-slate-400 mx-1">&rarr;</span>
              <span class="text-emerald-700 dark:text-emerald-400 font-semibold">${escapeHtml(ch.after || "(empty)")}</span>
            </div>
          `).join("")}
        </div>
      `).join("")
    : `<p class="text-xs text-slate-400 dark:text-slate-500 italic">No critical field modifications logged for this record.</p>`;

  bodyEl.innerHTML = `
    <div class="grid grid-cols-2 gap-3">
      <div class="bg-slate-50 dark:bg-slate-800/70 p-3.5 rounded-xl border border-slate-200/80 dark:border-slate-700/70">
        <span class="text-[11px] font-semibold uppercase text-slate-400 block">Joining Date (nJDate)</span>
        <span class="text-sm font-bold text-slate-900 dark:text-white mt-0.5 block">${escapeHtml(record.nJDate || "Missing")}</span>
        <div class="mt-1">${getOnboardingSlaBadge(record.nJDate)}</div>
      </div>
      <div class="bg-slate-50 dark:bg-slate-800/70 p-3.5 rounded-xl border border-slate-200/80 dark:border-slate-700/70">
        <span class="text-[11px] font-semibold uppercase text-slate-400 block">Keyed In (Created)</span>
        <span class="text-sm font-bold text-slate-900 dark:text-white mt-0.5 block">${escapeHtml(record.Created || "-")}</span>
        <span class="text-[11px] text-slate-500 dark:text-slate-400 mt-1 block">${escapeHtml(dayName)}</span>
      </div>
    </div>

    <div class="bg-slate-50 dark:bg-slate-800/70 p-4 rounded-xl border border-slate-200/80 dark:border-slate-700/70 space-y-2">
      <div class="flex items-center justify-between">
        <span class="text-xs font-bold text-slate-700 dark:text-slate-200">Power Automate Evaluation</span>
        ${isLate
          ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-rose-100 dark:bg-rose-950/80 text-rose-700 dark:text-rose-300">🚨 Late Entry</span>`
          : isThuFri
            ? `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-100 dark:bg-amber-950/80 text-amber-800 dark:text-amber-300">📅 ${escapeHtml(dayName)} Entry</span>`
            : `<span class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-100 dark:bg-emerald-950/80 text-emerald-700 dark:text-emerald-300">✅ On Time</span>`
        }
      </div>
      <p class="text-xs text-slate-600 dark:text-slate-300">Lead Time: <strong class="text-slate-800 dark:text-white">${escapeHtml(leadTimeSummary)}</strong></p>
    </div>

    <div class="space-y-2">
      <span class="text-xs font-bold uppercase tracking-wider text-slate-500 dark:text-slate-400 block">IT Asset &amp; Account Provisioning</span>
      <div class="p-3.5 rounded-xl border border-slate-200/80 dark:border-slate-700/70 bg-white dark:bg-slate-800/70">
        ${formatAssetPills(record.nJAssetRequest)}
      </div>
    </div>

    ${(record.nJPosition || record.nJCompanyList) ? `
      <div class="grid grid-cols-2 gap-3 text-xs">
        <div class="bg-slate-50 dark:bg-slate-800/70 p-3 rounded-xl border border-slate-200/80 dark:border-slate-700/70">
          <span class="text-slate-400 block text-[11px]">Position</span>
          <span class="font-semibold text-slate-800 dark:text-slate-100">${escapeHtml(record.nJPosition || "-")}</span>
        </div>
        <div class="bg-slate-50 dark:bg-slate-800/70 p-3 rounded-xl border border-slate-200/80 dark:border-slate-700/70">
          <span class="text-slate-400 block text-[11px]">Company</span>
          <span class="font-semibold text-slate-800 dark:text-slate-100">${escapeHtml(record.nJCompanyList || "-")}</span>
        </div>
      </div>
    ` : ""}

    <div class="space-y-2">
      <span class="text-xs font-bold uppercase tracking-wider text-slate-500 dark:text-slate-400 block">Modification Audit Trail</span>
      ${modHistoryHtml}
    </div>
  `;

  editBtn.onclick = () => {
    closeCandidateDrawer();
    openEditModal(record.ID);
  };

  drawer.classList.remove("hidden");
  drawer.classList.add("flex");
  if (window.lucide) window.lucide.createIcons();
}

function closeCandidateDrawer() {
  const drawer = document.getElementById("candidate-drawer");
  if (!drawer) return;
  drawer.classList.add("hidden");
  drawer.classList.remove("flex");
}

function toggleAnalyticsSection() {
  analyticsVisible = !analyticsVisible;
  const sec = document.getElementById("analytics-section");
  const lbl = document.getElementById("analytics-toggle-label");
  if (sec) sec.classList.toggle("hidden", !analyticsVisible);
  if (lbl) lbl.textContent = analyticsVisible ? "Hide Charts" : "Show Charts";
  if (analyticsVisible) renderCharts();
}

function renderCharts() {
  if (typeof Chart === "undefined") return;
  const trendCanvas = document.getElementById("weekly-trend-chart");
  const assetCanvas = document.getElementById("asset-breakdown-chart");
  if (!trendCanvas || !assetCanvas) return;

  const isDark = isDarkModeActive();
  const tickColor = isDark ? "#94a3b8" : "#64748b";
  const gridColor = isDark ? "rgba(148, 163, 184, 0.12)" : "rgba(15, 23, 42, 0.06)";
  const legendColor = isDark ? "#cbd5e1" : "#334155";

  const { monday } = getCurrentWeekBounds();
  const weeks = [];
  for (let i = 7; i >= 0; i--) {
    const start = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() - i * 7);
    const end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 6);
    const label = start.toLocaleDateString("en-US", { month: "short", day: "numeric" });
    weeks.push({ label, start, end, onTime: 0, thuFri: 0, late: 0 });
  }

  let laptopCount = 0;
  let desktopCount = 0;

  candidates.forEach(row => {
    const { isLate, isThuFri } = evaluateEntryStatus(row);
    const actDate = parseLocalDate(row.Created || row.nJDate);

    if (actDate) {
      for (const wk of weeks) {
        if (actDate >= wk.start && actDate <= wk.end) {
          if (isLate) wk.late++;
          else if (isThuFri) wk.thuFri++;
          else wk.onTime++;
          break;
        }
      }
    }

    if (hasAsset(row, "laptop")) laptopCount++;
    if (hasAsset(row, "desktop")) desktopCount++;
  });

  if (weeklyTrendChart) weeklyTrendChart.destroy();
  weeklyTrendChart = new Chart(trendCanvas.getContext("2d"), {
    type: "bar",
    data: {
      labels: weeks.map(w => w.label),
      datasets: [
        {
          label: "On Time",
          data: weeks.map(w => w.onTime),
          backgroundColor: "#10b981",
          borderRadius: 4
        },
        {
          label: "Thu / Fri Entry",
          data: weeks.map(w => w.thuFri),
          backgroundColor: "#f59e0b",
          borderRadius: 4
        },
        {
          label: "Late Entry",
          data: weeks.map(w => w.late),
          backgroundColor: "#f43f5e",
          borderRadius: 4
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: "bottom",
          labels: { color: legendColor, boxWidth: 12, font: { size: 11, family: "Inter" } }
        }
      },
      scales: {
        x: { stacked: true, grid: { display: false }, ticks: { color: tickColor, font: { size: 11 } } },
        y: { stacked: true, beginAtZero: true, grid: { color: gridColor }, ticks: { color: tickColor, stepSize: 1, font: { size: 11 } } }
      }
    }
  });

  if (assetBreakdownChart) assetBreakdownChart.destroy();
  assetBreakdownChart = new Chart(assetCanvas.getContext("2d"), {
    type: "bar",
    data: {
      labels: ["Laptop", "Desktop"],
      datasets: [
        {
          label: "Requested Units",
          data: [laptopCount, desktopCount],
          backgroundColor: ["#10b981", "#6366f1"],
          borderRadius: 8,
          barThickness: 36
        }
      ]
    },
    options: {
      indexAxis: "y",
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false }
      },
      scales: {
        x: { beginAtZero: true, grid: { color: gridColor }, ticks: { color: tickColor, stepSize: 1, font: { size: 11 } } },
        y: { grid: { display: false }, ticks: { color: legendColor, font: { size: 12, weight: "600" } } }
      }
    }
  });
}

function handleSort(column) {
  if (sortColumn === column) {
    sortDirection = sortDirection === "asc" ? "desc" : "asc";
  } else {
    sortColumn = column;
    sortDirection = "asc";
  }
  renderTable();
}

function renderTable() {
  const tbody = document.getElementById("excel-table-body");
  const emptyState = document.getElementById("empty-table-state");
  const countBadge = document.getElementById("table-count-badge");
  const filterBar = document.getElementById("active-filter-bar");
  const filterSummary = document.getElementById("active-filter-summary");

  const searchVal = (document.getElementById("search-input").value || "").toLowerCase().trim();
  const timeframeVal = document.getElementById("timeframe-filter").value;
  const assetVal = document.getElementById("asset-filter").value;
  const statusVal = document.getElementById("status-filter").value;

  const hasPositionData = candidates.some(r => String(r.nJPosition || "").trim() !== "");
  const hasCompanyData = candidates.some(r => String(r.nJCompanyList || "").trim() !== "");

  const thPos = document.getElementById("th-nJPosition");
  const thComp = document.getElementById("th-nJCompanyList");
  if (thPos) thPos.style.display = hasPositionData ? "" : "none";
  if (thComp) thComp.style.display = hasCompanyData ? "" : "none";

  const activeLabels = [];
  if (timeframeVal !== "ALL") activeLabels.push(`Timeframe: ${timeframeVal === "WEEK" ? "This Week" : "This Month"}`);
  if (statusVal !== "ALL") activeLabels.push(`Status: ${statusVal}`);
  if (assetVal !== "ALL") activeLabels.push(`Asset: ${assetVal}`);
  if (filterMissingOnly) activeLabels.push("Missing nJDate / nJEID");
  if (searchVal) activeLabels.push(`Search: "${searchVal}"`);

  if (filterBar && filterSummary) {
    if (activeLabels.length > 0) {
      filterBar.classList.remove("hidden");
      filterBar.classList.add("flex");
      filterSummary.textContent = activeLabels.join(" • ");
    } else {
      filterBar.classList.add("hidden");
      filterBar.classList.remove("flex");
    }
  }

  ["ID", "nJEID", "nJName", "nJPosition", "nJCompanyList", "nJDate", "nJAssetRequest"].forEach(col => {
    const el = document.getElementById(`sort-${col}`);
    if (el) {
      el.textContent = sortColumn === col ? (sortDirection === "asc" ? "↑" : "↓") : "↕";
    }
  });

  const filtered = candidates.filter(row => {
    const { isLate, isThuFri } = evaluateEntryStatus(row);
    const activityDate = row.Created || row.nJDate;

    if (filterMissingOnly && row.nJDate && row.nJEID) return false;

    if (timeframeVal === "WEEK" && !isInThisWeek(activityDate)) return false;
    if (timeframeVal === "MONTH" && !isInThisMonth(activityDate)) return false;

    if (assetVal === "LAPTOP" && !hasAsset(row, "laptop")) return false;
    if (assetVal === "DESKTOP" && !hasAsset(row, "desktop")) return false;

    if (statusVal === "LATE" && !isLate) return false;
    if (statusVal === "THUFRI" && !isThuFri) return false;
    if (statusVal === "ONTIME" && (isLate || isThuFri)) return false;

    if (searchVal) {
      const haystack = [
        row.ID,
        row.nJEID,
        row.nJName,
        row.nJPosition,
        row.nJCompanyList,
        row.nJDate,
        row.nJAssetRequest
      ].join(" ").toLowerCase();
      if (!haystack.includes(searchVal)) return false;
    }
    return true;
  });

  filtered.sort((a, b) => {
    let valA = a[sortColumn] ?? "";
    let valB = b[sortColumn] ?? "";
    if (sortColumn === "ID") {
      valA = Number(valA) || 0;
      valB = Number(valB) || 0;
    } else {
      valA = String(valA).toLowerCase();
      valB = String(valB).toLowerCase();
    }
    if (valA < valB) return sortDirection === "asc" ? -1 : 1;
    if (valA > valB) return sortDirection === "asc" ? 1 : -1;
    return 0;
  });

  countBadge.textContent = `Showing ${filtered.length} of ${candidates.length} records`;

  if (filtered.length === 0) {
    tbody.innerHTML = "";
    emptyState.classList.remove("hidden");
    return;
  }

  emptyState.classList.add("hidden");
  tbody.innerHTML = filtered.map(row => {
    const { isLate, isThuFri, dayName } = evaluateEntryStatus(row);
    let statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium bg-emerald-50 dark:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800/60">On Time</span>`;
    if (isLate) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-50 dark:bg-rose-950/70 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-800/60">🚨 Late Entry</span>`;
    } else if (isThuFri) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 dark:bg-amber-950/70 text-amber-700 dark:text-amber-300 border border-amber-200 dark:border-amber-800/60">📅 ${escapeHtml(dayName)}</span>`;
    }

    const modBadge = row.isModified
      ? `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-violet-50 dark:bg-violet-950/70 text-violet-700 dark:text-violet-300 border border-violet-200 dark:border-violet-800/60">✏️ Modified</span>`
      : "";

    const simBadge = row.isSimulated
      ? `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-sky-50 dark:bg-sky-950/70 text-sky-700 dark:text-sky-300 border border-sky-200 dark:border-sky-800/60">Simulated</span>`
      : "";

    const slaBadge = getOnboardingSlaBadge(row.nJDate);

    const posCell = hasPositionData
      ? `<td class="py-3 px-3 text-slate-700 dark:text-slate-300 text-xs">${escapeHtml(row.nJPosition || "-")}</td>`
      : "";
    const compCell = hasCompanyData
      ? `<td class="py-3 px-3 text-slate-600 dark:text-slate-400 text-xs">${escapeHtml(row.nJCompanyList || "-")}</td>`
      : "";

    return `
      <tr class="hover:bg-indigo-50/40 dark:hover:bg-slate-800/60 transition group">
        <td class="py-3 px-3 font-mono text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">#${escapeHtml(row.ID)}</td>
        <td class="py-3 px-3 font-semibold text-indigo-600 dark:text-indigo-400 text-xs whitespace-nowrap">${escapeHtml(row.nJEID || "-")}</td>
        <td class="py-3 px-3 max-w-[240px]">
          <div class="flex items-center gap-2.5">
            <div class="w-8 h-8 rounded-xl bg-gradient-to-br from-indigo-100 to-slate-100 dark:from-indigo-950 dark:to-slate-800 text-indigo-700 dark:text-indigo-300 font-bold text-xs flex items-center justify-center shrink-0 border border-indigo-200/60 dark:border-indigo-800/60">
              ${escapeHtml(getInitials(row.nJName))}
            </div>
            <div class="min-w-0">
              <button type="button" onclick="openCandidateDrawer(${Number(row.ID)})" class="text-left font-semibold text-slate-900 dark:text-slate-100 hover:text-indigo-600 dark:hover:text-indigo-400 leading-snug break-words cursor-pointer transition">
                ${escapeHtml(row.nJName)}
              </button>
              <div class="flex flex-wrap items-center gap-1 mt-1">${statusBadge}${modBadge}${simBadge}</div>
            </div>
          </div>
        </td>
        ${posCell}
        ${compCell}
        <td class="py-3 px-3 whitespace-nowrap">
          <div class="font-medium text-slate-800 dark:text-slate-200 text-xs">${escapeHtml(row.nJDate || "Missing")}</div>
          <div class="flex items-center gap-1.5 mt-0.5">
            <span class="text-[11px] text-slate-400 dark:text-slate-500">Keyed: ${escapeHtml(row.Created || "-")}</span>
            ${slaBadge}
          </div>
        </td>
        <td class="py-3 px-3">
          ${formatAssetPills(row.nJAssetRequest)}
        </td>
        <td class="py-3 px-3 text-right whitespace-nowrap">
          <div class="inline-flex items-center justify-end gap-1.5">
            <button type="button" onclick="openCandidateDrawer(${Number(row.ID)})" class="inline-flex items-center justify-center p-1.5 rounded-lg text-xs font-semibold bg-white dark:bg-slate-800 text-indigo-600 dark:text-indigo-400 border border-slate-300 dark:border-slate-700 hover:bg-indigo-50 dark:hover:bg-slate-700 hover:border-indigo-300 transition cursor-pointer" title="Inspect candidate details">
              <i data-lucide="eye" class="w-3.5 h-3.5"></i>
            </button>
            <button type="button" onclick="openEditModal(${Number(row.ID)})" class="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 border border-slate-300 dark:border-slate-700 hover:bg-indigo-50 dark:hover:bg-slate-700 hover:text-indigo-700 dark:hover:text-indigo-300 hover:border-indigo-300 transition cursor-pointer" title="Edit record">
              <i data-lucide="pencil" class="w-3.5 h-3.5"></i>
              <span>Edit</span>
            </button>
            <button type="button" onclick="deleteCandidate(${Number(row.ID)})" class="inline-flex items-center justify-center p-1.5 rounded-lg text-xs font-semibold bg-white dark:bg-slate-800 text-rose-600 dark:text-rose-400 border border-slate-300 dark:border-slate-700 hover:bg-rose-50 dark:hover:bg-rose-950/60 hover:border-rose-300 transition cursor-pointer" title="Delete row">
              <i data-lucide="trash-2" class="w-3.5 h-3.5"></i>
            </button>
          </div>
        </td>
      </tr>
    `;
  }).join("");

  if (window.lucide) window.lucide.createIcons();
}

function buildCombinedAlerts() {
  const entryAlerts = [];
  candidates.forEach(row => {
    const alertId = `ENT-${row.ID}`;
    if (dismissedAlertIds.includes(alertId)) return;

    const { isLate, isThuFri, dayName } = evaluateEntryStatus(row);
    if (isLate || isThuFri) {
      entryAlerts.push({
        id: alertId,
        category: "ENTRY",
        subType: isLate ? "LATE" : "THUFRI",
        dayName: dayName,
        sortDate: row.Created || row.nJDate || "",
        timestamp: `${row.Created || row.nJDate} 09:00 AM`,
        recordId: row.ID,
        candidateName: row.nJName,
        position: row.nJPosition || "-",
        company: row.nJCompanyList || "-",
        joinDate: row.nJDate,
        createdDate: row.Created,
        asset: row.nJAssetRequest
      });
    }
  });

  const modAlertsMapped = modificationAlerts
    .filter(m => !dismissedAlertIds.includes(m.id))
    .map(m => ({
      ...m,
      category: "MODIFIED",
      sortDate: m.modifiedDate || (m.timestamp ? m.timestamp.split(" ")[0] : "")
    }));

  return [...modAlertsMapped, ...entryAlerts].sort((a, b) => {
    if (a.sortDate === b.sortDate) return String(b.id).localeCompare(String(a.id));
    return String(b.sortDate).localeCompare(String(a.sortDate));
  });
}

function setAlertTab(tab) {
  currentAlertTab = tab;
  document.querySelectorAll(".alert-tab").forEach(btn => {
    const isActive = btn.getAttribute("data-tab") === tab;
    btn.className = isActive
      ? "alert-tab px-3 py-1.5 rounded-lg text-xs font-semibold bg-white text-slate-900 transition cursor-pointer whitespace-nowrap"
      : "alert-tab px-3 py-1.5 rounded-lg text-xs font-medium bg-white/10 text-indigo-100 hover:bg-white/20 transition cursor-pointer whitespace-nowrap";
  });
  renderAlerts();
}

function renderAlerts() {
  const container = document.getElementById("alert-feed-container");
  const allAlerts = buildCombinedAlerts();

  const entryCount = allAlerts.filter(a => a.category === "ENTRY").length;
  const modCount = allAlerts.filter(a => a.category === "MODIFIED").length;

  document.getElementById("count-tab-ALL").textContent = allAlerts.length;
  document.getElementById("count-tab-ENTRY").textContent = entryCount;
  document.getElementById("count-tab-MODIFIED").textContent = modCount;

  const visibleAlerts = allAlerts.filter(a => {
    if (currentAlertTab === "ALL") return true;
    return a.category === currentAlertTab;
  });

  if (visibleAlerts.length === 0) {
    container.innerHTML = `
      <div class="py-12 px-4 text-center">
        <div class="w-11 h-11 rounded-full bg-slate-200/70 dark:bg-slate-800 text-slate-400 flex items-center justify-center mx-auto mb-3">
          <i data-lucide="bell-off" class="w-5 h-5"></i>
        </div>
        <p class="text-sm font-semibold text-slate-700 dark:text-slate-200">No alerts in this view</p>
        <p class="text-xs text-slate-500 dark:text-slate-400 mt-1">Simulate an entry or edit a row to trigger a Flow Bot alert.</p>
      </div>
    `;
    if (window.lucide) window.lucide.createIcons();
    return;
  }

  container.innerHTML = visibleAlerts.map(alert => {
    if (alert.category === "MODIFIED") {
      const changesHtml = (alert.changes || []).map(ch => `
        <div class="bg-slate-50 dark:bg-slate-800/80 rounded-lg p-2 border border-slate-200/80 dark:border-slate-700 text-xs">
          <div class="font-semibold text-slate-700 dark:text-slate-200 mb-1">${escapeHtml(ch.field)}</div>
          <div class="flex flex-col gap-0.5">
            <span class="text-rose-600 dark:text-rose-400 line-through">Before: ${escapeHtml(ch.before || "(empty)")}</span>
            <span class="text-emerald-700 dark:text-emerald-400 font-medium">After: ${escapeHtml(ch.after || "(empty)")}</span>
          </div>
        </div>
      `).join("");

      return `
        <div class="bg-white dark:bg-slate-900 rounded-xl p-4 border border-violet-200 dark:border-violet-800/60 shadow-xs space-y-2.5 animate-slide-in">
          <div class="flex items-center justify-between gap-2">
            <span class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-violet-100 dark:bg-violet-950/80 text-violet-800 dark:text-violet-300">
              ✏️ DATA MODIFIED ALERT
            </span>
            <div class="flex items-center gap-2">
              <span class="text-[11px] text-slate-400">${escapeHtml(alert.timestamp)}</span>
              <button type="button" onclick="dismissSingleAlert('${escapeHtml(alert.id)}')" class="text-slate-400 hover:text-rose-600 dark:hover:text-rose-400 text-sm font-bold leading-none cursor-pointer" title="Dismiss alert">&times;</button>
            </div>
          </div>
          <div>
            <p class="text-sm font-bold text-slate-900 dark:text-white">${escapeHtml(alert.candidateName)} <span class="text-xs font-mono text-slate-400">(#${escapeHtml(alert.recordId)})</span></p>
            <p class="text-xs text-slate-500 dark:text-slate-400">Updated by <span class="font-medium text-slate-700 dark:text-slate-200">${escapeHtml(alert.modifiedBy)}</span></p>
          </div>
          <div class="space-y-1.5">${changesHtml}</div>
        </div>
      `;
    }

    const isLate = alert.subType === "LATE";
    const badgeClass = isLate
      ? "bg-rose-100 dark:bg-rose-950/80 text-rose-800 dark:text-rose-300"
      : "bg-amber-100 dark:bg-amber-950/80 text-amber-800 dark:text-amber-300";
    const borderClass = isLate
      ? "border-rose-200 dark:border-rose-800/60"
      : "border-amber-200 dark:border-amber-800/60";
    const titleText = isLate
      ? "🚨 LATE RECRUITMENT ENTRY"
      : `📅 ${String(alert.dayName || "THU/FRI").toUpperCase()} ENTRY ALERT`;

    return `
      <div class="bg-white dark:bg-slate-900 rounded-xl p-4 border ${borderClass} shadow-xs space-y-2 animate-slide-in">
        <div class="flex items-center justify-between gap-2">
          <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold ${badgeClass}">
            ${escapeHtml(titleText)}
          </span>
          <div class="flex items-center gap-2">
            <span class="text-[11px] text-slate-400">${escapeHtml(alert.timestamp)}</span>
            <button type="button" onclick="dismissSingleAlert('${escapeHtml(alert.id)}')" class="text-slate-400 hover:text-rose-600 dark:hover:text-rose-400 text-sm font-bold leading-none cursor-pointer" title="Dismiss alert">&times;</button>
          </div>
        </div>
        <div>
          <p class="text-sm font-bold text-slate-900 dark:text-white">${escapeHtml(alert.candidateName)} <span class="text-xs font-mono text-slate-400">(#${escapeHtml(alert.recordId)})</span></p>
          <p class="text-xs text-slate-600 dark:text-slate-400">${escapeHtml(alert.position)} &bull; ${escapeHtml(alert.company)}</p>
        </div>
        <div class="grid grid-cols-2 gap-2 pt-1.5 border-t border-slate-100 dark:border-slate-800 text-xs">
          <div>
            <span class="text-slate-400 block text-[11px]">Joining Date</span>
            <span class="font-semibold text-slate-800 dark:text-slate-200">${escapeHtml(alert.joinDate)}</span>
          </div>
          <div>
            <span class="text-slate-400 block text-[11px]">Keyed In Date</span>
            <span class="font-semibold ${isLate ? "text-rose-600 dark:text-rose-400" : "text-amber-700 dark:text-amber-400"}">${escapeHtml(alert.createdDate)}</span>
          </div>
        </div>
      </div>
    `;
  }).join("");

  if (window.lucide) window.lucide.createIcons();
}

function clearAlerts() {
  modificationAlerts = [];
  dismissedAlertIds = [];
  candidates.forEach(c => { c.isModified = false; });
  saveCandidatesToStorage();
  saveModAlertsToStorage();
  saveDismissedAlertsToStorage();
  renderAll();
  showToast("Cleared modification alerts and reset dismissed feed.", "info");
}

function renderAll() {
  updatePeriodLabels();
  renderKPIs();
  renderUpcomingSpotlight();
  evaluateDataHealth();
  renderTable();
  renderAlerts();
  renderCharts();
}

// =========================================================================
// 8. MODAL HANDLERS (EDIT RECORD, DELETE ROW & NEW ENTRY SIMULATION)
// =========================================================================
function deleteCandidate(id) {
  const target = candidates.find(c => Number(c.ID) === Number(id));
  if (!target) return;

  candidates = candidates.filter(c => Number(c.ID) !== Number(id));
  modificationAlerts = modificationAlerts.filter(m => Number(m.recordId) !== Number(id));
  saveCandidatesToStorage();
  saveModAlertsToStorage();
  renderAll();
  showToast(`Deleted record #${id} (${target.nJName}).`, "info");
}

function openEditModal(id) {
  const record = candidates.find(c => Number(c.ID) === Number(id));
  if (!record) return;

  document.getElementById("edit-id").value = record.ID;
  document.getElementById("edit-id-display").value = `#${record.ID}`;
  document.getElementById("edit-njeid").value = record.nJEID || "";
  document.getElementById("edit-njname").value = record.nJName || "";
  document.getElementById("edit-njdate").value = record.nJDate || "";
  document.getElementById("edit-njasset").value = record.nJAssetRequest || "";

  const modal = document.getElementById("edit-modal");
  modal.classList.remove("hidden");
  modal.classList.add("flex");
  if (window.lucide) window.lucide.createIcons();
}

function closeEditModal() {
  const modal = document.getElementById("edit-modal");
  modal.classList.add("hidden");
  modal.classList.remove("flex");
}

document.getElementById("edit-form").addEventListener("submit", function (e) {
  e.preventDefault();
  const id = Number(document.getElementById("edit-id").value);
  const record = candidates.find(c => Number(c.ID) === id);
  if (!record) return;

  const newEID = document.getElementById("edit-njeid").value.trim();
  const newName = document.getElementById("edit-njname").value.trim();
  const newDate = document.getElementById("edit-njdate").value.trim();
  const newAsset = document.getElementById("edit-njasset").value.trim();
  const modifiedBy = document.getElementById("edit-modified-by").value.trim() || "Mohamad Nasrullah";

  const changes = [];
  if (String(record.nJEID || "") !== newEID) {
    changes.push({ field: "nJEID", before: record.nJEID, after: newEID });
  }
  if (String(record.nJName || "") !== newName) {
    changes.push({ field: "nJName", before: record.nJName, after: newName });
  }
  if (String(record.nJDate || "") !== newDate) {
    changes.push({ field: "nJDate", before: record.nJDate, after: newDate });
  }
  if (String(record.nJAssetRequest || "") !== newAsset) {
    changes.push({ field: "nJAssetRequest", before: record.nJAssetRequest, after: newAsset });
  }

  record.nJEID = newEID;
  record.nJName = newName;
  record.nJDate = newDate;
  record.nJAssetRequest = newAsset;

  if (changes.length > 0) {
    record.isModified = true;
    const todayStr = getTodayISO();
    modificationAlerts.unshift({
      id: "MOD-" + Math.floor(1000 + Math.random() * 9000),
      type: "MODIFIED",
      modifiedDate: todayStr,
      timestamp: `${todayStr} ` + new Date().toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit" }),
      recordId: id,
      candidateName: newName,
      modifiedBy: modifiedBy,
      changes: changes
    });
    saveCandidatesToStorage();
    saveModAlertsToStorage();
    showToast(`Excel row #${id} updated & Before/After Teams alert fired!`, "warning");
  } else {
    saveCandidatesToStorage();
    showToast("No changes detected in monitored fields (nJEID, nJName, nJDate, nJAssetRequest).", "info");
  }

  closeEditModal();
  renderAll();
});

function openNewEntryModal() {
  const todayStr = getTodayISO();
  document.getElementById("new-njdate").value = todayStr;
  document.getElementById("new-created").value = todayStr;
  const modal = document.getElementById("new-entry-modal");
  modal.classList.remove("hidden");
  modal.classList.add("flex");
  if (window.lucide) window.lucide.createIcons();
}

function closeNewEntryModal() {
  const modal = document.getElementById("new-entry-modal");
  modal.classList.add("hidden");
  modal.classList.remove("flex");
}

document.getElementById("new-entry-form").addEventListener("submit", function (e) {
  e.preventDefault();
  const maxId = candidates.reduce((max, c) => Math.max(max, Number(c.ID) || 0), 3168);
  const selectedAssets = Array.from(document.querySelectorAll('input[name="new-asset-cb"]:checked'))
    .map(cb => cb.value)
    .join(", ");

  const newRow = {
    ID: maxId + 1,
    nJEID: document.getElementById("new-njeid").value.trim(),
    nJName: document.getElementById("new-njname").value.trim(),
    nJPosition: document.getElementById("new-position").value.trim(),
    nJCompanyList: document.getElementById("new-company").value,
    nJDate: document.getElementById("new-njdate").value,
    Created: document.getElementById("new-created").value,
    nJAssetRequest: selectedAssets || "None",
    isModified: false,
    isSimulated: true
  };

  candidates.unshift(newRow);
  saveCandidatesToStorage();

  const { isLate, isThuFri, dayName } = evaluateEntryStatus(newRow);

  closeNewEntryModal();
  this.reset();
  renderAll();

  if (isLate) {
    showToast(`🚨 Late Recruitment Entry Alert fired for ${newRow.nJName}!`, "danger");
  } else if (isThuFri) {
    showToast(`📅 ${dayName} Entry Alert fired for ${newRow.nJName}!`, "warning");
  } else {
    showToast(`Added ${newRow.nJName} (#${newRow.ID}) to Table2 (On-time entry).`, "success");
  }
});

// =========================================================================
// 9. MANUAL EXCEL UPLOAD & EXECUTIVE SUMMARY REPORT EXPORT (.XLSX)
// =========================================================================
document.getElementById("excel-upload-input").addEventListener("change", function (e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function (evt) {
    try {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: "array" });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });

      if (!jsonRows || jsonRows.length === 0) {
        showToast("The uploaded Excel file appears to be empty.", "warning");
        return;
      }

      const parsedCandidates = normalizeIncomingRows(jsonRows);
      candidates = parsedCandidates;
      modificationAlerts = [];
      dismissedAlertIds = [];
      saveCandidatesToStorage();
      saveModAlertsToStorage();
      saveDismissedAlertsToStorage();

      document.getElementById("kpi-file-label").textContent = file.name;
      updateSyncBadge(`Manual File • ${file.name}`, false);

      renderAll();
      showToast(`Loaded ${parsedCandidates.length} rows from "${file.name}".`, "success");
    } catch (err) {
      console.error(err);
      showToast("Failed to parse Excel file. Please verify the file format.", "danger");
    }
  };
  reader.readAsArrayBuffer(file);
  e.target.value = "";
});

function autoFitSheetColumns(ws, rowsArray) {
  if (!rowsArray || rowsArray.length === 0) return;
  const colWidths = [];
  rowsArray.forEach(row => {
    row.forEach((cellVal, colIdx) => {
      const len = String(cellVal === null || cellVal === undefined ? "" : cellVal).length;
      colWidths[colIdx] = Math.max(colWidths[colIdx] || 12, Math.min(len + 4, 65));
    });
  });
  ws["!cols"] = colWidths.map(wch => ({ wch }));
}

function exportManagementSummary() {
  try {
    const todayStr = getTodayISO();
    const todayDt = parseLocalDate(todayStr);
    const msPerDay = 86400000;
    const weekLabel = document.getElementById("label-week-range")?.textContent || "Current Week";
    const monthLabel = document.getElementById("label-month-range")?.textContent || "Current Month";
    const sourceLabel = document.getElementById("kpi-file-label")?.textContent || "Recruitment Center Data.xlsx";

    const totalCandidates = candidates.length;
    let lateAll = 0, thuFriAll = 0, onTimeAll = 0;
    let laptopAll = 0, desktopAll = 0;

    candidates.forEach(row => {
      const { isLate, isThuFri } = evaluateEntryStatus(row);
      if (isLate) lateAll++;
      else if (isThuFri) thuFriAll++;
      else onTimeAll++;

      if (hasAsset(row, "laptop")) laptopAll++;
      if (hasAsset(row, "desktop")) desktopAll++;
    });

    const onTimePct = totalCandidates > 0 ? `${Math.round((onTimeAll / totalCandidates) * 100)}%` : "0%";

    const summaryAOA = [
      ["RECRUITMENT CENTER — HR & IT MONITORING REPORT"],
      ["Generated Date:", todayStr, "", "Data Source:", sourceLabel],
      ["Reporting Week:", weekLabel, "", "Reporting Month:", monthLabel],
      [],
      [
        "Category",
        "KPI Metric",
        "This Week",
        "This Month",
        "All-Time Total",
        "Rule & Management Meaning"
      ],
      [
        "Overall Volume",
        "Total Candidate Records",
        "-",
        "-",
        totalCandidates,
        "Total candidate rows synced from SharePoint NewRecruit (Table2)."
      ],
      [
        "Overall Volume",
        "On-Time Submissions",
        "-",
        "-",
        `${onTimeAll} (${onTimePct})`,
        "Keyed in before joining date on Mon–Wed (meets recruitment SLA)."
      ],
      [
        "Entry Compliance",
        "Late Entry Alerts",
        Number(document.getElementById("kpi-late-week").textContent),
        Number(document.getElementById("kpi-late-month").textContent),
        lateAll,
        "URGENT: Keyed in ON or AFTER joining date (Created >= nJDate). Requires immediate IT setup."
      ],
      [
        "Entry Compliance",
        "Thu / Fri Entry Alerts",
        Number(document.getElementById("kpi-thufri-week").textContent),
        Number(document.getElementById("kpi-thufri-month").textContent),
        thuFriAll,
        "ADVISORY: Non-late entries keyed on Thursday or Friday (tight weekend turnaround for Monday joiners)."
      ],
      [
        "Audit & Changes",
        "Data Modified Alerts",
        Number(document.getElementById("kpi-modified-week").textContent),
        Number(document.getElementById("kpi-modified-month").textContent),
        modificationAlerts.length,
        "Edits to critical fields (nJEID, nJName, nJDate, or nJAssetRequest) after initial entry."
      ],
      [
        "IT Hardware Demand",
        "Laptop Requests",
        Number(document.getElementById("kpi-laptop-week").textContent),
        Number(document.getElementById("kpi-laptop-month").textContent),
        laptopAll,
        "Candidates requiring Laptop provisioning from IT."
      ],
      [
        "IT Hardware Demand",
        "Desktop Requests",
        Number(document.getElementById("kpi-desktop-week").textContent),
        Number(document.getElementById("kpi-desktop-month").textContent),
        desktopAll,
        "Candidates requiring Desktop workstation provisioning from IT."
      ]
    ];

    const flaggedAOA = [
      ["FLAGGED ENTRY ALERTS (LATE & THURSDAY/FRIDAY SUBMISSIONS)"],
      ["Generated Date:", todayStr, "", "Total Flagged Records:", lateAll + thuFriAll],
      [],
      [
        "Alert Priority",
        "SharePoint ID",
        "Employee ID (nJEID)",
        "Candidate Name (nJName)",
        "Joining Date (nJDate)",
        "Keyed In Date (Created)",
        "Day Keyed In",
        "Lead Time (Days)",
        "Requested IT Assets",
        "Recommended Action"
      ]
    ];

    candidates
      .filter(r => {
        const st = evaluateEntryStatus(r);
        return st.isLate || st.isThuFri;
      })
      .sort((a, b) => String(b.Created || "").localeCompare(String(a.Created || "")))
      .forEach(r => {
        const st = evaluateEntryStatus(r);
        const jDt = parseLocalDate(r.nJDate);
        const cDt = parseLocalDate(r.Created);
        let leadText = "Unknown";
        if (jDt && cDt) {
          const diff = Math.round((jDt.getTime() - cDt.getTime()) / msPerDay);
          if (diff < 0) leadText = `${Math.abs(diff)} day(s) late`;
          else if (diff === 0) leadText = "Same day (0 days notice)";
          else leadText = `${diff} day(s) notice`;
        }

        flaggedAOA.push([
          st.isLate ? "HIGH — LATE ENTRY" : "MEDIUM — THU/FRI ENTRY",
          r.ID,
          r.nJEID || "Pending",
          r.nJName,
          r.nJDate || "Missing",
          r.Created || "-",
          st.dayName,
          leadText,
          r.nJAssetRequest || "None",
          st.isLate
            ? "Expedite IT hardware & email setup immediately"
            : "Verify IT hardware readiness before Monday onboarding"
        ]);
      });

    if (flaggedAOA.length === 4) {
      flaggedAOA.push(["None", "-", "-", "No Late or Thu/Fri alerts recorded", "-", "-", "-", "-", "-", "-"]);
    }

    const itChecklistAOA = [
      ["IT ASSET & ONBOARDING READINESS CHECKLIST (SORTED BY JOINING DATE)"],
      ["Generated Date:", todayStr, "", "Total Candidates:", totalCandidates],
      [],
      [
        "Onboarding Timeline",
        "Joining Date (nJDate)",
        "SharePoint ID",
        "Employee ID (nJEID)",
        "Candidate Name (nJName)",
        "Requested IT Assets",
        "Entry Compliance Status"
      ]
    ];

    [...candidates]
      .sort((a, b) => String(a.nJDate || "9999-12-31").localeCompare(String(b.nJDate || "9999-12-31")))
      .forEach(r => {
        const st = evaluateEntryStatus(r);
        const jDt = parseLocalDate(r.nJDate);
        let timeline = "Missing Joining Date";
        if (jDt && todayDt) {
          const diff = Math.round((jDt.getTime() - todayDt.getTime()) / msPerDay);
          if (diff < 0) timeline = `Joined (${Math.abs(diff)} day(s) ago)`;
          else if (diff === 0) timeline = "JOINING TODAY";
          else if (diff <= 3) timeline = `URGENT (In ${diff} day(s))`;
          else timeline = `Upcoming (In ${diff} day(s))`;
        }

        itChecklistAOA.push([
          timeline,
          r.nJDate || "Missing",
          r.ID,
          r.nJEID || "Pending",
          r.nJName,
          r.nJAssetRequest || "None",
          st.isLate ? "Late Entry" : st.isThuFri ? `${st.dayName} Entry` : "On Time"
        ]);
      });

    const modLogAOA = [
      ["CRITICAL FIELD MODIFICATION AUDIT LOG (BEFORE VS. AFTER)"],
      ["Generated Date:", todayStr, "", "Tracked Fields:", "nJEID, nJName, nJDate, nJAssetRequest"],
      [],
      [
        "Timestamp",
        "SharePoint ID",
        "Candidate Name",
        "Modified By",
        "Field Changed",
        "Previous Value (Before)",
        "Updated Value (After)"
      ]
    ];

    modificationAlerts.forEach(m => {
      (m.changes || []).forEach(ch => {
        modLogAOA.push([
          m.timestamp,
          m.recordId,
          m.candidateName,
          m.modifiedBy,
          ch.field,
          ch.before || "(empty)",
          ch.after || "(empty)"
        ]);
      });
    });

    if (modLogAOA.length === 4) {
      modLogAOA.push(["-", "-", "No critical field modifications logged yet", "-", "-", "-", "-"]);
    }

    const wb = XLSX.utils.book_new();

    const wsSummary = XLSX.utils.aoa_to_sheet(summaryAOA);
    autoFitSheetColumns(wsSummary, summaryAOA);
    XLSX.utils.book_append_sheet(wb, wsSummary, "1_Executive_Summary");

    const wsFlagged = XLSX.utils.aoa_to_sheet(flaggedAOA);
    autoFitSheetColumns(wsFlagged, flaggedAOA);
    XLSX.utils.book_append_sheet(wb, wsFlagged, "2_Flagged_Entry_Alerts");

    const wsChecklist = XLSX.utils.aoa_to_sheet(itChecklistAOA);
    autoFitSheetColumns(wsChecklist, itChecklistAOA);
    XLSX.utils.book_append_sheet(wb, wsChecklist, "3_IT_Asset_Checklist");

    const wsMods = XLSX.utils.aoa_to_sheet(modLogAOA);
    autoFitSheetColumns(wsMods, modLogAOA);
    XLSX.utils.book_append_sheet(wb, wsMods, "4_Data_Modified_Log");

    XLSX.writeFile(wb, `Recruitment_Alert_Summary_${todayStr}.xlsx`);
    showToast("Exported formatted 4-tab Management Summary report!", "success");
  } catch (err) {
    console.error(err);
    showToast("Failed to export summary report.", "danger");
  }
}

// =========================================================================
// 10. EVENT LISTENERS & INITIALIZATION
// =========================================================================
document.getElementById("search-input").addEventListener("input", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});
document.getElementById("timeframe-filter").addEventListener("change", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});
document.getElementById("asset-filter").addEventListener("change", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});
document.getElementById("status-filter").addEventListener("change", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});

function startLiveHeaderClock() {
  const clockEl = document.getElementById("header-live-clock");
  if (!clockEl) return;
  const update = () => {
    const now = new Date();
    clockEl.textContent = now.toLocaleDateString("en-US", { weekday: "short", month: "short", day: "numeric" }) +
      " • " + now.toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
  };
  update();
  setInterval(update, 1000);
}

window.addEventListener("DOMContentLoaded", () => {
  updateThemeToggleUI(isDarkModeActive());
  candidates = loadCandidatesFromStorage();
  modificationAlerts = loadModAlertsFromStorage();
  dismissedAlertIds = loadDismissedAlertsFromStorage();
  startLiveHeaderClock();
  renderAll();
  if (window.lucide) window.lucide.createIcons();
  autoSyncDashboardData(true);
  startAutomaticSyncLoop();
});