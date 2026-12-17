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
    ID: 1,
    nJEID: "SAMPLE-001",
    nJName: "SAMPLE CANDIDATE ONE",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2026-12-21",
    Created: "2026-12-09",
    Modified: "",
    nJAssetRequest: "Access Card, Desktop, Email",
    isModified: false
  },
  {
    ID: 2,
    nJEID: "",
    nJName: "SAMPLE CANDIDATE TWO",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2027-01-04",
    Created: "2026-12-08",
    Modified: "",
    nJAssetRequest: "Access Card, Email, Laptop",
    isModified: false
  },
  {
    ID: 3,
    nJEID: "SAMPLE-003",
    nJName: "SAMPLE CANDIDATE THREE",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2026-12-21",
    Created: "2026-12-04",
    Modified: "",
    nJAssetRequest: "Desktop, Email",
    isModified: false
  },
  {
    ID: 4,
    nJEID: "SAMPLE-004",
    nJName: "SAMPLE CANDIDATE FOUR",
    nJPosition: "",
    nJCompanyList: "",
    nJDate: "2026-12-07",
    Created: "2026-12-03",
    Modified: "",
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
        // Re-normalize cached rows so any previously stored DD/MM/YYYY dates are repaired
        return normalizeIncomingRows(parsed);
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
  const icon = document.getElementById("theme-toggle-icon");
  const label = document.getElementById("theme-toggle-label");
  if (!icon || !label) return;

  if (isDark) {
    icon.setAttribute("data-lucide", "sun");
    label.textContent = "Light Mode";
  } else {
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
function formatDateToLocalISO(dateObj) {
  if (!(dateObj instanceof Date) || isNaN(dateObj.getTime())) return "";
  const y = dateObj.getFullYear();
  const m = String(dateObj.getMonth() + 1).padStart(2, "0");
  const d = String(dateObj.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function getTodayISO() {
  return formatDateToLocalISO(new Date());
}

function parseLocalDate(isoStr) {
  if (!isoStr) return null;
  if (isoStr instanceof Date && !isNaN(isoStr.getTime())) {
    return new Date(isoStr.getFullYear(), isoStr.getMonth(), isoStr.getDate());
  }
  const clean = String(isoStr).split("T")[0].trim();
  const parts = clean.split(/[-/]/);
  if (parts.length !== 3) return null;
  const y = parseInt(parts[0], 10);
  const m = parseInt(parts[1], 10) - 1;
  const d = parseInt(parts[2], 10);
  if (isNaN(y) || isNaN(m) || isNaN(d)) return null;
  const dt = new Date(y, m, d);
  return isNaN(dt.getTime()) ? null : dt;
}

function normalizeDateValue(val, preferMDY = false) {
  if (val === null || val === undefined || val === "") return "";

  // Handle real JS Date objects (from SheetJS cellDates: true)
  if (val instanceof Date && !isNaN(val.getTime())) {
    return formatDateToLocalISO(val);
  }

  // Handle Excel numeric serial dates (e.g., 46339 -> 2026-11-13) safely in UTC
  if (typeof val === "number") {
    const utcMs = Math.round((val - 25569) * 86400 * 1000);
    const dateObj = new Date(utcMs);
    if (!isNaN(dateObj.getTime())) {
      const y = dateObj.getUTCFullYear();
      const m = String(dateObj.getUTCMonth() + 1).padStart(2, "0");
      const d = String(dateObj.getUTCDate()).padStart(2, "0");
      return `${y}-${m}-${d}`;
    }
  }

  const str = String(val).trim();
  if (!str) return "";

  // 1. ISO timestamp with timezone (e.g., 2026-12-16T06:40:09Z) -> convert to local Malaysia date
  if (/^\d{4}-\d{2}-\d{2}T/.test(str)) {
    const parsedIso = new Date(str);
    if (!isNaN(parsedIso.getTime())) {
      return formatDateToLocalISO(parsedIso);
    }
  }

  // 2. Plain ISO date: YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (isoMatch) {
    const y = isoMatch[1];
    const m = isoMatch[2].padStart(2, "0");
    const d = isoMatch[3].padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  // 3. Slash/dash dates: support MM/DD/YYYY (Excel Modified) vs DD/MM/YYYY (Malaysian nJDate)
  const slashMatch = str.match(/^(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})/);
  if (slashMatch) {
    const first = parseInt(slashMatch[1], 10);
    const second = parseInt(slashMatch[2], 10);
    const year = slashMatch[3];
    let month, day;
    if (first > 12) {
      day = first;
      month = second;
    } else if (second > 12) {
      month = first;
      day = second;
    } else if (preferMDY) {
      month = first;
      day = second;
    } else {
      day = first;
      month = second;
    }
    return `${year}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
  }

  // 4. Fallback text date formatted in local time
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return formatDateToLocalISO(parsed);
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
// 4. TOAST & SYNC BADGE HELPERS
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

function updateSyncBadge(text, isSynced = true) {
  const badge = document.getElementById("sync-status-badge");
  if (!badge) return;
  const dotColor = isSynced ? "bg-emerald-500" : "bg-amber-500";
  badge.innerHTML = `
    <span class="w-2 h-2 rounded-full ${dotColor} animate-pulse shrink-0"></span>
    <span class="truncate">${escapeHtml(text)}</span>
  `;
}

// =========================================================================
// 5. AUTOMATIC LIVE SYNC & TABLE2 PARSING (INCLUDING MODIFIED COLUMN)
// =========================================================================
function normalizeIncomingRows(rawRows) {
  const todayStr = getTodayISO();
  return rawRows.map((row, idx) => {
    const rawCreated = row.Created || row.CreatedDate || "";
    const normDate = normalizeDateValue(row.nJDate || row.JoiningDate || "", false);
    const normCreated = normalizeDateValue(rawCreated || normDate || todayStr, false);
    // Excel's Modified column uses US M/D/YYYY format when exported as text
    const normModified = normalizeDateValue(row.Modified || row.modified || row.ModifiedDate || row.LastModified || "", true);

    let assetVal = row.nJAssetRequest ?? row.AssetRequest ?? "";
    if (Array.isArray(assetVal)) {
      assetVal = assetVal
        .map(a => (typeof a === "object" && a !== null ? (a.Value || "") : String(a)))
        .filter(Boolean)
        .join(", ");
    }

    // Only count as modified when a real Created date exists and Modified is strictly after Created
    const hasModifiedTimestamp = Boolean(rawCreated && normModified && normModified > normCreated);

    return {
      ID: Number(row.ID || row.Id || (idx + 1)),
      nJEID: String(row.nJEID || row.EmployeeID || ""),
      nJName: String(row.nJName || row.CandidateName || ""),
      nJPosition: String(row.nJPosition || row.Position || ""),
      nJCompanyList: String(row.nJCompanyList || row.Company || ""),
      nJDate: normDate,
      Created: normCreated,
      Modified: normModified,
      nJAssetRequest: String(assetVal),
      isModified: hasModifiedTimestamp,
      isSimulated: Boolean(row.isSimulated)
    };
  });
}

async function tryFetchTable2Json() {
  if (window.location.protocol === "file:") {
    return { ok: false, reason: "local_file" };
  }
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
    const labelEl = document.getElementById("kpi-file-label");
    if (labelEl) labelEl.textContent = `Power Automate Live Sync (${nowTime})`;
    updateSyncBadge(`Auto-Synced • ${nowTime}`, true);
    renderAll();
    return { ok: true, count: parsed.length };
  } catch (err) {
    return { ok: false, reason: "error" };
  }
}

async function tryFetchLocalExcel() {
  if (window.location.protocol === "file:") {
    return { ok: false, reason: "local_file" };
  }
  try {
    const cacheBuster = `?t=${Date.now()}`;
    const response = await fetch(`./${encodeURIComponent(DEFAULT_EXCEL_FILENAME)}${cacheBuster}`, { cache: "no-store" });
    if (!response.ok) return { ok: false, reason: "missing" };
    const arrayBuffer = await response.arrayBuffer();
    const data = new Uint8Array(arrayBuffer);
    const workbook = XLSX.read(data, { type: "array", cellDates: true });
    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];
    const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });
    if (!jsonRows || jsonRows.length === 0) return { ok: false, reason: "empty" };

    const parsed = normalizeIncomingRows(jsonRows);
    const localSimulations = candidates.filter(c => c.isSimulated === true);
    candidates = [...localSimulations, ...parsed];
    saveCandidatesToStorage();

    const nowTime = new Date().toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
    const labelEl = document.getElementById("kpi-file-label");
    if (labelEl) labelEl.textContent = `${DEFAULT_EXCEL_FILENAME} (${nowTime})`;
    updateSyncBadge(`Excel Synced • ${nowTime}`, true);
    renderAll();
    return { ok: true, count: parsed.length };
  } catch (err) {
    return { ok: false, reason: "error" };
  }
}

// Picks the first worksheet that looks like Table2, or the first non-empty one
function parseWorkbookRows(arrayBuffer) {
  const workbook = XLSX.read(new Uint8Array(arrayBuffer), { type: "array", cellDates: true });
  let firstNonEmpty = [];
  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" });
    if (rows.length === 0) continue;
    if ("nJName" in rows[0] || "ID" in rows[0]) return rows;
    if (firstNonEmpty.length === 0) firstNonEmpty = rows;
  }
  return firstNonEmpty;
}

// =========================================================================
// 5B. CONNECTED EXCEL FILE (OneDrive-synced copy on this computer)
// The browser remembers the picked file, so it is re-read without uploading.
// The file is only read locally; nothing is sent anywhere.
// =========================================================================
const FILE_DB_NAME = "recruitment_dashboard_files";
const FILE_DB_STORE = "handles";
const FILE_DB_KEY = "connected_excel";

let connectedFileHandle = null;
let connectedFileLastModified = null;
let connectedFileNeedsPermission = false;

function withFileStore(mode, action) {
  return new Promise((resolve, reject) => {
    const open = indexedDB.open(FILE_DB_NAME, 1);
    open.onupgradeneeded = () => open.result.createObjectStore(FILE_DB_STORE);
    open.onerror = () => reject(open.error);
    open.onsuccess = () => {
      const db = open.result;
      const tx = db.transaction(FILE_DB_STORE, mode);
      const request = action(tx.objectStore(FILE_DB_STORE));
      tx.oncomplete = () => { db.close(); resolve(request.result); };
      tx.onerror = () => { db.close(); reject(tx.error); };
    };
  });
}

function updateConnectButton() {
  const label = document.getElementById("connect-file-label");
  if (!label) return;
  if (!connectedFileHandle) label.textContent = "Connect OneDrive Excel";
  else if (connectedFileNeedsPermission) label.textContent = "Reconnect Excel File";
  else label.textContent = "Change Connected File";
}

async function restoreConnectedFile() {
  try {
    connectedFileHandle = (await withFileStore("readonly", store => store.get(FILE_DB_KEY))) || null;
  } catch (err) {
    console.warn("Could not restore the connected Excel file:", err);
  }
  updateConnectButton();
}

async function disconnectExcelFile() {
  connectedFileHandle = null;
  connectedFileLastModified = null;
  connectedFileNeedsPermission = false;
  updateConnectButton();
  try {
    await withFileStore("readwrite", store => store.delete(FILE_DB_KEY));
  } catch (err) {
    console.warn("Could not forget the connected Excel file:", err);
  }
}

async function connectExcelFile() {
  if (!window.showOpenFilePicker) {
    showToast("This browser cannot stay connected to a file. Please use Chrome or Edge on a computer.", "warning");
    return;
  }
  try {
    if (connectedFileHandle && connectedFileNeedsPermission) {
      const permission = await connectedFileHandle.requestPermission({ mode: "read" });
      if (permission !== "granted") return;
    } else {
      const [handle] = await window.showOpenFilePicker({
        types: [{
          description: "Excel workbook",
          accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] }
        }]
      });
      connectedFileHandle = handle;
      try {
        await withFileStore("readwrite", store => store.put(handle, FILE_DB_KEY));
      } catch (err) {
        console.warn("Could not remember the connected Excel file:", err);
      }
    }
    connectedFileLastModified = null;
    await autoSyncDashboardData(false);
  } catch (err) {
    if (err.name === "AbortError") return; // picker was closed
    console.error("Could not connect Excel file:", err);
    showToast("Could not connect to that Excel file.", "danger");
  }
}

async function trySyncConnectedFile(force) {
  const handle = connectedFileHandle;
  try {
    const permission = await handle.queryPermission({ mode: "read" });
    connectedFileNeedsPermission = permission !== "granted";
    updateConnectButton();
    if (connectedFileNeedsPermission) return { ok: false, reason: "permission" };

    const file = await handle.getFile();
    const nowTime = new Date().toLocaleTimeString("en-US", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
    if (!force && file.lastModified === connectedFileLastModified) {
      updateSyncBadge(`Excel Checked • ${nowTime}`, true);
      return { ok: true, count: candidates.length };
    }

    const rows = parseWorkbookRows(await file.arrayBuffer());
    if (rows.length === 0) return { ok: false, reason: "empty" };
    if (!("nJName" in rows[0])) return { ok: false, reason: "columns" };
    if (handle !== connectedFileHandle) return { ok: false, reason: "changed" };

    const localSimulations = candidates.filter(c => c.isSimulated === true);
    candidates = [...localSimulations, ...normalizeIncomingRows(rows)];
    connectedFileLastModified = file.lastModified;
    saveCandidatesToStorage();

    const labelEl = document.getElementById("kpi-file-label");
    if (labelEl) labelEl.textContent = `${file.name} (${nowTime})`;
    updateSyncBadge(`Excel Synced • ${nowTime}`, true);
    renderAll();
    return { ok: true, count: rows.length };
  } catch (err) {
    // Usually temporary, e.g. OneDrive or Excel is writing the file. Retried on the next sync.
    console.warn("Could not read the connected Excel file:", err);
    return { ok: false, reason: err.name === "NotFoundError" ? "missing" : "error" };
  }
}

const CONNECTED_FILE_PROBLEMS = {
  permission: ["Click Reconnect", "Click 'Reconnect Excel File' to let the dashboard read your Excel file again."],
  empty: ["Excel file is empty", "The connected Excel file has no rows."],
  columns: ["Wrong Excel file", "The connected Excel file has no nJName column. Please choose the Recruitment Center file."],
  missing: ["Excel file not found", "The connected Excel file was moved or deleted. Please connect it again."],
  error: ["Excel read failed, retrying", "Could not read the Excel file right now. The dashboard will try again in 30 seconds."]
};

async function autoSyncDashboardData(silent = true) {
  if (connectedFileHandle) {
    const result = await trySyncConnectedFile(!silent);
    if (result.ok) {
      if (!silent) showToast(`Synced ${result.count} records from your Excel file!`, "success");
      return true;
    }
    const problem = CONNECTED_FILE_PROBLEMS[result.reason];
    if (problem) {
      updateSyncBadge(problem[0], false);
      if (result.reason === "missing" || result.reason === "columns") await disconnectExcelFile();
      if (!silent) showToast(problem[1], "warning");
    }
    return false;
  }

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
    labelEl.textContent = "Awaiting Excel Upload / Sync";
    updateSyncBadge("No Excel file connected", false);
  }

  if (!silent) {
    if (jsonResult.reason === "empty") {
      showToast("table2_data.json is currently empty (0 rows). Click 'Connect OneDrive Excel' to choose your file.", "warning");
    } else {
      showToast("No Excel file connected yet. Click 'Connect OneDrive Excel' to choose your file.", "info");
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
// 6. KPI DRILL-DOWN, ALERT TABS & DATA HEALTH GUARDRAILS
// =========================================================================
function updateKpiBoxHighlights() {
  document.querySelectorAll(".kpi-drill-box").forEach(box => {
    if (box.id === activeKpiId) {
      box.classList.add("ring-2", "ring-indigo-600", "shadow-md");
    } else {
      box.classList.remove("ring-2", "ring-indigo-600", "shadow-md");
    }
  });
}

function setAlertTab(tab) {
  currentAlertTab = tab;
  document.querySelectorAll(".alert-tab").forEach(btn => {
    const isActive = btn.getAttribute("data-tab") === tab;
    btn.className = isActive
      ? "alert-tab px-3 py-1.5 rounded-xl text-xs font-semibold bg-white text-slate-900 transition cursor-pointer whitespace-nowrap"
      : "alert-tab px-3 py-1.5 rounded-xl text-xs font-medium bg-white/10 text-indigo-100 hover:bg-white/20 transition cursor-pointer whitespace-nowrap";
  });
  renderAlerts();
}

function clearAlerts() {
  modificationAlerts = [];
  candidates.forEach(c => {
    c.isModified = false;
    c.Modified = "";
  });
  saveModAlertsToStorage();
  saveCandidatesToStorage();
  renderAll();
  showToast("Cleared modification alerts from feed.", "info");
}

function applyKpiDrilldown(boxId, timeframe, asset, status) {
  if (activeKpiId === boxId) {
    resetAllFilters();
    return;
  }

  activeKpiId = boxId;
  filterMissingOnly = false;
  const searchEl = document.getElementById("search-input");
  const tfEl = document.getElementById("timeframe-filter");
  const assetEl = document.getElementById("asset-filter");
  const statusEl = document.getElementById("status-filter");

  if (searchEl) searchEl.value = "";
  if (tfEl) tfEl.value = timeframe || "ALL";
  if (assetEl) assetEl.value = asset || "ALL";
  if (statusEl) statusEl.value = status || "ALL";

  if (status === "MODIFIED") {
    setAlertTab("MODIFIED");
  } else if (status === "LATE" || status === "THUFRI") {
    setAlertTab("ENTRY");
  } else {
    setAlertTab("ALL");
  }

  updateKpiBoxHighlights();
  renderTable();
}

function resetAllFilters() {
  activeKpiId = null;
  filterMissingOnly = false;
  const searchEl = document.getElementById("search-input");
  const tfEl = document.getElementById("timeframe-filter");
  const assetEl = document.getElementById("asset-filter");
  const statusEl = document.getElementById("status-filter");

  if (searchEl) searchEl.value = "";
  if (tfEl) tfEl.value = "ALL";
  if (assetEl) assetEl.value = "ALL";
  if (statusEl) statusEl.value = "ALL";

  setAlertTab("ALL");
  updateKpiBoxHighlights();
  renderTable();
}

function filterMissingData() {
  activeKpiId = null;
  filterMissingOnly = !filterMissingOnly;
  updateKpiBoxHighlights();
  renderTable();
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
// 7. RENDER KPIS, RADAR, CHARTS, TABLE & POWER AUTOMATE ALERT FEED
// =========================================================================
function getAllModifiedAlertItems() {
  const manualIds = new Set(modificationAlerts.map(m => Number(m.recordId)));
  const items = modificationAlerts.map(m => ({
    ...m,
    category: "MODIFIED",
    modDate: m.modifiedDate || (m.timestamp ? m.timestamp.split(" ")[0] : getTodayISO()),
    sortDate: m.modifiedDate || (m.timestamp ? m.timestamp.split(" ")[0] : getTodayISO())
  }));

  // Read any row in Table2 where the Modified column indicates a modification
  candidates.forEach(row => {
    const autoId = `SYNC-MOD-${row.ID}`;
    if (dismissedAlertIds.includes(autoId)) return;
    if (row.isModified && !manualIds.has(Number(row.ID))) {
      const mDate = row.Modified || row.Created || getTodayISO();
      items.push({
        id: autoId,
        type: "MODIFIED",
        category: "MODIFIED",
        modifiedDate: mDate,
        modDate: mDate,
        sortDate: mDate,
        timestamp: `${mDate} (Table2 Modified)`,
        recordId: row.ID,
        candidateName: row.nJName,
        modifiedBy: "Teams Flow Bot",
        changes: [
          {
            field: "Modified Record Snapshot",
            before: `Created: ${row.Created || "-"}`,
            after: `ID: ${row.nJEID || "-"} | Join: ${row.nJDate || "-"} | Assets: ${row.nJAssetRequest || "None"}`
          }
        ]
      });
    }
  });

  return items;
}

function renderKPIs() {
  updatePeriodLabels();
  let lateWeek = 0, lateMonth = 0;
  let thuFriWeek = 0, thuFriMonth = 0;
  let modifiedWeek = 0, modifiedMonth = 0;
  let laptopWeek = 0, laptopMonth = 0;
  let desktopWeek = 0, desktopMonth = 0;
  let onTimeTotal = 0, thuFriTotal = 0, lateTotal = 0;

  candidates.forEach(row => {
    const { isLate, isThuFri } = evaluateEntryStatus(row);
    const activityDate = row.Created || row.nJDate;
    const inWeek = isInThisWeek(activityDate);
    const inMonth = isInThisMonth(activityDate);

    if (isLate) {
      lateTotal++;
      if (inWeek) lateWeek++;
      if (inMonth) lateMonth++;
    } else if (isThuFri) {
      thuFriTotal++;
      if (inWeek) thuFriWeek++;
      if (inMonth) thuFriMonth++;
    } else {
      onTimeTotal++;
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

  const allModAlerts = getAllModifiedAlertItems();
  allModAlerts.forEach(alert => {
    if (isInThisWeek(alert.modDate)) modifiedWeek++;
    if (isInThisMonth(alert.modDate)) modifiedMonth++;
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

  document.getElementById("strip-total-records").textContent = candidates.length;
  document.getElementById("strip-combined-week").textContent = lateWeek + thuFriWeek;
  document.getElementById("strip-combined-month").textContent = lateMonth + thuFriMonth;
  document.getElementById("strip-modified-count").textContent = allModAlerts.length;

  // Update SLA Compliance Hero Card
  const total = candidates.length;
  const onTimePct = total > 0 ? Math.round((onTimeTotal / total) * 100) : 0;
  const thuFriPct = total > 0 ? Math.round((thuFriTotal / total) * 100) : 0;
  const latePct = total > 0 ? Math.max(0, 100 - onTimePct - thuFriPct) : 0;

  const pctEl = document.getElementById("sla-ontime-pct");
  if (pctEl) pctEl.textContent = `${onTimePct}%`;
  const ontimeCountEl = document.getElementById("sla-count-ontime");
  if (ontimeCountEl) ontimeCountEl.textContent = onTimeTotal;
  const thufriCountEl = document.getElementById("sla-count-thufri");
  if (thufriCountEl) thufriCountEl.textContent = thuFriTotal;
  const lateCountEl = document.getElementById("sla-count-late");
  if (lateCountEl) lateCountEl.textContent = lateTotal;

  const barOntime = document.getElementById("sla-bar-ontime");
  const barThufri = document.getElementById("sla-bar-thufri");
  const barLate = document.getElementById("sla-bar-late");
  if (barOntime) barOntime.style.width = `${total > 0 ? onTimePct : 100}%`;
  if (barThufri) barThufri.style.width = `${thuFriPct}%`;
  if (barLate) barLate.style.width = `${latePct}%`;
}

function renderOnboardingRadar() {
  const container = document.getElementById("onboarding-radar-list");
  const countBadge = document.getElementById("radar-upcoming-count");
  if (!container) return;

  const todayDt = parseLocalDate(getTodayISO());
  const msPerDay = 86400000;

  const upcoming = candidates
    .map(row => {
      const joinDt = parseLocalDate(row.nJDate);
      if (!joinDt) return null;
      const diffDays = Math.round((joinDt.getTime() - todayDt.getTime()) / msPerDay);
      if (diffDays < 0 || diffDays > 14) return null;
      return { row, diffDays };
    })
    .filter(Boolean)
    .sort((a, b) => a.diffDays - b.diffDays);

  if (countBadge) countBadge.textContent = `${upcoming.length} Upcoming`;

  if (upcoming.length === 0) {
    container.innerHTML = `
      <div class="col-span-full py-5 px-4 rounded-2xl bg-slate-50 dark:bg-slate-800/60 border border-dashed border-slate-200 dark:border-slate-700 text-center text-xs text-slate-500 dark:text-slate-400">
        No candidates scheduled to join within the next 14 days.
      </div>
    `;
    return;
  }

  container.innerHTML = upcoming.slice(0, 8).map(({ row, diffDays }) => {
    const { isLate } = evaluateEntryStatus(row);
    const pillClass = diffDays === 0
      ? "bg-rose-600 text-white"
      : diffDays <= 2
      ? "bg-amber-500 text-white"
      : "bg-indigo-600 text-white";
    const pillText = diffDays === 0 ? "JOINING TODAY" : `IN ${diffDays}D`;

    return `
      <button type="button" onclick="openCandidateDrawer(${Number(row.ID)})" class="text-left p-3.5 rounded-2xl bg-slate-50/90 dark:bg-slate-800/75 hover:bg-indigo-50/70 dark:hover:bg-slate-800 border border-slate-200/80 dark:border-slate-700/80 hover:border-indigo-300 dark:hover:border-indigo-600 transition flex flex-col justify-between gap-2 cursor-pointer group">
        <div class="flex items-center justify-between gap-2">
          <span class="text-[11px] font-mono-code font-bold text-indigo-600 dark:text-indigo-400">${escapeHtml(row.nJEID || "#" + row.ID)}</span>
          <span class="px-2 py-0.5 rounded-full text-[10px] font-bold tracking-wide ${pillClass}">${pillText}</span>
        </div>
        <div>
          <p class="text-xs font-bold text-slate-900 dark:text-white line-clamp-1 group-hover:text-indigo-700 dark:group-hover:text-indigo-300">${escapeHtml(row.nJName)}</p>
          <p class="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">Join: <strong class="text-slate-700 dark:text-slate-200">${escapeHtml(row.nJDate)}</strong>${isLate ? ' • <span class="text-rose-600 dark:text-rose-400 font-semibold">Late</span>' : ''}</p>
        </div>
        <div class="pt-1.5 border-t border-slate-200/70 dark:border-slate-700/70 text-[11px] text-slate-600 dark:text-slate-300 truncate">
          ${escapeHtml(row.nJAssetRequest || "No assets requested")}
        </div>
      </button>
    `;
  }).join("");
}

function toggleAnalyticsSection() {
  const sec = document.getElementById("analytics-section");
  const lbl = document.getElementById("analytics-toggle-label");
  if (!sec || !lbl) return;
  analyticsVisible = !analyticsVisible;
  if (analyticsVisible) {
    sec.classList.remove("hidden");
    lbl.textContent = "Hide Charts";
    renderCharts();
  } else {
    sec.classList.add("hidden");
    lbl.textContent = "Show Charts";
  }
}

function renderCharts() {
  if (typeof Chart === "undefined") return;
  try {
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

    candidates.forEach(row => {
      const created = parseLocalDate(row.Created || row.nJDate);
      if (!created) return;
      const { isLate, isThuFri } = evaluateEntryStatus(row);
      for (const wk of weeks) {
        if (created >= wk.start && created <= wk.end) {
          if (isLate) wk.late++;
          else if (isThuFri) wk.thuFri++;
          else wk.onTime++;
          break;
        }
      }
    });

    if (weeklyTrendChart) weeklyTrendChart.destroy();
    weeklyTrendChart = new Chart(trendCanvas.getContext("2d"), {
      type: "bar",
      data: {
        labels: weeks.map(w => w.label),
        datasets: [
          { label: "On Time", data: weeks.map(w => w.onTime), backgroundColor: "#10b981", borderRadius: 4 },
          { label: "Thu / Fri Entry", data: weeks.map(w => w.thuFri), backgroundColor: "#f59e0b", borderRadius: 4 },
          { label: "Late Entry", data: weeks.map(w => w.late), backgroundColor: "#f43f5e", borderRadius: 4 }
        ]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { position: "bottom", labels: { color: legendColor, boxWidth: 12, font: { size: 11, family: "Plus Jakarta Sans" } } }
        },
        scales: {
          x: { stacked: true, grid: { display: false }, ticks: { color: tickColor, font: { size: 11 } } },
          y: { stacked: true, beginAtZero: true, grid: { color: gridColor }, ticks: { color: tickColor, stepSize: 1, font: { size: 11 } } }
        }
      }
    });

    let laptopCount = 0, desktopCount = 0;
    candidates.forEach(row => {
      if (hasAsset(row, "laptop")) laptopCount++;
      if (hasAsset(row, "desktop")) desktopCount++;
    });

    if (assetBreakdownChart) assetBreakdownChart.destroy();
    assetBreakdownChart = new Chart(assetCanvas.getContext("2d"), {
      type: "bar",
      data: {
        labels: ["Laptop", "Desktop"],
        datasets: [
          {
            label: "Total Requests",
            data: [laptopCount, desktopCount],
            backgroundColor: ["#10b981", "#0ea5e9"],
            borderRadius: 8,
            barThickness: 32
          }
        ]
      },
      options: {
        indexAxis: "y",
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false } },
        scales: {
          x: { beginAtZero: true, grid: { color: gridColor }, ticks: { color: tickColor, stepSize: 1, font: { size: 11 } } },
          y: { grid: { display: false }, ticks: { color: legendColor, font: { size: 12, weight: "600" } } }
        }
      }
    });
  } catch (err) {
    console.warn("Chart rendering skipped:", err);
  }
}

function renderTable() {
  const tbody = document.getElementById("excel-table-body");
  const emptyState = document.getElementById("empty-table-state");
  const countBadge = document.getElementById("table-count-badge");
  const filterBar = document.getElementById("active-filter-bar");
  const filterSummary = document.getElementById("active-filter-summary");
  if (!tbody) return;

  const searchVal = (document.getElementById("search-input")?.value || "").toLowerCase().trim();
  const timeframeVal = document.getElementById("timeframe-filter")?.value || "ALL";
  const assetVal = document.getElementById("asset-filter")?.value || "ALL";
  const statusVal = document.getElementById("status-filter")?.value || "ALL";

  ["ID", "nJEID", "nJName", "nJPosition", "nJCompanyList", "nJDate", "nJAssetRequest"].forEach(col => {
    const el = document.getElementById(`sort-${col}`);
    if (el) {
      el.textContent = sortColumn === col ? (sortDirection === "asc" ? "↑" : "↓") : "↕";
    }
  });

  const hasPosition = candidates.some(c => c.nJPosition && String(c.nJPosition).trim() !== "");
  const hasCompany = candidates.some(c => c.nJCompanyList && String(c.nJCompanyList).trim() !== "");
  const thPos = document.getElementById("th-nJPosition");
  const thComp = document.getElementById("th-nJCompanyList");
  if (thPos) thPos.classList.toggle("hidden", !hasPosition);
  if (thComp) thComp.classList.toggle("hidden", !hasCompany);

  const modDateByRecordId = new Map();
  getAllModifiedAlertItems().forEach(m => {
    const rId = Number(m.recordId);
    if (!modDateByRecordId.has(rId)) modDateByRecordId.set(rId, m.modDate);
  });

  const filtered = candidates.filter(row => {
    const { isLate, isThuFri } = evaluateEntryStatus(row);
    const rId = Number(row.ID);
    const isModifiedRecord = modDateByRecordId.has(rId) || Boolean(row.isModified);
    const activityDate = statusVal === "MODIFIED"
      ? (modDateByRecordId.get(rId) || row.Modified || row.Created)
      : (row.Created || row.nJDate);

    if (filterMissingOnly && row.nJDate && row.nJEID) return false;
    if (timeframeVal === "WEEK" && !isInThisWeek(activityDate)) return false;
    if (timeframeVal === "MONTH" && !isInThisMonth(activityDate)) return false;

    if (assetVal === "LAPTOP" && !hasAsset(row, "laptop")) return false;
    if (assetVal === "DESKTOP" && !hasAsset(row, "desktop")) return false;

    if (statusVal === "LATE" && !isLate) return false;
    if (statusVal === "THUFRI" && !isThuFri) return false;
    if (statusVal === "MODIFIED" && !isModifiedRecord) return false;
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

  if (filterBar && filterSummary) {
    const activeParts = [];
    if (timeframeVal === "WEEK") activeParts.push("This Week");
    if (timeframeVal === "MONTH") activeParts.push("This Month");
    if (assetVal === "LAPTOP") activeParts.push("Asset: Laptop");
    if (assetVal === "DESKTOP") activeParts.push("Asset: Desktop");
    if (statusVal === "LATE") activeParts.push("Late Entry");
    if (statusVal === "THUFRI") activeParts.push("Thu / Fri Entry");
    if (statusVal === "MODIFIED") activeParts.push("Data Modified");
    if (statusVal === "ONTIME") activeParts.push("On Time");
    if (filterMissingOnly) activeParts.push("Missing Fields");
    if (searchVal) activeParts.push(`Search: "${searchVal}"`);

    if (activeParts.length > 0) {
      filterBar.classList.remove("hidden");
      filterBar.classList.add("flex");
      filterSummary.textContent = activeParts.join(" • ");
    } else {
      filterBar.classList.add("hidden");
      filterBar.classList.remove("flex");
    }
  }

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

  if (countBadge) countBadge.textContent = `Showing ${filtered.length} of ${candidates.length} records`;

  if (filtered.length === 0) {
    tbody.innerHTML = "";
    if (emptyState) emptyState.classList.remove("hidden");
    return;
  }

  if (emptyState) emptyState.classList.add("hidden");
  tbody.innerHTML = filtered.map(row => {
    const rId = Number(row.ID);
    const { isLate, isThuFri, dayName } = evaluateEntryStatus(row);
    const isModifiedRecord = modDateByRecordId.has(rId) || Boolean(row.isModified);

    let statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium bg-emerald-50 dark:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800/60">On Time</span>`;
    if (isLate) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-50 dark:bg-rose-950/70 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-800/60">🚨 Late Entry</span>`;
    } else if (isThuFri) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 dark:bg-amber-950/70 text-amber-700 dark:text-amber-300 border border-amber-200 dark:border-amber-800/60">📅 ${escapeHtml(dayName)}</span>`;
    }

    const modBadge = isModifiedRecord
      ? `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-violet-50 dark:bg-violet-950/70 text-violet-700 dark:text-violet-300 border border-violet-200 dark:border-violet-800/60">✏️ Modified</span>`
      : "";

    const slaBadge = getOnboardingSlaBadge(row.nJDate);
    const posCell = hasPosition ? `<td class="py-3.5 px-3.5 text-slate-700 dark:text-slate-300 text-xs">${escapeHtml(row.nJPosition || "-")}</td>` : "";
    const compCell = hasCompany ? `<td class="py-3.5 px-3.5 text-slate-600 dark:text-slate-400 text-xs">${escapeHtml(row.nJCompanyList || "-")}</td>` : "";
    const modDateLine = row.Modified ? ` &bull; Mod: <span class="text-violet-500 dark:text-violet-400 font-medium">${escapeHtml(row.Modified)}</span>` : "";

    return `
      <tr class="hover:bg-slate-50/90 dark:hover:bg-slate-800/50 transition">
        <td class="py-3.5 px-3.5 font-mono-code text-xs text-slate-500 dark:text-slate-400 whitespace-nowrap">#${escapeHtml(row.ID)}</td>
        <td class="py-3.5 px-3.5 font-semibold text-indigo-600 dark:text-indigo-400 whitespace-nowrap">${escapeHtml(row.nJEID || "-")}</td>
        <td class="py-3.5 px-3.5">
          <button type="button" onclick="openCandidateDrawer(${rId})" class="text-left font-semibold text-slate-900 dark:text-white hover:text-indigo-600 dark:hover:text-indigo-300 transition cursor-pointer">
            ${escapeHtml(row.nJName)}
          </button>
          <div class="flex flex-wrap items-center gap-1.5 mt-1">${statusBadge}${modBadge}</div>
        </td>
        ${posCell}
        ${compCell}
        <td class="py-3.5 px-3.5 whitespace-nowrap">
          <div class="flex items-center gap-1.5">
            <span class="font-medium text-slate-800 dark:text-slate-200 text-xs">${escapeHtml(row.nJDate || "-")}</span>
            ${slaBadge}
          </div>
          <div class="text-[11px] text-slate-400 mt-0.5">Keyed: ${escapeHtml(row.Created || "-")}${modDateLine}</div>
        </td>
        <td class="py-3.5 px-3.5">${formatAssetPills(row.nJAssetRequest)}</td>
        <td class="py-3.5 px-3.5 text-right whitespace-nowrap">
          <div class="inline-flex items-center gap-1.5">
            <button type="button" onclick="openCandidateDrawer(${rId})" class="inline-flex items-center justify-center p-1.5 rounded-xl text-xs font-semibold bg-white dark:bg-slate-800 text-slate-600 dark:text-slate-300 border border-slate-200 dark:border-slate-700 hover:bg-indigo-50 dark:hover:bg-slate-700 hover:text-indigo-700 dark:hover:text-indigo-300 transition cursor-pointer" title="View Candidate Details">
              <i data-lucide="eye" class="w-3.5 h-3.5"></i>
            </button>
            <button onclick="openEditModal(${rId})" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-200 border border-slate-300 dark:border-slate-700 hover:bg-indigo-50 dark:hover:bg-slate-700 hover:text-indigo-700 dark:hover:text-indigo-300 hover:border-indigo-300 transition cursor-pointer">
              <i data-lucide="pencil" class="w-3.5 h-3.5"></i>
              Edit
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

  const modAlertsMapped = getAllModifiedAlertItems().filter(m => !dismissedAlertIds.includes(m.id));

  return [...modAlertsMapped, ...entryAlerts].sort((a, b) => {
    if (a.sortDate === b.sortDate) return String(b.id).localeCompare(String(a.id));
    return String(b.sortDate).localeCompare(String(a.sortDate));
  });
}

function renderAlerts() {
  const container = document.getElementById("alert-feed-container");
  if (!container) return;

  const allAlerts = buildCombinedAlerts();
  const entryCount = allAlerts.filter(a => a.category === "ENTRY").length;
  const modCount = allAlerts.filter(a => a.category === "MODIFIED").length;

  const allTabEl = document.getElementById("count-tab-ALL");
  const entryTabEl = document.getElementById("count-tab-ENTRY");
  const modTabEl = document.getElementById("count-tab-MODIFIED");
  if (allTabEl) allTabEl.textContent = allAlerts.length;
  if (entryTabEl) entryTabEl.textContent = entryCount;
  if (modTabEl) modTabEl.textContent = modCount;

  const visibleAlerts = allAlerts.filter(a => {
    if (currentAlertTab === "ALL") return true;
    return a.category === currentAlertTab;
  });

  if (visibleAlerts.length === 0) {
    container.innerHTML = `
      <div class="py-12 px-4 text-center">
        <div class="w-11 h-11 rounded-2xl bg-slate-200/70 dark:bg-slate-800 text-slate-400 flex items-center justify-center mx-auto mb-3">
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
        <div class="bg-slate-50 dark:bg-slate-800/80 rounded-xl p-2.5 border border-slate-200/80 dark:border-slate-700 text-xs">
          <div class="font-semibold text-slate-700 dark:text-slate-200 mb-1">${escapeHtml(ch.field)}</div>
          <div class="flex flex-col gap-0.5">
            <span class="text-rose-600 dark:text-rose-400 line-through">Before: ${escapeHtml(ch.before || "(empty)")}</span>
            <span class="text-emerald-700 dark:text-emerald-400 font-medium">After: ${escapeHtml(ch.after || "(empty)")}</span>
          </div>
        </div>
      `).join("");

      return `
        <div class="bg-white dark:bg-slate-900 rounded-2xl p-4 border border-violet-200 dark:border-violet-800/60 shadow-xs space-y-2.5 animate-slide-in">
          <div class="flex items-center justify-between gap-2">
            <span class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-violet-100 dark:bg-violet-950/90 text-violet-800 dark:text-violet-300">
              ✏️ DATA MODIFIED ALERT
            </span>
            <div class="flex items-center gap-2">
              <span class="text-[11px] text-slate-400">${escapeHtml(alert.timestamp)}</span>
              <button type="button" onclick="dismissSingleAlert('${escapeHtml(alert.id)}')" class="text-slate-400 hover:text-rose-500 transition cursor-pointer" title="Dismiss alert">&times;</button>
            </div>
          </div>
          <div>
            <p class="text-sm font-bold text-slate-900 dark:text-white">${escapeHtml(alert.candidateName)} <span class="text-xs font-mono-code text-slate-400">(#${escapeHtml(alert.recordId)})</span></p>
            <p class="text-xs text-slate-500 dark:text-slate-400">Updated by <span class="font-medium text-slate-700 dark:text-slate-200">${escapeHtml(alert.modifiedBy)}</span></p>
          </div>
          <div class="space-y-1.5">${changesHtml}</div>
        </div>
      `;
    }

    const isLate = alert.subType === "LATE";
    const badgeClass = isLate
      ? "bg-rose-100 dark:bg-rose-950/90 text-rose-800 dark:text-rose-300"
      : "bg-amber-100 dark:bg-amber-950/90 text-amber-800 dark:text-amber-300";
    const borderClass = isLate
      ? "border-rose-200 dark:border-rose-800/60"
      : "border-amber-200 dark:border-amber-800/60";
    const titleText = isLate
      ? "🚨 LATE RECRUITMENT ENTRY"
      : `📅 ${String(alert.dayName || "THU/FRI").toUpperCase()} ENTRY ALERT`;

    return `
      <div class="bg-white dark:bg-slate-900 rounded-2xl p-4 border ${borderClass} shadow-xs space-y-2 animate-slide-in">
        <div class="flex items-center justify-between gap-2">
          <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold ${badgeClass}">
            ${escapeHtml(titleText)}
          </span>
          <div class="flex items-center gap-2">
            <span class="text-[11px] text-slate-400">${escapeHtml(alert.timestamp)}</span>
            <button type="button" onclick="dismissSingleAlert('${escapeHtml(alert.id)}')" class="text-slate-400 hover:text-rose-500 transition cursor-pointer" title="Dismiss alert">&times;</button>
          </div>
        </div>
        <div>
          <p class="text-sm font-bold text-slate-900 dark:text-white">${escapeHtml(alert.candidateName)} <span class="text-xs font-mono-code text-slate-400">(#${escapeHtml(alert.recordId)})</span></p>
          <p class="text-xs text-slate-600 dark:text-slate-400">${escapeHtml(alert.position)} &bull; ${escapeHtml(alert.company)}</p>
        </div>
        <div class="grid grid-cols-2 gap-2 pt-1.5 border-t border-slate-100 dark:border-slate-800 text-xs">
          <div>
            <span class="text-slate-400 block text-[11px]">Joining Date</span>
            <span class="font-semibold text-slate-800 dark:text-slate-200">${escapeHtml(alert.joinDate)}</span>
          </div>
          <div>
            <span class="text-slate-400 block text-[11px]">Keyed In Date</span>
            <span class="font-semibold ${isLate ? "text-rose-600 dark:text-rose-400" : "text-amber-700 dark:text-amber-300"}">${escapeHtml(alert.createdDate)}</span>
          </div>
        </div>
      </div>
    `;
  }).join("");

  if (window.lucide) window.lucide.createIcons();
}

function openCandidateDrawer(id) {
  const row = candidates.find(c => Number(c.ID) === Number(id));
  if (!row) return;

  const { isLate, isThuFri, dayName } = evaluateEntryStatus(row);
  const joinDt = parseLocalDate(row.nJDate);
  const createdDt = parseLocalDate(row.Created);
  const leadDays = (joinDt && createdDt) ? Math.round((joinDt.getTime() - createdDt.getTime()) / 86400000) : null;

  document.getElementById("drawer-avatar").textContent = getInitials(row.nJName);
  document.getElementById("drawer-id-badge").textContent = `SharePoint ID #${row.ID}`;
  document.getElementById("drawer-name").textContent = row.nJName;
  document.getElementById("drawer-eid").textContent = `Employee ID: ${row.nJEID || "Not Assigned"}`;

  let statusHtml = `<span class="inline-flex items-center px-2.5 py-1 rounded-lg text-xs font-semibold bg-emerald-50 dark:bg-emerald-950/70 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-800/60">On-Time Entry</span>`;
  if (isLate) {
    statusHtml = `<span class="inline-flex items-center px-2.5 py-1 rounded-lg text-xs font-semibold bg-rose-50 dark:bg-rose-950/70 text-rose-700 dark:text-rose-300 border border-rose-200 dark:border-rose-800/60">🚨 Late Entry Alert</span>`;
  } else if (isThuFri) {
    statusHtml = `<span class="inline-flex items-center px-2.5 py-1 rounded-lg text-xs font-semibold bg-amber-50 dark:bg-amber-950/70 text-amber-800 dark:text-amber-300 border border-amber-200 dark:border-amber-800/60">📅 ${escapeHtml(dayName)} Entry Alert</span>`;
  }

  const recordMods = getAllModifiedAlertItems().filter(m => Number(m.recordId) === Number(row.ID));
  const modHistoryHtml = recordMods.length > 0
    ? recordMods.map(m => `
        <div class="p-3 rounded-xl bg-violet-50/70 dark:bg-violet-950/50 border border-violet-200/80 dark:border-violet-800/60 text-xs space-y-1">
          <div class="flex items-center justify-between text-violet-800 dark:text-violet-300 font-semibold">
            <span>Modified by ${escapeHtml(m.modifiedBy)}</span>
            <span class="text-[11px] font-normal">${escapeHtml(m.timestamp)}</span>
          </div>
          ${(m.changes || []).map(ch => `<div><strong>${escapeHtml(ch.field)}:</strong> <span class="line-through text-rose-600 dark:text-rose-400">${escapeHtml(ch.before || "(empty)")}</span> &rarr; <span class="text-emerald-700 dark:text-emerald-400 font-semibold">${escapeHtml(ch.after || "(empty)")}</span></div>`).join("")}
        </div>
      `).join("")
    : `<p class="text-xs text-slate-400 italic">No field modifications logged for this candidate.</p>`;

  document.getElementById("drawer-body").innerHTML = `
    <div class="flex flex-wrap items-center justify-between gap-2">
      ${statusHtml}
      ${getOnboardingSlaBadge(row.nJDate)}
    </div>

    <div class="grid grid-cols-2 gap-3 bg-slate-50 dark:bg-slate-800/70 p-4 rounded-2xl border border-slate-200/80 dark:border-slate-700/80 text-xs">
      <div>
        <span class="text-slate-400 block">Joining Date (nJDate)</span>
        <strong class="text-sm text-slate-900 dark:text-white mt-0.5 block">${escapeHtml(row.nJDate || "-")}</strong>
      </div>
      <div>
        <span class="text-slate-400 block">Keyed In Date (Created)</span>
        <strong class="text-sm text-slate-900 dark:text-white mt-0.5 block">${escapeHtml(row.Created || "-")}</strong>
      </div>
      <div>
        <span class="text-slate-400 block">Last Modified (Table2)</span>
        <strong class="text-sm text-violet-600 dark:text-violet-300 mt-0.5 block">${escapeHtml(row.Modified || "Never Modified")}</strong>
      </div>
      <div>
        <span class="text-slate-400 block">Submission Lead Time</span>
        <strong class="text-slate-800 dark:text-slate-200 mt-0.5 block">${leadDays === null ? "N/A" : leadDays < 0 ? `${Math.abs(leadDays)}d late` : leadDays === 0 ? "Same day" : `${leadDays}d notice`}</strong>
      </div>
    </div>

    <div>
      <h4 class="text-xs font-bold uppercase tracking-wider text-slate-400 mb-2">IT Asset &amp; Access Requests</h4>
      ${formatAssetPills(row.nJAssetRequest)}
    </div>

    <div>
      <h4 class="text-xs font-bold uppercase tracking-wider text-slate-400 mb-2">Modification Audit History</h4>
      <div class="space-y-2">${modHistoryHtml}</div>
    </div>
  `;

  const editBtn = document.getElementById("drawer-edit-btn");
  if (editBtn) {
    editBtn.onclick = () => {
      closeCandidateDrawer();
      openEditModal(row.ID);
    };
  }

  const drawer = document.getElementById("candidate-drawer");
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

function renderAll() {
  renderKPIs();
  renderOnboardingRadar();
  evaluateDataHealth();
  renderTable();
  renderAlerts();
  if (analyticsVisible) renderCharts();
}

// =========================================================================
// 8. MODAL HANDLERS & EXCEL IMPORT / EXPORT
// =========================================================================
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

document.getElementById("edit-form")?.addEventListener("submit", function (e) {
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
    const todayStr = getTodayISO();
    record.isModified = true;
    record.Modified = todayStr;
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
    saveModAlertsToStorage();
    saveCandidatesToStorage();
    showToast(`Teams Modified Alert counted for #${id} (${newName})!`, "success");
  } else {
    showToast("No changes detected in nJEID, nJName, nJDate, or nJAssetRequest.", "info");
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

document.getElementById("new-entry-form")?.addEventListener("submit", function (e) {
  e.preventDefault();
  const maxId = candidates.reduce((max, c) => Math.max(max, Number(c.ID) || 0), 3100);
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
    Modified: "",
    nJAssetRequest: selectedAssets || "None",
    isModified: false,
    isSimulated: true
  };

  candidates.unshift(newRow);
  saveCandidatesToStorage();
  closeNewEntryModal();
  this.reset();
  renderAll();

  const { isLate, isThuFri, dayName } = evaluateEntryStatus(newRow);
  if (isLate) {
    showToast(`🚨 Late Recruitment Entry Alert fired for ${newRow.nJName}!`, "danger");
  } else if (isThuFri) {
    showToast(`📅 ${dayName} Entry Alert fired for ${newRow.nJName}!`, "warning");
  } else {
    showToast(`Added ${newRow.nJName} (#${newRow.ID}) to Table2 (On-time entry).`, "success");
  }
});

document.getElementById("excel-upload-input")?.addEventListener("change", function (e) {
  const file = e.target.files[0];
  if (!file) return;

  if (typeof XLSX === "undefined") {
    showToast("Excel parser library (SheetJS) is still loading or blocked by network. Please check internet connection.", "danger");
    e.target.value = "";
    return;
  }

  const reader = new FileReader();
  reader.onload = function (evt) {
    try {
      const jsonRows = parseWorkbookRows(evt.target.result);

      if (!jsonRows || jsonRows.length === 0) {
        showToast("The uploaded Excel file appears to be empty.", "warning");
        return;
      }

      // A manual upload replaces the connected file as the data source
      disconnectExcelFile();
      updateSyncBadge("Manual upload", false);

      // Reset stale browser modification alerts so counts match the uploaded Excel file
      modificationAlerts = [];
      saveModAlertsToStorage();

      candidates = normalizeIncomingRows(jsonRows);
      saveCandidatesToStorage();
      const modCount = candidates.filter(c => c.isModified).length;
      const labelEl = document.getElementById("kpi-file-label");
      if (labelEl) labelEl.textContent = file.name;
      renderAll();
      showToast(
        modCount > 0
          ? `Loaded ${candidates.length} rows (${modCount} modified) from "${file.name}".`
          : `Loaded ${candidates.length} rows from "${file.name}" & recalculated Teams alert KPIs.`,
        "success"
      );
    } catch (err) {
      console.error("Excel parse error:", err);
      showToast(`Failed to parse Excel file: ${err.message || "Please verify the file format."}`, "danger");
    }
  };
  reader.readAsArrayBuffer(file);
  e.target.value = "";
});

function exportManagementSummary() {
  try {
    const todayStr = getTodayISO();
    const { monday, sunday, today } = getCurrentWeekBounds();
    const weekLabel = `${formatDateToLocalISO(monday)} to ${formatDateToLocalISO(sunday)}`;
    const monthLabel = today.toLocaleDateString("en-US", { month: "long", year: "numeric" });

    let lateW = 0, lateM = 0, lateAll = 0;
    let tfW = 0, tfM = 0, tfAll = 0;
    let modW = 0, modM = 0;
    let lapW = 0, lapM = 0, lapAll = 0;
    let dskW = 0, dskM = 0, dskAll = 0;

    const flaggedRows = [];
    const assetChecklistRows = [];

    candidates.forEach(c => {
      const { isLate, isThuFri, dayName } = evaluateEntryStatus(c);
      const actDate = c.Created || c.nJDate;
      const inW = isInThisWeek(actDate);
      const inM = isInThisMonth(actDate);

      if (isLate) {
        lateAll++;
        if (inW) lateW++;
        if (inM) lateM++;
      } else if (isThuFri) {
        tfAll++;
        if (inW) tfW++;
        if (inM) tfM++;
      }

      if (isLate || isThuFri) {
        const joinDt = parseLocalDate(c.nJDate);
        const createdDt = parseLocalDate(c.Created);
        const leadDays = (joinDt && createdDt) ? Math.round((joinDt - createdDt) / 86400000) : "";
        flaggedRows.push({
          "SharePoint ID": c.ID,
          "Employee ID": c.nJEID || "-",
          "Candidate Name": c.nJName,
          "Alert Category": isLate ? "Late Entry" : `Thu/Fri Entry (${dayName})`,
          "Joining Date": c.nJDate || "-",
          "Keyed In Date": c.Created || "-",
          "Lead Time (Days)": leadDays === "" ? "-" : (leadDays < 0 ? `${Math.abs(leadDays)} day(s) late` : `${leadDays} day(s) notice`),
          "IT Assets Requested": c.nJAssetRequest || "None"
        });
      }

      const hasLap = hasAsset(c, "laptop");
      const hasDsk = hasAsset(c, "desktop");
      if (hasLap) { lapAll++; if (inW) lapW++; if (inM) lapM++; }
      if (hasDsk) { dskAll++; if (inW) dskW++; if (inM) dskM++; }

      if (hasLap || hasDsk) {
        assetChecklistRows.push({
          "SharePoint ID": c.ID,
          "Employee ID": c.nJEID || "Pending",
          "Candidate Name": c.nJName,
          "Joining Date": c.nJDate || "-",
          "Hardware Type": [hasLap ? "Laptop" : "", hasDsk ? "Desktop" : ""].filter(Boolean).join(" + "),
          "Full Asset Request": c.nJAssetRequest || "None"
        });
      }
    });

    const allModAlerts = getAllModifiedAlertItems();
    allModAlerts.forEach(a => {
      if (isInThisWeek(a.modDate)) modW++;
      if (isInThisMonth(a.modDate)) modM++;
    });

    const summarySheetData = [
      ["RECRUITMENT CENTER — TEAMS ALERT & IT ASSET SUMMARY", "", "", "", ""],
      ["Report Generated On:", todayStr, "", "Active Week:", weekLabel],
      ["Active Month:", monthLabel, "", "Total Records:", candidates.length],
      ["", "", "", "", ""],
      ["Category", "KPI Metric", "This Week", "This Month", "All-Time Total"],
      ["Teams Entry Alert", "Late Entry Alerts (Created >= nJDate)", lateW, lateM, lateAll],
      ["Teams Entry Alert", "Thu / Fri Entry Alerts", tfW, tfM, tfAll],
      ["Teams Modified Alert", "Data Modified Alerts (Table2 Modified)", modW, modM, allModAlerts.length],
      ["IT Provisioning", "Laptop Requests", lapW, lapM, lapAll],
      ["IT Provisioning", "Desktop Workstation Requests", dskW, dskM, dskAll]
    ];

    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.aoa_to_sheet(summarySheetData);
    ws1["!cols"] = [{ wch: 24 }, { wch: 42 }, { wch: 14 }, { wch: 14 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, ws1, "1_Executive_Summary");

    const ws2 = XLSX.utils.json_to_sheet(flaggedRows.length > 0 ? flaggedRows : [{ Status: "No flagged entry alerts" }]);
    ws2["!cols"] = [{ wch: 14 }, { wch: 15 }, { wch: 36 }, { wch: 22 }, { wch: 14 }, { wch: 14 }, { wch: 18 }, { wch: 32 }];
    XLSX.utils.book_append_sheet(wb, ws2, "2_Flagged_Entry_Alerts");

    const ws3 = XLSX.utils.json_to_sheet(assetChecklistRows.length > 0 ? assetChecklistRows : [{ Status: "No Laptop/Desktop requests" }]);
    ws3["!cols"] = [{ wch: 14 }, { wch: 15 }, { wch: 36 }, { wch: 14 }, { wch: 18 }, { wch: 34 }];
    XLSX.utils.book_append_sheet(wb, ws3, "3_IT_Asset_Checklist");

    const modRows = allModAlerts.map(a => ({
      "Alert ID": a.id,
      "Record ID": a.recordId,
      "Candidate Name": a.candidateName,
      "Modified Date": a.modDate,
      "Updated By": a.modifiedBy,
      "Summary": (a.changes || []).map(c => `${c.field}: ${c.before} -> ${c.after}`).join(" | ")
    }));
    const ws4 = XLSX.utils.json_to_sheet(modRows.length > 0 ? modRows : [{ Status: "No modified alerts recorded yet" }]);
    ws4["!cols"] = [{ wch: 18 }, { wch: 12 }, { wch: 34 }, { wch: 15 }, { wch: 22 }, { wch: 48 }];
    XLSX.utils.book_append_sheet(wb, ws4, "4_Data_Modified_Log");

    XLSX.writeFile(wb, `Recruitment_Alert_Summary_${todayStr}.xlsx`);
    showToast("Exported Executive Summary Excel workbook!", "success");
  } catch (err) {
    console.error(err);
    showToast("Could not export Excel report.", "danger");
  }
}

// =========================================================================
// 9. EVENT LISTENERS & INITIALIZATION
// =========================================================================
document.getElementById("search-input")?.addEventListener("input", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});
document.getElementById("timeframe-filter")?.addEventListener("change", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});
document.getElementById("asset-filter")?.addEventListener("change", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});
document.getElementById("status-filter")?.addEventListener("change", () => {
  activeKpiId = null;
  updateKpiBoxHighlights();
  renderTable();
});

// Close open modals/drawers on Escape key or backdrop click
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    closeEditModal();
    closeNewEntryModal();
    closeCandidateDrawer();
  }
});

["edit-modal", "new-entry-modal", "candidate-drawer"].forEach(overlayId => {
  document.getElementById(overlayId)?.addEventListener("click", (e) => {
    if (e.target.id === overlayId) {
      if (overlayId === "edit-modal") closeEditModal();
      if (overlayId === "new-entry-modal") closeNewEntryModal();
      if (overlayId === "candidate-drawer") closeCandidateDrawer();
    }
  });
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

window.addEventListener("DOMContentLoaded", async () => {
  updateThemeToggleUI(isDarkModeActive());
  candidates = loadCandidatesFromStorage();
  modificationAlerts = loadModAlertsFromStorage();
  dismissedAlertIds = loadDismissedAlertsFromStorage();
  startLiveHeaderClock();
  renderAll();
  if (window.lucide) window.lucide.createIcons();
  await restoreConnectedFile();
  autoSyncDashboardData(true);
  startAutomaticSyncLoop();
});