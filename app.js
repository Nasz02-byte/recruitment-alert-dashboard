// =========================================================================
// 1. CONFIGURATION, STORAGE KEYS & DYNAMIC DATE HELPERS
// =========================================================================
const STORAGE_KEY_CANDIDATES = "recruitment_dashboard_candidates_v2";
const STORAGE_KEY_MOD_ALERTS = "recruitment_dashboard_mod_alerts_v1";
const STORAGE_KEY_ONEDRIVE_URL = "recruitment_dashboard_onedrive_excel_url_v1";
const STORAGE_KEY_ONEDRIVE_POLL = "recruitment_dashboard_onedrive_poll_v1";
const DEFAULT_EXCEL_FILENAME = "Recruitment Center Data.xlsx";

let oneDrivePollTimer = null;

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
  if (isNaN(y) || isNaN(m) || isNaN(d)) return null;
  const dt = new Date(y, m, d);
  return isNaN(dt.getTime()) ? null : dt;
}

// Converts Excel serial numbers (46390 or "46390") & ISO strings to YYYY-MM-DD
function normalizeDateValue(val) {
  if (val === null || val === undefined || val === "") return "";

  if (typeof val === "number" && val > 20000 && val < 100000) {
    const utcDays = Math.floor(val - 25569);
    const dateObj = new Date(utcDays * 86400 * 1000);
    if (!isNaN(dateObj.getTime())) {
      return dateObj.toISOString().split("T")[0];
    }
  }

  const str = String(val).trim();
  if (/^\d{5}$/.test(str)) {
    const serialNum = Number(str);
    if (serialNum > 20000 && serialNum < 100000) {
      const utcDays = Math.floor(serialNum - 25569);
      const dateObj = new Date(utcDays * 86400 * 1000);
      if (!isNaN(dateObj.getTime())) {
        return dateObj.toISOString().split("T")[0];
      }
    }
  }

  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.split("T")[0];
  }

  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    return parsed.toISOString().split("T")[0];
  }

  return str;
}

function getWeekBounds(refDateStr) {
  const ref = parseLocalDate(refDateStr || getTodayISO());
  if (!ref) return { monday: null, sunday: null };
  const dayOfWeek = ref.getDay(); // 0 = Sun, 1 = Mon ...
  const diffToMonday = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;
  const monday = new Date(ref.getFullYear(), ref.getMonth(), ref.getDate() + diffToMonday);
  const sunday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 6);
  return { monday, sunday };
}

function isInThisWeek(dateStr) {
  const dt = parseLocalDate(dateStr);
  const { monday, sunday } = getWeekBounds(getTodayISO());
  if (!dt || !monday || !sunday) return false;
  return dt >= monday && dt <= sunday;
}

function isInThisMonth(dateStr) {
  const dt = parseLocalDate(dateStr);
  const ref = parseLocalDate(getTodayISO());
  if (!dt || !ref) return false;
  return dt.getFullYear() === ref.getFullYear() && dt.getMonth() === ref.getMonth();
}

function getDayName(isoStr) {
  const dt = parseLocalDate(isoStr);
  if (!dt) return "";
  return dt.toLocaleDateString("en-US", { weekday: "long" });
}

function updatePeriodLabels() {
  const todayISO = getTodayISO();
  const { monday, sunday } = getWeekBounds(todayISO);
  const ref = parseLocalDate(todayISO);

  const weekEl = document.getElementById("label-week-range");
  const monthEl = document.getElementById("label-month-range");

  if (weekEl && monday && sunday) {
    const fmt = { month: "short", day: "numeric" };
    const startText = monday.toLocaleDateString("en-US", fmt);
    const endText = sunday.toLocaleDateString("en-US", { month: "short", day: "numeric", year: "numeric" });
    weekEl.textContent = `${startText} – ${endText}`;
  }

  if (monthEl && ref) {
    monthEl.textContent = ref.toLocaleDateString("en-US", { month: "short", year: "numeric" });
  }
}

// =========================================================================
// 2. INITIAL STATE, SAMPLE DATA & LOCALSTORAGE PERSISTENCE
// =========================================================================
const defaultSampleCandidates = [
  {
    ID: 451,
    nJEID: "LAG21",
    nJName: "Ahmad Faizal Bin Zulkifli",
    nJPosition: "Project Engineer",
    nJCompanyList: "Lagenda Properties Berhad",
    nJDate: "2026-12-07",
    Created: "2026-12-08",
    nJAssetRequest: "Laptop, Email",
    isModified: false,
    isSimulated: false
  },
  {
    ID: 450,
    nJEID: "SAK09",
    nJName: "Nurul Izzah Binti Kamarudin",
    nJPosition: "Accounts Executive",
    nJCompanyList: "Setia Awan Holdings",
    nJDate: "2026-12-07",
    Created: "2026-12-07",
    nJAssetRequest: "Desktop, Monitor",
    isModified: false,
    isSimulated: false
  },
  {
    ID: 449,
    nJEID: "TRB08",
    nJName: "Lim Kah Wai",
    nJPosition: "Site Quantity Surveyor",
    nJCompanyList: "Taroba Construction",
    nJDate: "2026-12-14",
    Created: "2026-12-10",
    nJAssetRequest: "Laptop",
    isModified: false,
    isSimulated: false
  },
  {
    ID: 448,
    nJEID: "OPT15",
    nJName: "Siti Aminah Binti Hashim",
    nJPosition: "Admin Coordinator",
    nJCompanyList: "Optima Properties",
    nJDate: "2026-12-15",
    Created: "2026-12-11",
    nJAssetRequest: "Desktop, Email",
    isModified: true,
    isSimulated: false
  }
];

let candidates = [];
let modificationAlerts = [];
let currentAlertTab = "ALL";
let sortColumn = "ID";
let sortDirection = "desc";

function loadCandidatesFromStorage() {
  try {
    const saved = localStorage.getItem(STORAGE_KEY_CANDIDATES);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return parsed;
      }
    }
  } catch (err) {
    console.warn("Could not read candidates from localStorage:", err);
  }
  return [...defaultSampleCandidates];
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
    const saved = localStorage.getItem(STORAGE_KEY_MOD_ALERTS);
    if (saved) {
      const parsed = JSON.parse(saved);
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

// =========================================================================
// 3. ROW MAPPING & AUTOMATIC ONEDRIVE EXCEL UPLOAD / SYNC
// =========================================================================
function mapRawRowsToCandidates(rawRows) {
  return rawRows.map((row, idx) => {
    const normDate = normalizeDateValue(row.nJDate || row.JoiningDate || "");
    const rawCreated = row.Created || row.CreatedDate || "";
    const normCreated = rawCreated ? normalizeDateValue(rawCreated) : "";

    let assetText = "";
    if (Array.isArray(row.nJAssetRequest)) {
      assetText = row.nJAssetRequest.map(item => (typeof item === "object" ? item.Value : item)).join(", ");
    } else {
      assetText = String(row.nJAssetRequest || row.AssetRequest || "");
    }

    let companyText = "";
    if (row.nJCompanyList && typeof row.nJCompanyList === "object") {
      companyText = String(row.nJCompanyList.Value || "");
    } else {
      companyText = String(row.nJCompanyList || row.Company || "");
    }

    return {
      ID: Number(row.ID || row.Id || (idx + 1)),
      nJEID: String(row.nJEID || row.EmployeeID || ""),
      nJName: String(row.nJName || row.CandidateName || ""),
      nJPosition: String(row.nJPosition || row.Position || ""),
      nJCompanyList: companyText,
      nJDate: normDate,
      Created: normCreated,
      nJAssetRequest: assetText,
      isModified: false,
      isSimulated: false
    };
  });
}

// Converts OneDrive / SharePoint sharing links into direct binary download URLs
function normalizeOneDriveExcelUrl(rawUrl) {
  const trimmed = (rawUrl || "").trim();
  if (!trimmed) return "";

  try {
    const urlObj = new URL(trimmed);
    if (
      urlObj.hostname.includes("sharepoint.com") ||
      urlObj.hostname.includes("onedrive.live.com") ||
      urlObj.hostname.includes("1drv.ms")
    ) {
      urlObj.searchParams.set("download", "1");
      return urlObj.toString();
    }
    return trimmed;
  } catch (err) {
    return trimmed;
  }
}

function parseExcelArrayBuffer(arrayBuffer, sourceLabel, isSilent = false) {
  const data = new Uint8Array(arrayBuffer);
  const workbook = XLSX.read(data, { type: "array" });

  // Prefer sheet named Table2 if present, otherwise use the first worksheet
  const targetSheetName = workbook.SheetNames.includes("Table2")
    ? "Table2"
    : workbook.SheetNames[0];
  const worksheet = workbook.Sheets[targetSheetName];
  const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: "" });

  if (!jsonRows || jsonRows.length === 0) {
    if (!isSilent) {
      showToast(`"${sourceLabel}" loaded, but ${targetSheetName} currently has 0 rows.`, "warning");
    }
    return false;
  }

  const parsedCandidates = mapRawRowsToCandidates(jsonRows);
  candidates = parsedCandidates;
  saveCandidatesToStorage();

  const fileLabel = document.getElementById("kpi-file-label");
  if (fileLabel) {
    fileLabel.textContent = `${sourceLabel} (${parsedCandidates.length} rows)`;
  }

  const seenIds = new Set();
  const duplicateIds = new Set();
  parsedCandidates.forEach(item => {
    const key = String(item.ID).trim();
    if (seenIds.has(key)) {
      duplicateIds.add(key);
    } else {
      seenIds.add(key);
    }
  });

  renderAll();
  if (!isSilent) {
    if (duplicateIds.size > 0) {
      showToast(`Auto-loaded ${parsedCandidates.length} rows, but duplicate ID(s) found: ${Array.from(duplicateIds).join(", ")}.`, "warning");
    } else {
      showToast(`Auto-uploaded ${parsedCandidates.length} live rows from OneDrive (${sourceLabel})!`, "success");
    }
  }
  return true;
}

async function autoLoadExcelFromOneDrive(isSilent = false) {
  const savedUrl = (localStorage.getItem(STORAGE_KEY_ONEDRIVE_URL) || "").trim();
  const candidatesToTry = [];

  if (savedUrl) {
    candidatesToTry.push({
      url: normalizeOneDriveExcelUrl(savedUrl),
      label: "OneDrive Live .xlsx"
    });
  }

  // Always try same-folder relative Excel file as automatic zero-config source
  candidatesToTry.push({
    url: `./${encodeURIComponent(DEFAULT_EXCEL_FILENAME)}?t=${Date.now()}`,
    label: DEFAULT_EXCEL_FILENAME
  });

  for (const source of candidatesToTry) {
    try {
      const response = await fetch(source.url, { cache: "no-store" });
      if (!response.ok) continue;

      const contentType = (response.headers.get("content-type") || "").toLowerCase();
      if (contentType.includes("text/html")) {
        throw new Error("OneDrive returned a login/preview HTML page instead of raw .xlsx binary.");
      }

      const buffer = await response.arrayBuffer();
      const loaded = parseExcelArrayBuffer(buffer, source.label, isSilent);
      if (loaded) return true;
    } catch (err) {
      console.warn(`Could not fetch Excel from ${source.label}:`, err);
    }
  }

  // Fallback: check if Power Automate synced table2_data.json in the same folder
  const jsonLoaded = await syncFromOneDriveJson(true);
  if (jsonLoaded) {
    if (!isSilent) {
      showToast("Synced live data from OneDrive JSON bridge (table2_data.json)!", "success");
    }
    return true;
  }

  if (!isSilent) {
    if (savedUrl) {
      showToast("OneDrive blocked direct browser fetch (CORS/Auth). Click 'Manual Upload (.xlsx)' or place Recruitment Center Data.xlsx in this folder.", "warning");
    } else {
      showToast("No OneDrive Excel URL configured yet. Click 'OneDrive Excel Sync' to paste your link.", "info");
    }
  }
  return false;
}

async function syncFromOneDriveJson(isSilent = false) {
  try {
    const response = await fetch(`./table2_data.json?t=${Date.now()}`, { cache: "no-store" });
    if (!response.ok) {
      throw new Error(`HTTP ${response.status}`);
    }

    const payload = await response.json();
    const rows = Array.isArray(payload) ? payload : (Array.isArray(payload.value) ? payload.value : []);

    if (rows.length === 0) {
      if (!isSilent) {
        showToast("table2_data.json currently has 0 rows. Run your Power Automate flow once to populate it.", "info");
      }
      return false;
    }

    const incoming = mapRawRowsToCandidates(rows);

    if (incoming.length >= 10 || candidates.length <= defaultSampleCandidates.length) {
      candidates = incoming;
    } else {
      const byId = new Map();
      candidates.forEach(item => byId.set(Number(item.ID), item));
      incoming.forEach(item => {
        const existing = byId.get(Number(item.ID));
        byId.set(Number(item.ID), {
          ...existing,
          ...item,
          Created: item.Created || (existing ? existing.Created : "")
        });
      });
      candidates = Array.from(byId.values());
    }

    saveCandidatesToStorage();
    const fileLabel = document.getElementById("kpi-file-label");
    if (fileLabel) {
      fileLabel.textContent = `${candidates.length} records (OneDrive Live)`;
    }

    renderAll();
    if (!isSilent) {
      showToast(`Synced ${incoming.length} live row(s) from OneDrive (table2_data.json)!`, "success");
    }
    return true;
  } catch (err) {
    if (!isSilent) {
      showToast("table2_data.json not found in this folder yet. Showing cached/uploaded data.", "info");
    }
    return false;
  }
}

function startOneDriveAutoPoll() {
  if (oneDrivePollTimer) {
    clearInterval(oneDrivePollTimer);
    oneDrivePollTimer = null;
  }
  const pollEnabled = localStorage.getItem(STORAGE_KEY_ONEDRIVE_POLL) !== "false";
  if (pollEnabled) {
    oneDrivePollTimer = setInterval(() => {
      autoLoadExcelFromOneDrive(true);
    }, 60000);
  }
}

function openOneDriveModal() {
  const savedUrl = localStorage.getItem(STORAGE_KEY_ONEDRIVE_URL) || "";
  const pollEnabled = localStorage.getItem(STORAGE_KEY_ONEDRIVE_POLL) !== "false";

  const urlInput = document.getElementById("onedrive-excel-url");
  const pollInput = document.getElementById("onedrive-auto-poll");
  if (urlInput) urlInput.value = savedUrl;
  if (pollInput) pollInput.checked = pollEnabled;

  const modal = document.getElementById("onedrive-modal");
  modal.classList.remove("hidden");
  modal.classList.add("flex");
  if (window.lucide) window.lucide.createIcons();
}

function closeOneDriveModal() {
  const modal = document.getElementById("onedrive-modal");
  modal.classList.add("hidden");
  modal.classList.remove("flex");
}

function clearOneDriveConfig() {
  localStorage.removeItem(STORAGE_KEY_ONEDRIVE_URL);
  const urlInput = document.getElementById("onedrive-excel-url");
  if (urlInput) urlInput.value = "";
  showToast("Cleared saved OneDrive Excel URL.", "info");
}

document.getElementById("onedrive-form").addEventListener("submit", async function (e) {
  e.preventDefault();
  const urlVal = (document.getElementById("onedrive-excel-url").value || "").trim();
  const pollVal = document.getElementById("onedrive-auto-poll").checked;

  if (urlVal) {
    localStorage.setItem(STORAGE_KEY_ONEDRIVE_URL, urlVal);
  } else {
    localStorage.removeItem(STORAGE_KEY_ONEDRIVE_URL);
  }
  localStorage.setItem(STORAGE_KEY_ONEDRIVE_POLL, String(pollVal));

  closeOneDriveModal();
  startOneDriveAutoPoll();
  await autoLoadExcelFromOneDrive(false);
});

// =========================================================================
// 4. ENTRY RULE EVALUATION, ASSET MATCHING & ESCAPING
// =========================================================================
function evaluateEntryStatus(row) {
  const created = parseLocalDate(row.Created);
  const joinDate = parseLocalDate(row.nJDate);

  // If Created is not stored in Excel yet, do not falsely mark as Late Entry
  if (!created) {
    return { isLate: false, isThuFri: false, dayName: "" };
  }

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

function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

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
// 5. RENDER KPIS, EXCEL TABLE & ALERT FEED
// =========================================================================
function renderKPIs() {
  let lateWeek = 0;
  let lateMonth = 0;
  let thuFriWeek = 0;
  let thuFriMonth = 0;
  let modifiedWeek = 0;
  let modifiedMonth = 0;
  let laptopWeek = 0;
  let laptopMonth = 0;
  let desktopWeek = 0;
  let desktopMonth = 0;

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

  document.getElementById("strip-total-records").textContent = candidates.length;
  document.getElementById("strip-combined-week").textContent = lateWeek + thuFriWeek;
  document.getElementById("strip-combined-month").textContent = lateMonth + thuFriMonth;
  document.getElementById("strip-modified-count").textContent = modificationAlerts.length;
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

  const searchVal = (document.getElementById("search-input").value || "").toLowerCase().trim();
  const timeframeVal = document.getElementById("timeframe-filter").value;
  const assetVal = document.getElementById("asset-filter").value;
  const statusVal = document.getElementById("status-filter").value;

  ["ID", "nJEID", "nJName", "nJPosition", "nJCompanyList", "nJDate", "nJAssetRequest"].forEach(col => {
    const el = document.getElementById(`sort-${col}`);
    if (el) {
      el.textContent = sortColumn === col ? (sortDirection === "asc" ? "↑" : "↓") : "↕";
    }
  });

  const filtered = candidates.filter(row => {
    const { isLate, isThuFri } = evaluateEntryStatus(row);
    const activityDate = row.Created || row.nJDate;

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

  // Auto-hide Position / Company columns if all rows are blank (e.g., standard 6-column Excel Table2)
  const hasPositionData = candidates.some(r => r.nJPosition && String(r.nJPosition).trim() !== "");
  const hasCompanyData = candidates.some(r => r.nJCompanyList && String(r.nJCompanyList).trim() !== "");

  const thPos = document.getElementById("th-nJPosition");
  const thComp = document.getElementById("th-nJCompanyList");
  if (thPos) thPos.classList.toggle("hidden", !hasPositionData);
  if (thComp) thComp.classList.toggle("hidden", !hasCompanyData);

  if (filtered.length === 0) {
    tbody.innerHTML = "";
    emptyState.classList.remove("hidden");
    return;
  }

  emptyState.classList.add("hidden");
  tbody.innerHTML = filtered.map(row => {
    const { isLate, isThuFri, dayName } = evaluateEntryStatus(row);

    let statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-100 text-slate-600 border border-slate-200">Scheduled</span>`;
    if (row.Created) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-medium bg-emerald-50 text-emerald-700 border border-emerald-200">On Time</span>`;
    }
    if (isLate) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-50 text-rose-700 border border-rose-200">🚨 Late Entry</span>`;
    } else if (isThuFri) {
      statusBadge = `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-700 border border-amber-200">📅 ${escapeHtml(dayName)}</span>`;
    }

    const modBadge = row.isModified
      ? `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-violet-50 text-violet-700 border border-violet-200">✏️ Modified</span>`
      : "";

    const simBadge = row.isSimulated
      ? `<span class="inline-flex items-center px-2 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200">⚡ Simulated</span>`
      : "";

    const posCell = hasPositionData
      ? `<td class="py-3 px-3 text-slate-700 text-xs">${escapeHtml(row.nJPosition || "-")}</td>`
      : "";
    const compCell = hasCompanyData
      ? `<td class="py-3 px-3 text-slate-600 text-xs">${escapeHtml(row.nJCompanyList || "-")}</td>`
      : "";

    return `
      <tr class="hover:bg-slate-50/90 transition">
        <td class="py-3 px-3 font-mono text-xs text-slate-500 whitespace-nowrap">#${escapeHtml(row.ID)}</td>
        <td class="py-3 px-3 font-semibold text-indigo-600 text-xs whitespace-nowrap">${escapeHtml(row.nJEID || "-")}</td>
        <td class="py-3 px-3 max-w-[230px]">
          <div class="font-semibold text-slate-900 leading-snug break-words">${escapeHtml(row.nJName)}</div>
          <div class="flex flex-wrap items-center gap-1 mt-1">${statusBadge}${modBadge}${simBadge}</div>
        </td>
        ${posCell}
        ${compCell}
        <td class="py-3 px-3 whitespace-nowrap">
          <div class="font-medium text-slate-800 text-xs">${escapeHtml(row.nJDate)}</div>
          <div class="text-[11px] text-slate-400">Keyed: ${escapeHtml(row.Created || "Not in Excel")}</div>
        </td>
        <td class="py-3 px-3">
          <span class="inline-flex items-center px-2 py-1 rounded-lg text-xs font-medium bg-slate-100 text-slate-700 leading-snug">
            ${escapeHtml(row.nJAssetRequest || "None")}
          </span>
        </td>
        <td class="py-3 px-3 text-right whitespace-nowrap">
          <div class="inline-flex items-center justify-end gap-1">
            <button onclick="openEditModal(${Number(row.ID)})" class="inline-flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold bg-white text-slate-700 border border-slate-300 hover:bg-indigo-50 hover:text-indigo-700 hover:border-indigo-300 transition cursor-pointer" title="Edit record">
              <i data-lucide="pencil" class="w-3.5 h-3.5"></i>
              <span>Edit</span>
            </button>
            <button onclick="deleteCandidateRow(${Number(row.ID)})" class="inline-flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold bg-white text-rose-600 border border-slate-300 hover:bg-rose-50 hover:border-rose-300 transition cursor-pointer" title="Remove from dashboard view only (does not delete from Excel file)">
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
    const { isLate, isThuFri, dayName } = evaluateEntryStatus(row);
    if (isLate || isThuFri) {
      entryAlerts.push({
        id: `ENT-${row.ID}`,
        category: "ENTRY",
        subType: isLate ? "LATE" : "THUFRI",
        dayName: dayName,
        sortDate: row.Created || row.nJDate || "",
        timestamp: `${row.Created || row.nJDate} 09:00 AM`,
        recordId: row.ID,
        candidateName: row.nJName,
        position: row.nJPosition,
        company: row.nJCompanyList,
        joinDate: row.nJDate,
        createdDate: row.Created,
        asset: row.nJAssetRequest
      });
    }
  });

  const modAlertsMapped = modificationAlerts.map(m => ({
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
        <div class="w-11 h-11 rounded-full bg-slate-200/70 text-slate-400 flex items-center justify-center mx-auto mb-3">
          <i data-lucide="bell-off" class="w-5 h-5"></i>
        </div>
        <p class="text-sm font-semibold text-slate-700">No alerts in this view</p>
        <p class="text-xs text-slate-500 mt-1">Simulate an entry or edit a row to trigger a Flow Bot alert.</p>
      </div>
    `;
    if (window.lucide) window.lucide.createIcons();
    return;
  }

  container.innerHTML = visibleAlerts.map(alert => {
    if (alert.category === "MODIFIED") {
      const changesHtml = (alert.changes || []).map(ch => `
        <div class="bg-slate-50 rounded-lg p-2 border border-slate-200/80 text-xs">
          <div class="font-semibold text-slate-700 mb-1">${escapeHtml(ch.field)}</div>
          <div class="flex flex-col gap-0.5">
            <span class="text-rose-600 line-through">Before: ${escapeHtml(ch.before || "(empty)")}</span>
            <span class="text-emerald-700 font-medium">After: ${escapeHtml(ch.after || "(empty)")}</span>
          </div>
        </div>
      `).join("");

      return `
        <div class="bg-white rounded-xl p-4 border border-violet-200 shadow-xs space-y-2.5 animate-slide-in">
          <div class="flex items-center justify-between gap-2">
            <span class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-violet-100 text-violet-800">
              ✏️ DATA MODIFIED ALERT
            </span>
            <span class="text-[11px] text-slate-400">${escapeHtml(alert.timestamp)}</span>
          </div>
          <div>
            <p class="text-sm font-bold text-slate-900">${escapeHtml(alert.candidateName)} <span class="text-xs font-mono text-slate-400">(#${escapeHtml(alert.recordId)})</span></p>
            <p class="text-xs text-slate-500">Updated by <span class="font-medium text-slate-700">${escapeHtml(alert.modifiedBy)}</span></p>
          </div>
          <div class="space-y-1.5">${changesHtml}</div>
        </div>
      `;
    }

    const isLate = alert.subType === "LATE";
    const badgeClass = isLate ? "bg-rose-100 text-rose-800" : "bg-amber-100 text-amber-800";
    const borderClass = isLate ? "border-rose-200" : "border-amber-200";
    const titleText = isLate
      ? "🚨 LATE RECRUITMENT ENTRY"
      : `📅 ${String(alert.dayName || "THU/FRI").toUpperCase()} ENTRY ALERT`;

    return `
      <div class="bg-white rounded-xl p-4 border ${borderClass} shadow-xs space-y-2 animate-slide-in">
        <div class="flex items-center justify-between gap-2">
          <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold ${badgeClass}">
            ${escapeHtml(titleText)}
          </span>
          <span class="text-[11px] text-slate-400">${escapeHtml(alert.timestamp)}</span>
        </div>
        <div>
          <p class="text-sm font-bold text-slate-900">${escapeHtml(alert.candidateName)} <span class="text-xs font-mono text-slate-400">(#${escapeHtml(alert.recordId)})</span></p>
          <p class="text-xs text-slate-600">${escapeHtml(alert.position || "-")} &bull; ${escapeHtml(alert.company || "-")}</p>
        </div>
        <div class="grid grid-cols-2 gap-2 pt-1.5 border-t border-slate-100 text-xs">
          <div>
            <span class="text-slate-400 block text-[11px]">Joining Date</span>
            <span class="font-semibold text-slate-800">${escapeHtml(alert.joinDate)}</span>
          </div>
          <div>
            <span class="text-slate-400 block text-[11px]">Keyed In Date</span>
            <span class="font-semibold ${isLate ? "text-rose-600" : "text-amber-700"}">${escapeHtml(alert.createdDate)}</span>
          </div>
        </div>
      </div>
    `;
  }).join("");

  if (window.lucide) window.lucide.createIcons();
}

function clearAlerts() {
  modificationAlerts = [];
  candidates.forEach(c => {
    c.isModified = false;
  });
  saveModAlertsToStorage();
  saveCandidatesToStorage();
  renderAll();
  showToast("Cleared modification alerts from feed.", "info");
}

function renderAll() {
  updatePeriodLabels();
  renderKPIs();
  renderTable();
  renderAlerts();
}

// =========================================================================
// 6. MODAL & ROW ACTION HANDLERS (EDIT, SIMULATE NEW ENTRY, DELETE)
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
    saveModAlertsToStorage();
    showToast(`Row #${id} updated & Before/After Teams alert fired!`, "warning");
  } else {
    showToast("No changes detected in monitored fields (nJEID, nJName, nJDate, nJAssetRequest).", "info");
  }

  saveCandidatesToStorage();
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
  const maxId = candidates.reduce((max, c) => Math.max(max, Number(c.ID) || 0), 400);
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

function deleteCandidateRow(id) {
  const idx = candidates.findIndex(c => Number(c.ID) === Number(id));
  if (idx === -1) return;

  const removed = candidates[idx];
  candidates.splice(idx, 1);

  modificationAlerts = modificationAlerts.filter(a => Number(a.recordId) !== Number(id));

  saveCandidatesToStorage();
  saveModAlertsToStorage();
  renderAll();
  showToast(`Removed #${removed.ID} (${removed.nJName || "record"}) from dashboard view (Excel file unchanged).`, "info");
}

// =========================================================================
// 7. EXCEL (.XLSX / .CSV) MANUAL IMPORT VIA SHEETJS
// =========================================================================
document.getElementById("excel-upload-input").addEventListener("change", function (e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function (evt) {
    try {
      parseExcelArrayBuffer(evt.target.result, file.name, false);
    } catch (err) {
      console.error(err);
      showToast("Failed to parse Excel file. Please verify the file format.", "danger");
    }
  };
  reader.readAsArrayBuffer(file);
  e.target.value = "";
});

// =========================================================================
// 8. EVENT LISTENERS & INITIALIZATION
// =========================================================================
document.getElementById("search-input").addEventListener("input", renderTable);
document.getElementById("timeframe-filter").addEventListener("change", renderTable);
document.getElementById("asset-filter").addEventListener("change", renderTable);
document.getElementById("status-filter").addEventListener("change", renderTable);

window.addEventListener("DOMContentLoaded", () => {
  candidates = loadCandidatesFromStorage();
  modificationAlerts = loadModAlertsFromStorage();
  renderAll();
  if (window.lucide) window.lucide.createIcons();
  autoLoadExcelFromOneDrive(true);
  startOneDriveAutoPoll();
});