(() => {
  "use strict";

  const RECORDS_KEY = "tracking_records_v1";
  const CASES_KEY = "tracking_cases_v2";
  const LEGACY_CASES_KEY = "tracking_cases_v1";
  const LEGACY_SEEDED_KEY = "tracking_cases_seeded_v1";
  const IDB_NAME = "tracking_pwa_db";
  const IDB_STORE = "kv";

  const RANGE_DAYS = {
    "7d": 7,
    "1m": 30,
    "3m": 90,
    "1y": 365,
    "all": null
  };

  const RANGE_LABELS = {
    "7d": "近1周",
    "1m": "近1个月",
    "3m": "近3个月",
    "1y": "近1年",
    "all": "成立以来"
  };

  // App State
  let records = []; // Sorted ascending by date: { date, netValue, principal, credit, note, updatedAt }
  let cases = [];   // Ordered list: { id, period, content }
  let activeRange = "7d";
  let activePageIndex = 0; // 0 = Unit NAV, 1 = Past Cases
  let principalSign = 1;
  let creditSign = 1;
  let chartRenderPoints = [];
  let activeScrubIndex = null;
  let currentSummaryDate = null;
  let editingCaseId = null;
  let pendingImportPayload = null;
  let welcomeDismissed = false;

  // DOM References
  const el = {
    welcomeScreen: document.getElementById("welcomeScreen"),
    appShell: document.getElementById("appShell"),
    pagesViewport: document.getElementById("pagesViewport"),
    pagePills: Array.from(document.querySelectorAll(".page-pill")),

    navDateLabel: document.getElementById("navDateLabel"),
    displayUnitNav: document.getElementById("displayUnitNav"),
    displayPeriodChange: document.getElementById("displayPeriodChange"),
    metricNet: document.getElementById("metricNet"),
    metricCost: document.getElementById("metricCost"),
    metricPrincipal: document.getElementById("metricPrincipal"),
    metricCredit: document.getElementById("metricCredit"),
    displayNoteReadout: document.getElementById("displayNoteReadout"),
    chartStage: document.getElementById("chartStage"),
    navCanvas: document.getElementById("navCanvas"),
    chartEmpty: document.getElementById("chartEmpty"),
    rangeTabs: Array.from(document.querySelectorAll(".range-tab")),

    casesList: document.getElementById("casesList"),
    casesCountBadge: document.getElementById("casesCountBadge"),

    btnOpenAdd: document.getElementById("btnOpenAdd"),

    // Modal 1: NAV Entry
    entryModal: document.getElementById("entryModal"),
    btnCloseModal: document.getElementById("btnCloseModal"),
    btnPrevRecordDate: document.getElementById("btnPrevRecordDate"),
    btnNextRecordDate: document.getElementById("btnNextRecordDate"),
    modalDateInput: document.getElementById("modalDateInput"),
    entryForm: document.getElementById("entryForm"),
    baseNetValue: document.getElementById("baseNetValue"),
    basePrincipal: document.getElementById("basePrincipal"),
    baseCredit: document.getElementById("baseCredit"),
    inputNetValue: document.getElementById("inputNetValue"),
    inputPrincipalDelta: document.getElementById("inputPrincipalDelta"),
    inputCreditDelta: document.getElementById("inputCreditDelta"),
    inputNote: document.getElementById("inputNote"),
    signPrincipal: document.getElementById("signPrincipal"),
    signCredit: document.getElementById("signCredit"),
    calcPreview: document.getElementById("calcPreview"),
    previewUnitNav: document.getElementById("previewUnitNav"),

    // Modal 2: Past Case Add/Edit
    caseModal: document.getElementById("caseModal"),
    caseModalTitle: document.getElementById("caseModalTitle"),
    btnCloseCaseModal: document.getElementById("btnCloseCaseModal"),
    caseForm: document.getElementById("caseForm"),
    inputCasePeriod: document.getElementById("inputCasePeriod"),
    inputCaseContent: document.getElementById("inputCaseContent"),
    caseErrorMsg: document.getElementById("caseErrorMsg"),
    btnDeleteCase: document.getElementById("btnDeleteCase"),

    // Modal 3: Excel & History
    btnHistory: document.getElementById("btnHistory"),
    historyModal: document.getElementById("historyModal"),
    btnCloseHistory: document.getElementById("btnCloseHistory"),
    historyList: document.getElementById("historyList"),
    btnDownloadTemplate: document.getElementById("btnDownloadTemplate"),
    btnExportExcel: document.getElementById("btnExportExcel"),
    inputImportExcel: document.getElementById("inputImportExcel"),
    importPreviewBox: document.getElementById("importPreviewBox"),
    importPreviewText: document.getElementById("importPreviewText"),
    btnConfirmMerge: document.getElementById("btnConfirmMerge"),
    btnConfirmReplace: document.getElementById("btnConfirmReplace"),
    btnCancelImport: document.getElementById("btnCancelImport"),
    excelStatusMsg: document.getElementById("excelStatusMsg"),
    btnForceRefreshApp: document.getElementById("btnForceRefreshApp")
  };

  /* -------------------- Date & Number Helpers -------------------- */

  function getLocalTodayStr() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const d = String(now.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function parseLocalDate(dateStr) {
    const [y, m, d] = dateStr.split("-").map(Number);
    return new Date(y, m - 1, d, 12, 0, 0, 0);
  }

  function formatDateFromObj(dt) {
    const y = dt.getFullYear();
    const m = String(dt.getMonth() + 1).padStart(2, "0");
    const d = String(dt.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function shiftDateStr(dateStr, deltaDays) {
    const dt = parseLocalDate(dateStr);
    dt.setDate(dt.getDate() + deltaDays);
    return formatDateFromObj(dt);
  }

  function formatShortDate(dateStr, includeYear = false) {
    const [y, m, d] = dateStr.split("-");
    return includeYear ? `${y.slice(2)}/${m}/${d}` : `${m}/${d}`;
  }

  function round2(n) {
    return Math.round((n + Number.EPSILON) * 100) / 100;
  }

  function formatUSD(val, compact = false) {
    if (!Number.isFinite(val)) return "$0";
    const abs = Math.abs(val);
    const sign = val < 0 ? "-" : "";
    if (compact && abs >= 1000000) {
      return `${sign}$${(abs / 1000000).toFixed(2)}M`;
    }
    if (compact && abs >= 100000) {
      return `${sign}$${(abs / 1000).toFixed(1)}k`;
    }
    const hasDecimals = Math.abs(val - Math.round(val)) > 0.004;
    return (
      sign +
      "$" +
      abs.toLocaleString("en-US", {
        minimumFractionDigits: hasDecimals ? 2 : 0,
        maximumFractionDigits: 2
      })
    );
  }

  function formatUnitNav(val) {
    if (!Number.isFinite(val) || val <= 0) return "--";
    return val.toFixed(4);
  }

  function computeUnitNav(record) {
    if (!record) return 0;
    const denom = record.principal + record.credit;
    if (denom <= 0) return 0;
    return record.netValue / denom;
  }

  function sanitizeDecimalString(raw) {
    let cleaned = String(raw || "").replace(/,/g, "").trim();
    cleaned = cleaned.replace(/[^0-9.]/g, "");
    const firstDot = cleaned.indexOf(".");
    if (firstDot !== -1) {
      cleaned =
        cleaned.slice(0, firstDot + 1) +
        cleaned.slice(firstDot + 1).replace(/\./g, "");
    }
    return cleaned;
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  /* -------------------- Local Persistence (IndexedDB + localStorage) -------------------- */

  function openIDB() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) {
        reject(new Error("IndexedDB unavailable"));
        return;
      }
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function idbGet(key) {
    const db = await openIDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, "readonly");
      const req = tx.objectStore(IDB_STORE).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function idbSet(key, val) {
    const db = await openIDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, "readwrite");
      tx.objectStore(IDB_STORE).put(val, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  }

  function normalizeRecords(list) {
    if (!Array.isArray(list)) return [];
    const map = new Map();
    for (const item of list) {
      if (!item || typeof item.date !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(item.date)) {
        continue;
      }
      const netValue = Number(item.netValue);
      const principal = Number(item.principal);
      const credit = Number(item.credit);
      if (
        !Number.isFinite(netValue) ||
        !Number.isFinite(principal) ||
        !Number.isFinite(credit) ||
        netValue < 0 ||
        principal < 0 ||
        credit < 0 ||
        principal + credit <= 0
      ) {
        continue;
      }
      map.set(item.date, {
        date: item.date,
        netValue: round2(netValue),
        principal: round2(principal),
        credit: round2(credit),
        note: item.note ? String(item.note).trim() : "",
        updatedAt: Number(item.updatedAt) || Date.now()
      });
    }
    return Array.from(map.values()).sort((a, b) => a.date.localeCompare(b.date));
  }

  function normalizeCases(list) {
    if (!Array.isArray(list)) return [];
    const out = [];
    list.forEach((item, idx) => {
      if (!item) return;
      const period = String(item.period || "").trim();
      const content = String(item.content || "").trim();
      if (!content) return;
      out.push({
        id: item.id ? String(item.id) : `case_${Date.now()}_${idx}`,
        period: period || "历史",
        content
      });
    });
    return out;
  }

  async function loadLocalData() {
    // 1. Load NAV Records
    let recLs = [];
    try {
      const raw = localStorage.getItem(RECORDS_KEY);
      if (raw) recLs = normalizeRecords(JSON.parse(raw));
    } catch (_) {}

    let recIdb = [];
    try {
      const stored = await idbGet(RECORDS_KEY);
      if (stored) recIdb = normalizeRecords(stored);
    } catch (_) {}

    records = recIdb.length >= recLs.length ? recIdb : recLs;
    await saveLocalRecords();

    // 2. Load Past Cases (strictly from user input / Excel import, zero hardcoded cases)
    try {
      localStorage.removeItem(LEGACY_CASES_KEY);
      localStorage.removeItem(LEGACY_SEEDED_KEY);
    } catch (_) {}

    let casesLs = [];
    try {
      const rawC = localStorage.getItem(CASES_KEY);
      if (rawC) casesLs = normalizeCases(JSON.parse(rawC));
    } catch (_) {}

    let casesIdb = [];
    try {
      const storedC = await idbGet(CASES_KEY);
      if (Array.isArray(storedC)) casesIdb = normalizeCases(storedC);
    } catch (_) {}

    cases = casesIdb.length >= casesLs.length ? casesIdb : casesLs;
    await saveLocalCases();

    if (navigator.storage && navigator.storage.persist) {
      navigator.storage.persist().catch(() => {});
    }
  }

  async function saveLocalRecords() {
    records = normalizeRecords(records);
    try {
      localStorage.setItem(RECORDS_KEY, JSON.stringify(records));
    } catch (_) {}
    try {
      await idbSet(RECORDS_KEY, records);
    } catch (_) {}
  }

  async function saveLocalCases() {
    cases = normalizeCases(cases);
    try {
      localStorage.setItem(CASES_KEY, JSON.stringify(cases));
    } catch (_) {}
    try {
      await idbSet(CASES_KEY, cases);
    } catch (_) {}
  }

  /* -------------------- Baseline Lookup & Entry Calculation -------------------- */

  function getBaselineForDate(dateStr) {
    const exact = records.find((r) => r.date === dateStr);
    if (exact) {
      return {
        netValue: exact.netValue,
        principal: exact.principal,
        credit: exact.credit,
        note: exact.note || "",
        isExistingDate: true
      };
    }
    let prev = null;
    for (const r of records) {
      if (r.date < dateStr) prev = r;
      else break;
    }
    if (prev) {
      return {
        netValue: prev.netValue,
        principal: prev.principal,
        credit: prev.credit,
        note: "",
        isExistingDate: false
      };
    }
    return {
      netValue: 0,
      principal: 0,
      credit: 0,
      note: "",
      isExistingDate: false
    };
  }

  function evaluateFormState() {
    const dateStr = el.modalDateInput.value || getLocalTodayStr();
    const base = getBaselineForDate(dateStr);

    const rawNet = el.inputNetValue.value.trim();
    const rawPrin = el.inputPrincipalDelta.value.trim();
    const rawCred = el.inputCreditDelta.value.trim();

    const prinAbs = rawPrin === "" ? 0 : Number(rawPrin);
    const credAbs = rawCred === "" ? 0 : Number(rawCred);

    if (!Number.isFinite(prinAbs) || !Number.isFinite(credAbs)) {
      return { valid: false, message: "请输入有效的数字金额" };
    }

    const prinDelta = round2(prinAbs * principalSign);
    const credDelta = round2(credAbs * creditSign);

    const nextPrincipal = round2(base.principal + prinDelta);
    const nextCredit = round2(base.credit + credDelta);

    let nextNetValue;
    if (rawNet !== "") {
      nextNetValue = round2(Number(rawNet));
    } else if (base.netValue > 0 || prinDelta !== 0 || credDelta !== 0) {
      nextNetValue = round2(base.netValue + prinDelta + credDelta);
    } else {
      return {
        valid: false,
        emptyInitial: true,
        message: "请输入净值与本金/信用（单位：美元）"
      };
    }

    if (!Number.isFinite(nextNetValue) || nextNetValue < 0) {
      return { valid: false, message: "更新后的净值不能小于 $0" };
    }
    if (nextPrincipal < 0) {
      return { valid: false, message: "更新后的本金不能小于 $0" };
    }
    if (nextCredit < 0) {
      return { valid: false, message: "更新后的信用不能小于 $0" };
    }
    const totalCapital = round2(nextPrincipal + nextCredit);
    if (totalCapital <= 0) {
      return { valid: false, message: "本金 + 信用需大于 $0" };
    }

    const unitNav = nextNetValue / totalCapital;
    return {
      valid: true,
      date: dateStr,
      netValue: nextNetValue,
      principal: nextPrincipal,
      credit: nextCredit,
      totalCapital,
      unitNav
    };
  }

  function refreshModalBaselineUI(prefillExistingNet = false) {
    const dateStr = el.modalDateInput.value || getLocalTodayStr();
    const base = getBaselineForDate(dateStr);

    el.baseNetValue.textContent = formatUSD(base.netValue);
    el.basePrincipal.textContent = formatUSD(base.principal, true);
    el.baseCredit.textContent = formatUSD(base.credit, true);

    el.inputNetValue.placeholder =
      base.netValue > 0 ? String(base.netValue) : "更新净值";

    if (prefillExistingNet && base.isExistingDate) {
      el.inputNetValue.value = String(base.netValue);
    }
    el.inputNote.value = base.isExistingDate ? base.note : "";

    updateLivePreview();
  }

  function updateLivePreview() {
    const res = evaluateFormState();
    if (!res.valid) {
      el.calcPreview.classList.toggle("error", !res.emptyInitial);
      el.calcPreview.innerHTML = res.message;
      return;
    }
    el.calcPreview.classList.remove("error");
    el.calcPreview.innerHTML =
      `更新后单位净值：<strong>${res.unitNav.toFixed(4)}</strong>` +
      ` · 净值 ${formatUSD(res.netValue)} / (本金 ${formatUSD(res.principal)} + 信用 ${formatUSD(res.credit)})`;
  }

  /* -------------------- Time Series Window & Chart Rendering -------------------- */

  function getWindowSeries(rangeKey) {
    if (records.length === 0) return [];

    // "成立以来": full recorded history from inception
    if (rangeKey === "all") {
      return records.map((r) => ({
        date: r.date,
        netValue: r.netValue,
        principal: r.principal,
        credit: r.credit,
        note: r.note || "",
        unitNav: computeUnitNav(r),
        synthetic: false
      }));
    }

    const days = RANGE_DAYS[rangeKey] || 7;
    const todayStr = getLocalTodayStr();
    const latestRecord = records[records.length - 1];
    const endDateStr = latestRecord.date > todayStr ? latestRecord.date : todayStr;
    const startDateStr = shiftDateStr(endDateStr, -days);

    const inWindow = records.filter(
      (r) => r.date >= startDateStr && r.date <= endDateStr
    );

    let prior = null;
    for (const r of records) {
      if (r.date < startDateStr) prior = r;
      else break;
    }

    const series = [];
    if (prior && (inWindow.length === 0 || inWindow[0].date > startDateStr)) {
      series.push({
        date: startDateStr,
        netValue: prior.netValue,
        principal: prior.principal,
        credit: prior.credit,
        note: "",
        unitNav: computeUnitNav(prior),
        synthetic: true
      });
    }

    for (const r of inWindow) {
      series.push({
        date: r.date,
        netValue: r.netValue,
        principal: r.principal,
        credit: r.credit,
        note: r.note || "",
        unitNav: computeUnitNav(r),
        synthetic: false
      });
    }

    if (inWindow.length === 0 && prior) {
      series.push({
        date: endDateStr,
        netValue: prior.netValue,
        principal: prior.principal,
        credit: prior.credit,
        note: "",
        unitNav: computeUnitNav(prior),
        synthetic: true
      });
    }

    return series;
  }

  function updateSummaryHeader(scrubPoint = null) {
    if (records.length === 0) {
      currentSummaryDate = null;
      el.navDateLabel.textContent = "单位净值";
      el.displayUnitNav.textContent = "--";
      el.displayPeriodChange.textContent = "--";
      el.displayPeriodChange.className = "nav-change neutral";
      el.metricNet.textContent = "$0";
      el.metricCost.textContent = "$0";
      el.metricPrincipal.textContent = "$0";
      el.metricCredit.textContent = "$0";
      el.displayNoteReadout.classList.add("hidden");
      return;
    }

    const series = getWindowSeries(activeRange);
    const firstPoint = series[0] || records[0];
    const latestRecord = records[records.length - 1];
    const target = scrubPoint || {
      ...latestRecord,
      unitNav: computeUnitNav(latestRecord),
      synthetic: false
    };

    if (scrubPoint) {
      el.navDateLabel.textContent = `${scrubPoint.date}${scrubPoint.synthetic ? " (延续前值)" : ""}`;
    } else {
      el.navDateLabel.textContent = `单位净值 · 最新 ${latestRecord.date}`;
    }

    const totalCost = round2(target.principal + target.credit);
    el.displayUnitNav.textContent = formatUnitNav(target.unitNav);
    el.metricNet.textContent = formatUSD(target.netValue);
    el.metricCost.textContent = formatUSD(totalCost);
    el.metricPrincipal.textContent = formatUSD(target.principal);
    el.metricCredit.textContent = formatUSD(target.credit);

    currentSummaryDate = target.synthetic ? latestRecord.date : target.date;
    const seriesHasNotes = series.some((s) => !s.synthetic && s.note && s.note.trim());
    const noteStr = !target.synthetic && target.note ? target.note.trim() : "";

    if (!seriesHasNotes) {
      el.displayNoteReadout.classList.add("hidden");
      el.displayNoteReadout.classList.remove("invisible-slot");
    } else if (noteStr) {
      el.displayNoteReadout.classList.remove("hidden", "invisible-slot");
      el.displayNoteReadout.textContent = noteStr;
    } else {
      el.displayNoteReadout.classList.remove("hidden");
      el.displayNoteReadout.classList.add("invisible-slot");
      el.displayNoteReadout.textContent = "·";
    }

    const baseNav = firstPoint.unitNav || computeUnitNav(firstPoint);
    if (baseNav > 0 && target.unitNav > 0) {
      const pct = ((target.unitNav - baseNav) / baseNav) * 100;
      const prefix = pct > 0.0001 ? "+" : "";
      const labelSuffix = scrubPoint ? "" : ` ${RANGE_LABELS[activeRange]}`;
      el.displayPeriodChange.textContent = `${prefix}${pct.toFixed(2)}%${labelSuffix}`;
      if (pct > 0.005) {
        el.displayPeriodChange.className = "nav-change up";
      } else if (pct < -0.005) {
        el.displayPeriodChange.className = "nav-change down";
      } else {
        el.displayPeriodChange.className = "nav-change neutral";
      }
    } else {
      el.displayPeriodChange.textContent = "0.00%";
      el.displayPeriodChange.className = "nav-change neutral";
    }
  }

  function buildMonotonePath(ctx, pts) {
    const n = pts.length;
    if (n === 0) return;
    ctx.moveTo(pts[0].x, pts[0].y);
    if (n === 1) return;
    if (n === 2) {
      ctx.lineTo(pts[1].x, pts[1].y);
      return;
    }

    const dx = [];
    const dy = [];
    const m = [];
    for (let i = 0; i < n - 1; i++) {
      const dxi = Math.max(pts[i + 1].x - pts[i].x, 0.001);
      const dyi = pts[i + 1].y - pts[i].y;
      dx.push(dxi);
      dy.push(dyi);
      m.push(dyi / dxi);
    }

    const tangents = [m[0]];
    for (let i = 1; i < n - 1; i++) {
      if (m[i - 1] * m[i] <= 0) {
        tangents.push(0);
      } else {
        tangents.push((m[i - 1] + m[i]) / 2);
      }
    }
    tangents.push(m[n - 2]);

    for (let i = 0; i < n - 1; i++) {
      if (Math.abs(m[i]) < 1e-6) {
        tangents[i] = 0;
        tangents[i + 1] = 0;
      } else {
        const a = tangents[i] / m[i];
        const b = tangents[i + 1] / m[i];
        const h = Math.hypot(a, b);
        if (h > 3) {
          const t = 3 / h;
          tangents[i] = t * a * m[i];
          tangents[i + 1] = t * b * m[i];
        }
      }
    }

    for (let i = 0; i < n - 1; i++) {
      const p0 = pts[i];
      const p1 = pts[i + 1];
      const step = dx[i] / 3;
      ctx.bezierCurveTo(
        p0.x + step,
        p0.y + tangents[i] * step,
        p1.x - step,
        p1.y - tangents[i + 1] * step,
        p1.x,
        p1.y
      );
    }
  }

  function renderChart() {
    const canvas = el.navCanvas;
    const rect = el.chartStage.getBoundingClientRect();
    const dpr = Math.min(window.devicePixelRatio || 2, 3);
    const width = Math.max(240, Math.floor(rect.width));
    const height = Math.max(105, Math.floor(rect.height));

    if (canvas.width !== width * dpr || canvas.height !== height * dpr) {
      canvas.width = width * dpr;
      canvas.height = height * dpr;
    }

    const ctx = canvas.getContext("2d");
    ctx.save();
    ctx.scale(dpr, dpr);
    ctx.clearRect(0, 0, width, height);

    if (records.length === 0) {
      el.chartEmpty.classList.remove("hidden");
      chartRenderPoints = [];
      ctx.strokeStyle = "rgba(216, 231, 243, 0.11)";
      ctx.lineWidth = 1;
      for (let i = 0; i < 3; i++) {
        const y = 18 + ((height - 40) * i) / 2;
        ctx.beginPath();
        ctx.moveTo(8, y);
        ctx.lineTo(width - 8, y);
        ctx.stroke();
      }
      ctx.restore();
      return;
    }

    el.chartEmpty.classList.add("hidden");
    const series = getWindowSeries(activeRange);

    const padLeft = 8;
    const padRight = 46;
    const padTop = 14;
    const padBottom = 22;
    const plotW = width - padLeft - padRight;
    const plotH = height - padTop - padBottom;

    const navValues = series.map((s) => s.unitNav);
    let minNav = Math.min(...navValues);
    let maxNav = Math.max(...navValues);

    if (Math.abs(maxNav - minNav) < 0.0005) {
      const delta = Math.max(minNav * 0.02, 0.02);
      minNav = Math.max(0, minNav - delta);
      maxNav = maxNav + delta;
    } else {
      const margin = (maxNav - minNav) * 0.14;
      minNav = Math.max(0, minNav - margin);
      maxNav = maxNav + margin;
    }

    const timestamps = series.map((s) => parseLocalDate(s.date).getTime());
    const minT = timestamps[0];
    const maxT = timestamps[timestamps.length - 1];
    const spanT = maxT - minT;

    const mapY = (v) => padTop + plotH - ((v - minNav) / (maxNav - minNav)) * plotH;
    const mapX = (t) => {
      if (spanT <= 0) return padLeft + plotW / 2;
      return padLeft + ((t - minT) / spanT) * plotW;
    };

    // Gridlines & Monospace Y Labels (Winter Alpine Lake & Snow Shadow)
    ctx.font = '500 10px "JetBrains Mono", "SF Mono", ui-monospace, Menlo, Consolas, monospace';
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";

    const gridLevels = [maxNav, (maxNav + minNav) / 2, minNav];
    for (const val of gridLevels) {
      const y = Math.round(mapY(val)) + 0.5;
      ctx.strokeStyle = "rgba(216, 231, 243, 0.12)";
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(padLeft, y);
      ctx.lineTo(width - padRight + 4, y);
      ctx.stroke();

      ctx.fillStyle = "rgba(155, 180, 201, 0.82)";
      ctx.fillText(val.toFixed(3), width - 3, y);
    }

    // Highlight 1.000 cost baseline in warm lakeside cabin ochre
    if (1.0 > minNav + (maxNav - minNav) * 0.06 && 1.0 < maxNav - (maxNav - minNav) * 0.06) {
      const yOne = Math.round(mapY(1.0)) + 0.5;
      ctx.save();
      ctx.setLineDash([4, 4]);
      ctx.strokeStyle = "rgba(216, 154, 108, 0.48)";
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(padLeft, yOne);
      ctx.lineTo(width - padRight + 4, yOne);
      ctx.stroke();
      ctx.restore();
    }

    chartRenderPoints = series.map((item, idx) => ({
      ...item,
      x: mapX(timestamps[idx]),
      y: mapY(item.unitNav)
    }));

    // Sunlit Snow-Peak Ridge Line (#F4F8FB) with Glacier Ice-Blue Lake Reflection
    const strokeColor = "#f4f8fb";
    const fillTop = "rgba(154, 200, 232, 0.30)";
    const fillMid = "rgba(130, 184, 220, 0.09)";
    const fillBottom = "rgba(21, 48, 71, 0.0)";

    if (chartRenderPoints.length === 1) {
      const pt = chartRenderPoints[0];
      ctx.save();
      ctx.setLineDash([4, 4]);
      ctx.strokeStyle = "rgba(244, 248, 251, 0.55)";
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.moveTo(padLeft, pt.y);
      ctx.lineTo(padLeft + plotW, pt.y);
      ctx.stroke();
      ctx.restore();
    } else {
      const grad = ctx.createLinearGradient(0, padTop, 0, padTop + plotH);
      grad.addColorStop(0, fillTop);
      grad.addColorStop(0.6, fillMid);
      grad.addColorStop(1, fillBottom);

      ctx.beginPath();
      buildMonotonePath(ctx, chartRenderPoints);
      ctx.lineTo(chartRenderPoints[chartRenderPoints.length - 1].x, padTop + plotH);
      ctx.lineTo(chartRenderPoints[0].x, padTop + plotH);
      ctx.closePath();
      ctx.fillStyle = grad;
      ctx.fill();

      // Crisp Snow-Ridge Stroke
      ctx.save();
      ctx.shadowColor = "rgba(154, 200, 232, 0.35)";
      ctx.shadowBlur = 6;
      ctx.beginPath();
      buildMonotonePath(ctx, chartRenderPoints);
      ctx.strokeStyle = strokeColor;
      ctx.lineWidth = 2.2;
      ctx.lineJoin = "round";
      ctx.lineCap = "round";
      ctx.stroke();
      ctx.restore();
    }

    // Real Data Nodes (remarks highlighted in warm cabin ochre #d89a6c)
    const realPts = chartRenderPoints.filter((p) => !p.synthetic);
    for (const pt of realPts) {
      const hasNote = Boolean(pt.note && pt.note.trim());
      if (realPts.length <= 32 || hasNote) {
        if (hasNote) {
          ctx.beginPath();
          ctx.arc(pt.x, pt.y, 5.4, 0, Math.PI * 2);
          ctx.fillStyle = "rgba(216, 154, 108, 0.28)";
          ctx.fill();
        }
        ctx.beginPath();
        ctx.arc(pt.x, pt.y, hasNote ? 3.2 : 2.5, 0, Math.PI * 2);
        ctx.fillStyle = hasNote ? "#d89a6c" : "#1a3a54";
        ctx.fill();
        ctx.lineWidth = 1.75;
        ctx.strokeStyle = hasNote ? "#f4f8fb" : "#dce7f1";
        ctx.stroke();
      }
    }

    const focusIdx =
      activeScrubIndex !== null && chartRenderPoints[activeScrubIndex]
        ? activeScrubIndex
        : chartRenderPoints.length - 1;
    const focusPt = chartRenderPoints[focusIdx];

    if (activeScrubIndex !== null && focusPt) {
      ctx.save();
      ctx.strokeStyle = "rgba(244, 248, 251, 0.42)";
      ctx.lineWidth = 1;
      ctx.setLineDash([3, 3]);
      ctx.beginPath();
      ctx.moveTo(focusPt.x, padTop - 4);
      ctx.lineTo(focusPt.x, padTop + plotH);
      ctx.stroke();
      ctx.restore();
    }

    if (focusPt) {
      ctx.beginPath();
      ctx.arc(focusPt.x, focusPt.y, 7.2, 0, Math.PI * 2);
      ctx.fillStyle = "rgba(244, 248, 251, 0.22)";
      ctx.fill();

      ctx.beginPath();
      ctx.arc(focusPt.x, focusPt.y, 3.6, 0, Math.PI * 2);
      ctx.fillStyle = "#f4f8fb";
      ctx.fill();
      ctx.lineWidth = 1.6;
      ctx.strokeStyle = "#1b3d58";
      ctx.stroke();
    }

    // X-axis Date Labels
    ctx.fillStyle = "rgba(155, 180, 201, 0.82)";
    ctx.textBaseline = "bottom";
    const showYear = activeRange === "1y" || activeRange === "all";

    if (chartRenderPoints.length === 1) {
      ctx.textAlign = "center";
      ctx.fillText(
        formatShortDate(chartRenderPoints[0].date, showYear),
        chartRenderPoints[0].x,
        height - 2
      );
    } else if (chartRenderPoints.length >= 2) {
      const first = chartRenderPoints[0];
      const last = chartRenderPoints[chartRenderPoints.length - 1];
      ctx.textAlign = "left";
      ctx.fillText(formatShortDate(first.date, showYear), padLeft, height - 2);

      if (spanT >= 3 * 86400000) {
        const midDateStr = formatDateFromObj(new Date((minT + maxT) / 2));
        ctx.textAlign = "center";
        ctx.fillText(
          formatShortDate(midDateStr, showYear),
          padLeft + plotW / 2,
          height - 2
        );
      }

      ctx.textAlign = "right";
      ctx.fillText(
        formatShortDate(last.date, showYear),
        padLeft + plotW,
        height - 2
      );
    }

    ctx.restore();
  }

  /* -------------------- Page 2: Past Cautionary Cases Rendering -------------------- */

  function extractDrawdownBadge(text) {
    const m = /(-\d+(?:\.\d+)?%)/.exec(String(text || ""));
    return m ? m[1] : null;
  }

  function renderCasesList() {
    el.casesCountBadge.textContent = `共 ${cases.length} 条 · 点击可编辑`;

    if (cases.length === 0) {
      el.casesList.innerHTML = `<div class="history-empty">暂无过往案例，点击下方「+」新增或从 Excel 导入</div>`;
      return;
    }

    el.casesList.innerHTML = cases
      .map((c) => {
        const dd = extractDrawdownBadge(c.content);
        const ddHtml = dd ? `<span class="case-drawdown-tag">${escapeHtml(dd)}</span>` : "";
        return `
          <article class="case-tile" data-case-id="${escapeHtml(c.id)}">
            <div class="case-tile-head">
              <span class="case-period-badge">${escapeHtml(c.period)}</span>
              <div class="case-meta-right">${ddHtml}</div>
            </div>
            <p class="case-tile-body">${escapeHtml(c.content)}</p>
          </article>
        `;
      })
      .join("");
  }

  function refreshAllUI() {
    activeScrubIndex = null;
    updateSummaryHeader(null);
    renderChart();
    renderCasesList();
    requestAnimationFrame(() => renderChart());
  }

  /* -------------------- Interactive Chart Scrubbing -------------------- */

  function handleScrubAtClientX(clientX) {
    if (chartRenderPoints.length === 0) return;
    const rect = el.navCanvas.getBoundingClientRect();
    const relX = clientX - rect.left;

    let bestIdx = 0;
    let bestDist = Infinity;
    for (let i = 0; i < chartRenderPoints.length; i++) {
      const dist = Math.abs(chartRenderPoints[i].x - relX);
      if (dist < bestDist) {
        bestDist = dist;
        bestIdx = i;
      }
    }
    if (activeScrubIndex !== bestIdx) {
      activeScrubIndex = bestIdx;
      updateSummaryHeader(chartRenderPoints[bestIdx]);
      renderChart();
    }
  }

  function clearScrub() {
    if (activeScrubIndex !== null) {
      activeScrubIndex = null;
      updateSummaryHeader(null);
      renderChart();
    }
  }

  /* -------------------- Modals (NAV Entry, Case Edit, Excel/History) -------------------- */

  function setSignButton(btn, sign) {
    if (sign >= 0) {
      btn.textContent = "+";
      btn.classList.add("plus");
      btn.classList.remove("minus");
    } else {
      btn.textContent = "−";
      btn.classList.add("minus");
      btn.classList.remove("plus");
    }
  }

  function openEntryModal(targetDateStr = null, prefillExistingNet = false, focusNote = false) {
    const dateStr = targetDateStr || getLocalTodayStr();
    el.modalDateInput.value = dateStr;

    principalSign = 1;
    creditSign = 1;
    setSignButton(el.signPrincipal, 1);
    setSignButton(el.signCredit, 1);

    el.inputNetValue.value = "";
    el.inputPrincipalDelta.value = "";
    el.inputCreditDelta.value = "";

    refreshModalBaselineUI(prefillExistingNet);
    el.entryModal.classList.remove("hidden");

    if (focusNote) {
      setTimeout(() => el.inputNote.focus(), 60);
    }
  }

  function stepModalRecordedDate(direction) {
    if (records.length === 0) return;
    const cur = el.modalDateInput.value || getLocalTodayStr();
    let nextDate = null;

    if (direction < 0) {
      for (let i = records.length - 1; i >= 0; i--) {
        if (records[i].date < cur) {
          nextDate = records[i].date;
          break;
        }
      }
      if (!nextDate) nextDate = records[0].date;
    } else {
      for (let i = 0; i < records.length; i++) {
        if (records[i].date > cur) {
          nextDate = records[i].date;
          break;
        }
      }
      if (!nextDate) nextDate = getLocalTodayStr();
    }

    if (nextDate && nextDate !== cur) {
      el.modalDateInput.value = nextDate;
      el.inputNetValue.value = "";
      el.inputPrincipalDelta.value = "";
      el.inputCreditDelta.value = "";
      principalSign = 1;
      creditSign = 1;
      setSignButton(el.signPrincipal, 1);
      setSignButton(el.signCredit, 1);
      refreshModalBaselineUI(false);
    }
  }

  function closeEntryModal() {
    el.entryModal.classList.add("hidden");
  }

  function openCaseModal(caseId = null) {
    el.caseErrorMsg.classList.add("hidden");
    const existing = caseId ? cases.find((c) => c.id === caseId) : null;

    if (existing) {
      editingCaseId = existing.id;
      el.caseModalTitle.textContent = "编辑过往案例";
      el.inputCasePeriod.value = existing.period;
      el.inputCaseContent.value = existing.content;
      el.btnDeleteCase.classList.remove("hidden");
    } else {
      editingCaseId = null;
      el.caseModalTitle.textContent = "新增过往案例";
      el.inputCasePeriod.value = "";
      el.inputCaseContent.value = "";
      el.btnDeleteCase.classList.add("hidden");
    }

    el.caseModal.classList.remove("hidden");
  }

  function closeCaseModal() {
    editingCaseId = null;
    el.caseModal.classList.add("hidden");
  }

  function renderHistoryList() {
    if (records.length === 0) {
      el.historyList.innerHTML = `<div class="history-empty">暂无本地净值记录</div>`;
      return;
    }

    const reversed = [...records].reverse();
    el.historyList.innerHTML = reversed
      .map((r) => {
        const nav = computeUnitNav(r).toFixed(4);
        const cost = round2(r.principal + r.credit);
        const noteHtml = r.note
          ? `<div class="history-note">备注：${escapeHtml(r.note)}</div>`
          : "";
        return `
          <div class="history-item" data-date="${r.date}">
            <div class="history-info">
              <div class="history-top">
                <span class="history-date">${r.date}</span>
                <span class="history-nav">单位净值 ${nav}</span>
              </div>
              <div class="history-sub">
                净值 ${formatUSD(r.netValue)} · cost ${formatUSD(cost)}（本金 ${formatUSD(r.principal)} 信用 ${formatUSD(r.credit)}）
              </div>
              ${noteHtml}
            </div>
            <div class="history-actions">
              <button type="button" class="mini-btn" data-action="edit" data-date="${r.date}">修改</button>
              <button type="button" class="mini-btn danger" data-action="delete" data-date="${r.date}">删除</button>
            </div>
          </div>
        `;
      })
      .join("");
  }

  function showExcelStatus(message, isError = false) {
    if (!message) {
      el.excelStatusMsg.classList.add("hidden");
      return;
    }
    el.excelStatusMsg.textContent = message;
    el.excelStatusMsg.classList.toggle("error", isError);
    el.excelStatusMsg.classList.remove("hidden");
  }

  function hideImportPreview() {
    pendingImportPayload = null;
    el.importPreviewBox.classList.add("hidden");
  }

  async function saveOrShareXlsx(bytes, filename) {
    const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    const blob = new Blob([bytes], { type: mime });

    const isIOS =
      /iPad|iPhone|iPod/.test(navigator.userAgent) ||
      (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1) ||
      window.navigator.standalone === true;

    if (isIOS && typeof File !== "undefined" && navigator.canShare) {
      try {
        const file = new File([blob], filename, { type: mime });
        if (navigator.canShare({ files: [file] })) {
          await navigator.share({ files: [file], title: filename });
          return true;
        }
      } catch (err) {
        if (err && err.name === "AbortError") {
          return false;
        }
      }
    }

    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    return true;
  }

  function openHistoryModal() {
    hideImportPreview();
    showExcelStatus("");
    renderHistoryList();
    el.historyModal.classList.remove("hidden");
  }

  function closeHistoryModal() {
    hideImportPreview();
    showExcelStatus("");
    el.historyModal.classList.add("hidden");
  }

  /* -------------------- Dual-Page Horizontal Sync & Vertical Lock -------------------- */

  function syncActivePageIndicator(idx) {
    if (idx === activePageIndex) return;
    activePageIndex = idx;
    el.pagePills.forEach((pill) => {
      pill.classList.toggle("active", Number(pill.dataset.page) === activePageIndex);
    });
  }

  function scrollToPage(idx) {
    const w = el.pagesViewport.clientWidth || 1;
    el.pagesViewport.scrollTo({
      left: idx * w,
      behavior: "smooth"
    });
    syncActivePageIndicator(idx);
  }

  function dismissWelcomeScreen(e) {
    if (welcomeDismissed || !el.welcomeScreen) return;
    welcomeDismissed = true;
    if (e && e.cancelable) {
      e.preventDefault();
    }

    // Temporarily guard underlying buttons against ghost-tap during fade-in
    if (el.appShell) {
      el.appShell.style.pointerEvents = "none";
      el.appShell.classList.remove("app-locked");
      setTimeout(() => {
        el.appShell.style.pointerEvents = "";
      }, 240);
    }

    el.welcomeScreen.classList.add("dismissing");
    setTimeout(() => {
      el.welcomeScreen.classList.add("hidden");
      renderChart();
    }, 460);
  }

  /* -------------------- Event Listeners -------------------- */

  function bindEvents() {
    // Welcome Screen Tap / Click / Key Unlock (strictly requires user tap to enter)
    if (el.welcomeScreen) {
      el.welcomeScreen.addEventListener("click", dismissWelcomeScreen);
      el.welcomeScreen.addEventListener("touchend", dismissWelcomeScreen, {
        passive: false
      });
      el.welcomeScreen.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") {
          dismissWelcomeScreen(e);
        }
      });
    }

    // Prevent vertical rubber-band scrolling anywhere outside designated scrollable lists
    document.addEventListener(
      "touchmove",
      (e) => {
        if (
          e.target.closest("#casesList") ||
          e.target.closest("#historyList") ||
          e.target.closest(".case-textarea")
        ) {
          return;
        }
        // Allow horizontal page swipe inside pagesViewport (handled natively), block vertical page bounce
        if (!e.target.closest("#pagesViewport") && !e.target.closest("input")) {
          e.preventDefault();
        }
      },
      { passive: false }
    );

    // Page Switcher Pills & Horizontal Scroll Listener
    el.pagePills.forEach((pill) => {
      pill.addEventListener("click", () => {
        scrollToPage(Number(pill.dataset.page) || 0);
      });
    });

    el.pagesViewport.addEventListener(
      "scroll",
      () => {
        const w = el.pagesViewport.clientWidth || 1;
        const idx = Math.round(el.pagesViewport.scrollLeft / w);
        syncActivePageIndicator(Math.min(1, Math.max(0, idx)));
      },
      { passive: true }
    );

    // 5 Time Range Tabs
    el.rangeTabs.forEach((tab) => {
      tab.addEventListener("click", () => {
        const nextRange = tab.dataset.range;
        if (!nextRange || nextRange === activeRange) return;
        activeRange = nextRange;
        el.rangeTabs.forEach((t) => {
          const isActive = t.dataset.range === activeRange;
          t.classList.toggle("active", isActive);
          t.setAttribute("aria-selected", String(isActive));
        });
        activeScrubIndex = null;
        updateSummaryHeader(null);
        renderChart();
      });
    });

    // Chart Touch / Mouse Scrubbing (isolated from horizontal page swipe)
    let isPointerDown = false;
    el.navCanvas.addEventListener("mousedown", (e) => {
      isPointerDown = true;
      handleScrubAtClientX(e.clientX);
    });
    window.addEventListener("mousemove", (e) => {
      if (isPointerDown) handleScrubAtClientX(e.clientX);
    });
    window.addEventListener("mouseup", () => {
      if (isPointerDown) {
        isPointerDown = false;
        clearScrub();
      }
    });
    el.navCanvas.addEventListener("mouseleave", () => {
      if (!isPointerDown) clearScrub();
    });

    el.navCanvas.addEventListener(
      "touchstart",
      (e) => {
        e.stopPropagation();
        if (e.touches.length === 1) {
          handleScrubAtClientX(e.touches[0].clientX);
        }
      },
      { passive: true }
    );
    el.navCanvas.addEventListener(
      "touchmove",
      (e) => {
        e.stopPropagation();
        if (e.cancelable) e.preventDefault();
        if (e.touches.length === 1) {
          handleScrubAtClientX(e.touches[0].clientX);
        }
      },
      { passive: false }
    );
    el.navCanvas.addEventListener("touchend", clearScrub);
    el.navCanvas.addEventListener("touchcancel", clearScrub);

    if (typeof ResizeObserver !== "undefined") {
      new ResizeObserver(() => renderChart()).observe(el.chartStage);
    } else {
      window.addEventListener("resize", () => renderChart());
    }

    // Contextual Bottom + Button (Page 0 -> NAV Entry, Page 1 -> Add Case)
    el.btnOpenAdd.addEventListener("click", () => {
      if (activePageIndex === 1) {
        openCaseModal(null);
      } else {
        openEntryModal(null, false, false);
      }
    });

    // NAV Entry Modal Events
    el.btnPrevRecordDate.addEventListener("click", () => stepModalRecordedDate(-1));
    el.btnNextRecordDate.addEventListener("click", () => stepModalRecordedDate(1));
    el.btnCloseModal.addEventListener("click", closeEntryModal);
    el.entryModal.addEventListener("click", (e) => {
      if (e.target === el.entryModal) closeEntryModal();
    });

    el.modalDateInput.addEventListener("change", () => {
      if (!el.modalDateInput.value) {
        el.modalDateInput.value = getLocalTodayStr();
      }
      el.inputNetValue.value = "";
      el.inputPrincipalDelta.value = "";
      el.inputCreditDelta.value = "";
      refreshModalBaselineUI(false);
    });

    el.signPrincipal.addEventListener("click", () => {
      principalSign *= -1;
      setSignButton(el.signPrincipal, principalSign);
      updateLivePreview();
    });

    el.signCredit.addEventListener("click", () => {
      creditSign *= -1;
      setSignButton(el.signCredit, creditSign);
      updateLivePreview();
    });

    el.inputNetValue.addEventListener("input", () => {
      const cleaned = sanitizeDecimalString(el.inputNetValue.value);
      if (el.inputNetValue.value !== cleaned) el.inputNetValue.value = cleaned;
      updateLivePreview();
    });

    el.inputPrincipalDelta.addEventListener("input", () => {
      const raw = el.inputPrincipalDelta.value;
      if (raw.includes("-")) {
        principalSign = -1;
        setSignButton(el.signPrincipal, -1);
      } else if (raw.includes("+")) {
        principalSign = 1;
        setSignButton(el.signPrincipal, 1);
      }
      const cleaned = sanitizeDecimalString(raw);
      if (el.inputPrincipalDelta.value !== cleaned) {
        el.inputPrincipalDelta.value = cleaned;
      }
      updateLivePreview();
    });

    el.inputCreditDelta.addEventListener("input", () => {
      const raw = el.inputCreditDelta.value;
      if (raw.includes("-")) {
        creditSign = -1;
        setSignButton(el.signCredit, -1);
      } else if (raw.includes("+")) {
        creditSign = 1;
        setSignButton(el.signCredit, 1);
      }
      const cleaned = sanitizeDecimalString(raw);
      if (el.inputCreditDelta.value !== cleaned) {
        el.inputCreditDelta.value = cleaned;
      }
      updateLivePreview();
    });

    el.entryForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const res = evaluateFormState();
      if (!res.valid) {
        el.calcPreview.classList.add("error");
        el.calcPreview.textContent = res.message;
        return;
      }

      const idx = records.findIndex((r) => r.date === res.date);
      const snapshot = {
        date: res.date,
        netValue: res.netValue,
        principal: res.principal,
        credit: res.credit,
        note: el.inputNote.value.trim(),
        updatedAt: Date.now()
      };

      if (idx >= 0) {
        records[idx] = snapshot;
      } else {
        records.push(snapshot);
      }

      await saveLocalRecords();
      closeEntryModal();
      refreshAllUI();
    });

    // Page 2 Past Cases Click & Modal Events
    el.casesList.addEventListener("click", (e) => {
      const tile = e.target.closest(".case-tile[data-case-id]");
      if (!tile) return;
      openCaseModal(tile.dataset.caseId);
    });

    el.btnCloseCaseModal.addEventListener("click", closeCaseModal);
    el.caseModal.addEventListener("click", (e) => {
      if (e.target === el.caseModal) closeCaseModal();
    });

    el.caseForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const period = el.inputCasePeriod.value.trim();
      const content = el.inputCaseContent.value.trim();

      if (!content) {
        el.caseErrorMsg.textContent = "请输入过往案例内容";
        el.caseErrorMsg.classList.remove("hidden");
        return;
      }

      if (editingCaseId) {
        const idx = cases.findIndex((c) => c.id === editingCaseId);
        if (idx >= 0) {
          cases[idx] = {
            ...cases[idx],
            period: period || "历史",
            content
          };
        }
      } else {
        cases.push({
          id: `case_${Date.now()}`,
          period: period || "历史",
          content
        });
      }

      await saveLocalCases();
      closeCaseModal();
      renderCasesList();
    });

    el.btnDeleteCase.addEventListener("click", async () => {
      if (!editingCaseId) return;
      cases = cases.filter((c) => c.id !== editingCaseId);
      await saveLocalCases();
      closeCaseModal();
      renderCasesList();
    });

    // History & Unified Excel Data Management
    el.btnHistory.addEventListener("click", openHistoryModal);
    el.btnCloseHistory.addEventListener("click", closeHistoryModal);
    el.historyModal.addEventListener("click", (e) => {
      if (e.target === el.historyModal) closeHistoryModal();
    });

    el.historyList.addEventListener("click", async (e) => {
      const btn = e.target.closest("button[data-action]");
      if (!btn) return;
      const action = btn.dataset.action;
      const dateStr = btn.dataset.date;
      if (!dateStr) return;

      if (action === "note") {
        closeHistoryModal();
        openEntryModal(dateStr, false, true);
      } else if (action === "edit") {
        closeHistoryModal();
        openEntryModal(dateStr, true, false);
      } else if (action === "delete") {
        records = records.filter((r) => r.date !== dateStr);
        await saveLocalRecords();
        renderHistoryList();
        refreshAllUI();
      }
    });

    el.btnDownloadTemplate.addEventListener("click", async () => {
      try {
        const bytes = window.TrackingExcel.createTemplateBytes([], []);
        const saved = await saveOrShareXlsx(bytes, "tracking_template.xlsx");
        if (saved) {
          showExcelStatus("已生成包含「净值记录」与「过往案例」双表的 Excel 模板", false);
        }
      } catch (err) {
        showExcelStatus("模板生成失败：" + (err.message || "未知错误"), true);
      }
    });

    el.btnExportExcel.addEventListener("click", async () => {
      if (records.length === 0 && cases.length === 0) {
        showExcelStatus("当前暂无数据可导出，可先下载 Excel 模板填写", true);
        return;
      }
      try {
        const bytes = window.TrackingExcel.createExportBytes(records, cases);
        const filename = `tracking-${getLocalTodayStr()}.xlsx`;
        const saved = await saveOrShareXlsx(bytes, filename);
        if (saved) {
          showExcelStatus(
            `已导出 ${records.length} 条净值与 ${cases.length} 条案例（${filename}）`,
            false
          );
        }
      } catch (err) {
        showExcelStatus("导出 Excel 失败：" + (err.message || "未知错误"), true);
      }
    });

    el.inputImportExcel.addEventListener("change", async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      hideImportPreview();
      showExcelStatus("");

      try {
        const buf = await file.arrayBuffer();
        const parsed = window.TrackingExcel.parseWorkbookBuffer(buf, file.name);
        const extractedRecs = normalizeRecords(parsed.records);
        const extractedCases = normalizeCases(parsed.cases);

        if (extractedRecs.length === 0 && extractedCases.length === 0) {
          showExcelStatus(
            "未识别到有效净值记录或过往案例，请检查表头格式",
            true
          );
          return;
        }

        pendingImportPayload = {
          records: extractedRecs,
          cases: extractedCases,
          hasRecordsSheet: parsed.hasRecordsSheet,
          hasCasesSheet: parsed.hasCasesSheet
        };

        const summaryParts = [];
        if (extractedRecs.length > 0) {
          const noteCount = extractedRecs.filter((r) => r.note && r.note.length > 0).length;
          summaryParts.push(
            `<strong>${extractedRecs.length}</strong> 条净值记录` +
              (noteCount > 0 ? `（含 ${noteCount} 条备注）` : "")
          );
        }
        if (extractedCases.length > 0) {
          summaryParts.push(`<strong>${extractedCases.length}</strong> 条过往案例`);
        }

        let rangeLine = "";
        if (extractedRecs.length > 0) {
          const first = extractedRecs[0];
          const last = extractedRecs[extractedRecs.length - 1];
          const lastNav = computeUnitNav(last).toFixed(4);
          rangeLine = `<br>净值区间：${first.date} 至 ${last.date} · 最新单位净值 <strong>${lastNav}</strong>`;
        }

        el.importPreviewText.innerHTML =
          `已从 <strong>${escapeHtml(file.name)}</strong> 识别：${summaryParts.join("、")}` +
          rangeLine;
        el.importPreviewBox.classList.remove("hidden");
      } catch (err) {
        showExcelStatus(err.message || "无法解析该 Excel 文件", true);
      } finally {
        el.inputImportExcel.value = "";
      }
    });

    el.btnConfirmMerge.addEventListener("click", async () => {
      if (!pendingImportPayload) return;
      const { records: inRecs, cases: inCases } = pendingImportPayload;

      if (inRecs.length > 0) {
        const mergedMap = new Map(records.map((r) => [r.date, r]));
        for (const item of inRecs) {
          const prev = mergedMap.get(item.date);
          mergedMap.set(item.date, {
            ...item,
            note: item.note !== "" ? item.note : prev && prev.note ? prev.note : ""
          });
        }
        records = Array.from(mergedMap.values());
        await saveLocalRecords();
      }

      if (inCases.length > 0) {
        const existingKeys = new Set(
          cases.map((c) => `${c.period}::${c.content}`)
        );
        for (const c of inCases) {
          const key = `${c.period}::${c.content}`;
          if (!existingKeys.has(key)) {
            cases.push(c);
            existingKeys.add(key);
          }
        }
        await saveLocalCases();
      }

      const msgParts = [];
      if (inRecs.length > 0) msgParts.push(`${inRecs.length} 条净值`);
      if (inCases.length > 0) msgParts.push(`${inCases.length} 条案例`);

      hideImportPreview();
      renderHistoryList();
      refreshAllUI();
      showExcelStatus(`已合并导入 ${msgParts.join("、")}`, false);
    });

    el.btnConfirmReplace.addEventListener("click", async () => {
      if (!pendingImportPayload) return;
      const { records: inRecs, cases: inCases, hasRecordsSheet, hasCasesSheet } =
        pendingImportPayload;

      if (hasRecordsSheet || inRecs.length > 0) {
        records = [...inRecs];
        await saveLocalRecords();
      }

      if (hasCasesSheet || inCases.length > 0) {
        cases = [...inCases];
        await saveLocalCases();
      }

      const msgParts = [];
      if (inRecs.length > 0) msgParts.push(`${inRecs.length} 条净值`);
      if (inCases.length > 0) msgParts.push(`${inCases.length} 条案例`);

      hideImportPreview();
      renderHistoryList();
      refreshAllUI();
      showExcelStatus(`已覆盖导入 ${msgParts.join("、")}`, false);
    });

    el.btnCancelImport.addEventListener("click", () => {
      hideImportPreview();
    });

    if (el.btnForceRefreshApp) {
      el.btnForceRefreshApp.addEventListener("click", async () => {
        el.btnForceRefreshApp.textContent = "正在拉取最新版本…";
        try {
          if ("serviceWorker" in navigator) {
            const regs = await navigator.serviceWorker.getRegistrations();
            await Promise.all(regs.map((r) => r.unregister()));
          }
          if ("caches" in window) {
            const keys = await caches.keys();
            await Promise.all(keys.map((k) => caches.delete(k)));
          }
        } catch (_) {}
        const base = location.href.split("?")[0];
        location.replace(`${base}?t=${Date.now()}`);
      });
    }
  }

  /* -------------------- Offline Service Worker Registration -------------------- */

  function registerServiceWorker() {
    if ("serviceWorker" in navigator && location.protocol.startsWith("http")) {
      window.addEventListener("load", () => {
        navigator.serviceWorker
          .register("./sw.js", { updateViaCache: "none" })
          .then((reg) => {
            reg.update().catch(() => {});
            document.addEventListener("visibilitychange", () => {
              if (!document.hidden) reg.update().catch(() => {});
            });
          })
          .catch(() => {});
      });
    }
  }

  /* -------------------- Bootstrap -------------------- */

  async function init() {
    bindEvents();
    await loadLocalData();
    refreshAllUI();
    registerServiceWorker();
  }

  init();
})();
