(() => {
  "use strict";

  const STORAGE_KEY = "tracking_records_v1";
  const IDB_NAME = "tracking_pwa_db";
  const IDB_STORE = "kv";
  const RANGE_DAYS = {
    "7d": 7,
    "1m": 30,
    "3m": 90,
    "1y": 365
  };
  const RANGE_LABELS = {
    "7d": "近一周",
    "1m": "近一个月",
    "3m": "近3个月",
    "1y": "近1年"
  };

  // App State
  let records = []; // Sorted ascending by date: { date, netValue, principal, credit, updatedAt }
  let activeRange = "7d";
  let principalSign = 1;
  let creditSign = 1;
  let chartRenderPoints = [];
  let activeScrubIndex = null;
  let pendingImportRecords = null;
  let currentSummaryDate = null;

  // DOM References
  const el = {
    navDateLabel: document.getElementById("navDateLabel"),
    displayUnitNav: document.getElementById("displayUnitNav"),
    displayPeriodChange: document.getElementById("displayPeriodChange"),
    metricNet: document.getElementById("metricNet"),
    metricPrincipal: document.getElementById("metricPrincipal"),
    metricCredit: document.getElementById("metricCredit"),
    btnQuickNote: document.getElementById("btnQuickNote"),
    displayNoteText: document.getElementById("displayNoteText"),
    chartStage: document.getElementById("chartStage"),
    navCanvas: document.getElementById("navCanvas"),
    chartEmpty: document.getElementById("chartEmpty"),
    rangeTabs: Array.from(document.querySelectorAll(".range-tab")),

    btnOpenAdd: document.getElementById("btnOpenAdd"),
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
    excelStatusMsg: document.getElementById("excelStatusMsg")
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

  function sanitizeDecimalString(raw, allowMinus = false) {
    let cleaned = String(raw || "").replace(/,/g, "").trim();
    let hasLeadingMinus = false;
    if (allowMinus && cleaned.startsWith("-")) {
      hasLeadingMinus = true;
    }
    cleaned = cleaned.replace(/[^0-9.]/g, "");
    const firstDot = cleaned.indexOf(".");
    if (firstDot !== -1) {
      cleaned =
        cleaned.slice(0, firstDot + 1) +
        cleaned.slice(firstDot + 1).replace(/\./g, "");
    }
    return (hasLeadingMinus ? "-" : "") + cleaned;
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

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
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

  async function loadLocalRecords() {
    let fromLs = [];
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) fromLs = normalizeRecords(JSON.parse(raw));
    } catch (_) {
      fromLs = [];
    }

    let fromIdb = [];
    try {
      const stored = await idbGet(STORAGE_KEY);
      if (stored) fromIdb = normalizeRecords(stored);
    } catch (_) {
      fromIdb = [];
    }

    records = fromIdb.length >= fromLs.length ? fromIdb : fromLs;
    await saveLocalRecords();

    if (navigator.storage && navigator.storage.persist) {
      navigator.storage.persist().catch(() => {});
    }
  }

  async function saveLocalRecords() {
    records = normalizeRecords(records);
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(records));
    } catch (_) {}
    try {
      await idbSet(STORAGE_KEY, records);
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
      el.metricPrincipal.textContent = "$0";
      el.metricCredit.textContent = "$0";
      el.btnQuickNote.classList.add("hidden");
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

    el.displayUnitNav.textContent = formatUnitNav(target.unitNav);
    el.metricNet.textContent = formatUSD(target.netValue);
    el.metricPrincipal.textContent = formatUSD(target.principal);
    el.metricCredit.textContent = formatUSD(target.credit);

    // Update interactive remark bar for real recorded points
    if (target.synthetic) {
      currentSummaryDate = latestRecord.date;
      el.btnQuickNote.classList.add("hidden");
    } else {
      currentSummaryDate = target.date;
      el.btnQuickNote.classList.remove("hidden");
      const noteStr = (target.note || "").trim();
      if (noteStr) {
        el.btnQuickNote.classList.remove("empty-note");
        el.displayNoteText.textContent = noteStr;
      } else {
        el.btnQuickNote.classList.add("empty-note");
        el.displayNoteText.textContent = `+ 添加 ${target.date.slice(5)} 备注`;
      }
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

  // Monotone Cubic Hermite Spline so curve never overshoots data extrema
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
    const width = Math.max(260, Math.floor(rect.width));
    const height = Math.max(160, Math.floor(rect.height));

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
      // Subtle empty background grid
      ctx.strokeStyle = "rgba(255, 255, 255, 0.04)";
      ctx.lineWidth = 1;
      for (let i = 0; i < 3; i++) {
        const y = 24 + ((height - 52) * i) / 2;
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

    const padLeft = 10;
    const padRight = 50;
    const padTop = 16;
    const padBottom = 26;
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

    // Draw Horizontal Gridlines & Y Labels
    ctx.font = '500 10.5px -apple-system, BlinkMacSystemFont, "SF Pro Text", sans-serif';
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";

    const gridLevels = [maxNav, (maxNav + minNav) / 2, minNav];
    for (const val of gridLevels) {
      const y = Math.round(mapY(val)) + 0.5;
      ctx.strokeStyle = "rgba(255, 255, 255, 0.055)";
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(padLeft, y);
      ctx.lineTo(width - padRight + 4, y);
      ctx.stroke();

      ctx.fillStyle = "rgba(148, 163, 184, 0.68)";
      ctx.fillText(val.toFixed(3), width - 4, y);
    }

    // Highlight 1.000 cost baseline if inside range
    if (1.0 > minNav + (maxNav - minNav) * 0.06 && 1.0 < maxNav - (maxNav - minNav) * 0.06) {
      const yOne = Math.round(mapY(1.0)) + 0.5;
      ctx.save();
      ctx.setLineDash([3, 4]);
      ctx.strokeStyle = "rgba(56, 189, 248, 0.24)";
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

    const isPositive =
      chartRenderPoints[chartRenderPoints.length - 1].unitNav >=
      chartRenderPoints[0].unitNav - 1e-6;
    const strokeColor = isPositive ? "#38bdf8" : "#fb7185";
    const fillTop = isPositive
      ? "rgba(56, 189, 248, 0.24)"
      : "rgba(251, 113, 133, 0.22)";
    const fillBottom = "rgba(9, 11, 16, 0.0)";

    if (chartRenderPoints.length === 1) {
      // Single data point reference line + glowing dot
      const pt = chartRenderPoints[0];
      ctx.save();
      ctx.setLineDash([4, 4]);
      ctx.strokeStyle = "rgba(56, 189, 248, 0.45)";
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.moveTo(padLeft, pt.y);
      ctx.lineTo(padLeft + plotW, pt.y);
      ctx.stroke();
      ctx.restore();
    } else {
      // Area Gradient Fill
      const grad = ctx.createLinearGradient(0, padTop, 0, padTop + plotH);
      grad.addColorStop(0, fillTop);
      grad.addColorStop(1, fillBottom);

      ctx.beginPath();
      buildMonotonePath(ctx, chartRenderPoints);
      ctx.lineTo(chartRenderPoints[chartRenderPoints.length - 1].x, padTop + plotH);
      ctx.lineTo(chartRenderPoints[0].x, padTop + plotH);
      ctx.closePath();
      ctx.fillStyle = grad;
      ctx.fill();

      // Main Curve Stroke
      ctx.beginPath();
      buildMonotonePath(ctx, chartRenderPoints);
      ctx.strokeStyle = strokeColor;
      ctx.lineWidth = 2.25;
      ctx.lineJoin = "round";
      ctx.lineCap = "round";
      ctx.stroke();
    }

    // Draw Real Data Nodes (highlight points with remarks in warm amber ring)
    const realPts = chartRenderPoints.filter((p) => !p.synthetic);
    for (const pt of realPts) {
      const hasNote = Boolean(pt.note && pt.note.trim());
      if (realPts.length <= 28 || hasNote) {
        if (hasNote) {
          ctx.beginPath();
          ctx.arc(pt.x, pt.y, 5.2, 0, Math.PI * 2);
          ctx.fillStyle = "rgba(251, 191, 36, 0.22)";
          ctx.fill();
        }
        ctx.beginPath();
        ctx.arc(pt.x, pt.y, hasNote ? 3.1 : 2.6, 0, Math.PI * 2);
        ctx.fillStyle = "#090b10";
        ctx.fill();
        ctx.lineWidth = 1.9;
        ctx.strokeStyle = hasNote ? "#fbbf24" : strokeColor;
        ctx.stroke();
      }
    }

    const focusIdx =
      activeScrubIndex !== null && chartRenderPoints[activeScrubIndex]
        ? activeScrubIndex
        : chartRenderPoints.length - 1;
    const focusPt = chartRenderPoints[focusIdx];

    if (activeScrubIndex !== null && focusPt) {
      // Vertical Scrub Crosshair
      ctx.save();
      ctx.strokeStyle = "rgba(241, 245, 249, 0.28)";
      ctx.lineWidth = 1;
      ctx.setLineDash([3, 3]);
      ctx.beginPath();
      ctx.moveTo(focusPt.x, padTop - 4);
      ctx.lineTo(focusPt.x, padTop + plotH);
      ctx.stroke();
      ctx.restore();
    }

    if (focusPt) {
      // Halo + Core Dot
      ctx.beginPath();
      ctx.arc(focusPt.x, focusPt.y, 7, 0, Math.PI * 2);
      ctx.fillStyle = isPositive
        ? "rgba(56, 189, 248, 0.22)"
        : "rgba(251, 113, 133, 0.22)";
      ctx.fill();

      ctx.beginPath();
      ctx.arc(focusPt.x, focusPt.y, 3.6, 0, Math.PI * 2);
      ctx.fillStyle = strokeColor;
      ctx.fill();
      ctx.lineWidth = 1.5;
      ctx.strokeStyle = "#ffffff";
      ctx.stroke();
    }

    // X-axis Date Labels
    ctx.fillStyle = "rgba(148, 163, 184, 0.68)";
    ctx.textBaseline = "bottom";
    const showYear = activeRange === "1y";

    if (chartRenderPoints.length === 1) {
      ctx.textAlign = "center";
      ctx.fillText(
        formatShortDate(chartRenderPoints[0].date, showYear),
        chartRenderPoints[0].x,
        height - 3
      );
    } else if (chartRenderPoints.length >= 2) {
      const first = chartRenderPoints[0];
      const last = chartRenderPoints[chartRenderPoints.length - 1];
      ctx.textAlign = "left";
      ctx.fillText(formatShortDate(first.date, showYear), padLeft, height - 3);

      if (spanT >= 3 * 86400000) {
        const midDateStr = formatDateFromObj(new Date((minT + maxT) / 2));
        ctx.textAlign = "center";
        ctx.fillText(
          formatShortDate(midDateStr, showYear),
          padLeft + plotW / 2,
          height - 3
        );
      }

      ctx.textAlign = "right";
      ctx.fillText(
        formatShortDate(last.date, showYear),
        padLeft + plotW,
        height - 3
      );
    }

    ctx.restore();
  }

  function refreshAllUI() {
    activeScrubIndex = null;
    updateSummaryHeader(null);
    renderChart();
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

  /* -------------------- Modal & History Interactions -------------------- */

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
      setTimeout(() => {
        el.inputNote.focus();
      }, 60);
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

  function renderHistoryList() {
    if (records.length === 0) {
      el.historyList.innerHTML = `<div class="history-empty">暂无本地记录</div>`;
      return;
    }

    const reversed = [...records].reverse();
    el.historyList.innerHTML = reversed
      .map((r) => {
        const nav = computeUnitNav(r).toFixed(4);
        const noteHtml = r.note
          ? `<div class="history-note">备注：${escapeHtml(r.note)}</div>`
          : `<div class="history-note muted">无备注（点击备注/修改可添加）</div>`;
        return `
          <div class="history-item" data-date="${r.date}">
            <div class="history-info">
              <div class="history-top">
                <span class="history-date">${r.date}</span>
                <span class="history-nav">单位净值 ${nav}</span>
              </div>
              <div class="history-sub">
                净值 ${formatUSD(r.netValue)} · 本金 ${formatUSD(r.principal)} · 信用 ${formatUSD(r.credit)}
              </div>
              ${noteHtml}
            </div>
            <div class="history-actions">
              <button type="button" class="mini-btn" data-action="note" data-date="${r.date}">备注</button>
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
    pendingImportRecords = null;
    el.importPreviewBox.classList.add("hidden");
  }

  async function saveOrShareXlsx(bytes, filename) {
    const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    const blob = new Blob([bytes], { type: mime });

    // On iOS / iPhone standalone PWA, prefer native Share / "Save to Files" sheet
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

  /* -------------------- Event Listeners -------------------- */

  function bindEvents() {
    // Range Tabs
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
        refreshAllUI();
      });
    });

    // Chart Touch / Mouse Scrubbing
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
        if (e.touches.length === 1) {
          handleScrubAtClientX(e.touches[0].clientX);
        }
      },
      { passive: true }
    );
    el.navCanvas.addEventListener(
      "touchmove",
      (e) => {
        if (e.touches.length === 1) {
          handleScrubAtClientX(e.touches[0].clientX);
        }
      },
      { passive: true }
    );
    el.navCanvas.addEventListener("touchend", clearScrub);
    el.navCanvas.addEventListener("touchcancel", clearScrub);

    window.addEventListener("resize", () => {
      renderChart();
    });

    // Open / Close Entry Modal & Quick Note Edit
    el.btnOpenAdd.addEventListener("click", () => openEntryModal(null, false, false));
    el.btnQuickNote.addEventListener("click", () => {
      if (currentSummaryDate) {
        openEntryModal(currentSummaryDate, false, true);
      }
    });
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

    // Input Sanitization & Sign Toggles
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
      const cleaned = sanitizeDecimalString(el.inputNetValue.value, false);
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
      const cleaned = sanitizeDecimalString(raw, false);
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
      const cleaned = sanitizeDecimalString(raw, false);
      if (el.inputCreditDelta.value !== cleaned) {
        el.inputCreditDelta.value = cleaned;
      }
      updateLivePreview();
    });

    // Confirm Entry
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

    // History & Excel Data Management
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
        const bytes = window.TrackingExcel.createTemplateBytes();
        const saved = await saveOrShareXlsx(bytes, "tracking_template.xlsx");
        if (saved) {
          showExcelStatus("已生成 Excel 模板（tracking_template.xlsx）", false);
        }
      } catch (err) {
        showExcelStatus("模板生成失败：" + (err.message || "未知错误"), true);
      }
    });

    el.btnExportExcel.addEventListener("click", async () => {
      if (records.length === 0) {
        showExcelStatus("当前暂无记录可导出，可先下载 Excel 模板填写", true);
        return;
      }
      try {
        const bytes = window.TrackingExcel.createExportBytes(records);
        const filename = `tracking-${getLocalTodayStr()}.xlsx`;
        const saved = await saveOrShareXlsx(bytes, filename);
        if (saved) {
          showExcelStatus(`已导出 ${records.length} 条记录（${filename}）`, false);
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
        const extracted = normalizeRecords(
          window.TrackingExcel.parseExcelBuffer(buf, file.name)
        );

        if (extracted.length === 0) {
          showExcelStatus(
            "未识别到有效记录，请确认表头包含「日期、净值、本金、信用」且本金+信用 > 0",
            true
          );
          return;
        }

        pendingImportRecords = extracted;
        const first = extracted[0];
        const last = extracted[extracted.length - 1];
        const noteCount = extracted.filter((r) => r.note && r.note.length > 0).length;
        const lastNav = computeUnitNav(last).toFixed(4);
        el.importPreviewText.innerHTML =
          `已从 <strong>${escapeHtml(file.name)}</strong> 识别 <strong>${extracted.length}</strong> 条记录` +
          (noteCount > 0 ? `（含 <strong>${noteCount}</strong> 条备注）` : "") +
          `<br>区间：${first.date} 至 ${last.date} · 最新单位净值 <strong>${lastNav}</strong>`;
        el.importPreviewBox.classList.remove("hidden");
      } catch (err) {
        showExcelStatus(err.message || "无法解析该 Excel 文件", true);
      } finally {
        el.inputImportExcel.value = "";
      }
    });

    el.btnConfirmMerge.addEventListener("click", async () => {
      if (!pendingImportRecords || pendingImportRecords.length === 0) return;
      const count = pendingImportRecords.length;
      const mergedMap = new Map(records.map((r) => [r.date, r]));
      for (const item of pendingImportRecords) {
        const prev = mergedMap.get(item.date);
        mergedMap.set(item.date, {
          ...item,
          note: item.note !== "" ? item.note : prev && prev.note ? prev.note : ""
        });
      }
      records = Array.from(mergedMap.values());
      await saveLocalRecords();
      hideImportPreview();
      renderHistoryList();
      refreshAllUI();
      showExcelStatus(`已合并导入 ${count} 条 Excel 记录`, false);
    });

    el.btnConfirmReplace.addEventListener("click", async () => {
      if (!pendingImportRecords || pendingImportRecords.length === 0) return;
      const count = pendingImportRecords.length;
      records = [...pendingImportRecords];
      await saveLocalRecords();
      hideImportPreview();
      renderHistoryList();
      refreshAllUI();
      showExcelStatus(`已覆盖导入 ${count} 条 Excel 记录`, false);
    });

    el.btnCancelImport.addEventListener("click", () => {
      hideImportPreview();
    });
  }

  /* -------------------- Offline Service Worker Registration -------------------- */

  function registerServiceWorker() {
    if ("serviceWorker" in navigator && location.protocol.startsWith("http")) {
      window.addEventListener("load", () => {
        navigator.serviceWorker.register("./sw.js").catch(() => {});
      });
    }
  }

  /* -------------------- Bootstrap -------------------- */

  async function init() {
    bindEvents();
    await loadLocalRecords();
    refreshAllUI();
    registerServiceWorker();
  }

  init();
})();
