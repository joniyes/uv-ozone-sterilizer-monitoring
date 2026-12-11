(() => {
  "use strict";

  const NOMINAL_INTERVAL_MIN = 10;
  const GAP_THRESHOLD_MIN = 15;
  const MONTH_SHORT = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
  const MONTH_FULL = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
  ];

  const DATA_SOURCES = [
    {
      id: "tpst",
      name: "TPST",
      sheetId: "1yNj-ytfV44WyUipXutiYW4ZpCReDqhIGOHkyCewYXlM"
    },
    {
      id: "rainwater",
      name: "Rain-water Treatment",
      sheetId: "1AiXZtOCJkrUmmodaoOV32YzgS8jUITBdfdgIR6Zu9MM"
    }
  ];

  function createEmptySourceState() {
    return {
      rawRows: [],       // Chronologically sorted Sheet1 rows
      recentRow: null,   // Row from Recent sheet (if present)
      latestRow: null,   // Active latest row shown in hero
      latestSource: "Recent",
      status: "loading", // "loading" | "ok" | "error"
      errorMessage: null,
      lastFetchAt: null
    };
  }

  const state = {
    activeSourceId: DATA_SOURCES[0].id,
    sources: Object.fromEntries(DATA_SOURCES.map((src) => [src.id, createEmptySourceState()])),
    chartRange: "all", // "24h" | "72h" | "all"
    continuityGroup: "day", // "day" | "week" | "month"
    searchQuery: "",
    locationFilter: "ALL",
    sortOrder: "desc",
    page: 1,
    pageSize: 15,
    refreshIntervalSec: 30,
    countdownSec: 30,
    isLoading: false,
    chartPoints: [],   // Screen coordinates for hover tooltip
    continuityBars: [], // Screen coordinates for continuity chart hover tooltip
    lastFetchAt: null
  };

  function getActiveSourceConfig() {
    return DATA_SOURCES.find((src) => src.id === state.activeSourceId) || DATA_SOURCES[0];
  }

  function getActiveSourceState() {
    return state.sources[state.activeSourceId] || createEmptySourceState();
  }

  const els = {
    connectionPill: document.getElementById("connectionPill"),
    connectionText: document.getElementById("connectionText"),
    refreshSelect: document.getElementById("refreshSelect"),
    countdownBadge: document.getElementById("countdownBadge"),
    refreshBtn: document.getElementById("refreshBtn"),
    statusBanner: document.getElementById("statusBanner"),
    locationSwitcher: document.getElementById("locationSwitcher"),
    activeLocationBadge: document.getElementById("activeLocationBadge"),
    sourceBadge: document.getElementById("sourceBadge"),

    chamberDiagram: document.getElementById("chamberDiagram"),
    wiperTag: document.getElementById("wiperTag"),
    schematicNote: document.getElementById("schematicNote"),

    latestLocationPill: document.getElementById("latestLocationPill"),
    latestLocationDesc: document.getElementById("latestLocationDesc"),
    latestCounter: document.getElementById("latestCounter"),
    latestCounterDesc: document.getElementById("latestCounterDesc"),
    latestTimestamp: document.getElementById("latestTimestamp"),
    latestTimestampRelative: document.getElementById("latestTimestampRelative"),
    freshnessBadge: document.getElementById("freshnessBadge"),

    statTotalRows: document.getElementById("statTotalRows"),
    statTopCount: document.getElementById("statTopCount"),
    statBottomCount: document.getElementById("statBottomCount"),
    statAvgInterval: document.getElementById("statAvgInterval"),
    ratioTopBar: document.getElementById("ratioTopBar"),
    ratioBottomBar: document.getElementById("ratioBottomBar"),
    statTopPct: document.getElementById("statTopPct"),
    statBottomPct: document.getElementById("statBottomPct"),

    historyChart: document.getElementById("historyChart"),
    chartTooltip: document.getElementById("chartTooltip"),
    rangeButtons: Array.from(document.querySelectorAll(".range-btn")),
    transitionList: document.getElementById("transitionList"),

    continuityTabs: Array.from(document.querySelectorAll(".continuity-tab")),
    exportContinuityCsvBtn: document.getElementById("exportContinuityCsvBtn"),
    contOverallMean: document.getElementById("contOverallMean"),
    contOverallMeanMeta: document.getElementById("contOverallMeanMeta"),
    contOverallCompleteness: document.getElementById("contOverallCompleteness"),
    contOverallCompletenessMeta: document.getElementById("contOverallCompletenessMeta"),
    contGroupCount: document.getElementById("contGroupCount"),
    contGroupCountMeta: document.getElementById("contGroupCountMeta"),
    contMaxGap: document.getElementById("contMaxGap"),
    contMaxGapMeta: document.getElementById("contMaxGapMeta"),
    continuityChart: document.getElementById("continuityChart"),
    continuityTooltip: document.getElementById("continuityTooltip"),
    continuityTableBody: document.getElementById("continuityTableBody"),

    searchInput: document.getElementById("searchInput"),
    locationFilter: document.getElementById("locationFilter"),
    sortOrder: document.getElementById("sortOrder"),
    exportCsvBtn: document.getElementById("exportCsvBtn"),
    dataTableBody: document.getElementById("dataTableBody"),
    tableSubtitle: document.getElementById("tableSubtitle"),
    paginationInfo: document.getElementById("paginationInfo"),
    pageSizeSelect: document.getElementById("pageSizeSelect"),
    prevPageBtn: document.getElementById("prevPageBtn"),
    nextPageBtn: document.getElementById("nextPageBtn"),
    pageIndicator: document.getElementById("pageIndicator"),
    lastFetchInfo: document.getElementById("lastFetchInfo")
  };

  let jsonpSeq = 0;

  /**
   * Fetch a sheet using Google Visualization JSONP so it works across
   * localhost, static hosting, and file:// without CORS errors.
   */
  function fetchSheetJsonp(sheetId, sheetName, timeoutMs = 12000) {
    return new Promise((resolve, reject) => {
      jsonpSeq += 1;
      const cbName = `__gvizCb_${Date.now()}_${jsonpSeq}`;
      const script = document.createElement("script");
      let settled = false;

      const cleanup = () => {
        if (script.parentNode) script.parentNode.removeChild(script);
        try {
          delete window[cbName];
        } catch {
          window[cbName] = undefined;
        }
      };

      const timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        cleanup();
        reject(new Error("Timeout saat mengambil data dari server."));
      }, timeoutMs);

      window[cbName] = (payload) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        cleanup();
        if (!payload || payload.status === "error") {
          const detail = payload?.errors?.[0]?.detailed_message || payload?.errors?.[0]?.message;
          const msg = detail || "Data belum dapat dibaca dari sumber.";
          reject(new Error(msg));
          return;
        }
        resolve(payload);
      };

      const gvizBase = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq`;
      const tqx = `out:json;responseHandler:${cbName}`;
      const url = `${gvizBase}?tqx=${encodeURIComponent(tqx)}&sheet=${encodeURIComponent(sheetName)}&headers=1&_ts=${Date.now()}`;
      script.src = url;
      script.async = true;
      script.onerror = () => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        cleanup();
        reject(new Error("Spreadsheet tidak dapat diakses (periksa koneksi atau izin akses publik)."));
      };
      document.head.appendChild(script);
    });
  }

  /**
   * Parse gviz Date(y, m0, d, h, min, s) or string timestamp into a JS Date.
   */
  function parseTimestampCell(cell) {
    if (!cell) return { date: null, raw: "" };
    const val = cell.v;
    const formatted = cell.f != null ? String(cell.f).trim() : "";

    if (typeof val === "string" && val.startsWith("Date(")) {
      const nums = val.slice(5, -1).split(",").map((n) => parseInt(n.trim(), 10));
      if (nums.length >= 3 && !nums.some(Number.isNaN)) {
        const [y, m0, d, h = 0, min = 0, s = 0] = nums;
        const date = new Date(y, m0, d, h, min, s);
        return { date, raw: formatted || formatDateTime(date) };
      }
    }

    const str = formatted || (val != null ? String(val).trim() : "");
    if (!str) return { date: null, raw: "" };

    // Handle "YYYY/MM/DD H:MM:SS" or "YYYY-MM-DD HH:MM:SS"
    const match = str.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
    if (match) {
      const [, y, m, d, hh = "0", mm = "0", ss = "0"] = match;
      const date = new Date(
        parseInt(y, 10),
        parseInt(m, 10) - 1,
        parseInt(d, 10),
        parseInt(hh, 10),
        parseInt(mm, 10),
        parseInt(ss, 10)
      );
      return { date, raw: str };
    }

    const parsed = new Date(str);
    return {
      date: Number.isNaN(parsed.getTime()) ? null : parsed,
      raw: str
    };
  }

  function parseGvizRows(payload) {
    const rows = payload?.table?.rows || [];
    const parsed = [];

    rows.forEach((row, idx) => {
      const cells = row?.c || [];
      const tsCell = cells[0];
      const locCell = cells[1];
      const cntCell = cells[2];

      const { date, raw } = parseTimestampCell(tsCell);
      const locationRaw = locCell?.v != null ? String(locCell.v).trim() : (locCell?.f ? String(locCell.f).trim() : "");
      const location = locationRaw.toUpperCase();
      const counterVal = cntCell?.v != null ? Number(cntCell.v) : (cntCell?.f != null ? Number(cntCell.f) : NaN);

      // Skip completely empty rows
      if (!raw && !location && Number.isNaN(counterVal)) return;

      // Skip accidental duplicate header row if gviz didn't strip it
      if (raw.toLowerCase() === "timestamp" && location === "CLEANER LOCATION") return;

      parsed.push({
        sheetRowIndex: idx + 2,
        date,
        timestampMs: date ? date.getTime() : 0,
        timestampRaw: raw || "--",
        location: location || "--",
        counter: Number.isNaN(counterVal) ? 0 : counterVal
      });
    });

    return parsed;
  }

  function pad2(n) {
    return String(n).padStart(2, "0");
  }

  function formatDateTime(date) {
    if (!date || Number.isNaN(date.getTime())) return "--";
    return `${date.getFullYear()}/${pad2(date.getMonth() + 1)}/${pad2(date.getDate())} ${pad2(date.getHours())}:${pad2(date.getMinutes())}:${pad2(date.getSeconds())}`;
  }

  function formatDisplayDateTime(date, fallbackRaw) {
    if (!date || Number.isNaN(date.getTime())) return fallbackRaw || "--";
    const months = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
    return `${pad2(date.getDate())} ${months[date.getMonth()]} ${date.getFullYear()}, ${pad2(date.getHours())}:${pad2(date.getMinutes())}:${pad2(date.getSeconds())}`;
  }

  function formatRelativeTime(date) {
    if (!date || Number.isNaN(date.getTime())) return "Waktu tidak valid";
    const diffMs = Date.now() - date.getTime();
    const absSec = Math.floor(Math.abs(diffMs) / 1000);
    const suffix = diffMs >= 0 ? "yang lalu" : "mendatang";

    if (absSec < 60) return `${absSec} detik ${suffix}`;
    const mins = Math.floor(absSec / 60);
    if (mins < 60) return `${mins} menit ${suffix}`;
    const hours = Math.floor(mins / 60);
    const remMins = mins % 60;
    if (hours < 24) return remMins > 0 ? `${hours} jam ${remMins} mnt ${suffix}` : `${hours} jam ${suffix}`;
    const days = Math.floor(hours / 24);
    return `${days} hari ${suffix}`;
  }

  function escapeHtml(text) {
    return String(text)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function setConnectionState(kind, label) {
    els.connectionPill.setAttribute("data-state", kind);
    els.connectionText.textContent = label;
  }

  function showBanner(message, type = "info") {
    if (!message) {
      els.statusBanner.className = "status-banner hidden";
      els.statusBanner.textContent = "";
      return;
    }
    const cls = type === "error" ? "is-error" : type === "warning" ? "is-warning" : "";
    els.statusBanner.className = `status-banner ${cls}`.trim();
    els.statusBanner.textContent = message;
  }

  async function fetchSourceTelemetry(source) {
    const [recentRes, sheet1Res] = await Promise.allSettled([
      fetchSheetJsonp(source.sheetId, "Recent"),
      fetchSheetJsonp(source.sheetId, "Sheet1")
    ]);

    if (sheet1Res.status === "rejected" && recentRes.status === "rejected") {
      return {
        rawRows: [],
        recentRow: null,
        latestRow: null,
        latestSource: "Recent",
        status: "error",
        errorMessage: sheet1Res.reason?.message || recentRes.reason?.message || "Gagal memuat data.",
        lastFetchAt: null
      };
    }

    let sheet1Rows = [];
    if (sheet1Res.status === "fulfilled") {
      sheet1Rows = parseGvizRows(sheet1Res.value);
    }

    // Sort Sheet1 chronologically ascending by timestamp (tie-break by sheet row order)
    sheet1Rows.sort((a, b) => {
      if (a.timestampMs !== b.timestampMs) return a.timestampMs - b.timestampMs;
      return a.sheetRowIndex - b.sheetRowIndex;
    });

    let recentRows = [];
    if (recentRes.status === "fulfilled") {
      recentRows = parseGvizRows(recentRes.value);
    }

    if (recentRows.length > 0) {
      const recentRow = recentRows[recentRows.length - 1];
      return {
        rawRows: sheet1Rows,
        recentRow,
        latestRow: recentRow,
        latestSource: "Recent",
        status: "ok",
        errorMessage: null,
        lastFetchAt: new Date()
      };
    }

    if (sheet1Rows.length > 0) {
      return {
        rawRows: sheet1Rows,
        recentRow: null,
        latestRow: sheet1Rows[sheet1Rows.length - 1],
        latestSource: "Sheet1",
        status: "ok",
        errorMessage: null,
        lastFetchAt: new Date()
      };
    }

    return {
      rawRows: [],
      recentRow: null,
      latestRow: null,
      latestSource: "Recent",
      status: "error",
      errorMessage: "Tidak ada data telemetri yang tersedia pada spreadsheet.",
      lastFetchAt: null
    };
  }

  function updateBannerForActiveSource() {
    const activeCfg = getActiveSourceConfig();
    const activeState = getActiveSourceState();

    if (activeState.status === "error") {
      showBanner(
        `Gagal memuat data lokasi ${activeCfg.name}: ${activeState.errorMessage} Pastikan akses berbagi Google Sheet diatur ke "Anyone with the link (Viewer)".`,
        "error"
      );
      return;
    }

    const failedOthers = DATA_SOURCES.filter((src) => {
      const st = state.sources[src.id];
      return src.id !== activeCfg.id && st && st.status === "error";
    });

    if (failedOthers.length > 0) {
      const names = failedOthers.map((s) => s.name).join(", ");
      const firstErr = state.sources[failedOthers[0].id].errorMessage;
      showBanner(
        `Menampilkan ${activeCfg.name}. Sumber data ${names} belum dapat dimuat (${firstErr}).`,
        "warning"
      );
      return;
    }

    showBanner(null);
  }

  async function loadTelemetry() {
    if (state.isLoading) return;
    state.isLoading = true;
    els.refreshBtn.classList.add("spinning");
    setConnectionState("loading", "Memperbarui...");

    try {
      const results = await Promise.all(
        DATA_SOURCES.map(async (src) => ({
          id: src.id,
          data: await fetchSourceTelemetry(src)
        }))
      );

      results.forEach(({ id, data }) => {
        state.sources[id] = data;
      });

      const okCount = results.filter((r) => r.data.status === "ok").length;
      if (okCount === DATA_SOURCES.length) {
        setConnectionState("ok", `Terhubung • ${okCount}/${DATA_SOURCES.length} Lokasi`);
      } else if (okCount > 0) {
        setConnectionState("warning", `Sebagian • ${okCount}/${DATA_SOURCES.length} Lokasi`);
      } else {
        setConnectionState("error", "Gagal Terhubung");
      }

      state.lastFetchAt = new Date();
      updateBannerForActiveSource();
      renderAll();
    } catch (err) {
      setConnectionState("error", "Gagal Terhubung");
      showBanner(`Gagal memuat data telemetri: ${err.message}`, "error");
    } finally {
      state.isLoading = false;
      els.refreshBtn.classList.remove("spinning");
      resetCountdown();
    }
  }

  function switchActiveSource(sourceId) {
    if (!state.sources[sourceId] || state.activeSourceId === sourceId) return;
    state.activeSourceId = sourceId;
    state.page = 1;
    els.chartTooltip.classList.add("hidden");
    if (els.continuityTooltip) els.continuityTooltip.classList.add("hidden");
    updateBannerForActiveSource();
    renderAll();
  }

  function renderLocationSwitcher() {
    if (!els.locationSwitcher) return;

    els.locationSwitcher.innerHTML = DATA_SOURCES.map((src) => {
      const srcState = state.sources[src.id] || createEmptySourceState();
      const isActive = src.id === state.activeSourceId;
      const latest = srcState.latestRow;

      let statusLabel = "Memuat...";
      let statusCls = "";
      if (srcState.status === "error") {
        statusLabel = "Gagal Muat";
        statusCls = "is-error";
      } else if (latest && latest.date) {
        const ageMinutes = (Date.now() - latest.date.getTime()) / 60000;
        if (ageMinutes <= 30 && ageMinutes >= -5) {
          statusLabel = "Terbaru";
          statusCls = "is-fresh";
        } else {
          statusLabel = "Data Tersimpan";
          statusCls = "is-stale";
        }
      } else if (srcState.status === "ok") {
        statusLabel = "Terhubung";
        statusCls = "is-fresh";
      }

      const locText = latest ? latest.location : "--";
      const locCls = locText === "TOP" ? "is-top" : locText === "BOTTOM" ? "is-bottom" : "";
      const counterText = latest ? `${latest.counter.toLocaleString("id-ID")} siklus` : "--";
      const timeText = latest ? formatRelativeTime(latest.date) : "--";

      return `
        <button
          type="button"
          class="card location-card ${isActive ? "is-active" : ""} ${srcState.status === "error" ? "has-error" : ""}"
          data-source-id="${escapeHtml(src.id)}"
          aria-pressed="${isActive ? "true" : "false"}"
        >
          <div class="location-card-top">
            <div class="location-card-title-wrap">
              <span class="location-card-kicker">
                <span>Lokasi Unit</span>
                ${isActive ? '<span class="active-dot-tag">Aktif</span>' : ""}
              </span>
              <h2 class="location-card-name">${escapeHtml(src.name)}</h2>
            </div>
            <span class="location-card-status ${statusCls}">${escapeHtml(statusLabel)}</span>
          </div>
          <div class="location-card-metrics">
            <div class="location-metric">
              <span class="location-metric-label">Posisi Wiper</span>
              <span class="location-metric-value ${locCls}">${escapeHtml(locText)}</span>
            </div>
            <div class="location-metric">
              <span class="location-metric-label">Cleaning Counter</span>
              <span class="location-metric-value">${escapeHtml(counterText)}</span>
            </div>
            <div class="location-metric">
              <span class="location-metric-label">Update Terakhir</span>
              <span class="location-metric-value">${escapeHtml(timeText)}</span>
            </div>
          </div>
          ${srcState.status === "error" && srcState.errorMessage ? `<p class="location-card-error-note">${escapeHtml(srcState.errorMessage)}</p>` : ""}
        </button>
      `;
    }).join("");
  }

  function renderAll() {
    renderLocationSwitcher();
    renderHero();
    renderSummary();
    renderChart();
    renderTransitions();
    renderContinuity();
    renderTable();
    els.lastFetchInfo.textContent = state.lastFetchAt
      ? `Sinkronisasi terakhir: ${formatDisplayDateTime(state.lastFetchAt)}`
      : "Sinkronisasi terakhir: --";
  }

  function renderHero() {
    const activeCfg = getActiveSourceConfig();
    const activeState = getActiveSourceState();
    const latest = activeState.latestRow;

    if (els.activeLocationBadge) {
      els.activeLocationBadge.textContent = `Lokasi: ${activeCfg.name}`;
    }

    if (!latest) {
      els.sourceBadge.textContent = activeState.status === "loading" ? "Status: Memuat..." : "Status: Tidak Tersedia";
      els.sourceBadge.classList.add("is-fallback");
      els.chamberDiagram.setAttribute("data-location", "UNKNOWN");
      els.wiperTag.textContent = "--";
      els.schematicNote.textContent = activeState.status === "error"
        ? `Data lokasi ${activeCfg.name} gagal dimuat`
        : "Menunggu data posisi...";
      els.latestLocationPill.textContent = "--";
      els.latestLocationPill.className = "location-pill";
      els.latestLocationDesc.textContent = `Belum ada status posisi wiper untuk ${activeCfg.name}`;
      els.latestCounter.textContent = "--";
      els.latestCounterDesc.textContent = "Total akumulasi pembersihan otomatis";
      els.latestTimestamp.textContent = "--";
      els.latestTimestampRelative.textContent = "Belum ada waktu pengukuran";
      els.freshnessBadge.textContent = "--";
      els.freshnessBadge.className = "freshness-badge";
      return;
    }

    // Source badge
    if (activeState.latestSource === "Sheet1") {
      els.sourceBadge.textContent = "Status: Sheet1";
      els.sourceBadge.classList.add("is-fallback");
    } else {
      els.sourceBadge.textContent = "Status: Data Terbaru";
      els.sourceBadge.classList.remove("is-fallback");
    }

    // Location & Wiper schematic
    const loc = latest.location;
    const isTop = loc === "TOP";
    const isBottom = loc === "BOTTOM";

    els.chamberDiagram.setAttribute("data-location", isTop ? "TOP" : isBottom ? "BOTTOM" : "UNKNOWN");
    els.wiperTag.textContent = loc;
    els.schematicNote.textContent = isTop
      ? "Wiper berada di posisi atas tabung UV"
      : isBottom
        ? "Wiper berada di posisi bawah tabung UV"
        : `Posisi terbaca: ${loc}`;

    els.latestLocationPill.textContent = loc;
    els.latestLocationPill.className = `location-pill ${isTop ? "is-top" : isBottom ? "is-bottom" : ""}`;
    els.latestLocationDesc.textContent = isTop
      ? "Pembersih otomatis berada di ujung atas (TOP)"
      : isBottom
        ? "Pembersih otomatis berada di ujung bawah (BOTTOM)"
        : `Status posisi pembersih: ${loc}`;

    // Counter
    els.latestCounter.textContent = latest.counter.toLocaleString("id-ID");
    const lastCycleChange = findLastCounterChange();
    els.latestCounterDesc.textContent = lastCycleChange
      ? `Pembaruan counter terakhir: ${formatDisplayDateTime(lastCycleChange.date, lastCycleChange.timestampRaw)}`
      : "Total akumulasi siklus pembersihan otomatis";

    // Timestamp & Freshness
    els.latestTimestamp.textContent = formatDisplayDateTime(latest.date, latest.timestampRaw);
    els.latestTimestampRelative.textContent = `Waktu alat: ${latest.timestampRaw} (${formatRelativeTime(latest.date)})`;

    if (latest.date) {
      const ageMinutes = (Date.now() - latest.date.getTime()) / 60000;
      if (ageMinutes <= 30 && ageMinutes >= -5) {
        els.freshnessBadge.textContent = "Terbaru";
        els.freshnessBadge.className = "freshness-badge is-fresh";
      } else {
        els.freshnessBadge.textContent = "Data Tersimpan";
        els.freshnessBadge.className = "freshness-badge is-stale";
      }
    } else {
      els.freshnessBadge.textContent = "--";
      els.freshnessBadge.className = "freshness-badge";
    }
  }

  function findLastCounterChange() {
    const rows = getActiveSourceState().rawRows;
    for (let i = rows.length - 1; i > 0; i -= 1) {
      if (rows[i].counter !== rows[i - 1].counter) {
        return rows[i];
      }
    }
    return rows.length > 0 ? rows[0] : null;
  }

  function renderSummary() {
    const rows = getActiveSourceState().rawRows;
    const total = rows.length;
    let topCount = 0;
    let bottomCount = 0;
    const deltasMin = [];

    for (let i = 0; i < rows.length; i += 1) {
      if (rows[i].location === "TOP") topCount += 1;
      else if (rows[i].location === "BOTTOM") bottomCount += 1;

      if (i > 0 && rows[i].timestampMs && rows[i - 1].timestampMs) {
        const diffMin = (rows[i].timestampMs - rows[i - 1].timestampMs) / 60000;
        if (diffMin >= 0) {
          deltasMin.push(diffMin);
        }
      }
    }

    els.statTotalRows.textContent = total.toLocaleString("id-ID");
    els.statTopCount.textContent = topCount.toLocaleString("id-ID");
    els.statBottomCount.textContent = bottomCount.toLocaleString("id-ID");

    if (deltasMin.length > 0) {
      const mean = deltasMin.reduce((acc, v) => acc + v, 0) / deltasMin.length;
      els.statAvgInterval.textContent = formatIntervalMinutes(mean);
    } else {
      els.statAvgInterval.textContent = "--";
    }

    const totalPositions = topCount + bottomCount;
    const topPct = totalPositions > 0 ? Math.round((topCount / totalPositions) * 100) : 0;
    const bottomPct = totalPositions > 0 ? 100 - topPct : 0;
    els.ratioTopBar.style.width = `${topPct}%`;
    els.ratioBottomBar.style.width = `${bottomPct}%`;
    els.statTopPct.textContent = `${topPct}%`;
    els.statBottomPct.textContent = `${bottomPct}%`;
  }

  function getChartRows() {
    const rows = getActiveSourceState().rawRows.filter((r) => r.timestampMs > 0);
    if (rows.length === 0 || state.chartRange === "all") return rows;

    const latestMs = rows[rows.length - 1].timestampMs;
    const hours = state.chartRange === "24h" ? 24 : 72;
    const cutoffMs = latestMs - hours * 3600 * 1000;
    const filtered = rows.filter((r) => r.timestampMs >= cutoffMs);
    return filtered.length > 0 ? filtered : rows;
  }

  function renderChart() {
    const canvas = els.historyChart;
    const wrapper = canvas.parentElement;
    const width = wrapper.clientWidth || 640;
    const height = 300;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);

    canvas.width = width * dpr;
    canvas.height = height * dpr;
    canvas.style.width = `${width}px`;
    canvas.style.height = `${height}px`;

    const ctx = canvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, width, height);

    const rows = getChartRows();
    state.chartPoints = [];
    els.chartTooltip.classList.add("hidden");

    if (rows.length === 0) {
      ctx.fillStyle = "#64748b";
      ctx.font = "14px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("Belum ada data untuk ditampilkan", width / 2, height / 2);
      return;
    }

    const pad = { top: 20, right: 32, bottom: 38, left: 48 };
    const plotW = Math.max(40, width - pad.left - pad.right);
    const plotH = Math.max(40, height - pad.top - pad.bottom);

    const minT = rows[0].timestampMs;
    const maxT = rows[rows.length - 1].timestampMs;
    const spanT = Math.max(1, maxT - minT);

    const counters = rows.map((r) => r.counter);
    let minC = Math.min(...counters);
    let maxC = Math.max(...counters);
    if (minC === maxC) {
      minC = Math.max(0, minC - 1);
      maxC += 1;
    }
    const spanC = Math.max(1, maxC - minC);

    const xOf = (t) => pad.left + ((t - minT) / spanT) * plotW;
    const yOf = (c) => pad.top + plotH - ((c - minC) / spanC) * plotH;

    // Horizontal grid lines
    const yTicks = 5;
    ctx.strokeStyle = "#e2e8f0";
    ctx.lineWidth = 1;
    ctx.fillStyle = "#64748b";
    ctx.font = "11px monospace";
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";

    for (let i = 0; i <= yTicks; i += 1) {
      const val = minC + (spanC * i) / yTicks;
      const y = yOf(val);
      ctx.beginPath();
      ctx.moveTo(pad.left, y);
      ctx.lineTo(width - pad.right, y);
      ctx.stroke();
      ctx.fillText(Math.round(val).toString(), pad.left - 8, y);
    }

    // X-axis time labels
    const xTicks = Math.min(5, Math.max(2, Math.floor(plotW / 130)));
    ctx.textBaseline = "top";
    for (let i = 0; i <= xTicks; i += 1) {
      const t = minT + (spanT * i) / xTicks;
      const x = xOf(t);
      const d = new Date(t);
      const label = `${pad2(d.getDate())}/${pad2(d.getMonth() + 1)} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
      ctx.textAlign = i === 0 ? "left" : i === xTicks ? "right" : "center";
      ctx.fillText(label, x, height - pad.bottom + 10);
    }

    // Area gradient under curve
    const areaGrad = ctx.createLinearGradient(0, pad.top, 0, pad.top + plotH);
    areaGrad.addColorStop(0, "rgba(79, 70, 229, 0.22)");
    areaGrad.addColorStop(1, "rgba(79, 70, 229, 0.01)");

    ctx.beginPath();
    rows.forEach((r, idx) => {
      const x = xOf(r.timestampMs);
      const y = yOf(r.counter);
      if (idx === 0) ctx.moveTo(x, y);
      else ctx.lineTo(x, y);
    });
    ctx.lineTo(xOf(rows[rows.length - 1].timestampMs), pad.top + plotH);
    ctx.lineTo(xOf(rows[0].timestampMs), pad.top + plotH);
    ctx.closePath();
    ctx.fillStyle = areaGrad;
    ctx.fill();

    // Counter line
    ctx.beginPath();
    rows.forEach((r, idx) => {
      const x = xOf(r.timestampMs);
      const y = yOf(r.counter);
      if (idx === 0) ctx.moveTo(x, y);
      else ctx.lineTo(x, y);
    });
    ctx.strokeStyle = "#4f46e5";
    ctx.lineWidth = 2.2;
    ctx.stroke();

    // Sample points for dot rendering & hover lookup
    const step = Math.max(1, Math.floor(rows.length / 180));
    rows.forEach((r, idx) => {
      const x = xOf(r.timestampMs);
      const y = yOf(r.counter);
      state.chartPoints.push({ x, y, row: r });

      if (idx % step === 0 || idx === rows.length - 1) {
        ctx.beginPath();
        ctx.arc(x, y, idx === rows.length - 1 ? 4.2 : 2.6, 0, Math.PI * 2);
        ctx.fillStyle = r.location === "TOP" ? "#0284c7" : r.location === "BOTTOM" ? "#0d9488" : "#64748b";
        ctx.fill();
      }
    });
  }

  function handleChartHover(evt) {
    const points = state.chartPoints;
    if (!points.length) return;

    const rect = els.historyChart.getBoundingClientRect();
    const mouseX = evt.clientX - rect.left;
    const mouseY = evt.clientY - rect.top;

    let nearest = null;
    let bestDist = Infinity;
    for (const pt of points) {
      const dx = Math.abs(pt.x - mouseX);
      if (dx < bestDist) {
        bestDist = dx;
        nearest = pt;
      }
    }

    if (!nearest || bestDist > 28) {
      els.chartTooltip.classList.add("hidden");
      return;
    }

    const r = nearest.row;
    els.chartTooltip.innerHTML =
      `<div><strong>${escapeHtml(formatDisplayDateTime(r.date, r.timestampRaw))}</strong></div>` +
      `<div>Lokasi: <strong>${escapeHtml(r.location)}</strong></div>` +
      `<div>Counter: <strong>${escapeHtml(r.counter)}</strong></div>`;
    els.chartTooltip.classList.remove("hidden");

    const tipW = els.chartTooltip.offsetWidth || 160;
    const tipH = els.chartTooltip.offsetHeight || 60;
    let left = nearest.x + 12;
    if (left + tipW > rect.width - 8) left = nearest.x - tipW - 12;
    let top = Math.max(8, Math.min(mouseY - tipH / 2, rect.height - tipH - 8));

    els.chartTooltip.style.left = `${Math.max(8, left)}px`;
    els.chartTooltip.style.top = `${top}px`;
  }

  function renderTransitions() {
    const rows = getActiveSourceState().rawRows;
    const events = [];

    for (let i = 1; i < rows.length; i += 1) {
      const prev = rows[i - 1];
      const curr = rows[i];
      const counterChanged = curr.counter !== prev.counter;
      const locChanged = curr.location !== prev.location;
      if (counterChanged || locChanged) {
        events.push({
          row: curr,
          prevLoc: prev.location,
          prevCounter: prev.counter,
          counterChanged,
          locChanged
        });
      }
    }

    const recentEvents = events.slice(-20).reverse();
    if (recentEvents.length === 0) {
      els.transitionList.innerHTML = `<li class="transition-empty">Belum ada perubahan posisi atau counter yang tercatat.</li>`;
      return;
    }

    els.transitionList.innerHTML = recentEvents
      .map((ev) => {
        const locClass = ev.row.location === "TOP" ? "is-top" : ev.row.location === "BOTTOM" ? "is-bottom" : "is-other";
        const parts = [];
        if (ev.counterChanged) parts.push(`Counter ${ev.prevCounter} &rarr; ${ev.row.counter}`);
        if (ev.locChanged) parts.push(`Posisi ${ev.prevLoc} &rarr; ${ev.row.location}`);
        return `
          <li class="transition-item">
            <div class="transition-main">
              <span class="transition-title">${parts.join(" &bull; ")}</span>
              <span class="transition-time">${escapeHtml(formatDisplayDateTime(ev.row.date, ev.row.timestampRaw))}</span>
            </div>
            <span class="badge-loc ${locClass}">${escapeHtml(ev.row.location)}</span>
          </li>
        `;
      })
      .join("");
  }

  function formatIntervalMinutes(min) {
    if (min == null || !Number.isFinite(min)) return "--";
    if (min < 60) return `${min.toFixed(1)} mnt`;
    if (min < 1440) {
      const hrs = Math.floor(min / 60);
      const rem = Math.round(min % 60);
      if (rem === 60) return `${hrs + 1} jam`;
      return rem > 0 ? `${hrs} jam ${rem} mnt` : `${hrs} jam`;
    }
    const days = Math.floor(min / 1440);
    const remHrs = Math.round((min % 1440) / 60);
    if (remHrs === 24) return `${days + 1} hari`;
    return remHrs > 0 ? `${days} hr ${remHrs} jam` : `${days} hari`;
  }

  function getIsoWeekInfo(date) {
    const local = new Date(date.getFullYear(), date.getMonth(), date.getDate());
    const dayIdx = (local.getDay() + 6) % 7; // Mon=0 .. Sun=6
    const monday = new Date(local.getFullYear(), local.getMonth(), local.getDate() - dayIdx);
    const sunday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 6);
    const nextMonday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 7);
    const thursday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 3);
    const isoYear = thursday.getFullYear();
    const jan4 = new Date(isoYear, 0, 4);
    const jan4DayIdx = (jan4.getDay() + 6) % 7;
    const firstMonday = new Date(isoYear, 0, 4 - jan4DayIdx);
    const weekNo = Math.round((monday.getTime() - firstMonday.getTime()) / (7 * 86400000)) + 1;
    return { monday, sunday, nextMonday, isoYear, weekNo };
  }

  function getContinuityGroupMeta(date, groupBy) {
    const y = date.getFullYear();
    const m = date.getMonth();
    const d = date.getDate();

    if (groupBy === "week") {
      const { monday, sunday, nextMonday, isoYear, weekNo } = getIsoWeekInfo(date);
      const startLabel = `${pad2(monday.getDate())} ${MONTH_SHORT[monday.getMonth()]}`;
      const endLabel = `${pad2(sunday.getDate())} ${MONTH_SHORT[sunday.getMonth()]} ${sunday.getFullYear()}`;
      return {
        key: `${isoYear}-W${pad2(weekNo)}`,
        label: `Minggu ${weekNo} (${isoYear})`,
        shortLabel: `W${pad2(weekNo)}`,
        subLabel: `${startLabel} – ${endLabel}`,
        startMs: monday.getTime(),
        endMs: nextMonday.getTime(),
        fullNominalCount: 7 * 144
      };
    }

    if (groupBy === "month") {
      const start = new Date(y, m, 1, 0, 0, 0, 0);
      const end = new Date(y, m + 1, 1, 0, 0, 0, 0);
      const daysInMonth = new Date(y, m + 1, 0).getDate();
      const fullNominalCount = daysInMonth * 144;
      return {
        key: `${y}-${pad2(m + 1)}`,
        label: `${MONTH_FULL[m]} ${y}`,
        shortLabel: `${MONTH_SHORT[m]} ${String(y).slice(-2)}`,
        subLabel: `${daysInMonth} hari • Target ${fullNominalCount.toLocaleString("id-ID")}`,
        startMs: start.getTime(),
        endMs: end.getTime(),
        fullNominalCount
      };
    }

    // Default: "day" (24 jam)
    const start = new Date(y, m, d, 0, 0, 0, 0);
    const end = new Date(y, m, d + 1, 0, 0, 0, 0);
    return {
      key: `${y}-${pad2(m + 1)}-${pad2(d)}`,
      label: `${pad2(d)} ${MONTH_SHORT[m]} ${y}`,
      shortLabel: `${pad2(d)}/${pad2(m + 1)}`,
      subLabel: "24 jam • Target 144",
      startMs: start.getTime(),
      endMs: end.getTime(),
      fullNominalCount: 144
    };
  }

  function classifyContinuityQuality(meanInterval, completenessPct, count) {
    if (count < 2 || meanInterval == null) {
      return { label: "Data Minim", cls: "is-low" };
    }
    if (meanInterval <= 12 && completenessPct >= 85) {
      return { label: "Sangat Baik", cls: "is-excellent" };
    }
    if (meanInterval <= 15 && completenessPct >= 65) {
      return { label: "Baik", cls: "is-good" };
    }
    if (meanInterval <= 25 && completenessPct >= 40) {
      return { label: "Cukup", cls: "is-fair" };
    }
    return { label: "Kurang", cls: "is-poor" };
  }

  function computeContinuityReport(rows, groupBy) {
    const validRows = rows.filter((r) => r.date && r.timestampMs > 0);
    const nowMs = Date.now();

    const allDeltas = [];
    for (let i = 1; i < validRows.length; i += 1) {
      const diffMin = (validRows[i].timestampMs - validRows[i - 1].timestampMs) / 60000;
      if (diffMin >= 0) allDeltas.push(diffMin);
    }

    const globalMeanInterval = allDeltas.length > 0
      ? allDeltas.reduce((acc, v) => acc + v, 0) / allDeltas.length
      : null;
    const globalMaxGap = allDeltas.length > 0 ? Math.max(...allDeltas) : null;
    const globalGapCount = allDeltas.filter((d) => d > GAP_THRESHOLD_MIN).length;

    const groupsMap = new Map();
    validRows.forEach((row) => {
      const meta = getContinuityGroupMeta(row.date, groupBy);
      let bucket = groupsMap.get(meta.key);
      if (!bucket) {
        bucket = { ...meta, rows: [] };
        groupsMap.set(meta.key, bucket);
      }
      bucket.rows.push(row);
    });

    let withinSum = 0;
    let withinCount = 0;
    let totalReceived = 0;
    let totalExpected = 0;

    const groups = Array.from(groupsMap.values()).map((g) => {
      const deltas = [];
      for (let i = 1; i < g.rows.length; i += 1) {
        const diffMin = (g.rows[i].timestampMs - g.rows[i - 1].timestampMs) / 60000;
        if (diffMin >= 0) deltas.push(diffMin);
      }

      const sumDeltas = deltas.reduce((acc, v) => acc + v, 0);
      withinSum += sumDeltas;
      withinCount += deltas.length;

      const meanInterval = deltas.length > 0 ? sumDeltas / deltas.length : null;
      const minInterval = deltas.length > 0 ? Math.min(...deltas) : null;
      const maxInterval = deltas.length > 0 ? Math.max(...deltas) : null;
      const gapCount = deltas.filter((d) => d > GAP_THRESHOLD_MIN).length;

      const isOngoing = nowMs >= g.startMs && nowMs < g.endMs;
      const expectedCount = isOngoing
        ? Math.min(
            g.fullNominalCount,
            Math.max(1, Math.floor((nowMs - g.startMs) / (NOMINAL_INTERVAL_MIN * 60000)) + 1)
          )
        : g.fullNominalCount;

      const count = g.rows.length;
      const completenessPct = expectedCount > 0 ? Math.min(100, (count / expectedCount) * 100) : 0;
      const quality = classifyContinuityQuality(meanInterval, completenessPct, count);

      totalReceived += count;
      totalExpected += expectedCount;

      return {
        key: g.key,
        label: g.label,
        shortLabel: g.shortLabel,
        subLabel: g.subLabel,
        count,
        expectedCount,
        fullNominalCount: g.fullNominalCount,
        isOngoing,
        intervalCount: deltas.length,
        meanInterval,
        minInterval,
        maxInterval,
        gapCount,
        completenessPct,
        quality
      };
    });

    const withinGroupMean = withinCount > 0 ? withinSum / withinCount : null;
    const overallCompletenessPct = totalExpected > 0 ? Math.min(100, (totalReceived / totalExpected) * 100) : null;

    return {
      groupBy,
      groups,
      validCount: validRows.length,
      globalMeanInterval,
      withinGroupMean,
      globalMaxGap,
      globalGapCount,
      totalReceived,
      totalExpected,
      overallCompletenessPct
    };
  }

  function renderContinuity() {
    if (!els.continuityChart || !els.continuityTableBody) return;

    const rows = getActiveSourceState().rawRows;
    const report = computeContinuityReport(rows, state.continuityGroup);
    const groupUnit = state.continuityGroup === "week" ? "Minggu" : state.continuityGroup === "month" ? "Bulan" : "Hari";
    const groupDesc = state.continuityGroup === "week"
      ? "minggu (nominal 1.008/mgg)"
      : state.continuityGroup === "month"
        ? "bulan (nominal 144/hr)"
        : "hari 24 jam (nominal 144/hr)";

    if (report.globalMeanInterval != null) {
      els.contOverallMean.textContent = formatIntervalMinutes(report.globalMeanInterval);
      const diff = report.globalMeanInterval - NOMINAL_INTERVAL_MIN;
      const sign = diff >= 0 ? "+" : "";
      const withinNote = report.withinGroupMean != null && Math.abs(report.withinGroupMean - report.globalMeanInterval) >= 0.1
        ? ` • Dalam ${groupUnit.toLowerCase()}: ${formatIntervalMinutes(report.withinGroupMean)}`
        : "";
      els.contOverallMeanMeta.textContent = `Selisih ${sign}${diff.toFixed(1)} mnt dr nominal 10 mnt${withinNote}`;
    } else {
      els.contOverallMean.textContent = "--";
      els.contOverallMeanMeta.textContent = "Minimal 2 data valid diperlukan";
    }

    if (report.overallCompletenessPct != null) {
      els.contOverallCompleteness.textContent = `${report.overallCompletenessPct.toFixed(1)}%`;
      els.contOverallCompletenessMeta.textContent =
        `${report.totalReceived.toLocaleString("id-ID")} / ${report.totalExpected.toLocaleString("id-ID")} data diterima`;
    } else {
      els.contOverallCompleteness.textContent = "--";
      els.contOverallCompletenessMeta.textContent = "Belum ada data valid";
    }

    const numGroups = report.groups.length;
    els.contGroupCount.textContent = `${numGroups.toLocaleString("id-ID")} ${groupUnit}`;
    if (numGroups > 0) {
      const avgRowsPerGroup = report.totalReceived / numGroups;
      els.contGroupCountMeta.textContent = `Rata-rata ${avgRowsPerGroup.toFixed(1)} data/${groupDesc}`;
    } else {
      els.contGroupCountMeta.textContent = `Pengelompokan per ${groupDesc}`;
    }

    if (report.globalMaxGap != null) {
      els.contMaxGap.textContent = formatIntervalMinutes(report.globalMaxGap);
      els.contMaxGapMeta.textContent = `${report.globalGapCount.toLocaleString("id-ID")} jeda terdeteksi > ${GAP_THRESHOLD_MIN} mnt`;
    } else {
      els.contMaxGap.textContent = "--";
      els.contMaxGapMeta.textContent = "Belum ada jeda terukur";
    }

    renderContinuityChart(report);
    renderContinuityTable(report);
  }

  function fillTopRoundedRect(ctx, x, y, w, h, radius) {
    const r = Math.min(radius, w / 2, h);
    ctx.beginPath();
    ctx.moveTo(x, y + h);
    ctx.lineTo(x, y + r);
    ctx.quadraticCurveTo(x, y, x + r, y);
    ctx.lineTo(x + w - r, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + r);
    ctx.lineTo(x + w, y + h);
    ctx.closePath();
    ctx.fill();
  }

  function renderContinuityChart(report) {
    const canvas = els.continuityChart;
    const wrapper = canvas.parentElement;
    const width = wrapper.clientWidth || 600;
    const height = 270;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);

    canvas.width = width * dpr;
    canvas.height = height * dpr;
    canvas.style.width = `${width}px`;
    canvas.style.height = `${height}px`;

    const ctx = canvas.getContext("2d");
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, width, height);

    state.continuityBars = [];
    if (els.continuityTooltip) els.continuityTooltip.classList.add("hidden");

    const groups = report.groups;
    if (groups.length === 0) {
      ctx.fillStyle = "#64748b";
      ctx.font = "14px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("Belum ada data untuk dihitung kontinuitasnya", width / 2, height / 2);
      return;
    }

    const pad = { top: 22, right: 20, bottom: 38, left: 48 };
    const plotW = Math.max(40, width - pad.left - pad.right);
    const plotH = Math.max(40, height - pad.top - pad.bottom);

    const meanValues = groups.map((g) => g.meanInterval).filter((v) => v != null);
    const maxMean = meanValues.length > 0 ? Math.max(...meanValues) : NOMINAL_INTERVAL_MIN;
    const yMax = Math.max(20, Math.ceil((maxMean * 1.15) / 5) * 5);

    const yOf = (val) => pad.top + plotH - (Math.min(val, yMax) / yMax) * plotH;

    // Horizontal grid lines
    const yTicks = 4;
    ctx.strokeStyle = "#e2e8f0";
    ctx.lineWidth = 1;
    ctx.fillStyle = "#64748b";
    ctx.font = "11px monospace";
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";

    for (let i = 0; i <= yTicks; i += 1) {
      const val = (yMax * i) / yTicks;
      const y = yOf(val);
      ctx.beginPath();
      ctx.moveTo(pad.left, y);
      ctx.lineTo(width - pad.right, y);
      ctx.stroke();
      ctx.fillText(`${Math.round(val)}m`, pad.left - 8, y);
    }

    const slotW = plotW / groups.length;
    const barW = Math.max(4, Math.min(38, slotW * 0.66));
    const labelStep = Math.max(1, Math.ceil((groups.length * 58) / plotW));

    groups.forEach((g, idx) => {
      const slotLeft = pad.left + idx * slotW;
      const barX = slotLeft + (slotW - barW) / 2;

      if (g.meanInterval == null) {
        const barH = 5;
        const barY = pad.top + plotH - barH;
        ctx.fillStyle = "#cbd5e1";
        ctx.fillRect(barX, barY, barW, barH);
        state.continuityBars.push({
          slotLeft,
          slotRight: slotLeft + slotW,
          centerX: slotLeft + slotW / 2,
          topY: barY,
          group: g
        });
      } else {
        const barY = yOf(g.meanInterval);
        const barH = Math.max(3, pad.top + plotH - barY);
        ctx.fillStyle = g.meanInterval <= 12
          ? "#0d9488"
          : g.meanInterval <= 20
            ? "#d97706"
            : "#e11d48";
        fillTopRoundedRect(ctx, barX, barY, barW, barH, 4);
        state.continuityBars.push({
          slotLeft,
          slotRight: slotLeft + slotW,
          centerX: slotLeft + slotW / 2,
          topY: barY,
          group: g
        });
      }

      if (idx % labelStep === 0) {
        ctx.fillStyle = "#64748b";
        ctx.font = "11px monospace";
        ctx.textAlign = "center";
        ctx.textBaseline = "top";
        ctx.fillText(g.shortLabel, slotLeft + slotW / 2, height - pad.bottom + 10);
      }
    });

    // Nominal 10-minute dashed reference line
    const nomY = yOf(NOMINAL_INTERVAL_MIN);
    ctx.save();
    ctx.strokeStyle = "#0284c7";
    ctx.lineWidth = 1.8;
    ctx.setLineDash([6, 4]);
    ctx.beginPath();
    ctx.moveTo(pad.left, nomY);
    ctx.lineTo(width - pad.right, nomY);
    ctx.stroke();
    ctx.restore();

    // Nominal pill label
    const pillText = "Nominal 10 mnt";
    ctx.font = "bold 10px sans-serif";
    const pillW = ctx.measureText(pillText).width + 12;
    const pillX = width - pad.right - pillW - 4;
    const pillY = Math.max(pad.top + 2, nomY - 19);
    ctx.fillStyle = "rgba(224, 242, 254, 0.94)";
    ctx.strokeStyle = "#7dd3fc";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.rect(pillX, pillY, pillW, 16);
    ctx.fill();
    ctx.stroke();
    ctx.fillStyle = "#0369a1";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText(pillText, pillX + pillW / 2, pillY + 8);
  }

  function handleContinuityChartHover(evt) {
    const bars = state.continuityBars;
    if (!bars.length || !els.continuityTooltip) return;

    const rect = els.continuityChart.getBoundingClientRect();
    const mouseX = evt.clientX - rect.left;
    const mouseY = evt.clientY - rect.top;

    let hit = bars.find((b) => mouseX >= b.slotLeft && mouseX <= b.slotRight);
    if (!hit) {
      let bestDist = Infinity;
      bars.forEach((b) => {
        const dist = Math.abs(b.centerX - mouseX);
        if (dist < bestDist) {
          bestDist = dist;
          hit = b;
        }
      });
      if (!hit || bestDist > 30) {
        els.continuityTooltip.classList.add("hidden");
        return;
      }
    }

    const g = hit.group;
    const meanStr = g.meanInterval != null ? formatIntervalMinutes(g.meanInterval) : "Perlu min. 2 data";
    const rangeStr = g.minInterval != null
      ? `${formatIntervalMinutes(g.minInterval)} – ${formatIntervalMinutes(g.maxInterval)}`
      : "--";

    els.continuityTooltip.innerHTML =
      `<div><strong>${escapeHtml(g.label)}</strong>${g.isOngoing ? " (Berjalan)" : ""}</div>` +
      `<div>${escapeHtml(g.subLabel)}</div>` +
      `<div>Data: <strong>${g.count.toLocaleString("id-ID")} / ${g.expectedCount.toLocaleString("id-ID")}</strong> (${g.completenessPct.toFixed(1)}%)</div>` +
      `<div>Rata-rata Interval: <strong>${escapeHtml(meanStr)}</strong></div>` +
      `<div>Min / Maks: <strong>${escapeHtml(rangeStr)}</strong></div>` +
      `<div>Jeda &gt;${GAP_THRESHOLD_MIN} mnt: <strong>${g.gapCount} kali</strong> &bull; ${escapeHtml(g.quality.label)}</div>`;
    els.continuityTooltip.classList.remove("hidden");

    const tipW = els.continuityTooltip.offsetWidth || 210;
    const tipH = els.continuityTooltip.offsetHeight || 90;
    let left = hit.centerX + 12;
    if (left + tipW > rect.width - 8) left = hit.centerX - tipW - 12;
    const top = Math.max(8, Math.min(mouseY - tipH / 2, rect.height - tipH - 8));

    els.continuityTooltip.style.left = `${Math.max(8, left)}px`;
    els.continuityTooltip.style.top = `${top}px`;
  }

  function renderContinuityTable(report) {
    const groups = report.groups.slice().reverse();
    if (groups.length === 0) {
      els.continuityTableBody.innerHTML =
        `<tr><td colspan="6" class="table-empty">Belum ada data untuk pengelompokan periode ini.</td></tr>`;
      return;
    }

    els.continuityTableBody.innerHTML = groups
      .map((g) => {
        const meanText = g.meanInterval != null ? formatIntervalMinutes(g.meanInterval) : "--";
        const minMaxText = g.minInterval != null
          ? `${g.minInterval.toFixed(1)} / ${formatIntervalMinutes(g.maxInterval)}`
          : "--";
        const countLabel = g.isOngoing && g.expectedCount !== g.fullNominalCount
          ? `${g.count.toLocaleString("id-ID")} / ${g.expectedCount.toLocaleString("id-ID")}`
          : `${g.count.toLocaleString("id-ID")} / ${g.fullNominalCount.toLocaleString("id-ID")}`;

        return `
          <tr>
            <td>
              <span class="continuity-period-title">
                ${escapeHtml(g.label)}${g.isOngoing ? '<span class="continuity-ongoing-tag">Berjalan</span>' : ""}
              </span>
              <span class="continuity-period-sub">${escapeHtml(g.subLabel)}</span>
            </td>
            <td class="mono">${countLabel}</td>
            <td class="mono"><strong>${escapeHtml(meanText)}</strong></td>
            <td class="mono">${escapeHtml(minMaxText)}</td>
            <td>
              <div class="continuity-progress-cell">
                <span class="mono">${g.completenessPct.toFixed(1)}%</span>
                <div class="continuity-progress-track">
                  <div class="continuity-progress-fill ${g.quality.cls}" style="width: ${g.completenessPct.toFixed(1)}%"></div>
                </div>
              </div>
            </td>
            <td><span class="continuity-badge ${g.quality.cls}">${escapeHtml(g.quality.label)}</span></td>
          </tr>
        `;
      })
      .join("");
  }

  function exportContinuityCsv() {
    const activeCfg = getActiveSourceConfig();
    const rows = getActiveSourceState().rawRows;
    const report = computeContinuityReport(rows, state.continuityGroup);
    const groupLabel = state.continuityGroup === "week" ? "Mingguan" : state.continuityGroup === "month" ? "Bulanan" : "Harian (24 Jam)";
    const header = [
      "Lokasi",
      "Granularitas",
      "Periode",
      "Keterangan Rentang",
      "Jumlah Data",
      "Target Nominal",
      "Kelengkapan (%)",
      "Rata-rata Interval (mnt)",
      "Interval Min (mnt)",
      "Interval Maks (mnt)",
      "Jeda > 15 mnt",
      "Kualitas"
    ];
    const lines = [header.join(",")];

    report.groups.forEach((g) => {
      const cells = [
        activeCfg.name,
        groupLabel,
        g.label,
        g.subLabel,
        g.count,
        g.expectedCount,
        g.completenessPct.toFixed(1),
        g.meanInterval != null ? g.meanInterval.toFixed(2) : "",
        g.minInterval != null ? g.minInterval.toFixed(2) : "",
        g.maxInterval != null ? g.maxInterval.toFixed(2) : "",
        g.gapCount,
        g.quality.label
      ].map((v) => `"${String(v).replace(/"/g, '""')}"`);
      lines.push(cells.join(","));
    });

    const slug = activeCfg.name.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
    const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `temporal-continuity-${slug}-${state.continuityGroup}-${new Date().toISOString().slice(0, 10)}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  }

  function getFilteredTableRows() {
    const query = state.searchQuery.trim().toLowerCase();
    const locFilter = state.locationFilter;

    let rows = getActiveSourceState().rawRows.filter((r) => {
      if (locFilter !== "ALL" && r.location !== locFilter) return false;
      if (!query) return true;
      return (
        r.timestampRaw.toLowerCase().includes(query) ||
        r.location.toLowerCase().includes(query) ||
        String(r.counter).includes(query)
      );
    });

    if (state.sortOrder === "desc") {
      rows = rows.slice().reverse();
    }
    return rows;
  }

  function renderTable() {
    const activeCfg = getActiveSourceConfig();
    const allRows = getActiveSourceState().rawRows;
    const filtered = getFilteredTableRows();
    const total = filtered.length;
    const totalPages = Math.max(1, Math.ceil(total / state.pageSize));
    if (state.page > totalPages) state.page = totalPages;

    const startIdx = (state.page - 1) * state.pageSize;
    const pageRows = filtered.slice(startIdx, startIdx + state.pageSize);

    els.tableSubtitle.textContent = `Menampilkan ${total.toLocaleString("id-ID")} dari ${allRows.length.toLocaleString("id-ID")} total rekaman • ${activeCfg.name}`;

    if (pageRows.length === 0) {
      els.dataTableBody.innerHTML = `<tr><td colspan="5" class="table-empty">Tidak ada data yang sesuai dengan filter.</td></tr>`;
    } else {
      els.dataTableBody.innerHTML = pageRows
        .map((r, i) => {
          const rowNumber = state.sortOrder === "desc" ? total - (startIdx + i) : startIdx + i + 1;
          const locClass = r.location === "TOP" ? "is-top" : r.location === "BOTTOM" ? "is-bottom" : "is-other";
          const note =
            r.location === "TOP"
              ? "Wiper di posisi atas"
              : r.location === "BOTTOM"
                ? "Wiper di posisi bawah"
                : "Status lapangan";
          return `
            <tr>
              <td class="mono">${rowNumber}</td>
              <td class="mono">${escapeHtml(r.timestampRaw)}</td>
              <td><span class="badge-loc ${locClass}">${escapeHtml(r.location)}</span></td>
              <td class="mono"><strong>${escapeHtml(r.counter)}</strong></td>
              <td>${note}</td>
            </tr>
          `;
        })
        .join("");
    }

    const from = total === 0 ? 0 : startIdx + 1;
    const to = Math.min(total, startIdx + state.pageSize);
    els.paginationInfo.textContent = `Menampilkan ${from}-${to} dari ${total} data`;
    els.pageIndicator.textContent = `${state.page} / ${totalPages}`;
    els.prevPageBtn.disabled = state.page <= 1;
    els.nextPageBtn.disabled = state.page >= totalPages;
  }

  function exportFilteredCsv() {
    const activeCfg = getActiveSourceConfig();
    const rows = getFilteredTableRows();
    const header = ["Lokasi", "Timestamp", "Cleaner Location", "Cleaning Counter"];
    const lines = [header.join(",")];
    rows.forEach((r) => {
      const cells = [activeCfg.name, r.timestampRaw, r.location, r.counter].map((v) => `"${String(v).replace(/"/g, '""')}"`);
      lines.push(cells.join(","));
    });

    const slug = activeCfg.name.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
    const blob = new Blob([lines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `monitoring-sterilisasi-uv-ozon-${slug}-${new Date().toISOString().slice(0, 10)}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  }

  function resetCountdown() {
    state.countdownSec = state.refreshIntervalSec;
    updateCountdownBadge();
  }

  function updateCountdownBadge() {
    if (state.refreshIntervalSec <= 0) {
      els.countdownBadge.textContent = "Manual";
    } else {
      els.countdownBadge.textContent = `${state.countdownSec}s`;
    }
  }

  function startAutoRefreshTicker() {
    setInterval(() => {
      if (state.refreshIntervalSec <= 0 || state.isLoading) return;
      state.countdownSec -= 1;
      if (state.countdownSec <= 0) {
        loadTelemetry();
      } else {
        updateCountdownBadge();
      }
    }, 1000);
  }

  function bindEvents() {
    if (els.locationSwitcher) {
      els.locationSwitcher.addEventListener("click", (e) => {
        const card = e.target.closest("[data-source-id]");
        if (!card) return;
        switchActiveSource(card.getAttribute("data-source-id"));
      });
    }

    els.refreshBtn.addEventListener("click", () => loadTelemetry());

    els.refreshSelect.addEventListener("change", (e) => {
      state.refreshIntervalSec = parseInt(e.target.value, 10) || 0;
      resetCountdown();
    });

    els.rangeButtons.forEach((btn) => {
      btn.addEventListener("click", () => {
        els.rangeButtons.forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        state.chartRange = btn.dataset.range || "all";
        renderChart();
      });
    });

    els.historyChart.addEventListener("mousemove", handleChartHover);
    els.historyChart.addEventListener("mouseleave", () => els.chartTooltip.classList.add("hidden"));

    els.continuityTabs.forEach((btn) => {
      btn.addEventListener("click", () => {
        els.continuityTabs.forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        state.continuityGroup = btn.dataset.group || "day";
        renderContinuity();
      });
    });

    if (els.continuityChart) {
      els.continuityChart.addEventListener("mousemove", handleContinuityChartHover);
      els.continuityChart.addEventListener("mouseleave", () => {
        if (els.continuityTooltip) els.continuityTooltip.classList.add("hidden");
      });
    }

    if (els.exportContinuityCsvBtn) {
      els.exportContinuityCsvBtn.addEventListener("click", exportContinuityCsv);
    }

    els.searchInput.addEventListener("input", (e) => {
      state.searchQuery = e.target.value;
      state.page = 1;
      renderTable();
    });

    els.locationFilter.addEventListener("change", (e) => {
      state.locationFilter = e.target.value;
      state.page = 1;
      renderTable();
    });

    els.sortOrder.addEventListener("change", (e) => {
      state.sortOrder = e.target.value;
      state.page = 1;
      renderTable();
    });

    els.pageSizeSelect.addEventListener("change", (e) => {
      state.pageSize = parseInt(e.target.value, 10) || 15;
      state.page = 1;
      renderTable();
    });

    els.prevPageBtn.addEventListener("click", () => {
      if (state.page > 1) {
        state.page -= 1;
        renderTable();
      }
    });

    els.nextPageBtn.addEventListener("click", () => {
      state.page += 1;
      renderTable();
    });

    els.exportCsvBtn.addEventListener("click", exportFilteredCsv);

    window.addEventListener("resize", () => {
      renderChart();
      renderContinuity();
    });
  }

  renderLocationSwitcher();
  bindEvents();
  updateCountdownBadge();
  startAutoRefreshTicker();
  loadTelemetry();
})();
