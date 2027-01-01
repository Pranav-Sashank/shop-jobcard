(function () {
  "use strict";

  const MONTHS = ["", "JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
  const MONTHS_TITLE = ["", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  function formatSheetDate(dateStr) {
    const s = String(dateStr || "").trim();
    if (!s) return "";
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) {
      const mo = parseInt(m[2], 10);
      if (mo >= 1 && mo <= 12) {
        return `${m[3]}-${MONTHS_TITLE[mo]}-${m[1]}`;
      }
    }
    return s;
  }

  let state = {
    currentJobCardId: null,
    suggestedNextJno: "1",
    suggestedNextQuotNo: "Q-1",
    lastVisitRef: null,
    lookupPhone: "",
    lookupVisits: [],
    lookupVehicles: [],
    lookupEmail: "",
    eodLastVisitRef: null,
    eodComputedAvgKms: "",
    eodKmsCoveredManuallyEdited: false,
    eodLoadedCard: null,
    eodSelectedCardId: null,
    eodSelectedExcelKey: null,
    eodDailyCards: [],
    eodFilter: "ALL",
    historyFilter: "ALL",
    timeInManuallyEdited: false,
  };

  function $(id) {
    return document.getElementById(id);
  }

  function todayIso() {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  }

  function nowTime12h() {
    const d = new Date();
    let h = d.getHours();
    const m = d.getMinutes();
    const ampm = h >= 12 ? "PM" : "AM";
    h = h % 12;
    if (h === 0) h = 12;
    return `${String(h).padStart(2, "0")}:${String(m).padStart(2, "0")} ${ampm}`;
  }

  function parseTimeString(str) {
    const s = String(str || "").trim().toUpperCase();
    const m12 = s.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/);
    if (m12) {
      let h = Math.min(12, Math.max(1, parseInt(m12[1], 10)));
      const m = Math.min(59, Math.max(0, parseInt(m12[2], 10)));
      return { hour12: h, minute: m, ampm: m12[3] };
    }
    const m24 = s.match(/^(\d{1,2}):(\d{2})$/);
    if (m24) {
      const h24 = Math.min(23, Math.max(0, parseInt(m24[1], 10)));
      const m = Math.min(59, Math.max(0, parseInt(m24[2], 10)));
      const ampm = h24 >= 12 ? "PM" : "AM";
      let h12 = h24 % 12;
      if (h12 === 0) h12 = 12;
      return { hour12: h12, minute: m, ampm };
    }
    const now = new Date();
    let h = now.getHours();
    const ampm = h >= 12 ? "PM" : "AM";
    h = h % 12 || 12;
    return { hour12: h, minute: now.getMinutes(), ampm };
  }

  function formatTime12h(hour12, minute, ampm) {
    return `${String(hour12).padStart(2, "0")}:${String(minute).padStart(2, "0")} ${ampm}`;
  }

  function normalizePhone(val) {
    const digits = String(val || "").replace(/\D/g, "");
    return digits.length >= 10 ? digits.slice(-10) : digits;
  }

  function normalizeJnoInput(val) {
    const s = String(val || "").trim();
    return s === "2-" ? "" : s;
  }

  let toastTimer = null;
  function showToast(msg, isError = false) {
    const el = $("toast");
    el.textContent = msg;
    el.classList.toggle("error", isError);
    el.classList.add("hidden");
    void el.offsetWidth;
    el.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.add("hidden"), 4000);
  }

  async function apiJson(url, options = {}) {
    const res = await fetch(url, {
      headers: { "Content-Type": "application/json", ...(options.headers || {}) },
      ...options,
    });
    if (!res.ok) {
      let detail = `Request failed (${res.status})`;
      try {
        const body = await res.json();
        detail = body.detail || detail;
      } catch (_) {}
      throw new Error(detail);
    }
    return res.json();
  }

  // Interactive Analog Clock UI
  const clockState = {
    targetInput: null,
    mode: "hour", // "hour" | "minute"
    hour12: 12,
    minute: 0,
    ampm: "AM",
  };

  function renderClockDial() {
    $("clkModeHour").textContent = String(clockState.hour12).padStart(2, "0");
    $("clkModeMin").textContent = String(clockState.minute).padStart(2, "0");
    $("clkModeHour").classList.toggle("active", clockState.mode === "hour");
    $("clkModeMin").classList.toggle("active", clockState.mode === "minute");
    $("clkAm").classList.toggle("active", clockState.ampm === "AM");
    $("clkPm").classList.toggle("active", clockState.ampm === "PM");

    const cx = 110;
    const cy = 110;
    const r = 78;
    const numGroup = $("clockNumbers");
    numGroup.innerHTML = "";

    const angleDeg =
      clockState.mode === "hour"
        ? (clockState.hour12 % 12) * 30
        : clockState.minute * 6;
    const rad = ((angleDeg - 90) * Math.PI) / 180;
    const hx = cx + r * Math.cos(rad);
    const hy = cy + r * Math.sin(rad);

    $("clockHand").setAttribute("x2", hx.toFixed(1));
    $("clockHand").setAttribute("y2", hy.toFixed(1));
    $("clockHandTip").setAttribute("cx", hx.toFixed(1));
    $("clockHandTip").setAttribute("cy", hy.toFixed(1));

    for (let i = 0; i < 12; i++) {
      const deg = i * 30;
      const a = ((deg - 90) * Math.PI) / 180;
      const x = cx + r * Math.cos(a);
      const y = cy + r * Math.sin(a);

      let label;
      let isSelected;
      if (clockState.mode === "hour") {
        const hVal = i === 0 ? 12 : i;
        label = String(hVal);
        isSelected = clockState.hour12 === hVal;
      } else {
        const mVal = i * 5;
        label = String(mVal).padStart(2, "0");
        isSelected = clockState.minute === mVal;
      }

      const txt = document.createElementNS("http://www.w3.org/2000/svg", "text");
      txt.setAttribute("x", x.toFixed(1));
      txt.setAttribute("y", (y + 4.5).toFixed(1));
      txt.setAttribute("text-anchor", "middle");
      txt.setAttribute("font-size", "12");
      txt.setAttribute("font-weight", "700");
      txt.setAttribute("font-family", "Segoe UI, Arial, sans-serif");
      txt.setAttribute("fill", isSelected ? "#ffffff" : "#111111");
      txt.textContent = label;
      numGroup.appendChild(txt);
    }
  }

  function openClockPicker(inputEl) {
    clockState.targetInput = inputEl;
    const parsed = parseTimeString(inputEl.value);
    clockState.hour12 = parsed.hour12;
    clockState.minute = parsed.minute;
    clockState.ampm = parsed.ampm;
    clockState.mode = "hour";
    renderClockDial();
    $("clockModal").classList.remove("hidden");
  }

  function closeClockPicker() {
    $("clockModal").classList.add("hidden");
    clockState.targetInput = null;
  }

  function handleClockPointer(ev) {
    const svg = $("clockSvg");
    const rect = svg.getBoundingClientRect();
    const x = ((ev.clientX - rect.left) / rect.width) * 220 - 110;
    const y = ((ev.clientY - rect.top) / rect.height) * 220 - 110;
    let deg = (Math.atan2(y, x) * 180) / Math.PI + 90;
    if (deg < 0) deg += 360;

    if (clockState.mode === "hour") {
      let h = Math.round(deg / 30) % 12;
      if (h === 0) h = 12;
      clockState.hour12 = h;
      clockState.mode = "minute";
    } else {
      let m = Math.round(deg / 6) % 60;
      clockState.minute = m;
    }
    renderClockDial();
  }

  let clockDragging = false;
  $("clockSvg").addEventListener("mousedown", (e) => {
    clockDragging = true;
    const svg = $("clockSvg");
    const rect = svg.getBoundingClientRect();
    const x = ((e.clientX - rect.left) / rect.width) * 220 - 110;
    const y = ((e.clientY - rect.top) / rect.height) * 220 - 110;
    let deg = (Math.atan2(y, x) * 180) / Math.PI + 90;
    if (deg < 0) deg += 360;
    if (clockState.mode === "hour") {
      let h = Math.round(deg / 30) % 12;
      if (h === 0) h = 12;
      clockState.hour12 = h;
      renderClockDial();
    } else {
      clockState.minute = Math.round(deg / 6) % 60;
      renderClockDial();
    }
  });
  window.addEventListener("mousemove", (e) => {
    if (!clockDragging) return;
    const svg = $("clockSvg");
    const rect = svg.getBoundingClientRect();
    const x = ((e.clientX - rect.left) / rect.width) * 220 - 110;
    const y = ((e.clientY - rect.top) / rect.height) * 220 - 110;
    let deg = (Math.atan2(y, x) * 180) / Math.PI + 90;
    if (deg < 0) deg += 360;
    if (clockState.mode === "hour") {
      let h = Math.round(deg / 30) % 12;
      if (h === 0) h = 12;
      clockState.hour12 = h;
    } else {
      clockState.minute = Math.round(deg / 6) % 60;
    }
    renderClockDial();
  });
  window.addEventListener("mouseup", () => {
    if (clockDragging) {
      clockDragging = false;
      if (clockState.mode === "hour") {
        clockState.mode = "minute";
        renderClockDial();
      }
    }
  });

  $("clkModeHour").addEventListener("click", () => {
    clockState.mode = "hour";
    renderClockDial();
  });
  $("clkModeMin").addEventListener("click", () => {
    clockState.mode = "minute";
    renderClockDial();
  });
  $("clkAm").addEventListener("click", () => {
    clockState.ampm = "AM";
    renderClockDial();
  });
  $("clkPm").addEventListener("click", () => {
    clockState.ampm = "PM";
    renderClockDial();
  });
  $("clkNow").addEventListener("click", () => {
    const now = parseTimeString(nowTime12h());
    clockState.hour12 = now.hour12;
    clockState.minute = now.minute;
    clockState.ampm = now.ampm;
    renderClockDial();
  });
  $("clkClear").addEventListener("click", () => {
    if (clockState.targetInput) {
      clockState.targetInput.value = "";
      if (clockState.targetInput.id === "jcTimeIn") {
        state.timeInManuallyEdited = true;
      }
    }
    closeClockPicker();
  });
  $("clkCancel").addEventListener("click", closeClockPicker);
  $("clkOk").addEventListener("click", () => {
    if (clockState.targetInput) {
      clockState.targetInput.value = formatTime12h(clockState.hour12, clockState.minute, clockState.ampm);
      if (clockState.targetInput.id === "jcTimeIn") {
        state.timeInManuallyEdited = true;
      }
    }
    closeClockPicker();
  });
  $("clockModal").addEventListener("click", (e) => {
    if (e.target === $("clockModal")) closeClockPicker();
  });

  document.querySelectorAll(".clock-input").forEach((inp) => {
    inp.addEventListener("click", () => openClockPicker(inp));
    inp.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        openClockPicker(inp);
      }
    });
  });

  // Fuel gauge needle visual update
  function updateFuelNeedle() {
    const val = $("jcFuelLevel").value;
    const angles = { "": [-12, 0], E: [-8, 8], "1/4": [-10, 4], "1/2": [-12, 0], "3/4": [-10, -4], F: [-8, -8] };
    const [dx, dy] = angles[val] || [-12, 0];
    $("fuelNeedle").setAttribute("x2", String(24 + dx));
    $("fuelNeedle").setAttribute("y2", String(17 + dy));
  }
  $("jcFuelLevel").addEventListener("change", updateFuelNeedle);

  // Tabs
  function switchTab(tabName) {
    document.querySelectorAll(".tab-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.tab === tabName);
    });
    document.querySelectorAll(".tab-panel").forEach((p) => {
      p.classList.toggle("active", p.id === `tab-${tabName}`);
    });
    if (tabName === "eod") {
      refreshStatus(false);
      loadTodayCards(false);
    } else if (tabName === "history") {
      loadHistoryCards();
    } else if (tabName === "quotation") {
      loadQuotationsList();
    }
  }

  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });

  // Status & Google Sheet Settings
  async function refreshGsheetConfigUi() {
    try {
      const cfg = await apiJson("/api/gsheet/config");
      $("gsheetUrlInput").value = cfg.webapp_url || "";
      $("btnGsheetSetup").classList.toggle("btn-connected", Boolean(cfg.connected));
      $("btnGsheetSetup").textContent = cfg.connected ? "Google Sheet (Live)" : "Google Sheet";
      if (cfg.connected) {
        $("gsheetConfigStatus").textContent = `Connected to ${cfg.sheet_name || "Google Sheet"}${cfg.last_sync_iso ? " (Last sync: " + cfg.last_sync_iso + ")" : ""}`;
        if (cfg.sheet_url) {
          $("gsheetOpenLink").href = cfg.sheet_url;
          $("gsheetOpenLink").classList.remove("hidden");
          if ($("topGsheetLink")) {
            $("topGsheetLink").href = cfg.sheet_url;
            $("topGsheetLink").classList.remove("hidden");
          }
        } else {
          $("gsheetOpenLink").classList.add("hidden");
        }
      } else {
        $("gsheetConfigStatus").textContent = "Using local Excel file";
        $("gsheetOpenLink").classList.add("hidden");
      }
    } catch (_) {}
  }

  async function refreshStatus(force = false, opts = {}) {
    try {
      const url = force ? "/api/status?refresh=true" : "/api/status";
      const s = await apiJson(url);
      if (!opts.preserveNextJno) {
        state.suggestedNextJno = s.suggested_next_j_no || "1";
        if ($("btnSuggestJno")) {
          $("btnSuggestJno").textContent = `Use Next (${state.suggestedNextJno})`;
        }
      }
      $("btnGsheetSetup").classList.toggle("btn-connected", Boolean(s.gsheet_connected));
      $("btnGsheetSetup").textContent = s.gsheet_connected ? "Google Sheet (Live)" : "Google Sheet";
      if ($("topGsheetLink") && s.sheet_url) {
        $("topGsheetLink").href = s.sheet_url;
      }
      if (s.error) {
        $("statusSummary").textContent = `Sheet Error: ${s.error}`;
      } else if (s.cache_loading) {
        state._wasCacheLoading = true;
        $("statusSummary").textContent = `Google Sheet: Connecting & loading history... | Today: ${s.today_total ?? 0} | Open: ${s.open_count}`;
        clearTimeout(state._outboxPollTimer);
        state._outboxPollTimer = setTimeout(() => {
          refreshStatus(false);
        }, 3000);
      } else {
        const label = s.gsheet_connected
          ? `Google Sheet: ${s.excel_path || "Connected"}`
          : (s.excel_path || "PCR_CUSTOMER_LIST_MERGED_SORTED.xlsx").split(/[\\/]/).pop();
        const pendingSuffix = s.outbox_pending > 0 ? ` | Sheet Syncing (${s.outbox_pending})...` : "";
        $("statusSummary").textContent = `${label} | ${Number(s.total_visits).toLocaleString()} visits | Today: ${s.today_total ?? 0} | Open: ${s.open_count}${pendingSuffix}`;
        if (state._wasCacheLoading) {
          state._wasCacheLoading = false;
          loadTodayCards(false);
        }
        if (s.outbox_pending > 0) {
          clearTimeout(state._outboxPollTimer);
          state._outboxPollTimer = setTimeout(() => refreshStatus(false), 2500);
        }
      }
    } catch (_) {
      $("statusSummary").textContent = "Status unavailable";
    }
  }

  $("btnGsheetSetup").addEventListener("click", async () => {
    $("gsheetSetupBar").classList.toggle("hidden");
    if (!$("gsheetSetupBar").classList.contains("hidden")) {
      await refreshGsheetConfigUi();
    }
  });

  $("btnGsheetClose").addEventListener("click", () => {
    $("gsheetSetupBar").classList.add("hidden");
  });

  $("btnCopyAppsScript").addEventListener("click", async () => {
    try {
      const res = await apiJson("/api/gsheet/script");
      try {
        await navigator.clipboard.writeText(res.script);
      } catch (_) {
        const ta = document.createElement("textarea");
        ta.value = res.script;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        ta.remove();
      }
      showToast("Copied Google Apps Script to clipboard.");
    } catch (err) {
      showToast(err.message, true);
    }
  });

  $("btnGsheetConnect").addEventListener("click", async () => {
    const url = $("gsheetUrlInput").value.trim();
    const token = $("gsheetTokenInput").value.trim();
    if (!url) {
      showToast("Paste your Google Apps Script Web App URL first.", true);
      $("gsheetUrlInput").focus();
      return;
    }
    $("btnGsheetConnect").disabled = true;
    $("btnGsheetConnect").textContent = "Connecting...";
    try {
      const res = await apiJson("/api/gsheet/config", {
        method: "POST",
        body: JSON.stringify({ webapp_url: url, token }),
      });
      await refreshGsheetConfigUi();
      await refreshStatus();
      await loadTodayCards();
      showToast(res.message || "Connected to Google Sheet.");
    } catch (err) {
      showToast(err.message, true);
    } finally {
      $("btnGsheetConnect").disabled = false;
      $("btnGsheetConnect").textContent = "Connect & Sync";
    }
  });

  $("btnGsheetDisconnect").addEventListener("click", async () => {
    try {
      const res = await apiJson("/api/gsheet/config", {
        method: "POST",
        body: JSON.stringify({ webapp_url: "", token: "" }),
      });
      $("gsheetUrlInput").value = "";
      $("gsheetTokenInput").value = "";
      await refreshGsheetConfigUi();
      await refreshStatus();
      await loadTodayCards();
      showToast(res.message || "Switched back to local Excel.");
    } catch (err) {
      showToast(err.message, true);
    }
  });

  $("btnSyncSheet").addEventListener("click", async () => {
    $("btnSyncSheet").disabled = true;
    $("btnSyncSheet").textContent = "Syncing...";
    try {
      const res = await apiJson("/api/gsheet/sync", { method: "POST" });
      await refreshGsheetConfigUi();
      await refreshStatus();
      await loadTodayCards();
      showToast(`Synced ${Number(res.total_visits || 0).toLocaleString()} visits from ${res.source_mode === "gsheet" ? "Google Sheet" : "local Excel"}.`);
    } catch (err) {
      showToast(err.message, true);
    } finally {
      $("btnSyncSheet").disabled = false;
      $("btnSyncSheet").textContent = "Sync Sheet";
    }
  });
  // Auto-calculate Avg Kms / Day
  function computeAvgKms(currentKmsStr, currentDateIso, ref) {
    if (!ref || ref.kms == null || !currentKmsStr) return "";
    const curKms = parseFloat(currentKmsStr);
    const prevKms = parseFloat(ref.kms);
    if (!Number.isFinite(curKms) || !Number.isFinite(prevKms) || curKms < prevKms) return "";
    if (!ref.date_iso || !currentDateIso) return "";
    const d1 = new Date(ref.date_iso);
    const d2 = new Date(currentDateIso);
    const days = Math.round((d2 - d1) / (1000 * 60 * 60 * 24));
    if (days <= 0) return "";
    return String(Math.round((curKms - prevKms) / days));
  }

  $("jcOdometer").addEventListener("input", () => {
    const avg = computeAvgKms($("jcOdometer").value, $("jcDate").value, state.lastVisitRef);
    if (avg) $("jcAvgKms").value = avg;
  });

  function updateKmsCoveredPreview() {
    if (state.eodKmsCoveredManuallyEdited) return;
    const cur = parseFloat($("eodOdometer").value);
    const fit = parseFloat($("eodOdoAtFitment").value);
    if (Number.isFinite(cur) && Number.isFinite(fit)) {
      const diff = cur - fit;
      $("eodKmsCovered").value = String(Number.isInteger(diff) ? diff : diff);
    }
  }

  $("eodKmsCovered").addEventListener("input", () => {
    state.eodKmsCoveredManuallyEdited = $("eodKmsCovered").value.trim() !== "";
  });

  $("eodOdometer").addEventListener("input", () => {
    const avg = computeAvgKms($("eodOdometer").value, $("eodDate").value, state.eodLastVisitRef);
    if (avg) state.eodComputedAvgKms = avg;
    updateKmsCoveredPreview();
  });

  $("eodOdoAtFitment").addEventListener("input", updateKmsCoveredPreview);

  // Checkboxes Select All
  const ITEM_KEYS = [
    "vehicle_document_book",
    "idol",
    "wheel_caps",
    "stereo_speaker",
    "floor_mats",
    "tool_kit",
    "air_freshner",
    "mobile_charger",
    "spare_wheel",
  ];

  $("chkAllItems").addEventListener("change", (e) => {
    const checked = e.target.checked;
    ITEM_KEYS.forEach((k) => {
      const box = document.querySelector(`input[data-chk="${k}"]`);
      if (box) box.checked = checked;
    });
  });

  function updateAllServicesCheck(chkAttr, allChkId) {
    const boxes = Array.from(document.querySelectorAll(`input[${chkAttr}]`));
    $(allChkId).checked = boxes.length > 0 && boxes.every((el) => el.checked);
  }

  function bindServiceSync(chkAttr, qtyAttr, allChkId) {
    document.querySelectorAll(`input[${chkAttr}]`).forEach((box) => {
      const key = box.getAttribute(chkAttr);
      const sel = document.querySelector(`select[${qtyAttr}="${key}"]`);
      box.addEventListener("change", () => {
        if (sel) {
          if (box.checked && Number(sel.value) === 0) {
            sel.value = "1";
          } else if (!box.checked) {
            sel.value = "0";
          }
        }
        updateAllServicesCheck(chkAttr, allChkId);
      });
      if (sel) {
        sel.addEventListener("change", () => {
          box.checked = Number(sel.value) > 0;
          updateAllServicesCheck(chkAttr, allChkId);
        });
      }
    });

    $(allChkId).addEventListener("change", (e) => {
      const checked = e.target.checked;
      document.querySelectorAll(`input[${chkAttr}]`).forEach((box) => {
        box.checked = checked;
        const key = box.getAttribute(chkAttr);
        const sel = document.querySelector(`select[${qtyAttr}="${key}"]`);
        if (sel) {
          if (checked && Number(sel.value) === 0) {
            sel.value = "1";
          } else if (!checked) {
            sel.value = "0";
          }
        }
      });
    });
  }

  function collectServicesMap(chkAttr, qtyAttr) {
    const services = {};
    document.querySelectorAll(`input[${chkAttr}]`).forEach((el) => {
      const key = el.getAttribute(chkAttr);
      const sel = document.querySelector(`select[${qtyAttr}="${key}"]`);
      const qty = sel ? Math.min(5, Math.max(0, parseInt(sel.value, 10) || 0)) : (el.checked ? 1 : 0);
      services[key] = el.checked ? Math.max(1, qty) : 0;
    });
    return services;
  }

  function populateServicesMap(servicesObj, chkAttr, qtyAttr, allChkId) {
    const srv = servicesObj || {};
    document.querySelectorAll(`input[${chkAttr}]`).forEach((el) => {
      const key = el.getAttribute(chkAttr);
      const raw = srv[key];
      const qty = typeof raw === "number"
        ? Math.min(5, Math.max(0, raw))
        : (raw ? 1 : 0);
      el.checked = qty > 0;
      const sel = document.querySelector(`select[${qtyAttr}="${key}"]`);
      if (sel) sel.value = String(qty);
    });
    updateAllServicesCheck(chkAttr, allChkId);
  }

  bindServiceSync("data-srv", "data-srv-qty", "chkAllServices");

  // Collect & Populate Job Card
  function collectJobCardPayload() {
    const checklist = {};
    document.querySelectorAll("input[data-chk]").forEach((el) => {
      checklist[el.dataset.chk] = el.checked;
    });

    const services = collectServicesMap("data-srv", "data-srv-qty");

    const tyre_details = {};
    document.querySelectorAll("#tyreDetailsBody tr[data-td-row]").forEach((tr) => {
      const rk = tr.dataset.tdRow;
      tyre_details[rk] = {};
      tr.querySelectorAll("input[data-td]").forEach((inp) => {
        tyre_details[rk][inp.dataset.td] = inp.value.trim();
      });
    });

    const wheel_balancing = {};
    document.querySelectorAll("#wheelBalancingRow input[data-wb]").forEach((inp) => {
      wheel_balancing[inp.dataset.wb] = inp.value.trim();
    });

    const wheel_alignment = {};
    document.querySelectorAll("#wheelAlignmentBody tr[data-wa-row]").forEach((tr) => {
      const rk = tr.dataset.waRow;
      wheel_alignment[rk] = {};
      tr.querySelectorAll("input[data-wa]").forEach((inp) => {
        wheel_alignment[rk][inp.dataset.wa] = inp.value.trim();
      });
    });

    return {
      id: state.currentJobCardId,
      j_no: normalizeJnoInput($("jcNo").value),
      date_iso: $("jcDate").value || todayIso(),
      time_in: $("jcTimeIn").value.trim(),
      time_out: $("jcTimeOut").value.trim(),
      name: $("jcName").value.trim(),
      address: $("jcAddress").value.trim(),
      email: $("jcEmail").value.trim(),
      mobile: normalizePhone($("jcMobile").value) || $("jcMobile").value.trim(),
      vehicle_make_model: $("jcVehicleMakeModel").value.trim(),
      regn_no: $("jcRegnNo").value.trim().toUpperCase(),
      odometer_reading: $("jcOdometer").value.trim(),
      avg_kms_day: $("jcAvgKms").value.trim(),
      tyres: $("jcTyres").value.trim(),
      fuel_level: $("jcFuelLevel").value,
      other_observations: $("jcOtherObs").value.trim(),
      checklist,
      services,
      internal: {
        tyre_details,
        wheel_balancing,
        wheel_alignment,
        remarks: $("jcRemarks").value.trim(),
        technician_name: $("jcTechName").value.trim(),
      },
      status: $("jcTimeOut").value.trim() ? "COMPLETED" : "OPEN",
    };
  }

  function updateJcSaveStatusText(card) {
    const el = $("jcSaveStatusText");
    if (!el) return;
    if (state.currentJobCardId) {
      const jnoText = card && card.j_no ? `J.No ${card.j_no}` : "Job ID pending EOD";
      el.textContent = `Saved in Today's List (#${state.currentJobCardId}, ${jnoText}) — saving again updates this card.`;
    } else {
      el.textContent = "New unsaved job card — fills into Today's EOD list when saved.";
    }
  }

  function populateJobCard(card, isExistingRecord = true) {
    state.timeInManuallyEdited = isExistingRecord;
    state.currentJobCardId = isExistingRecord && card.id ? card.id : null;
    $("jcNo").value = card.j_no || "2-";
    $("jcDate").value = card.date_iso || todayIso();
    $("jcTimeIn").value = card.time_in || (isExistingRecord ? "" : nowTime12h());
    $("jcTimeOut").value = card.time_out || "";
    $("jcName").value = card.name || "";
    $("jcAddress").value = card.address || "";
    $("jcEmail").value = card.email || "";
    $("jcMobile").value = card.mobile || "";
    $("jcVehicleMakeModel").value = card.vehicle_make_model || "";
    $("jcRegnNo").value = (card.regn_no || "").toUpperCase();
    $("jcOdometer").value = card.odometer_reading || "";
    $("jcAvgKms").value = card.avg_kms_day || "";
    $("jcTyres").value = card.tyres || "";
    $("jcFuelLevel").value = card.fuel_level || "";
    updateFuelNeedle();
    $("jcOtherObs").value = card.other_observations || "";

    const chk = card.checklist || {};
    document.querySelectorAll("input[data-chk]").forEach((el) => {
      el.checked = Boolean(chk[el.dataset.chk]);
    });
    $("chkAllItems").checked = ITEM_KEYS.every((k) => Boolean(chk[k]));

    populateServicesMap(card.services || {}, "data-srv", "data-srv-qty", "chkAllServices");

    const internal = card.internal || {};
    const td = internal.tyre_details || {};
    document.querySelectorAll("#tyreDetailsBody tr[data-td-row]").forEach((tr) => {
      const rowMap = td[tr.dataset.tdRow] || {};
      tr.querySelectorAll("input[data-td]").forEach((inp) => {
        inp.value = rowMap[inp.dataset.td] || "";
      });
    });

    const wb = internal.wheel_balancing || {};
    document.querySelectorAll("#wheelBalancingRow input[data-wb]").forEach((inp) => {
      inp.value = wb[inp.dataset.wb] || "";
    });

    const wa = internal.wheel_alignment || {};
    document.querySelectorAll("#wheelAlignmentBody tr[data-wa-row]").forEach((tr) => {
      const rowMap = wa[tr.dataset.waRow] || {};
      tr.querySelectorAll("input[data-wa]").forEach((inp) => {
        inp.value = rowMap[inp.dataset.wa] || "";
      });
    });

    $("jcRemarks").value = internal.remarks || "";
    $("jcTechName").value = internal.technician_name || "";
    updateJcSaveStatusText(card);
  }

  let activeLookupController = null;
  let activeLookupQuery = "";
  let activeLookupSeq = 0;
  let phoneDebounce = null;
  let regnDebounce = null;

  function clearJobCard({ scrollTop = false } = {}) {
    clearTimeout(phoneDebounce);
    clearTimeout(regnDebounce);
    if (activeLookupController) {
      activeLookupController.abort();
      activeLookupController = null;
      activeLookupQuery = "";
    }
    activeLookupSeq++;
    state.currentJobCardId = null;
    state.lastVisitRef = null;
    state.timeInManuallyEdited = false;
    $("jcLastKmsHint").textContent = "";
    populateJobCard(
      {
        j_no: "",
        date_iso: todayIso(),
        time_in: nowTime12h(),
        time_out: "",
        checklist: {},
        services: {},
        internal: {},
      },
      false
    );
    $("sidePhoneInput").value = "";
    $("sideLookupStatus").textContent = "Waiting for phone number or vehicle regn no.";
    $("vehicleOptionsBox").classList.add("hidden");
    $("vehicleOptionsList").innerHTML = "";
    $("visitsHistoryBox").classList.add("hidden");
    $("visitsTableBody").innerHTML = '<tr><td colspan="7" class="empty-cell">Select a vehicle above to view visits.</td></tr>';
    $("sideCreateNewBox").classList.add("hidden");
    state.lookupPhone = "";
    state.lookupRegn = "";
    state.lookupMode = "phone";
    state.lookupVisits = [];
    state.lookupVehicles = [];
    state.lookupEmail = "";
    if (scrollTop) {
      window.scrollTo({ top: 0, behavior: "smooth" });
      if ($("sidePhoneInput")) $("sidePhoneInput").focus({ preventScroll: true });
    }
  }

  function resetJobCardForSelection(fields = {}) {
    state.currentJobCardId = null;
    state.timeInManuallyEdited = false;
    populateJobCard(
      {
        j_no: "",
        date_iso: todayIso(),
        time_in: nowTime12h(),
        time_out: "",
        checklist: {},
        services: {},
        internal: {},
        ...fields,
      },
      false
    );
  }

  async function handleNewCard() {
    await refreshStatus();
    clearJobCard({ scrollTop: true });
    showToast("Ready for new job card.");
  }

  function scrollToJobCard(focusEl = null) {
    const target = $("jobcardSection") || $("printableJobCard");
    if (target && target.scrollIntoView) {
      target.scrollIntoView({ behavior: "smooth", block: "start" });
    }
    if (focusEl && typeof focusEl.focus === "function") {
      setTimeout(() => {
        try { focusEl.focus({ preventScroll: true }); } catch (_) { focusEl.focus(); }
      }, 220);
    }
  }

  $("btnNewCard").addEventListener("click", handleNewCard);
  $("btnNewCardBottom").addEventListener("click", handleNewCard);

  // Phone Lookup & Side Table
  function applyVehicleSelection(record, email) {
    resetJobCardForSelection({
      name: record.name || "",
      address: record.area || "",
      email: email || "",
      mobile: record.mobile || normalizePhone($("sidePhoneInput").value),
      vehicle_make_model: record.vehicle_full || "",
      regn_no: (record.regn_no || "").toUpperCase(),
    });

    const lastKms = record.last_kms !== undefined ? record.last_kms : record.kms;
    const lastDateIso = record.last_date_iso || record.date_iso || "";
    const lastDateDisplay = (lastDateIso ? formatSheetDate(lastDateIso) : "") || record.last_date_display || record.date_display || "";

    if (lastKms !== null && lastKms !== undefined && lastKms !== "") {
      state.lastVisitRef = { kms: lastKms, date_iso: lastDateIso, date_display: lastDateDisplay };
      $("jcLastKmsHint").textContent = `Last ODO: ${lastKms}${lastDateDisplay ? " (" + lastDateDisplay + ")" : ""}`;
    } else {
      state.lastVisitRef = null;
      $("jcLastKmsHint").textContent = "";
    }

    showToast(`Auto-filled ${record.vehicle_full || "vehicle"} (${record.regn_no || "no regn"})`);
  }

  function renderVisitsForVehicle(veh, visits, savedEmail) {
    const tbody = $("visitsTableBody");
    tbody.innerHTML = "";
    const matched = visits.filter(
      (v) => (v.regn_no || "") === (veh.regn_no || "") && (v.vehicle_full || "") === (veh.vehicle_full || "")
    );
    $("visitsHistoryTitle").textContent = `2. Individual Visits — ${veh.vehicle_full || "VEHICLE"}${veh.regn_no ? " (" + veh.regn_no + ")" : ""} (${matched.length})`;
    $("visitsHistoryBox").classList.remove("hidden");

    if (matched.length === 0) {
      tbody.innerHTML = '<tr><td colspan="7" class="empty-cell">No visits found for this vehicle.</td></tr>';
      return;
    }

    matched.forEach((v, idx) => {
      const tr = document.createElement("tr");
      tr.title = "Click visit to fill Job Card";
      tr.innerHTML = `
        <td>${idx + 1}</td>
        <td>${escapeHtml(v.date_display || "")}</td>
        <td>${escapeHtml(v.vehicle_full || "")}</td>
        <td>${escapeHtml(v.regn_no || "")}</td>
        <td>${escapeHtml(v.j_no || "")}</td>
        <td>${v.kms !== null && v.kms !== undefined ? escapeHtml(String(v.kms)) : ""}</td>
        <td>${escapeHtml(v.tyres || "")}</td>
      `;
      tr.addEventListener("click", () => {
        tbody.querySelectorAll("tr").forEach((r) => r.classList.remove("selected-visit-row"));
        tr.classList.add("selected-visit-row");
        applyVehicleSelection(v, savedEmail);
        scrollToJobCard($("jcOdometer"));
      });
      tbody.appendChild(tr);
    });
  }

  function parseLookupInput(rawInput) {
    const raw = String(rawInput || "").trim();
    const hasLetters = /[a-zA-Z]/.test(raw);
    const digits = raw.replace(/\D/g, "");
    const cleanReg = raw.toUpperCase().replace(/[^A-Z0-9]/g, "");
    if (!hasLetters && digits.length >= 7) {
      const phone = digits.length >= 10 ? digits.slice(-10) : digits;
      return { valid: true, mode: "phone", query: phone };
    }
    if (cleanReg.length >= 4 && (hasLetters || cleanReg.length <= 6)) {
      return { valid: true, mode: "regn", query: cleanReg };
    }
    return { valid: false, mode: hasLetters ? "regn" : "phone", query: raw };
  }

  async function runPhoneLookup(rawInput, { force = false, fromSide = false } = {}) {
    const parsed = parseLookupInput(rawInput);
    if (!parsed.valid) {
      if (activeLookupController) {
        activeLookupController.abort();
        activeLookupController = null;
        activeLookupQuery = "";
      }
      $("sideLookupStatus").textContent = "Enter at least 7 digits (phone) or 4 characters (vehicle regn no.).";
      $("vehicleOptionsBox").classList.add("hidden");
      $("visitsHistoryBox").classList.add("hidden");
      $("sideCreateNewBox").classList.add("hidden");
      $("visitsTableBody").innerHTML = '<tr><td colspan="7" class="empty-cell">Select a vehicle above to view visits.</td></tr>';
      return;
    }

    const query = parsed.query;
    if (!force && activeLookupController && activeLookupQuery === query) {
      return;
    }
    if (activeLookupController) {
      activeLookupController.abort();
    }
    const controller = new AbortController();
    activeLookupController = controller;
    activeLookupQuery = query;
    const seq = ++activeLookupSeq;

    $("sidePhoneInput").value = query;
    $("sideLookupStatus").textContent = `Searching for ${query}...`;
    $("btnSideSearch").disabled = true;
    $("btnSideSearch").textContent = "Searching...";
    $("visitsHistoryBox").classList.add("hidden");
    $("sideCreateNewBox").classList.add("hidden");

    try {
      const data = await apiJson(`/api/lookup/phone?q=${encodeURIComponent(query)}`, {
        signal: controller.signal,
      });
      if (seq !== activeLookupSeq) return;
      const visits = data.visits || [];
      const vehicles = data.vehicles || [];
      const savedEmail = data.email || "";
      const mode = data.mode || parsed.mode;

      state.lookupMode = mode;
      state.lookupPhone = mode === "phone" ? (data.phone || query) : (data.phone || "");
      state.lookupRegn = mode === "regn" ? (data.regn_no || query) : "";
      state.lookupVisits = visits;
      state.lookupVehicles = vehicles;
      state.lookupEmail = savedEmail;

      const vList = $("vehicleOptionsList");
      vList.innerHTML = "";
      $("visitsTableBody").innerHTML = '<tr><td colspan="7" class="empty-cell">Select a vehicle above to view visits.</td></tr>';

      if (visits.length === 0) {
        const label = mode === "regn" ? `vehicle ${query}` : `customer number ${query}`;
        $("sideLookupStatus").textContent = `New ${label} — no previous visits found. Continue in the Job Card below.`;
        $("vehicleOptionsBox").classList.add("hidden");
        $("visitsHistoryBox").classList.add("hidden");
        $("sideCreateNewPrompt").innerHTML = `No history found for <strong>${escapeHtml(query)}</strong>.`;
        $("btnSideCreateNew").textContent = "Go to Job Card";
        $("sideCreateNewBox").classList.remove("hidden");
        if (fromSide) {
          transferLookupToNewJobCard({ scroll: true });
        }
        return;
      }

      $("sideLookupStatus").textContent = `Found ${vehicles.length} vehicle(s) (${visits.length} visit(s)) for ${query}. Select a vehicle, then click a visit to fill the Job Card.`;

      if (vehicles.length > 0) {
        $("vehicleOptionsBox").classList.remove("hidden");
        vehicles.forEach((veh, vIdx) => {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "vehicle-option-btn";
          btn.innerHTML = `
            <span><strong>${escapeHtml(veh.vehicle_full || "VEHICLE")}</strong> | ${escapeHtml(veh.regn_no || "NO REGN")}<br />
            <span class="muted">${escapeHtml(veh.name || "")}${veh.mobile ? " | " + escapeHtml(veh.mobile) : ""}${veh.area ? " | " + escapeHtml(veh.area) : ""}</span></span>
            <span>${veh.visit_count} visit(s) &rarr;</span>
          `;
          btn.addEventListener("click", () => {
            vList.querySelectorAll(".vehicle-option-btn").forEach((b) => b.classList.remove("active"));
            btn.classList.add("active");
            renderVisitsForVehicle(veh, visits, savedEmail);
          });
          vList.appendChild(btn);

          // Automatically show visits when there is only 1 matching vehicle
          if (vehicles.length === 1 && vIdx === 0) {
            btn.classList.add("active");
            renderVisitsForVehicle(veh, visits, savedEmail);
          }
        });
      } else {
        $("vehicleOptionsBox").classList.add("hidden");
      }

      const newPromptTarget = mode === "regn" && state.lookupPhone ? state.lookupPhone : query;
      $("sideCreateNewPrompt").innerHTML = `New car / vehicle for <strong>${escapeHtml(newPromptTarget)}</strong>?`;
      $("btnSideCreateNew").textContent = "Create New Vehicle";
      $("sideCreateNewBox").classList.remove("hidden");
    } catch (err) {
      if (err && err.name === "AbortError") return;
      $("sideLookupStatus").textContent = `Lookup error: ${err.message}`;
    } finally {
      if (seq === activeLookupSeq) {
        activeLookupController = null;
        activeLookupQuery = "";
        $("btnSideSearch").disabled = false;
        $("btnSideSearch").textContent = "Search";
      }
    }
  }

  function transferLookupToNewJobCard({ scroll = true } = {}) {
    const parsed = parseLookupInput($("sidePhoneInput").value);
    const phone = state.lookupPhone || (parsed.mode === "phone" ? parsed.query : "");
    const regn = state.lookupRegn || (parsed.mode === "regn" ? parsed.query : "");
    if (!phone && !regn) {
      showToast("Enter a phone number or vehicle registration number first.", true);
      $("sidePhoneInput").focus();
      return;
    }
    state.lastVisitRef = null;
    $("jcLastKmsHint").textContent = "";

    const existingCustomer = state.lookupVehicles && state.lookupVehicles[0];
    resetJobCardForSelection({
      mobile: phone,
      regn_no: regn || "",
      name: existingCustomer && existingCustomer.name ? existingCustomer.name : "",
      address: existingCustomer && existingCustomer.area ? existingCustomer.area : "",
      email: existingCustomer && state.lookupEmail ? state.lookupEmail : "",
    });

    if (existingCustomer) {
      if (scroll) scrollToJobCard($("jcVehicleMakeModel"));
      else $("jcVehicleMakeModel").focus();
      showToast(`Loaded customer for ${phone || regn} — enter new vehicle details.`);
    } else if (regn) {
      if (scroll) scrollToJobCard($("jcName"));
      else $("jcName").focus();
      showToast(`Transferred ${regn} to Job Card — continue entering details.`);
    } else {
      if (scroll) scrollToJobCard($("jcName"));
      else $("jcName").focus();
      showToast(`Transferred ${phone} to Job Card — continue entering details.`);
    }
  }

  $("btnSideCreateNew").addEventListener("click", () => transferLookupToNewJobCard({ scroll: true }));

  $("jcMobile").addEventListener("input", () => {
    const norm = normalizePhone($("jcMobile").value);
    $("sidePhoneInput").value = norm;
    clearTimeout(phoneDebounce);
    if (norm.length === 10) {
      runPhoneLookup(norm);
    } else if (norm.length >= 7) {
      phoneDebounce = setTimeout(() => runPhoneLookup(norm), 350);
    }
  });

  $("jcMobile").addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      runPhoneLookup($("jcMobile").value);
    }
  });

  $("jcRegnNo").addEventListener("input", () => {
    const cleanReg = $("jcRegnNo").value.toUpperCase().replace(/[^A-Z0-9]/g, "");
    clearTimeout(regnDebounce);
    if (cleanReg.length >= 6) {
      regnDebounce = setTimeout(() => runPhoneLookup(cleanReg), 350);
    }
  });

  $("jcRegnNo").addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      runPhoneLookup($("jcRegnNo").value);
    }
  });

  $("btnSideSearch").addEventListener("click", () => runPhoneLookup($("sidePhoneInput").value, { fromSide: true }));
  $("sidePhoneInput").addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      runPhoneLookup($("sidePhoneInput").value, { fromSide: true });
    }
  });

  // Bottom-right Shared Action Progress Bar (Save Job Card, Save & Update Excel, Delete)
  let actionProgressTimer = null;
  let actionProgressHideTimer = null;

  function startActionProgress(labelText) {
    clearInterval(actionProgressTimer);
    clearTimeout(actionProgressHideTimer);
    $("toast").classList.add("hidden");
    const box = $("deleteProgressBox");
    const fill = $("deleteProgressFill");
    const pctEl = $("deleteProgressPct");
    const textEl = $("deleteProgressText");
    let pct = 22;
    textEl.textContent = labelText || "Working...";
    pctEl.textContent = `${pct}%`;
    fill.style.width = `${pct}%`;
    box.classList.remove("hidden");

    actionProgressTimer = setInterval(() => {
      if (pct < 76) {
        pct = Math.min(76, pct + 10);
      } else if (pct < 92) {
        pct = Math.min(92, pct + 2);
      }
      pctEl.textContent = `${pct}%`;
      fill.style.width = `${pct}%`;
    }, 140);
  }

  function finishActionProgress(success, doneLabel = "Done", onAfter = null) {
    clearInterval(actionProgressTimer);
    clearTimeout(actionProgressHideTimer);
    actionProgressTimer = null;
    const box = $("deleteProgressBox");
    const fill = $("deleteProgressFill");
    const pctEl = $("deleteProgressPct");
    const textEl = $("deleteProgressText");
    if (success) {
      textEl.textContent = doneLabel;
      pctEl.textContent = "100%";
      fill.style.width = "100%";
      actionProgressHideTimer = setTimeout(() => {
        box.classList.add("hidden");
        fill.style.width = "0%";
        if (typeof onAfter === "function") onAfter();
      }, 380);
    } else {
      box.classList.add("hidden");
      fill.style.width = "0%";
    }
  }

  // Save Job Card (allowed without Job ID / Odometer / No. of Tyres; appears in Today's EOD list)
  let saveInFlight = false;
  let saveInFlightPromise = null;
  async function saveCurrentJobCard({ clearAfter = true } = {}) {
    if (saveInFlight && saveInFlightPromise) return saveInFlightPromise;
    const payload = collectJobCardPayload();
    if (!payload.name && !payload.mobile && !payload.regn_no && !payload.vehicle_make_model) {
      showToast("Enter at least Customer Name, Contact No., or Vehicle details before saving.", true);
      $("jcName").focus();
      return false;
    }
    saveInFlight = true;
    const saveBtns = [$("btnSaveCard"), $("btnSaveCardBottom")].filter(Boolean);
    saveBtns.forEach((b) => { b.disabled = true; });
    startActionProgress("Saving Job Card...");
    let saveSucceeded = false;
    let toastMessage = "";
    saveInFlightPromise = (async () => {
      try {
        const res = await apiJson("/api/jobcards", {
          method: "POST",
          body: JSON.stringify(payload),
        });
        state.timeInManuallyEdited = true;
        state.currentJobCardId = res.jobcard.id;
        updateJcSaveStatusText(res.jobcard);
        const label = res.jobcard.regn_no || res.jobcard.name || `#${res.jobcard.id}`;
        toastMessage = `Saved Job Card (${label}) to Today's EOD List — cleared for next entry.`;
        saveSucceeded = true;
        if (clearAfter) {
          clearJobCard({ scrollTop: true });
        }
        Promise.all([refreshStatus(false), loadTodayCards(false)]).catch(() => {});
        return true;
      } catch (err) {
        finishActionProgress(false);
        showToast(err.message, true);
        return false;
      } finally {
        saveInFlight = false;
        saveInFlightPromise = null;
        saveBtns.forEach((b) => { b.disabled = false; });
        if (saveSucceeded) {
          finishActionProgress(true, "Saved", () => showToast(toastMessage));
        }
      }
    })();
    return saveInFlightPromise;
  }

  async function ensureSavedBeforeGenerate() {
    const payload = collectJobCardPayload();
    if (payload.name || payload.mobile || payload.regn_no || payload.vehicle_make_model) {
      await saveCurrentJobCard({ clearAfter: false });
    }
    return collectJobCardPayload();
  }

  async function printCurrentJobCard() {
    const payload = collectJobCardPayload();
    const hasData = Boolean(payload.name || payload.mobile || payload.regn_no || payload.vehicle_make_model);
    if (hasData) {
      const ok = await saveCurrentJobCard({ clearAfter: false });
      if (!ok) return;
    }
    let clearedAfterPrint = false;
    const finishPrintReset = () => {
      if (clearedAfterPrint) return;
      clearedAfterPrint = true;
      clearJobCard({ scrollTop: true });
    };
    window.addEventListener("afterprint", finishPrintReset, { once: true });
    window.print();
    setTimeout(finishPrintReset, 800);
  }

  $("btnSaveCard").addEventListener("click", () => saveCurrentJobCard({ clearAfter: true }));
  $("btnSaveCardBottom").addEventListener("click", () => saveCurrentJobCard({ clearAfter: true }));

  // Shared Export Helpers
  async function downloadBlobExport(url, payload, filename) {
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    if (!res.ok) {
      let msg = `Export failed (${res.status})`;
      try {
        const body = await res.json();
        msg = body.detail || msg;
      } catch (_) {}
      throw new Error(msg);
    }
    const blob = await res.blob();
    const link = document.createElement("a");
    const objUrl = URL.createObjectURL(blob);
    link.href = objUrl;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(objUrl), 2000);
  }

  function buildExcelTsvRow(payload) {
    const dStr = payload.date_iso || todayIso();
    const mm = String(payload.vehicle_make_model || "").trim().toUpperCase();
    let company = payload.company || "";
    let vehicle = payload.vehicle || "";
    if (!company && !vehicle && mm) {
      const sp = mm.split(/\s+/);
      company = sp[0] || "";
      vehicle = sp.slice(1).join(" ");
    }

    const cols = [
      "",
      formatSheetDate(dStr),
      payload.name,
      normalizePhone(payload.mobile),
      vehicle,
      (payload.regn_no || "").toUpperCase(),
      formatSheetDate(payload.vehicle_purchase_date),
      payload.current_tyre_size,
      payload.current_fitted_brand,
      formatSheetDate(payload.current_fitment_date),
      payload.odometer_at_fitment,
      payload.odometer_reading,
      "",
      formatSheetDate(payload.new_fitment_date),
      payload.new_tyre_size,
      payload.new_brand_fitted,
      payload.tyres,
      payload.j_no,
      company,
      payload.address,
    ].map(value => value ?? "");
    return cols.map((v) => String(v).replace(/\t|\r|\n/g, " ")).join("\t");
  }

  async function copyForExcel(payload) {
    const tsv = buildExcelTsvRow(payload);
    try {
      await navigator.clipboard.writeText(tsv);
    } catch (_) {
      const ta = document.createElement("textarea");
      ta.value = tsv;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      ta.remove();
    }
    showToast(`Copied Sheet1 Excel row for Job Card #${payload.j_no || "(blank)"} to clipboard.`);
  }

  $("btnPrintCard").addEventListener("click", printCurrentJobCard);
  $("btnPrintCardBottom").addEventListener("click", printCurrentJobCard);

  $("btnDownloadPdf").addEventListener("click", async () => {
    const payload = await ensureSavedBeforeGenerate();
    if (!payload.j_no) payload.j_no = state.suggestedNextJno || "jobcard";
    try {
      await downloadBlobExport("/api/export/pdf", payload, `JobCard_${payload.j_no}.pdf`);
      showToast(`Downloaded JobCard_${payload.j_no}.pdf — cleared for next entry.`);
      clearJobCard({ scrollTop: true });
    } catch (err) {
      showToast(err.message, true);
    }
  });

  $("btnCopyExcel").addEventListener("click", async () => {
    const payload = await ensureSavedBeforeGenerate();
    await copyForExcel(payload);
    clearJobCard({ scrollTop: true });
  });

  $("btnDownloadExcel").addEventListener("click", async () => {
    const payload = await ensureSavedBeforeGenerate();
    if (!payload.j_no) payload.j_no = state.suggestedNextJno || "jobcard";
    try {
      await downloadBlobExport("/api/export/excel", payload, `JobCard_${payload.j_no}.xlsx`);
      showToast(`Downloaded JobCard_${payload.j_no}.xlsx — cleared for next entry.`);
      clearJobCard({ scrollTop: true });
    } catch (err) {
      showToast(err.message, true);
    }
  });

  // EOD SECTION
  function collectEodPayload() {
    const base = state.eodLoadedCard || {};
    const internal = base.internal || {};
    const services = base.services ? { ...base.services } : {};
    const company = $("eodCompany").value.trim().toUpperCase();
    const vehicle = $("eodVehicle").value.trim().toUpperCase();
    const makeModel = [company, vehicle].filter(Boolean).join(" ");
    return {
      id: base.id ? base.id : null,
      excel_row: base.excel_row ? base.excel_row : null,
      j_no: normalizeJnoInput($("eodJno").value),
      date_iso: $("eodDate").value || todayIso(),
      time_in: base.time_in || "",
      time_out: base.time_out || nowTime12h(),
      name: $("eodName").value.trim(),
      address: $("eodAddress").value.trim(),
      email: base.email || "",
      mobile: normalizePhone($("eodMobile").value) || $("eodMobile").value.trim(),
      vehicle_make_model: makeModel,
      company,
      vehicle,
      regn_no: $("eodRegnNo").value.trim().toUpperCase(),
      odometer_reading: $("eodOdometer").value.trim(),
      avg_kms_day: state.eodComputedAvgKms || base.avg_kms_day || "",
      tyres: $("eodTyres").value.trim(),
      vehicle_purchase_date: $("eodVehPurchaseDate").value || "",
      current_tyre_size: $("eodCurTyreSize").value.trim().toUpperCase(),
      current_fitted_brand: $("eodCurBrand").value.trim().toUpperCase(),
      current_fitment_date: $("eodCurFitDate").value || "",
      odometer_at_fitment: $("eodOdoAtFitment").value.trim(),
      kms_covered: $("eodKmsCovered").value.trim(),
      new_fitment_date: $("eodNewFitDate").value || "",
      new_tyre_size: $("eodNewTyreSize").value.trim().toUpperCase(),
      new_brand_fitted: $("eodNewBrand").value.trim().toUpperCase(),
      services,
      technician_name: internal.technician_name || "",
      remarks: internal.remarks || "",
    };
  }

  function collectEodAsJobCardPayload() {
    const eod = collectEodPayload();
    const base = state.eodLoadedCard ? { ...state.eodLoadedCard } : {};
    const internal = { ...(base.internal || {}) };
    if (eod.technician_name) internal.technician_name = eod.technician_name;
    if (eod.remarks) internal.remarks = eod.remarks;

    return {
      id: base.id || null,
      j_no: eod.j_no || "",
      date_iso: eod.date_iso,
      time_in: eod.time_in,
      time_out: eod.time_out,
      name: eod.name,
      address: eod.address,
      email: eod.email,
      mobile: eod.mobile,
      vehicle_make_model: eod.vehicle_make_model || base.vehicle_make_model || "",
      company: eod.company || base.company || "",
      vehicle: eod.vehicle || base.vehicle || "",
      regn_no: eod.regn_no,
      odometer_reading: eod.odometer_reading,
      avg_kms_day: eod.avg_kms_day,
      tyres: eod.tyres,
      vehicle_purchase_date: eod.vehicle_purchase_date,
      current_tyre_size: eod.current_tyre_size,
      current_fitted_brand: eod.current_fitted_brand,
      current_fitment_date: eod.current_fitment_date,
      odometer_at_fitment: eod.odometer_at_fitment,
      kms_covered: eod.kms_covered,
      new_fitment_date: eod.new_fitment_date,
      new_tyre_size: eod.new_tyre_size,
      new_brand_fitted: eod.new_brand_fitted,
      fuel_level: base.fuel_level || "",
      other_observations: base.other_observations || "",
      checklist: base.checklist || {},
      services: eod.services,
      internal,
      status: base.status || (eod.j_no ? "COMPLETED" : "OPEN"),
    };
  }

  function renderSelectedSummary(card) {
    const isDone = card.status === "COMPLETED";
    $("eodSelectedSummary").innerHTML = `
      <div class="summary-top">
        <span>${escapeHtml(card.name || "Unnamed Customer")} — ${escapeHtml(card.regn_no || "NO REGN")}</span>
        <span class="badge ${isDone ? "completed" : ""}">${escapeHtml(card.status || "OPEN")}</span>
      </div>
      <div class="muted">
        ${escapeHtml(card.vehicle_make_model || "Vehicle not specified")}
        ${card.mobile ? " | " + escapeHtml(card.mobile) : ""}
      </div>
      <div class="muted">
        Date: ${escapeHtml(formatSheetDate(card.date_iso || ""))} | Time In: ${escapeHtml(card.time_in || "--")}
        ${card.excel_row ? " | Excel Row: " + escapeHtml(String(card.excel_row)) : ""}
      </div>
    `;
  }

  function populateEodForm(card, lastVisit = null) {
    state.eodLoadedCard = card;
    state.eodSelectedCardId = card.id || null;
    state.eodSelectedExcelKey = card.id ? null : `${card.excel_row || ""}:${card.sheet || ""}`;
    state.eodLastVisitRef = lastVisit
      ? { kms: lastVisit.kms, date_iso: lastVisit.date_iso, date_display: lastVisit.date_display }
      : null;

    $("eodEmptyState").classList.add("hidden");
    $("eodEditorBody").classList.remove("hidden");
    const canDelete = Boolean(card.id != null || card.excel_row != null);
    $("btnEodDelete").classList.toggle("hidden", !canDelete);
    $("btnEodDelete").textContent = card.excel_row != null ? "Delete Excel Listing" : "Delete";
    renderSelectedSummary(card);

    state.eodComputedAvgKms = card.avg_kms_day || "";
    state.eodKmsCoveredManuallyEdited = false;
    $("eodJno").value = card.j_no || "2-";
    $("eodDate").value = card.date_iso || todayIso();
    $("eodMobile").value = card.mobile || "";
    $("eodName").value = card.name || "";
    $("eodAddress").value = card.address || "";
    $("eodCompany").value = (card.company || "").toUpperCase();
    $("eodVehicle").value = (card.vehicle || (!card.company ? card.vehicle_make_model || "" : "")).toUpperCase();
    $("eodRegnNo").value = (card.regn_no || "").toUpperCase();
    $("eodOdometer").value = card.odometer_reading ?? "";
    $("eodTyres").value = card.tyres || "";
    $("eodVehPurchaseDate").value = card.vehicle_purchase_date || "";
    $("eodCurTyreSize").value = (card.current_tyre_size || "").toUpperCase();
    $("eodCurBrand").value = (card.current_fitted_brand || "").toUpperCase();
    $("eodCurFitDate").value = card.current_fitment_date || "";
    $("eodOdoAtFitment").value = card.odometer_at_fitment ?? "";
    $("eodKmsCovered").value = card.kms_covered ?? "";
    if ($("eodKmsCovered").value === "") {
      updateKmsCoveredPreview();
    }
    $("eodNewFitDate").value = card.new_fitment_date || "";
    $("eodNewTyreSize").value = (card.new_tyre_size || "").toUpperCase();
    $("eodNewBrand").value = (card.new_brand_fitted || "").toUpperCase();

    if (lastVisit && lastVisit.kms != null && lastVisit.kms !== "") {
      const prevDate = lastVisit.date_display || (lastVisit.date_iso ? formatSheetDate(lastVisit.date_iso) : "");
      $("eodLastKmsHint").textContent = `(Prev ODO: ${lastVisit.kms}${prevDate ? " on " + prevDate : ""})`;
    } else {
      $("eodLastKmsHint").textContent = "";
    }

    renderDailyCards();
    const panel = document.querySelector(".eod-update-panel");
    if (panel) panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  async function selectDailyRow(card) {
    if (card && card.id != null) {
      await selectDailyCard(card.id);
      return;
    }
    $("eodResultBanner").classList.add("hidden");
    let lastVisit = null;
    if (card.mobile) {
      try {
        const pRes = await apiJson(`/api/lookup/phone?q=${encodeURIComponent(card.mobile)}`);
        const visits = pRes.visits || [];
        const cardReg = String(card.regn_no || "").replace(/[^A-Za-z0-9]/g, "").toUpperCase();
        const cardJno = String(card.j_no || "").trim();
        const cardDate = String(card.date_iso || "").trim();
        lastVisit = visits.find((v) => {
          if (v.kms === null || v.kms === undefined || v.kms === "") return false;
          const vReg = String(v.regn_no || "").replace(/[^A-Za-z0-9]/g, "").toUpperCase();
          if (cardReg && vReg !== cardReg) return false;
          if (card.excel_row && v.sheet === "Sheet1" && Number(v.row_num) === Number(card.excel_row)) return false;
          const vJno = String(v.j_no || "").trim();
          if (cardJno && vJno === cardJno) return false;
          const vDate = String(v.date_iso || "").trim();
          if (cardDate && vDate && vDate > cardDate) return false;
          if (cardDate && vDate === cardDate && !cardJno) return false;
          return true;
        }) || null;
      } catch (_) {}
    }
    populateEodForm(card, lastVisit);
    $("eodLoadStatus").textContent = card.j_no
      ? `Loaded Excel listing (J.No #${card.j_no})`
      : `Loaded Excel Row #${card.excel_row || ""}`;
  }

  async function selectDailyCard(cardId) {
    $("eodLoadStatus").textContent = "Loading...";
    $("eodResultBanner").classList.add("hidden");
    try {
      const res = await apiJson(`/api/jobcards/${encodeURIComponent(cardId)}`);
      populateEodForm(res.jobcard, res.last_visit);
      $("eodLoadStatus").textContent = res.jobcard.j_no ? `Loaded J.No #${res.jobcard.j_no}` : `Loaded Card #${cardId}`;
      if (!res.jobcard.j_no) {
        const jnoEl = $("eodJno");
        jnoEl.focus();
        const len = jnoEl.value.length;
        if (jnoEl.setSelectionRange) jnoEl.setSelectionRange(len, len);
      } else if (!res.jobcard.odometer_reading) {
        $("eodOdometer").focus();
      }
    } catch (err) {
      $("eodLoadStatus").textContent = `Error: ${err.message}`;
      showToast(err.message, true);
    }
  }

  let deleteInFlight = false;
  let eodSubmitInFlight = false;

  async function deleteDailyCard(card) {
    if (deleteInFlight || !card || (card.id == null && card.excel_row == null)) return;
    const label = [card.name || "Unnamed", card.regn_no || ""].filter(Boolean).join(" - ");
    const isExcel = card.excel_row != null;
    const confirmMsg = isExcel
      ? `Delete this saved Excel listing (${label}, ${card.sheet || "Sheet1"} row #${card.excel_row})? A backup will be saved in /backups before removing it from Excel.`
      : `Delete job card (${label}) from the saved list?`;
    if (!window.confirm(confirmMsg)) {
      return;
    }
    deleteInFlight = true;
    $("btnEodDelete").disabled = true;
    document.querySelectorAll(".act-eod-del, .act-hist-del").forEach((b) => { b.disabled = true; });
    startActionProgress(isExcel ? `Deleting ${card.j_no || card.regn_no || "listing"} from Sheet...` : "Deleting job card...");
    let deleteSucceeded = false;
    let toastMessage = "";
    try {
      if (isExcel) {
        const res = await apiJson("/api/excel/delete", {
          method: "POST",
          body: JSON.stringify({
            row_num: card.excel_row,
            sheet: card.sheet || "Sheet1",
            regn_no: card.regn_no || "",
            j_no: card.j_no || "",
            date_iso: card.date_iso || "",
            card_id: card.id != null ? card.id : null,
          }),
        });
        toastMessage = res.message || `Deleted row #${card.excel_row}.`;
      } else {
        await apiJson(`/api/jobcards/${encodeURIComponent(card.id)}`, { method: "DELETE" });
        toastMessage = `Deleted job card (${label}).`;
      }

      const wasSelected = card.id != null
        ? state.eodSelectedCardId === card.id
        : state.eodSelectedExcelKey === `${card.excel_row || ""}:${card.sheet || ""}`;
      if (wasSelected) {
        state.eodLoadedCard = null;
        state.eodSelectedCardId = null;
        state.eodSelectedExcelKey = null;
        state.eodLastVisitRef = null;
        $("eodEditorBody").classList.add("hidden");
        $("eodEmptyState").classList.remove("hidden");
        $("eodLoadStatus").textContent = "";
        $("eodResultBanner").classList.add("hidden");
      }
      if (card.id != null && state.currentJobCardId === card.id) {
        state.currentJobCardId = null;
        updateJcSaveStatusText(null);
      }
      await Promise.all([refreshStatus(), loadTodayCards(), loadHistoryCards()]);
      deleteSucceeded = true;
    } catch (err) {
      finishActionProgress(false);
      showToast(err.message, true);
    } finally {
      deleteInFlight = false;
      $("btnEodDelete").disabled = false;
      document.querySelectorAll(".act-eod-del, .act-hist-del").forEach((b) => { b.disabled = false; });
      if (deleteSucceeded) {
        finishActionProgress(true, "Deleted", () => showToast(toastMessage));
      }
    }
  }

  let fetchingNextJno = false;
  $("btnSuggestJno").addEventListener("click", async () => {
    if (fetchingNextJno) return;
    fetchingNextJno = true;
    const btn = $("btnSuggestJno");
    btn.disabled = true;
    btn.textContent = "Fetching...";
    try {
      const res = await apiJson("/api/next-jno");
      const nextJno = res.next_j_no || state.suggestedNextJno || "1";
      state.suggestedNextJno = nextJno;
      $("eodJno").value = nextJno;
      const lastLabel = res.last_j_no ? ` (last in sheet: ${res.last_j_no})` : "";
      if (res.apps_script_outdated) {
        $("eodLoadStatus").textContent = `Next Job ID: ${nextJno}${lastLabel} — Redeploy Apps Script (New version) for <1s speed`;
        showToast(`Fetched ${nextJno}${lastLabel}. Redeploy Apps Script (New version) in Google Sheet for fast <1s fetch.`);
      } else {
        $("eodLoadStatus").textContent = `Next Job ID: ${nextJno}${lastLabel}`;
        showToast(`Fetched next Job ID ${nextJno} from sheet${lastLabel}.`);
      }
      refreshStatus(false, { preserveNextJno: true });
      loadTodayCards(false);
      $("eodOdometer").focus();
    } catch (err) {
      showToast(err.message || "Could not fetch next Job ID from sheet.", true);
      $("eodJno").value = state.suggestedNextJno;
    } finally {
      fetchingNextJno = false;
      btn.disabled = false;
      btn.textContent = `Use Next (${state.suggestedNextJno})`;
    }
  });

  $("btnEodSubmit").addEventListener("click", async () => {
    if (eodSubmitInFlight) return;
    const payload = collectEodPayload();
    if (!payload.j_no) {
      showToast("Enter Job ID (J.NO) after 2- before updating Excel.", true);
      const jnoEl = $("eodJno");
      jnoEl.focus();
      const len = jnoEl.value.length;
      if (jnoEl.setSelectionRange) jnoEl.setSelectionRange(len, len);
      return;
    }
    const banner = $("eodResultBanner");
    banner.classList.add("hidden");
    banner.classList.remove("error");

    eodSubmitInFlight = true;
    $("btnEodSubmit").disabled = true;
    $("btnEodSubmit").textContent = "Updating...";
    startActionProgress(`Saving & updating ${payload.j_no}...`);
    let eodSucceeded = false;
    try {
      const res = await apiJson("/api/eod", {
        method: "POST",
        body: JSON.stringify(payload),
      });
      banner.textContent = res.message;
      banner.classList.remove("hidden");
      state.eodLoadedCard = res.jobcard;
      state.eodSelectedCardId = res.jobcard.id;
      if (state.eodFilter === "OPEN") {
        state.eodFilter = "ALL";
        document.querySelectorAll(".eod-filter-btn").forEach((b) => {
          b.classList.toggle("active", b.dataset.eodFilter === "ALL");
        });
      }
      if ($("eodListDate").value && res.jobcard.date_iso && $("eodListDate").value !== res.jobcard.date_iso) {
        $("eodListDate").value = "";
        updateEodDateButtons();
      }
      renderSelectedSummary(res.jobcard);
      await Promise.all([refreshStatus(false), loadTodayCards(false)]);
      eodSucceeded = true;
    } catch (err) {
      finishActionProgress(false);
      banner.textContent = err.message;
      banner.classList.add("error");
      banner.classList.remove("hidden");
      showToast(err.message, true);
    } finally {
      eodSubmitInFlight = false;
      $("btnEodSubmit").disabled = false;
      $("btnEodSubmit").textContent = "Save & Update Excel";
      if (eodSucceeded) {
        finishActionProgress(true, "Updated", () => showToast("Excel updated successfully."));
      }
    }
  });

  $("btnEodDelete").addEventListener("click", () => {
    if (state.eodLoadedCard) {
      deleteDailyCard(state.eodLoadedCard);
    }
  });

  function renderDailyCards() {
    const tbody = $("eodDailyTableBody");
    const items = state.eodDailyCards || [];
    $("eodDailyCount").textContent = String(items.length);

    const q = ($("eodListSearch").value || "").trim().toLowerCase();
    const filtered = items.filter((c) => {
      if (state.eodFilter !== "ALL" && c.status !== state.eodFilter) return false;
      if (!q) return true;
      const hay = `${c.name || ""} ${c.mobile || ""} ${c.regn_no || ""} ${c.vehicle_make_model || ""} ${c.j_no || ""}`.toLowerCase();
      return hay.includes(q);
    });

    tbody.innerHTML = "";
    if (filtered.length === 0) {
      const msg = items.length === 0
        ? "No job cards saved for this date yet. Save a Job Card on the first tab to see it here."
        : "No job cards match the current filter.";
      tbody.innerHTML = `<tr><td colspan="8" class="empty-cell">${msg}</td></tr>`;
      return;
    }

    filtered.forEach((c, idx) => {
      const tr = document.createElement("tr");
      const isDone = c.status === "COMPLETED";
      const isSelected = c.id != null
        ? state.eodSelectedCardId === c.id
        : state.eodSelectedExcelKey === `${c.excel_row || ""}:${c.sheet || ""}`;
      if (isSelected) {
        tr.classList.add("eod-row-selected");
      }
      const srNo = c.sr_no || (c.excel_row ? String(c.excel_row - 2) : String(idx + 1));
      const jnoHtml = c.j_no
        ? `<div class="cell-main">${escapeHtml(c.j_no)}</div>`
        : '<span class="pending-pill">Pending</span>';
      const actionHtml = c.excel_row != null
        ? `<button type="button" class="btn btn-xs btn-danger act-eod-del">Delete Excel</button><span class="cell-sub">Row #${escapeHtml(String(c.excel_row))}</span>`
        : (c.id != null
          ? '<button type="button" class="btn btn-xs btn-danger act-eod-del">Delete</button>'
          : "");

      let kmsCovDisplay = c.kms_covered;
      if ((kmsCovDisplay === "" || kmsCovDisplay == null) && c.odometer_reading !== "" && c.odometer_at_fitment !== "" && c.odometer_at_fitment != null) {
        const diff = parseFloat(c.odometer_reading) - parseFloat(c.odometer_at_fitment);
        if (Number.isFinite(diff)) kmsCovDisplay = String(diff);
      }

      const vehicleTitle = [c.company, c.vehicle].filter(Boolean).join(" ") || c.vehicle_make_model || "—";
      const curTyre = [c.current_tyre_size, c.current_fitted_brand].filter(Boolean).join(" · ");
      const newTyre = [c.new_tyre_size, c.new_brand_fitted].filter(Boolean).join(" · ");

      tr.innerHTML = `
        <td>
          <div class="cell-main">#${escapeHtml(srNo)}</div>
          <div class="cell-sub">${escapeHtml(formatSheetDate(c.date_iso || ""))}</div>
          ${c.time_in ? `<div class="cell-sub">In: ${escapeHtml(c.time_in)}</div>` : ""}
        </td>
        <td>
          <div class="cell-main">${escapeHtml(c.name || "Unnamed")}</div>
          ${c.mobile ? `<div class="cell-sub">${escapeHtml(c.mobile)}</div>` : ""}
          ${c.address ? `<div class="cell-sub">${escapeHtml(c.address)}</div>` : ""}
        </td>
        <td>
          <div class="cell-main">${escapeHtml(vehicleTitle)}</div>
          ${c.regn_no ? `<div><span class="regn-pill">${escapeHtml(c.regn_no)}</span></div>` : ""}
          ${c.vehicle_purchase_date ? `<div class="cell-sub">Bought: ${escapeHtml(formatSheetDate(c.vehicle_purchase_date))}</div>` : ""}
        </td>
        <td>${jnoHtml}</td>
        <td>
          <div class="cell-main">${c.odometer_reading ? escapeHtml(c.odometer_reading) : '<span class="muted">—</span>'}</div>
          ${c.odometer_at_fitment !== "" && c.odometer_at_fitment != null ? `<div class="cell-sub">Fitment: ${escapeHtml(String(c.odometer_at_fitment))}</div>` : ""}
          ${kmsCovDisplay !== "" && kmsCovDisplay != null ? `<div class="cell-sub">Covered: ${escapeHtml(String(kmsCovDisplay))} km</div>` : ""}
        </td>
        <td>
          <div class="cell-main">${curTyre ? escapeHtml(curTyre) : '<span class="muted">—</span>'}</div>
          ${c.current_fitment_date ? `<div class="cell-sub">Date: ${escapeHtml(formatSheetDate(c.current_fitment_date))}</div>` : ""}
        </td>
        <td>
          ${newTyre ? `<div class="cell-main">${escapeHtml(newTyre)}</div>` : (c.tyres ? "" : '<div class="muted">—</div>')}
          ${c.tyres ? `<div><span class="tyre-qty-pill">Tyres: ${escapeHtml(c.tyres)}</span></div>` : ""}
          ${c.new_fitment_date ? `<div class="cell-sub">Date: ${escapeHtml(formatSheetDate(c.new_fitment_date))}</div>` : ""}
        </td>
        <td>
          <div class="eod-status-stack">
            <span class="badge ${isDone ? "completed" : ""}">${isDone ? "EXCEL UPDATED" : "PENDING"}</span>
            ${actionHtml}
          </div>
        </td>
      `;
      const delBtn = tr.querySelector(".act-eod-del");
      if (delBtn) {
        delBtn.addEventListener("click", (ev) => {
          ev.stopPropagation();
          deleteDailyCard(c);
        });
      }
      tr.addEventListener("click", () => selectDailyRow(c));
      tbody.appendChild(tr);
    });
  }

  function updateEodDateButtons() {
    const val = $("eodListDate").value;
    $("btnEodAllDates").classList.toggle("active", !val);
    $("btnEodToday").classList.toggle("active", val === todayIso());
  }

  async function loadTodayCards(forceRefresh = false) {
    const tbody = $("eodDailyTableBody");
    const dateIso = $("eodListDate").value || "";
    updateEodDateButtons();
    try {
      const refreshParam = forceRefresh ? "&refresh=true" : "";
      const res = await apiJson(`/api/jobcards?status=ALL&date_iso=${encodeURIComponent(dateIso)}&include_excel=true${refreshParam}&limit=1000`);
      state.eodDailyCards = res.items || [];
      renderDailyCards();
    } catch (err) {
      tbody.innerHTML = `<tr><td colspan="8" class="empty-cell">${escapeHtml(err.message)}</td></tr>`;
    }
  }

  document.querySelectorAll(".eod-filter-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".eod-filter-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.eodFilter = btn.dataset.eodFilter;
      renderDailyCards();
    });
  });

  $("eodListDate").addEventListener("change", () => loadTodayCards(false));
  $("btnEodAllDates").addEventListener("click", () => {
    $("eodListDate").value = "";
    loadTodayCards(false);
  });
  $("btnEodToday").addEventListener("click", () => {
    $("eodListDate").value = todayIso();
    loadTodayCards(false);
  });
  $("eodListSearch").addEventListener("input", renderDailyCards);
  $("btnRefreshOpen").addEventListener("click", async () => {
    await Promise.all([refreshStatus(true), loadTodayCards(true)]);
    showToast("Refreshed from live sheet.");
  });

  // Saved Cards Tab
  document.querySelectorAll(".filter-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".filter-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.historyFilter = btn.dataset.filter;
      loadHistoryCards();
    });
  });

  $("btnRefreshHistory").addEventListener("click", loadHistoryCards);

  async function loadHistoryCards() {
    const tbody = $("historyTableBody");
    try {
      const res = await apiJson(`/api/jobcards?status=${encodeURIComponent(state.historyFilter)}&limit=100`);
      const items = res.items || [];
      tbody.innerHTML = "";
      if (items.length === 0) {
        tbody.innerHTML = '<tr><td colspan="10" class="empty-cell">No job cards match this filter.</td></tr>';
        return;
      }
      items.forEach((c) => {
        const tr = document.createElement("tr");
        const jnoDisplay = c.j_no ? `<strong>${escapeHtml(c.j_no)}</strong>` : '<span class="pending-pill">Pending</span>';
        tr.innerHTML = `
          <td>${jnoDisplay}</td>
          <td>${escapeHtml(formatSheetDate(c.date_iso || ""))}</td>
          <td>${escapeHtml(c.time_in || "--")} / ${escapeHtml(c.time_out || "--")}</td>
          <td>${escapeHtml(c.name || "")}</td>
          <td>${escapeHtml(c.mobile || "")}</td>
          <td>${escapeHtml(c.vehicle_make_model || "")}</td>
          <td>${escapeHtml(c.regn_no || "")}</td>
          <td>${escapeHtml(c.odometer_reading || "")}</td>
          <td><span class="badge ${c.status === "COMPLETED" ? "completed" : ""}">${escapeHtml(c.status)}</span></td>
          <td>
            <button type="button" class="btn btn-xs act-jc">Job Card</button>
            <button type="button" class="btn btn-xs act-eod">EOD</button>
            <button type="button" class="btn btn-xs act-pdf">PDF</button>
            <button type="button" class="btn btn-xs act-copy">Copy Excel</button>
            <button type="button" class="btn btn-xs btn-danger act-hist-del">${c.excel_row != null ? "Delete Excel" : "Delete"}</button>
          </td>
        `;
        tr.querySelector(".act-jc").addEventListener("click", () => {
          populateJobCard(c, true);
          switchTab("jobcard");
          if (c.mobile) runPhoneLookup(c.mobile);
        });
        tr.querySelector(".act-eod").addEventListener("click", () => {
          if (c.date_iso) $("eodListDate").value = c.date_iso;
          switchTab("eod");
          if (c.id) {
            selectDailyCard(c.id);
          } else {
            populateEodForm(c);
          }
        });
        tr.querySelector(".act-pdf").addEventListener("click", async () => {
          try {
            await downloadBlobExport("/api/export/pdf", c, `JobCard_${c.j_no || c.id || "card"}.pdf`);
          } catch (err) {
            showToast(err.message, true);
          }
        });
        tr.querySelector(".act-copy").addEventListener("click", () => copyForExcel(c));
        tr.querySelector(".act-hist-del").addEventListener("click", (ev) => {
          ev.stopPropagation();
          deleteDailyCard(c);
        });
        tbody.appendChild(tr);
      });
    } catch (err) {
      tbody.innerHTML = `<tr><td colspan="10" class="empty-cell">${escapeHtml(err.message)}</td></tr>`;
    }
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  // Keep DATE and TIME IN synced automatically to live clock on unsaved new cards
  function syncLiveClockOnNewCard(forceNow = false) {
    if (forceNow || (!state.timeInManuallyEdited && state.currentJobCardId === null)) {
      const nowStr = nowTime12h();
      $("jcDate").value = todayIso();
      $("jcTimeIn").value = nowStr;
      if (forceNow) {
        state.timeInManuallyEdited = false;
      }
      return nowStr;
    }
    return $("jcTimeIn").value;
  }

  if ($("btnRefreshTime")) {
    $("btnRefreshTime").addEventListener("click", () => {
      window.location.reload();
    });
  }

  function scheduleMinuteClockTick() {
    const now = new Date();
    const delayMs = Math.max(250, (60 - now.getSeconds()) * 1000 - now.getMilliseconds() + 40);
    setTimeout(() => {
      syncLiveClockOnNewCard(false);
      scheduleMinuteClockTick();
    }, delayMs);
  }

  scheduleMinuteClockTick();
  setInterval(() => syncLiveClockOnNewCard(false), 15000);
  window.addEventListener("focus", () => syncLiveClockOnNewCard(false));
  window.addEventListener("pageshow", () => syncLiveClockOnNewCard(false));
  document.addEventListener("visibilitychange", () => {
    if (!document.hidden) syncLiveClockOnNewCard(false);
  });

  // ================= QUOTATION TAB =================
  const _ONES = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen",
  ];
  const _TENS = ["", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"];

  function twoDigitsWords(n) {
    if (n < 20) return _ONES[n];
    return (_TENS[Math.floor(n / 10)] + (n % 10 ? " " + _ONES[n % 10] : "")).trim();
  }

  function threeDigitsWords(n) {
    if (n < 100) return twoDigitsWords(n);
    const rem = n % 100;
    const head = `${_ONES[Math.floor(n / 100)]} Hundred`;
    return rem ? `${head} ${twoDigitsWords(rem)}`.trim() : head;
  }

  function numberToIndianWords(amount) {
    const totalPaise = Math.round(Math.abs(Number(amount || 0)) * 100);
    let rupees = Math.floor(totalPaise / 100);
    const paise = totalPaise % 100;
    let rupeeWords = "";
    if (rupees === 0) {
      rupeeWords = "Zero";
    } else {
      const parts = [];
      const crore = Math.floor(rupees / 10000000);
      rupees %= 10000000;
      const lakh = Math.floor(rupees / 100000);
      rupees %= 100000;
      const thousand = Math.floor(rupees / 1000);
      const rest = rupees % 1000;
      if (crore) parts.push(`${threeDigitsWords(crore)} Crore`);
      if (lakh) parts.push(`${twoDigitsWords(lakh)} Lakh`);
      if (thousand) parts.push(`${twoDigitsWords(thousand)} Thousand`);
      if (rest) parts.push(threeDigitsWords(rest));
      rupeeWords = parts.join(" ");
    }
    const paiseWords = paise === 0 ? "No Paise" : `${twoDigitsWords(paise)} Paise`;
    return `${rupeeWords} Rupees and ${paiseWords}`;
  }

  function groupIndianInt(absIntStr) {
    if (absIntStr.length <= 3) return absIntStr;
    const last3 = absIntStr.slice(-3);
    let rest = absIntStr.slice(0, -3);
    const groups = [];
    while (rest.length > 2) {
      groups.unshift(rest.slice(-2));
      rest = rest.slice(0, -2);
    }
    if (rest) groups.unshift(rest);
    return `${groups.join(",")},${last3}`;
  }

  function formatIndianNumber(val, decimals = 0) {
    const num = Number(val || 0);
    let neg = num < 0;
    if (decimals > 0) {
      const rounded = Math.round(Math.abs(num) * 10 ** decimals) / 10 ** decimals;
      if (rounded === 0) neg = false;
      const [intPart, decPart] = rounded.toFixed(decimals).split(".");
      const out = `${groupIndianInt(intPart)}.${decPart}`;
      return neg ? `-${out}` : out;
    }
    const n = Math.round(num);
    const out = groupIndianInt(String(Math.abs(n)));
    return n < 0 ? `-${out}` : out;
  }

  function formatIndianDecimal(val) {
    return formatIndianNumber(val, 2);
  }

  function formatQuotDateDisplay(dateStr) {
    const m = String(dateStr || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : (dateStr || "");
  }

  function formatQuotVariant(variant, qty) {
    const v = String(variant || "").trim().toUpperCase();
    if (!v) return "";
    const plural = Number(qty || 0) > 1;
    if (v === "TYRE" || v === "TYRES") return plural ? "(TYRES)" : "(TYRE)";
    if (v === "TYRE+TUBE" || v === "TYRES+TUBES") return plural ? "(TYRES+TUBES)" : "(TYRE+TUBE)";
    if (v === "TYRE+TUBE+FLAP" || v === "TYRES+TUBES+FLAPS") {
      return plural ? "(TYRES+TUBES+FLAPS)" : "(TYRE+TUBE+FLAP)";
    }
    return `(${v})`;
  }

  let currentQuotationId = null;

  function reindexQuotationRows() {
    const cards = Array.from(document.querySelectorAll("#quotItemsForm .quot-item-card"));
    cards.forEach((card, idx) => {
      card.dataset.qIdx = String(idx);
      const badge = card.querySelector(".quot-item-badge");
      if (badge) badge.textContent = String(idx + 1);
      const rem = card.querySelector(".q-remove-btn");
      if (rem) rem.classList.toggle("hidden", cards.length <= 1 && idx === 0);
    });
    if ($("btnQuotAddItem")) {
      $("btnQuotAddItem").classList.toggle("hidden", cards.length >= 6);
    }
  }

  function addQuotationItemRow(initial = null) {
    const container = $("quotItemsForm");
    if (!container) return null;
    const count = container.querySelectorAll(".quot-item-card").length;
    if (count >= 6) return null;

    const card = document.createElement("div");
    card.className = "quot-item-card";
    card.innerHTML = `
      <div class="quot-item-row-top">
        <span class="quot-item-badge">${count + 1}</span>
        <input type="text" class="uppercase-input q-desc" placeholder="Product Description (e.g. 10.00-20 SUPERMILER 99)" />
        <select class="q-variant" title="Included items">
          <option value="TYRE">Tyre</option>
          <option value="TYRE+TUBE">Tyre + Tube</option>
          <option value="TYRE+TUBE+FLAP">Tyre + Tube + Flap</option>
        </select>
        <button type="button" class="q-remove-btn" title="Remove item">&times;</button>
      </div>
      <div class="quot-item-row-nums">
        <div class="quot-mini-field">
          <label>Qty</label>
          <input type="text" inputmode="numeric" class="q-qty" value="1" placeholder="1" autocomplete="off" />
        </div>
        <div class="quot-mini-field">
          <label>Rate (Incl. GST)</label>
          <input type="text" inputmode="decimal" class="q-rate-incl" placeholder="e.g. 18900" autocomplete="off" />
        </div>
        <div class="quot-mini-field">
          <label>GST %</label>
          <select class="q-gst-pct" title="GST %">
            <option value="18">18%</option>
            <option value="5">5%</option>
          </select>
        </div>
      </div>
      <div class="quot-item-calc muted"></div>
    `;
    if (initial) {
      card.querySelector(".q-desc").value = initial.description || "";
      card.querySelector(".q-variant").value = initial.variant || "TYRE";
      card.querySelector(".q-qty").value = initial.qty != null ? (initial.qty > 0 ? String(initial.qty) : "") : "1";
      card.querySelector(".q-rate-incl").value = initial.rate_incl_gst ? String(initial.rate_incl_gst) : "";
      const gstVal = Number(initial.gst_pct) === 5 ? "5" : "18";
      card.querySelector(".q-gst-pct").value = gstVal;
    } else if (count === 0) {
      card.querySelector(".q-variant").value = "TYRE";
    }

    card.querySelectorAll("input, select").forEach((el) => {
      el.addEventListener("input", renderQuotationPreview);
      el.addEventListener("change", renderQuotationPreview);
    });
    card.querySelector(".q-remove-btn").addEventListener("click", () => {
      card.remove();
      reindexQuotationRows();
      renderQuotationPreview();
    });

    container.appendChild(card);
    reindexQuotationRows();
    return card;
  }

  function collectQuotationForm() {
    const rawItems = [];
    const computedItems = [];
    let subtotalAmount = 0;
    let sgstTotal = 0;
    let cgstTotal = 0;
    let expectedInclSum = 0;

    document.querySelectorAll("#quotItemsForm .quot-item-card").forEach((card) => {
      const desc = card.querySelector(".q-desc").value.trim().toUpperCase();
      const variant = card.querySelector(".q-variant").value;
      const qtyRaw = parseFloat(card.querySelector(".q-qty").value);
      const rateInclRaw = parseFloat(card.querySelector(".q-rate-incl").value);
      const gstRaw = parseFloat(card.querySelector(".q-gst-pct").value);
      const qty = Number.isFinite(qtyRaw) && qtyRaw > 0 ? qtyRaw : 0;
      const rateIncl = Number.isFinite(rateInclRaw) && rateInclRaw > 0 ? rateInclRaw : 0;
      const itemGst = Number.isFinite(gstRaw) && gstRaw >= 0 ? gstRaw : 18;
      const itemHalf = Math.round((itemGst / 2) * 100) / 100;
      const factor = 1 + itemGst / 100;
      const calcEl = card.querySelector(".quot-item-calc");

      if (!desc && rateIncl === 0) {
        calcEl.textContent = card.dataset.qIdx === "0" ? "Enter description, qty, GST-inclusive rate & GST%" : "";
        return;
      }

      const round2 = (x) => Math.round(x * 100) / 100;
      const rateExcl = factor > 0 ? round2(rateIncl / factor) : round2(rateIncl);
      const amount = round2(rateExcl * qty);
      const sgst = round2(amount * (itemHalf / 100));
      const cgst = round2(amount * (itemHalf / 100));
      const lineTotal = round2(amount + sgst + cgst);
      const variantDisplay = formatQuotVariant(variant, qty || 1);

      subtotalAmount = round2(subtotalAmount + amount);
      sgstTotal = round2(sgstTotal + sgst);
      cgstTotal = round2(cgstTotal + cgst);
      expectedInclSum += rateIncl * qty;

      calcEl.textContent = `Rate Excl: ₹${formatIndianDecimal(rateExcl)} | GST: ${itemGst}% | Amt: ₹${formatIndianDecimal(amount)} | SGST@${itemHalf}%: ₹${formatIndianDecimal(sgst)} | CGST@${itemHalf}%: ₹${formatIndianDecimal(cgst)} | Total: ₹${formatIndianDecimal(lineTotal)}`;

      rawItems.push({
        description: desc,
        variant,
        qty,
        rate_incl_gst: rateIncl,
        gst_pct: itemGst,
      });
      computedItems.push({
        description: desc,
        variantDisplay,
        qty,
        gstPct: itemGst,
        halfPct: itemHalf,
        rateExcl,
        amount,
        sgst,
        cgst,
        lineTotal,
      });
    });

    const distinctGsts = [...new Set(computedItems.map((it) => it.gstPct))];
    const mixedGst = distinctGsts.length > 1;
    const effGst = distinctGsts.length === 1 ? distinctGsts[0] : (distinctGsts[0] ?? 18);
    const effHalf = Math.round((effGst / 2) * 100) / 100;

    const sumTotals = Math.round((subtotalAmount + sgstTotal + cgstTotal) * 100) / 100;
    const targetInclTotal = Math.round(expectedInclSum * 100) / 100;
    let rounded = computedItems.length > 0 ? Math.round((targetInclTotal - sumTotals) * 100) / 100 : 0;
    if (Math.abs(rounded) < 0.005) rounded = 0;
    const grandTotal = Math.round((sumTotals + rounded) * 100) / 100;
    const amountWords = numberToIndianWords(grandTotal);

    return {
      id: currentQuotationId,
      quotation_no: $("quotNoInput").value.trim().toUpperCase(),
      date_iso: $("quotDate").value || todayIso(),
      name: $("quotName").value.trim().toUpperCase(),
      vehicle_no: $("quotVehicleNo").value.trim().toUpperCase(),
      care_of: $("quotCareOf").value.trim().toUpperCase(),
      gst_pct: effGst,
      half_pct: effHalf,
      mixed_gst: mixedGst,
      items: rawItems,
      computedItems,
      rounded,
      grandTotal,
      amountWords,
      terms: [
        $("quotTerm1").value.trim(),
        $("quotTerm2").value.trim(),
        $("quotTerm3").value.trim(),
      ],
    };
  }

  function renderQuotationPreview() {
    if (!$("quotDate")) return;
    const q = collectQuotationForm();
    $("quotGstSplitHint").textContent = q.mixed_gst
      ? "Mixed GST% across items"
      : `Split: SGST ${q.half_pct}% + CGST ${q.half_pct}%`;
    $("quotFormGrandTotal").textContent = `₹ ${formatIndianDecimal(q.grandTotal)}`;
    $("quotFormWords").textContent = q.amountWords;

    if ($("qsQuotNo")) $("qsQuotNo").textContent = q.quotation_no || "";
    $("qsDate").textContent = formatQuotDateDisplay(q.date_iso);
    $("qsName").textContent = q.name;
    $("qsVehicleNo").textContent = q.vehicle_no;
    $("qsCareOf").textContent = q.care_of || "";

    $("qsSgstHdr").textContent = q.mixed_gst ? "SGST" : `SGST@${q.half_pct}%`;
    $("qsCgstHdr").textContent = q.mixed_gst ? "CGST" : `CGST@${q.half_pct}%`;

    const tbody = $("qsTableBody");
    tbody.innerHTML = "";
    const slots = Math.max(4, q.computedItems.length);
    for (let i = 0; i < slots; i++) {
      const it = q.computedItems[i] || null;
      const trMain = document.createElement("tr");
      const slotNo = it || i < 3 ? String(i + 1) : "";
      trMain.innerHTML = `
        <td class="qs-center">${escapeHtml(slotNo)}</td>
        <td>${it ? escapeHtml(it.description) : ""}</td>
        <td class="qs-center">${it ? escapeHtml(String(it.qty)) : ""}</td>
        <td class="qs-num">${it ? escapeHtml(formatIndianDecimal(it.rateExcl)) : ""}</td>
        <td class="qs-center">${it ? escapeHtml(`${it.gstPct}%`) : ""}</td>
        <td class="qs-num">${it ? escapeHtml(formatIndianDecimal(it.amount)) : ""}</td>
        <td class="qs-num">${it ? escapeHtml(formatIndianDecimal(it.sgst)) : ""}</td>
        <td class="qs-num">${it ? escapeHtml(formatIndianDecimal(it.cgst)) : ""}</td>
        <td class="qs-num">${it ? escapeHtml(formatIndianDecimal(it.lineTotal)) : ""}</td>
      `;
      tbody.appendChild(trMain);

      const subText = it ? it.variantDisplay : "";
      const trSub = document.createElement("tr");
      trSub.innerHTML = `
        <td></td>
        <td class="qs-center">${escapeHtml(subText)}</td>
        <td></td><td></td><td></td><td></td><td></td><td></td><td></td>
      `;
      tbody.appendChild(trSub);
    }

    $("qsRoundedVal").textContent = q.rounded !== 0 ? formatIndianDecimal(q.rounded) : "";
    $("qsGrandTotalBox").textContent = formatIndianDecimal(q.grandTotal);
    $("qsAmountWords").textContent = q.amountWords;
    $("qsTerm1").textContent = q.terms[0] || "";
    $("qsTerm2").textContent = q.terms[1] || "";
    $("qsTerm3").textContent = q.terms[2] || "";
  }

  function resetQuotationForm(nextQno = "") {
    currentQuotationId = null;
    if (nextQno) $("quotNoInput").value = nextQno;
    $("quotDate").value = todayIso();
    $("quotName").value = "";
    $("quotVehicleNo").value = "";
    $("quotCareOf").value = "";
    $("quotItemsForm").innerHTML = "";
    addQuotationItemRow({ variant: "TYRE", qty: 1, gst_pct: 18 });
    $("quotTerm1").value = "Delivery against Payment only at Anakapalli";
    $("quotTerm2").value = "Validity for 7 days only";
    $("quotTerm3").value = "";
    $("quotWarningBanner").classList.add("hidden");
    renderQuotationPreview();
  }

  function populateQuotationForm(item) {
    currentQuotationId = item.id || null;
    $("quotNoInput").value = item.quotation_no || "";
    $("quotDate").value = item.date_iso || todayIso();
    $("quotName").value = item.name || "";
    $("quotVehicleNo").value = item.vehicle_no || "";
    $("quotCareOf").value = item.care_of || "";
    const list = item.items || [];
    $("quotItemsForm").innerHTML = "";
    if (list.length === 0) {
      addQuotationItemRow({ variant: "TYRE", qty: 1, gst_pct: item.gst_pct ?? 18 });
    } else {
      list.forEach((it) => {
        addQuotationItemRow({
          description: it.description || "",
          variant: it.variant || "TYRE",
          qty: it.qty,
          rate_incl_gst: it.rate_incl_gst,
          gst_pct: it.gst_pct != null ? it.gst_pct : (item.gst_pct ?? 18),
        });
      });
    }
    const terms = item.terms || [];
    $("quotTerm1").value = terms[0] ?? "Delivery against Payment only at Anakapalli";
    $("quotTerm2").value = terms[1] ?? "Validity for 7 days only";
    $("quotTerm3").value = terms[2] ?? "";
    renderQuotationPreview();
  }

  function buildQuotationShareText(q) {
    const lines = [
      `*LAKSHMI SAHASRA TYRE ZONE (MRF T&S)*`,
      `Quotation ${q.quotation_no || ""} | Date: ${formatQuotDateDisplay(q.date_iso)}`,
      `Customer: ${q.name}`,
    ];
    if (q.vehicle_no) lines.push(`Vehicle: ${q.vehicle_no}`);
    if (q.care_of) lines.push(`Address: ${q.care_of}`);
    lines.push("");
    q.computedItems.forEach((it, idx) => {
      lines.push(`${idx + 1}. ${it.description} ${it.variantDisplay} x${it.qty} (${it.gstPct}% GST) = Rs. ${formatIndianDecimal(it.lineTotal)}`);
    });
    if (q.rounded !== 0) lines.push(`Rounded: ${formatIndianDecimal(q.rounded)}`);
    lines.push(`*Total: Rs. ${formatIndianDecimal(q.grandTotal)}* (${q.amountWords})`);
    return lines.join("\n");
  }

  function triggerBlobDownload(blob, filename) {
    const objUrl = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = objUrl;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(objUrl), 5000);
  }

  async function openWindowsShareDialog(blob, filename, q) {
    const title = `Quotation ${q.quotation_no || ""} - ${q.name}`;
    const summaryText = buildQuotationShareText(q);
    if (!navigator.share) {
      triggerBlobDownload(blob, filename);
      return "downloaded";
    }
    try {
      const file = new File([blob], filename, { type: "application/pdf" });
      if (navigator.canShare && navigator.canShare({ files: [file] })) {
        await navigator.share({ title, text: summaryText, files: [file] });
        return "shared";
      }
      await navigator.share({ title, text: summaryText });
      triggerBlobDownload(blob, filename);
      return "shared_text_and_downloaded";
    } catch (err) {
      if (err && err.name === "AbortError") {
        return "aborted";
      }
      triggerBlobDownload(blob, filename);
      return "fallback_downloaded";
    }
  }

  let quotActionInFlight = false;

  async function deleteQuotationEntry(q) {
    if (!q || q.id == null || quotActionInFlight) return;
    const label = `${q.quotation_no || "Quotation"} - ${q.name || "Unnamed"}`;
    const sheetNote = q.gsheet_row ? ` (Qotations row #${q.gsheet_row})` : "";
    if (!window.confirm(`Delete ${label}${sheetNote} from saved list and Google Sheet?`)) {
      return;
    }
    quotActionInFlight = true;
    document.querySelectorAll(".act-quot-del").forEach((b) => { b.disabled = true; });
    startActionProgress(`Deleting ${q.quotation_no || "quotation"} from Sheet...`);
    let ok = false;
    let toastMsg = "";
    let hasWarn = false;
    try {
      const res = await apiJson(`/api/quotations/${encodeURIComponent(q.id)}`, { method: "DELETE" });
      if (currentQuotationId === q.id) {
        resetQuotationForm(res.next_quotation_no || "");
      } else if (res.next_quotation_no && !$("quotName").value.trim() && !currentQuotationId) {
        $("quotNoInput").value = res.next_quotation_no;
      }
      if (res.warning) {
        $("quotWarningBanner").textContent = res.warning;
        $("quotWarningBanner").classList.remove("hidden");
        toastMsg = res.warning;
        hasWarn = true;
      } else {
        toastMsg = res.message || `Deleted ${label}.`;
      }
      await loadQuotationsList();
      ok = true;
    } catch (err) {
      finishActionProgress(false);
      showToast(err.message, true);
    } finally {
      quotActionInFlight = false;
      document.querySelectorAll(".act-quot-del").forEach((b) => { b.disabled = false; });
      if (ok) {
        finishActionProgress(true, "Deleted", () => showToast(toastMsg, hasWarn));
      }
    }
  }

  async function loadQuotationsList() {
    if (!$("quotRecentTableBody")) return;
    try {
      const res = await apiJson("/api/quotations");
      if (res.next_quotation_no) {
        state.suggestedNextQuotNo = res.next_quotation_no;
        if ($("btnSuggestQuotNo")) {
          $("btnSuggestQuotNo").textContent = `Use Next (${state.suggestedNextQuotNo})`;
        }
        if (!currentQuotationId && !$("quotNoInput").value.trim()) {
          $("quotNoInput").value = res.next_quotation_no;
        }
      }
      if (res.warning) {
        $("quotWarningBanner").textContent = res.warning;
        $("quotWarningBanner").classList.remove("hidden");
      }
      const items = res.items || [];
      const tbody = $("quotRecentTableBody");
      tbody.innerHTML = "";
      if (items.length === 0) {
        tbody.innerHTML = '<tr><td colspan="5" class="empty-cell">No quotations saved yet.</td></tr>';
        return;
      }
      items.forEach((q) => {
        const tr = document.createElement("tr");
        tr.innerHTML = `
          <td><strong>${escapeHtml(q.quotation_no || "")}</strong></td>
          <td>${escapeHtml(formatQuotDateDisplay(q.date_iso || ""))}</td>
          <td><div class="cell-main">${escapeHtml(q.name || "UNNAMED")}</div><div class="cell-sub">${escapeHtml(q.vehicle_no || "")}</div></td>
          <td><strong>₹${escapeHtml(formatIndianDecimal(q.grand_total || 0))}</strong></td>
          <td>
            <div class="toolbar-group" style="gap:6px;flex-wrap:nowrap;">
              <span class="badge">${escapeHtml(q.action_type || "PRINT")}</span>
              <button type="button" class="btn btn-xs btn-danger act-quot-del">Delete</button>
            </div>
          </td>
        `;
        tr.querySelector(".act-quot-del").addEventListener("click", (ev) => {
          ev.stopPropagation();
          deleteQuotationEntry(q);
        });
        tr.style.cursor = "pointer";
        tr.addEventListener("click", () => populateQuotationForm(q));
        tbody.appendChild(tr);
      });
    } catch (_) {}
  }

  function validateQuotationSnapshot() {
    const q = collectQuotationForm();
    if (!q.name) {
      showToast("Enter Customer Name before continuing.", true);
      $("quotName").focus();
      return null;
    }
    if (q.items.length === 0) {
      showToast("Enter at least one product description, qty, and rate.", true);
      return null;
    }
    const zeroQtyIdx = q.items.findIndex((it) => Number(it.qty || 0) <= 0);
    if (zeroQtyIdx !== -1) {
      showToast(`Enter Qty (> 0) for product item #${zeroQtyIdx + 1}.`, true);
      const qtyInputs = document.querySelectorAll("#quotItemsForm .q-qty");
      if (qtyInputs[zeroQtyIdx]) qtyInputs[zeroQtyIdx].focus();
      return null;
    }
    return q;
  }

  async function saveQuotationToSheet(actionType) {
    const q = validateQuotationSnapshot();
    if (!q) return null;
    const res = await apiJson("/api/quotations", {
      method: "POST",
      body: JSON.stringify({
        id: q.id,
        quotation_no: q.quotation_no,
        date_iso: q.date_iso,
        name: q.name,
        vehicle_no: q.vehicle_no,
        care_of: q.care_of,
        gst_pct: q.gst_pct,
        items: q.items,
        terms: q.terms,
        action_type: actionType,
      }),
    });
    currentQuotationId = res.quotation.id;
    $("quotNoInput").value = res.quotation.quotation_no;
    if (res.warning) {
      $("quotWarningBanner").textContent = res.warning;
      $("quotWarningBanner").classList.remove("hidden");
    } else {
      $("quotWarningBanner").classList.add("hidden");
    }
    await loadQuotationsList();
    return res;
  }

  if ($("tab-quotation")) {
    ["quotNoInput", "quotDate", "quotName", "quotVehicleNo", "quotCareOf", "quotTerm1", "quotTerm2", "quotTerm3"].forEach((id) => {
      $(id).addEventListener("input", renderQuotationPreview);
      $(id).addEventListener("change", renderQuotationPreview);
    });

    $("btnQuotAddItem").addEventListener("click", () => {
      const added = addQuotationItemRow({ variant: "TYRE", qty: 1, gst_pct: 18 });
      if (added) added.querySelector(".q-desc").focus();
      renderQuotationPreview();
    });

    $("btnQuotNew").addEventListener("click", async () => {
      let nextNo = state.suggestedNextQuotNo || "Q-1";
      try {
        const res = await apiJson("/api/next-quotation-no");
        if (res.next_quotation_no) {
          nextNo = res.next_quotation_no;
          state.suggestedNextQuotNo = nextNo;
          if ($("btnSuggestQuotNo")) $("btnSuggestQuotNo").textContent = `Use Next (${nextNo})`;
        }
      } catch (_) {}
      resetQuotationForm(nextNo);
    });

    let fetchingNextQuotNo = false;
    if ($("btnSuggestQuotNo")) {
      $("btnSuggestQuotNo").addEventListener("click", async () => {
        if (fetchingNextQuotNo) return;
        fetchingNextQuotNo = true;
        const btn = $("btnSuggestQuotNo");
        btn.disabled = true;
        btn.textContent = "Fetching...";
        try {
          const res = await apiJson("/api/next-quotation-no");
          const nextQno = res.next_quotation_no || state.suggestedNextQuotNo || "Q-1";
          state.suggestedNextQuotNo = nextQno;
          $("quotNoInput").value = nextQno;
          const lastLabel = res.last_quotation_no ? ` (last in sheet: ${res.last_quotation_no})` : " (sheet has no quotations yet)";
          showToast(`Fetched next Quotation No ${nextQno}${lastLabel}.`);
        } catch (err) {
          showToast(err.message || "Could not fetch next Quotation No from sheet.", true);
          $("quotNoInput").value = state.suggestedNextQuotNo || "Q-1";
        } finally {
          fetchingNextQuotNo = false;
          btn.disabled = false;
          btn.textContent = `Use Next (${state.suggestedNextQuotNo || "Q-1"})`;
        }
      });
    }

    $("btnQuotRefreshList").addEventListener("click", loadQuotationsList);

    function setQuotActionBtnsDisabled(disabled) {
      $("btnQuotPrint").disabled = disabled;
      $("btnQuotDownload").disabled = disabled;
      $("btnQuotShare").disabled = disabled;
    }

    function buildQuotPdfFilename(qSnapshot) {
      const safeName = (qSnapshot.name || "Customer").replace(/[^A-Za-z0-9_-]+/g, "_").replace(/^_+|_+$/g, "");
      const safeQno = (qSnapshot.quotation_no || "Q").replace(/[^A-Za-z0-9_-]+/g, "_");
      return `Quotation_${safeQno}_${safeName}.pdf`;
    }

    async function fetchStampedQuotationPdf(qSnapshot, actionType) {
      const res = await fetch("/api/quotations/pdf", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          id: qSnapshot.id,
          quotation_no: qSnapshot.quotation_no,
          date_iso: qSnapshot.date_iso,
          name: qSnapshot.name,
          vehicle_no: qSnapshot.vehicle_no,
          care_of: qSnapshot.care_of,
          gst_pct: qSnapshot.gst_pct,
          items: qSnapshot.items,
          terms: qSnapshot.terms,
          action_type: actionType,
          include_stamp: true,
        }),
      });
      if (!res.ok) throw new Error(`PDF export failed (${res.status})`);
      return res.blob();
    }

    $("btnQuotPrint").addEventListener("click", async () => {
      if (quotActionInFlight) return;
      quotActionInFlight = true;
      setQuotActionBtnsDisabled(true);
      startActionProgress("Saving & preparing Print...");
      let ok = false;
      let msg = "";
      let warn = "";
      try {
        const saved = await saveQuotationToSheet("PRINT");
        if (!saved) {
          finishActionProgress(false);
          return;
        }
        ok = true;
        msg = saved.message || "Saved quotation to Qotations.";
        warn = saved.warning || "";
      } catch (err) {
        finishActionProgress(false);
        showToast(err.message, true);
      } finally {
        quotActionInFlight = false;
        setQuotActionBtnsDisabled(false);
        if (ok) {
          finishActionProgress(true, "Saved", () => {
            showToast(warn || msg, Boolean(warn));
            window.print();
          });
        }
      }
    });

    $("btnQuotDownload").addEventListener("click", async () => {
      if (quotActionInFlight) return;
      const qSnapshot = validateQuotationSnapshot();
      if (!qSnapshot) return;

      quotActionInFlight = true;
      setQuotActionBtnsDisabled(true);
      startActionProgress("Saving & downloading Signed PDF...");
      let ok = false;
      let savedMsg = "";
      let savedWarn = "";
      let filename = buildQuotPdfFilename(qSnapshot);
      try {
        const [saved, pdfBlob] = await Promise.all([
          saveQuotationToSheet("DOWNLOAD"),
          fetchStampedQuotationPdf(qSnapshot, "DOWNLOAD"),
        ]);
        if (!saved) {
          finishActionProgress(false);
          return;
        }
        filename = buildQuotPdfFilename({ ...qSnapshot, quotation_no: saved.quotation?.quotation_no || qSnapshot.quotation_no });
        triggerBlobDownload(pdfBlob, filename);
        savedMsg = saved.message || `Downloaded ${filename}.`;
        savedWarn = saved.warning || "";
        ok = true;
      } catch (err) {
        finishActionProgress(false);
        showToast(err.message, true);
      } finally {
        quotActionInFlight = false;
        setQuotActionBtnsDisabled(false);
        if (ok) {
          finishActionProgress(true, "Downloaded", () => {
            showToast(savedWarn || `${savedMsg} PDF: ${filename}`, Boolean(savedWarn));
          });
        }
      }
    });

    $("btnQuotShare").addEventListener("click", async () => {
      if (quotActionInFlight) return;
      const qSnapshot = validateQuotationSnapshot();
      if (!qSnapshot) return;

      quotActionInFlight = true;
      setQuotActionBtnsDisabled(true);
      startActionProgress("Preparing Stamped PDF & Share...");
      let ok = false;
      let savedMsg = "";
      let savedWarn = "";
      let shareOutcome = "";

      const savePromise = saveQuotationToSheet("SHARE").then(
        (res) => ({ ok: true, res }),
        (err) => ({ ok: false, err })
      );

      try {
        const pdfBlob = await fetchStampedQuotationPdf(qSnapshot, "SHARE");
        const filename = buildQuotPdfFilename(qSnapshot);

        // Open native Windows Share Dialog immediately while transient user activation is active
        shareOutcome = await openWindowsShareDialog(pdfBlob, filename, qSnapshot);

        const saveRes = await savePromise;
        if (!saveRes.ok) throw saveRes.err;
        savedMsg = saveRes.res.message || "Saved quotation to Qotations.";
        savedWarn = saveRes.res.warning || "";
        ok = true;
      } catch (err) {
        await savePromise;
        finishActionProgress(false);
        showToast(err.message, true);
      } finally {
        quotActionInFlight = false;
        setQuotActionBtnsDisabled(false);
        if (ok) {
          finishActionProgress(true, "Ready", () => {
            const note = shareOutcome === "downloaded" || shareOutcome === "fallback_downloaded"
              ? `${savedWarn || savedMsg} Stamped PDF downloaded.`
              : (savedWarn || savedMsg);
            showToast(note, Boolean(savedWarn));
          });
        }
      }
    });
  }

  async function init() {
    $("jcNo").value = "2-";
    $("jcDate").value = todayIso();
    $("jcTimeIn").value = nowTime12h();
    $("eodJno").value = "2-";
    $("eodDate").value = todayIso();
    $("eodListDate").value = "";
    updateFuelNeedle();
    updateJcSaveStatusText(null);
    if ($("sidePhoneInput")) $("sidePhoneInput").focus({ preventScroll: true });
    if ($("quotDate")) {
      resetQuotationForm();
    }
    await Promise.all([refreshGsheetConfigUi(), refreshStatus(), loadTodayCards(), loadQuotationsList()]);
  }

  init();
})();
