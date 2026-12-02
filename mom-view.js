/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 4: mom-view.js (March–February FY Comparison, Overrides & MoM PDF)
   ========================================================================== */

(function (window) {
  "use strict";

  var Core = window.SabinoCore;
  if (!Core) {
    console.error("SabinoCore must be loaded before mom-view.js");
    return;
  }

  var selectedFyStart = null;

  /* ========================================================================
     1. SOUTH AFRICAN FINANCIAL YEAR (MARCH – FEBRUARY) HELPERS
     ======================================================================== */
  function getFyStartYearForYm(ym) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return 2026;
    var parts = ym.split("-");
    var y = parseInt(parts[0], 10);
    var m = parseInt(parts[1], 10);
    return m >= 3 ? y : (y - 1);
  }

  function getFyMonthSlots(fyStartYear) {
    var slots = [];
    for (var i = 0; i < 12; i++) {
      var m = ((2 + i) % 12) + 1;
      var y = m >= 3 ? fyStartYear : (fyStartYear + 1);
      slots.push(y + "-" + String(m).padStart(2, "0"));
    }
    return slots;
  }

  function getAvailableFiscalYears() {
    var yearsMap = {};
    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    yearsMap[getFyStartYearForYm(appState.reportingMonth || "2026-09")] = true;
    yearsMap[2026] = true;

    var snapshots = Core.Store.loadSnapshots();
    Object.keys(snapshots).forEach(function (ym) {
      yearsMap[getFyStartYearForYm(ym)] = true;
    });

    var overrides = Core.Store.loadMomOverrides();
    Object.keys(overrides).forEach(function (ym) {
      yearsMap[getFyStartYearForYm(ym)] = true;
    });

    return Object.keys(yearsMap)
      .map(function (k) { return parseInt(k, 10); })
      .sort(function (a, b) { return b - a; });
  }

  function computeMonthSlotData(ym, appState, snapshots, overrides) {
    var glTotals = {};
    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      glTotals[acc.code] = 0;
    });

    var sourceType = "EMPTY";
    var hasData = false;

    if (overrides && overrides[ym] && Object.keys(overrides[ym]).length > 0) {
      sourceType = "OVERRIDE";
      hasData = true;
      Object.keys(overrides[ym]).forEach(function (code) {
        if (glTotals.hasOwnProperty(code)) {
          glTotals[code] = Number(overrides[ym][code]) || 0;
        }
      });
    } else if (ym === appState.reportingMonth && Array.isArray(appState.transactions) && appState.transactions.length > 0) {
      sourceType = "ACTIVE";
      hasData = true;
      var activePnl = Core.computePnL(appState.transactions, {
        taxBasis: appState.taxBasis,
        t1Cutoff: appState.t1Cutoff
      });
      glTotals = activePnl.glTotals;
    } else if (snapshots && snapshots[ym] && Array.isArray(snapshots[ym].transactions)) {
      sourceType = "SNAPSHOT";
      hasData = true;
      var snapPnl = Core.computePnL(snapshots[ym].transactions, {
        taxBasis: appState.taxBasis,
        t1Cutoff: appState.t1Cutoff
      });
      glTotals = snapPnl.glTotals;
    }

    function sumSec(secId) {
      var total = 0;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section === secId) {
          total += glTotals[acc.code] || 0;
        }
      });
      return total;
    }

    var totalRevenue = sumSec("SEC_1");
    var totalCogs = sumSec("SEC_2");
    var grossProfit = totalRevenue - totalCogs;
    var totalLabour = sumSec("SEC_3");
    var primeCost = totalCogs + totalLabour;
    var totalControllable = sumSec("SEC_4");
    var controllableProfit = grossProfit - totalLabour - totalControllable;
    var totalOccupancy = sumSec("SEC_5");
    var ebitda = controllableProfit - totalOccupancy;
    var totalNonOperating = sumSec("SEC_6");
    var storeNetProfit = ebitda - totalNonOperating;
    var totalOwnerSpend = sumSec("SEC_7");
    var totalTdk = sumSec("SEC_TDK");
    var trueNetSurplus = storeNetProfit - totalOwnerSpend - totalTdk;

    return {
      ym: ym,
      shortLabel: Core.formatShortMonth(ym),
      sourceType: sourceType,
      hasData: hasData,
      glTotals: glTotals,
      totalRevenue: totalRevenue,
      totalCogs: totalCogs,
      grossProfit: grossProfit,
      totalLabour: totalLabour,
      primeCost: primeCost,
      totalControllable: totalControllable,
      controllableProfit: controllableProfit,
      totalOccupancy: totalOccupancy,
      ebitda: ebitda,
      totalNonOperating: totalNonOperating,
      storeNetProfit: storeNetProfit,
      totalOwnerSpend: totalOwnerSpend,
      totalTdk: totalTdk,
      trueNetSurplus: trueNetSurplus
    };
  }

  function buildFiscalYearMatrix(fyStartYear) {
    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var snapshots = Core.Store.loadSnapshots();
    var overrides = Core.Store.loadMomOverrides();
    var slots = getFyMonthSlots(fyStartYear);

    var months = slots.map(function (ym) {
      return computeMonthSlotData(ym, appState, snapshots, overrides);
    });

    var ytdGlTotals = {};
    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      ytdGlTotals[acc.code] = 0;
    });

    var ytd = {
      ym: "YTD",
      shortLabel: "FY YTD",
      glTotals: ytdGlTotals,
      totalRevenue: 0,
      totalCogs: 0,
      grossProfit: 0,
      totalLabour: 0,
      primeCost: 0,
      totalControllable: 0,
      controllableProfit: 0,
      totalOccupancy: 0,
      ebitda: 0,
      totalNonOperating: 0,
      storeNetProfit: 0,
      totalOwnerSpend: 0,
      totalTdk: 0,
      trueNetSurplus: 0
    };

    months.forEach(function (m) {
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        ytd.glTotals[acc.code] += m.glTotals[acc.code] || 0;
      });
      ytd.totalRevenue += m.totalRevenue;
      ytd.totalCogs += m.totalCogs;
      ytd.grossProfit += m.grossProfit;
      ytd.totalLabour += m.totalLabour;
      ytd.primeCost += m.primeCost;
      ytd.totalControllable += m.totalControllable;
      ytd.controllableProfit += m.controllableProfit;
      ytd.totalOccupancy += m.totalOccupancy;
      ytd.ebitda += m.ebitda;
      ytd.totalNonOperating += m.totalNonOperating;
      ytd.storeNetProfit += m.storeNetProfit;
      ytd.totalOwnerSpend += m.totalOwnerSpend;
      ytd.totalTdk += m.totalTdk;
      ytd.trueNetSurplus += m.trueNetSurplus;
    });

    return {
      fyStartYear: fyStartYear,
      fyLabel: "FY " + fyStartYear + "/" + (fyStartYear + 1) + " (Mar " + fyStartYear + " – Feb " + (fyStartYear + 1) + ")",
      months: months,
      ytd: ytd
    };
  }

  /* ========================================================================
     2. RENDER MONTH-OVER-MONTH P&L TABLE
     ======================================================================== */
  function syncFyDropdown() {
    var sel = document.getElementById("momFySelect");
    if (!sel) return;
    var years = getAvailableFiscalYears();
    if (!selectedFyStart || years.indexOf(selectedFyStart) === -1) {
      var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
      selectedFyStart = getFyStartYearForYm(appState.reportingMonth || "2026-09");
    }

    sel.innerHTML = years.map(function (y) {
      var selAttr = y === selectedFyStart ? " selected" : "";
      return '<option value="' + y + '"' + selAttr + '>FY ' + y + '/' + (y + 1) + ' (Mar ' + y + ' – Feb ' + (y + 1) + ')</option>';
    }).join("");
  }

  function render() {
    syncFyDropdown();
    var container = document.getElementById("momTableContainer");
    if (!container) return;

    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var detailMode = (document.getElementById("momDetailSelect") || {}).value || "DETAILED";
    var showPct = Boolean((document.getElementById("momShowPctToggle") || {}).checked);
    var hideZero = Boolean(appState.hideZeroPnl);
    var esc = window.SabinoApp ? window.SabinoApp.escapeHtml : function (s) { return String(s || ""); };

    var matrix = buildFiscalYearMatrix(selectedFyStart);
    var cols = matrix.months.concat([matrix.ytd]);

    function formatCell(val, revVal) {
      var num = Number(val) || 0;
      var zar = Core.formatZAR(num);
      if (!showPct) return zar;
      var pct = (revVal && Math.abs(revVal) >= 0.01) ? (((num / revVal) * 100).toFixed(1) + "%") : "—";
      return '<div>' + zar + '</div><div style="font-size:10.5px; color:var(--text-muted); font-weight:500;">' + pct + '</div>';
    }

    var html = '<table><thead><tr>' +
      '<th class="col-gl" style="width:72px;">GL</th>' +
      '<th style="min-width:220px;">Account / Category</th>';

    matrix.months.forEach(function (m) {
      var tag = m.sourceType === "ACTIVE" ? " *"
        : m.sourceType === "SNAPSHOT" ? " •"
        : m.sourceType === "OVERRIDE" ? " ✎"
        : "";
      html += '<th class="num" style="min-width:105px;">' + esc(m.shortLabel + tag) + '</th>';
    });
    html += '<th class="num" style="min-width:118px; background-color:var(--slate-dark);">FY YTD</th>';
    html += '</tr></thead><tbody>';

    function renderSection(secId, subtotalKey, subtotalLabel, secClass, customSubClass) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var out = "";

      if (detailMode === "DETAILED") {
        out += '<tr class="pnl-cat-header ' + (secClass || "") + '">' +
          '<td class="col-gl">' + esc(sec.codeRange) + '</td>' +
          '<td colspan="14">' + esc(sec.title) + '</td>' +
          '</tr>';

        Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
          if (acc.section !== secId) return;
          var ytdVal = matrix.ytd.glTotals[acc.code] || 0;
          var anyNonZero = cols.some(function (c) { return Math.abs(c.glTotals[acc.code] || 0) >= 0.005; });
          if (hideZero && !anyNonZero && Math.abs(ytdVal) < 0.005) return;

          out += '<tr class="' + (secClass || "") + '">' +
            '<td class="col-gl"><strong>' + esc(acc.code) + '</strong></td>' +
            '<td>' + esc(acc.name) + '</td>';

          cols.forEach(function (c) {
            out += '<td class="num">' + formatCell(c.glTotals[acc.code] || 0, c.totalRevenue) + '</td>';
          });
          out += '</tr>';
        });
      }

      var subCls = customSubClass || "pnl-subtotal";
      out += '<tr class="' + subCls + ' ' + (secClass || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + esc(subtotalLabel) + '</td>';

      cols.forEach(function (c) {
        out += '<td class="num">' + formatCell(c[subtotalKey], c.totalRevenue) + '</td>';
      });
      out += '</tr>';
      return out;
    }

    function renderMetricRow(label, metricKey, rowCls, extraSecCls) {
      var out = '<tr class="' + rowCls + ' ' + (extraSecCls || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + esc(label) + '</td>';
      cols.forEach(function (c) {
        out += '<td class="num">' + formatCell(c[metricKey], c.totalRevenue) + '</td>';
      });
      out += '</tr>';
      return out;
    }

    html += renderSection("SEC_1", "totalRevenue", "TOTAL REVENUE (NET TURNOVER)", "", "");
    html += renderSection("SEC_2", "totalCogs", "TOTAL COST OF SALES", "", "");
    html += renderMetricRow("GROSS PROFIT", "grossProfit", "pnl-kpi-row", "");

    html += renderSection("SEC_3", "totalLabour", "TOTAL LABOUR & PEOPLE COSTS", "", "");
    html += renderMetricRow("PRIME COST (COGS + LABOUR)", "primeCost", "pnl-subtotal", "");

    html += renderSection("SEC_4", "totalControllable", "TOTAL CONTROLLABLE OPERATING EXPENSES", "", "");
    html += renderMetricRow("CONTROLLABLE PROFIT", "controllableProfit", "pnl-kpi-row", "");

    html += renderSection("SEC_5", "totalOccupancy", "TOTAL OCCUPANCY & FIXED OVERHEADS", "", "");
    html += renderMetricRow("EBITDA", "ebitda", "pnl-subtotal", "");

    html += renderSection("SEC_6", "totalNonOperating", "TOTAL NON-OPERATING & FINANCE COSTS", "", "");
    html += renderMetricRow("NET PROFIT BEFORE TAX (Store Operating P&L)", "storeNetProfit", "pnl-kpi-row", "");

    /* Section 7: Owner & Personal Expenditure (9010-9090) */
    html += renderSection("SEC_7", "totalOwnerSpend", "TOTAL OWNER & PERSONAL EXPENDITURE", "section-7-owner", "");

    /* Section TDK: Dedicated Knysna / TDK Category */
    html += renderSection("SEC_TDK", "totalTdk", "TOTAL TDK", "section-tdk", "pnl-tdk-total");

    /* Combined Net Surplus after Owner & TDK */
    html += renderMetricRow("NET SURPLUS (AFTER OWNER & TDK)", "trueNetSurplus", "pnl-owner-total", "section-7-owner section-tdk");

    html += '</tbody></table>';
    html += '<div class="no-print" style="padding:8px 12px; font-size:11.5px; color:var(--text-muted); background:var(--canvas-bg); border-top:1px solid var(--border-subtle);">' +
      'Column Markers: <strong>*</strong> Active Loaded Statement &nbsp;|&nbsp; <strong>•</strong> Saved Monthly Snapshot &nbsp;|&nbsp; <strong>✎</strong> Manual Slot Override' +
      '</div>';

    container.innerHTML = html;
  }

  /* ========================================================================
     3. MANUAL SLOT OVERRIDES MODAL (ANY MONTH IN SELECTED FY)
     ======================================================================== */
  function populateOverrideInputsForMonth(ym) {
    var container = document.getElementById("overrideInputsContainer");
    if (!container) return;

    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var snapshots = Core.Store.loadSnapshots();
    var overrides = Core.Store.loadMomOverrides();
    var slotData = computeMonthSlotData(ym, appState, snapshots, overrides);
    var esc = window.SabinoApp ? window.SabinoApp.escapeHtml : function (s) { return String(s || ""); };

    var html = '<table style="margin-top:8px;"><thead><tr>' +
      '<th style="width:80px;">GL</th><th>Account Name</th><th class="num" style="width:150px;">Amount (ZAR)</th>' +
      '</tr></thead><tbody>';

    Core.SECTIONS.forEach(function (sec) {
      if (sec.id === "SEC_8") return;
      html += '<tr class="pnl-cat-header"><td colspan="3">' + esc(sec.title + " (" + sec.codeRange + ")") + '</td></tr>';
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== sec.id) return;
        var val = slotData.glTotals[acc.code] || 0;
        html += '<tr>' +
          '<td><strong>' + esc(acc.code) + '</strong></td>' +
          '<td>' + esc(acc.name) + '</td>' +
          '<td class="num"><input type="number" step="0.01" class="mom-ov-input" data-gl="' + esc(acc.code) + '" value="' + (Math.abs(val) >= 0.005 ? val.toFixed(2) : "") + '" placeholder="0.00" style="width:130px; text-align:right;" /></td>' +
          '</tr>';
      });
    });

    html += '</tbody></table>';
    container.innerHTML = html;
  }

  function openMomOverrideModal() {
    syncFyDropdown();
    var slots = getFyMonthSlots(selectedFyStart);
    var slotSel = document.getElementById("overrideMonthSlotSelect");
    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var defaultSlot = slots.indexOf(appState.reportingMonth) !== -1 ? appState.reportingMonth : slots[0];

    slotSel.innerHTML = slots.map(function (ym) {
      var sel = ym === defaultSlot ? " selected" : "";
      return '<option value="' + ym + '"' + sel + '>' + ym + ' (' + Core.formatMonthLabel(ym) + ')</option>';
    }).join("");

    populateOverrideInputsForMonth(defaultSlot);
    document.getElementById("momOverrideModal").classList.add("open");
  }

  /* ========================================================================
     4. MOM PDF PRINT HANDLER (NO GENERATED SUBLINE)
     ======================================================================== */
  function triggerMomPdfPrint() {
    syncFyDropdown();
    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    document.body.classList.add("print-mode-mom");
    document.body.classList.toggle("export-store-only", appState.exportScope === "STORE_ONLY");
    document.getElementById("printTitle").textContent =
      "Sabino Canyon Spur - Month-over-Month Income Statement (FY " + selectedFyStart + "/" + (selectedFyStart + 1) + ")";

    if (window.SabinoApp && typeof window.SabinoApp.switchTab === "function") {
      window.SabinoApp.switchTab("tab-mom");
    }
    render();

    setTimeout(function () {
      window.print();
    }, 80);
  }

  /* ========================================================================
     5. EVENT WIRING
     ======================================================================== */
  function initMomEvents() {
    var fySel = document.getElementById("momFySelect");
    if (fySel) {
      fySel.addEventListener("change", function (e) {
        selectedFyStart = parseInt(e.target.value, 10);
        render();
      });
    }

    var detSel = document.getElementById("momDetailSelect");
    if (detSel) detSel.addEventListener("change", render);

    var pctToggle = document.getElementById("momShowPctToggle");
    if (pctToggle) pctToggle.addEventListener("change", render);

    var btnOvModal = document.getElementById("btnMomManualOverrideModal");
    if (btnOvModal) btnOvModal.addEventListener("click", openMomOverrideModal);

    var slotSel = document.getElementById("overrideMonthSlotSelect");
    if (slotSel) {
      slotSel.addEventListener("change", function (e) {
        populateOverrideInputsForMonth(e.target.value);
      });
    }

    var btnSaveOv = document.getElementById("btnSaveMonthOverride");
    if (btnSaveOv) {
      btnSaveOv.addEventListener("click", function () {
        var ym = document.getElementById("overrideMonthSlotSelect").value;
        if (!ym) return;
        var overrides = Core.Store.loadMomOverrides();
        var map = {};
        document.querySelectorAll("#overrideInputsContainer .mom-ov-input").forEach(function (inp) {
          var v = parseFloat(inp.value);
          if (!isNaN(v) && Math.abs(v) >= 0.005) {
            map[inp.getAttribute("data-gl")] = Number(v.toFixed(2));
          }
        });
        if (Object.keys(map).length > 0) {
          overrides[ym] = map;
        } else {
          delete overrides[ym];
        }
        Core.Store.saveMomOverrides(overrides);
        document.getElementById("momOverrideModal").classList.remove("open");
        render();
      });
    }

    var btnClearOv = document.getElementById("btnClearMonthOverride");
    if (btnClearOv) {
      btnClearOv.addEventListener("click", function () {
        var ym = document.getElementById("overrideMonthSlotSelect").value;
        if (!ym) return;
        var overrides = Core.Store.loadMomOverrides();
        delete overrides[ym];
        Core.Store.saveMomOverrides(overrides);
        populateOverrideInputsForMonth(ym);
        render();
      });
    }

    var btnMomPdf = document.getElementById("btnExportMomPdf");
    if (btnMomPdf) btnMomPdf.addEventListener("click", triggerMomPdfPrint);

    var btnMomXlsx = document.getElementById("btnExportMomXlsx");
    if (btnMomXlsx) {
      btnMomXlsx.addEventListener("click", function () {
        if (window.SabinoExcel && typeof window.SabinoExcel.exportMomWorkbook === "function") {
          window.SabinoExcel.exportMomWorkbook(selectedFyStart);
        } else {
          alert("Excel export module is loading.");
        }
      });
    }

    window.addEventListener("afterprint", function () {
      document.body.classList.remove("print-mode-mom");
    });
  }

  window.SabinoMoM = {
    render: render,
    getAvailableFiscalYears: getAvailableFiscalYears,
    buildFiscalYearMatrix: buildFiscalYearMatrix,
    getSelectedFyStart: function () {
      syncFyDropdown();
      return selectedFyStart;
    }
  };

  document.addEventListener("DOMContentLoaded", function () {
    initMomEvents();
    render();
  });

})(window);
