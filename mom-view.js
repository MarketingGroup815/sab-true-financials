/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 4: mom-view.js (March–February SA Financial Year Comparison & Overrides)
   ========================================================================== */

(function (window) {
  "use strict";

  var Core = window.SabinoCore;
  var App = window.SabinoApp;

  if (!Core || !App) {
    console.error("SabinoCore and SabinoApp must be loaded before mom-view.js");
    return;
  }

  var selectedFyStartYear = null;

  /* ========================================================================
     1. SOUTH AFRICAN FINANCIAL YEAR (MARCH – FEBRUARY) HELPERS
     ======================================================================== */
  function getFyStartYearFromMonth(ym) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return 2026;
    var parts = ym.split("-");
    var year = parseInt(parts[0], 10);
    var month = parseInt(parts[1], 10);
    /* Jan (01) and Feb (02) belong to the FY that started in March of year - 1 */
    return month >= 3 ? year : (year - 1);
  }

  function getFyMonthSlots(fyStartYear) {
    var slots = [];
    var m;
    for (m = 3; m <= 12; m++) {
      slots.push(fyStartYear + "-" + String(m).padStart(2, "0"));
    }
    for (m = 1; m <= 2; m++) {
      slots.push((fyStartYear + 1) + "-" + String(m).padStart(2, "0"));
    }
    return slots;
  }

  function formatFyLabel(fyStartYear) {
    return "FY " + fyStartYear + "/" + (fyStartYear + 1) + " (Mar " + fyStartYear + " – Feb " + (fyStartYear + 1) + ")";
  }

  function populateFySelector() {
    var sel = document.getElementById("momFySelect");
    if (!sel) return;
    var state = App.getState();
    var defaultFy = getFyStartYearFromMonth(state.reportingMonth || "2026-09");
    if (selectedFyStartYear === null) {
      selectedFyStartYear = defaultFy;
    }

    var years = [2024, 2025, 2026, 2027, 2028];
    if (years.indexOf(selectedFyStartYear) === -1) {
      years.push(selectedFyStartYear);
      years.sort();
    }

    sel.innerHTML = years.map(function (y) {
      var isSel = y === selectedFyStartYear ? " selected" : "";
      return '<option value="' + y + '"' + isSel + '>' + formatFyLabel(y) + "</option>";
    }).join("");
  }

  /* ========================================================================
     2. BUILD 12-MONTH + FY YTD MATRIX (LIVE + SNAPSHOTS + MANUAL OVERRIDES)
     ======================================================================== */
  function buildFyMatrix(fyStartYear) {
    var startYr = fyStartYear || selectedFyStartYear || 2026;
    var slots = getFyMonthSlots(startYr);
    var state = App.getState();
    var snapshots = Core.Store.loadSnapshots();
    var overrides = Core.Store.loadMomOverrides();

    var monthData = {};
    var monthSources = {};

    slots.forEach(function (ym) {
      var glTotals = {};
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        glTotals[acc.code] = 0;
      });

      if (overrides[ym] && typeof overrides[ym] === "object") {
        Object.keys(overrides[ym]).forEach(function (code) {
          if (glTotals.hasOwnProperty(code)) {
            glTotals[code] = Number(overrides[ym][code]) || 0;
          }
        });
        monthSources[ym] = "Manual Override";
      } else if (state.reportingMonth === ym && Array.isArray(state.transactions) && state.transactions.length > 0) {
        var livePnl = Core.computePnL(state.transactions, {
          taxBasis: state.taxBasis,
          t1Cutoff: state.t1Cutoff
        });
        glTotals = livePnl.glTotals;
        monthSources[ym] = "Active Ledger";
      } else if (snapshots[ym]) {
        var snap = snapshots[ym];
        var snapPnl = Core.computePnL(snap.transactions || [], {
          taxBasis: snap.taxBasis || state.taxBasis,
          t1Cutoff: snap.t1Cutoff !== false
        });
        glTotals = snapPnl.glTotals;
        monthSources[ym] = "Snapshot";
      } else {
        monthSources[ym] = "Empty";
      }

      monthData[ym] = computeMonthSummaryFromTotals(glTotals);
    });

    /* Aggregate FY YTD across all 12 slots */
    var ytdGlTotals = {};
    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      var sum = 0;
      slots.forEach(function (ym) {
        sum += monthData[ym].glTotals[acc.code] || 0;
      });
      ytdGlTotals[acc.code] = sum;
    });
    var ytdSummary = computeMonthSummaryFromTotals(ytdGlTotals);

    return {
      fyStartYear: startYr,
      fyLabel: formatFyLabel(startYr),
      slots: slots,
      monthSources: monthSources,
      months: monthData,
      ytd: ytdSummary
    };
  }

  function computeMonthSummaryFromTotals(glTotals) {
    function sumSec(secId) {
      var s = 0;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section === secId) {
          s += Number(glTotals[acc.code]) || 0;
        }
      });
      return s;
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
    var trueNetSurplus = storeNetProfit - totalOwnerSpend;

    return {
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
      trueNetSurplus: trueNetSurplus
    };
  }

  /* ========================================================================
     3. RENDER MONTH-OVER-MONTH TABLE (NO VARIANCE COLUMNS, CLEAN HEADERS)
     ======================================================================== */
  function renderMoM() {
    populateFySelector();
    var matrix = buildFyMatrix(selectedFyStartYear);
    var detailMode = document.getElementById("momDetailSelect").value || "DETAILED";
    var showPct = document.getElementById("momShowPctToggle").checked;
    var esc = App.escapeHtml;

    function formatPctCell(val, rev) {
      if (!rev || Math.abs(rev) < 0.01) return "—";
      return ((val / rev) * 100).toFixed(1) + "%";
    }

    var html = '<table><thead><tr>' +
      '<th class="col-gl" style="width:75px;">GL</th>' +
      '<th style="min-width:230px;">Account / Category</th>';

    matrix.slots.forEach(function (ym) {
      var src = matrix.monthSources[ym];
      var srcTag = src !== "Empty"
        ? ('<div class="no-print" style="font-size:10px; font-weight:400; color:#DCE5EE;">' + esc(src) + '</div>')
        : ('<div class="no-print" style="font-size:10px; font-weight:400; color:#9FB1C2;">—</div>');
      html += '<th class="num" style="min-width:105px;">' + esc(Core.formatShortMonth(ym)) + srcTag + '</th>';
    });

    html += '<th class="num" style="min-width:120px; background-color:var(--slate-dark);">FY YTD</th>';
    html += '</tr></thead><tbody>';

    function renderSection(secId, subtotalLabel, summaryKey, secClass) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var rows = '<tr class="pnl-cat-header ' + (secClass || "") + '">' +
        '<td class="col-gl">' + esc(sec.codeRange) + '</td>' +
        '<td>' + esc(sec.title) + ' <span class="gl-range-tag" style="font-weight:500; opacity:0.8;">(' + esc(sec.codeRange) + ')</span></td>';
      for (var i = 0; i < 13; i++) {
        rows += '<td></td>';
      }
      rows += '</tr>';

      if (detailMode === "DETAILED") {
        Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
          if (acc.section !== secId) return;
          rows += '<tr class="' + (secClass || "") + '">' +
            '<td class="col-gl"><strong>' + esc(acc.code) + '</strong></td>' +
            '<td>' + esc(acc.name) + '</td>';

          matrix.slots.forEach(function (ym) {
            var v = matrix.months[ym].glTotals[acc.code] || 0;
            rows += '<td class="num">' + Core.formatZAR(v) + '</td>';
          });

          rows += '<td class="num" style="font-weight:600;">' + Core.formatZAR(matrix.ytd.glTotals[acc.code] || 0) + '</td>';
          rows += '</tr>';

          if (showPct) {
            rows += '<tr class="' + (secClass || "") + '" style="background-color:#FAFBFD; color:var(--text-muted); font-size:11.5px;">' +
              '<td class="col-gl"></td>' +
              '<td style="padding-left:24px;">% of Turnover</td>';
            matrix.slots.forEach(function (ym) {
              var mObj = matrix.months[ym];
              rows += '<td class="num">' + formatPctCell(mObj.glTotals[acc.code] || 0, mObj.totalRevenue) + '</td>';
            });
            rows += '<td class="num">' + formatPctCell(matrix.ytd.glTotals[acc.code] || 0, matrix.ytd.totalRevenue) + '</td>';
            rows += '</tr>';
          }
        });
      }

      /* Section Subtotal Row */
      rows += '<tr class="pnl-subtotal ' + (secClass || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + esc(subtotalLabel) + '</td>';
      matrix.slots.forEach(function (ym) {
        rows += '<td class="num">' + Core.formatZAR(matrix.months[ym][summaryKey]) + '</td>';
      });
      rows += '<td class="num">' + Core.formatZAR(matrix.ytd[summaryKey]) + '</td>';
      rows += '</tr>';

      if (showPct && secId !== "SEC_1") {
        rows += '<tr class="' + (secClass || "") + '" style="background-color:#F3F6FA; color:var(--slate-primary); font-size:11.5px; font-weight:600;">' +
          '<td class="col-gl"></td>' +
          '<td style="padding-left:24px;">' + esc(subtotalLabel) + ' (% Turnover)</td>';
        matrix.slots.forEach(function (ym) {
          var mObj = matrix.months[ym];
          rows += '<td class="num">' + formatPctCell(mObj[summaryKey], mObj.totalRevenue) + '</td>';
        });
        rows += '<td class="num">' + formatPctCell(matrix.ytd[summaryKey], matrix.ytd.totalRevenue) + '</td>';
        rows += '</tr>';
      }

      return rows;
    }

    function renderMetricRow(label, summaryKey, rowClass, secClass) {
      var r = '<tr class="' + rowClass + ' ' + (secClass || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + esc(label) + '</td>';
      matrix.slots.forEach(function (ym) {
        r += '<td class="num">' + Core.formatZAR(matrix.months[ym][summaryKey]) + '</td>';
      });
      r += '<td class="num">' + Core.formatZAR(matrix.ytd[summaryKey]) + '</td>';
      r += '</tr>';

      if (showPct) {
        r += '<tr class="' + (secClass || "") + '" style="background-color:#F3F6FA; color:var(--sage-text); font-size:11.5px; font-weight:600;">' +
          '<td class="col-gl"></td>' +
          '<td style="padding-left:24px;">' + esc(label) + ' (% Turnover)</td>';
        matrix.slots.forEach(function (ym) {
          var mObj = matrix.months[ym];
          r += '<td class="num">' + formatPctCell(mObj[summaryKey], mObj.totalRevenue) + '</td>';
        });
        r += '<td class="num">' + formatPctCell(matrix.ytd[summaryKey], matrix.ytd.totalRevenue) + '</td>';
        r += '</tr>';
      }
      return r;
    }

    html += renderSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "totalRevenue", "");
    html += renderSection("SEC_2", "TOTAL COST OF SALES", "totalCogs", "");
    html += renderMetricRow("GROSS PROFIT", "grossProfit", "pnl-kpi-row", "");

    html += renderSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "totalLabour", "");
    html += renderMetricRow("PRIME COST (COGS + LABOUR)", "primeCost", "pnl-subtotal", "");

    html += renderSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "totalControllable", "");
    html += renderMetricRow("CONTROLLABLE PROFIT", "controllableProfit", "pnl-kpi-row", "");

    html += renderSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "totalOccupancy", "");
    html += renderMetricRow("EBITDA", "ebitda", "pnl-subtotal", "");

    html += renderSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "totalNonOperating", "");
    html += renderMetricRow("NET PROFIT BEFORE TAX (Store Operating P&L)", "storeNetProfit", "pnl-kpi-row", "");

    /* Section 7: Owner & Personal Expenditure (Controlled by Export Scope) */
    html += renderSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "totalOwnerSpend", "section-7-owner");
    html += renderMetricRow("TRUE NET SURPLUS (AFTER OWNER SPEND)", "trueNetSurplus", "pnl-owner-total", "section-7-owner");

    html += '</tbody></table>';
    document.getElementById("momTableContainer").innerHTML = html;
  }

  /* ========================================================================
     4. MANUAL MONTH-SLOT OVERRIDES MODAL
     ======================================================================== */
  function openMomOverrideModal() {
    var matrix = buildFyMatrix(selectedFyStartYear);
    var slotSel = document.getElementById("overrideMonthSlotSelect");
    var state = App.getState();
    var defaultSlot = matrix.slots.indexOf(state.reportingMonth) !== -1
      ? state.reportingMonth
      : matrix.slots[0];

    slotSel.innerHTML = matrix.slots.map(function (ym) {
      var sel = ym === defaultSlot ? " selected" : "";
      var src = matrix.monthSources[ym];
      return '<option value="' + ym + '"' + sel + '>' +
        Core.formatMonthLabel(ym) + " [" + src + "]</option>";
    }).join("");

    renderOverrideInputsForSlot(defaultSlot);
    document.getElementById("momOverrideModal").classList.add("open");
  }

  function renderOverrideInputsForSlot(ym) {
    var matrix = buildFyMatrix(selectedFyStartYear);
    var mObj = matrix.months[ym];
    var esc = App.escapeHtml;
    var html = '<table><thead><tr><th style="width:80px;">GL</th><th>Account Name</th><th class="num" style="width:160px;">Amount (ZAR)</th></tr></thead><tbody>';

    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      /* Exclude Section 8 non-P&L items */
      if (acc.section === "SEC_8") return;
      var val = mObj ? (mObj.glTotals[acc.code] || 0) : 0;
      html += '<tr>' +
        '<td><strong>' + esc(acc.code) + '</strong></td>' +
        '<td>' + esc(acc.name) + '</td>' +
        '<td class="num"><input type="number" step="0.01" class="mom-ov-input" data-gl="' + esc(acc.code) + '" value="' + val.toFixed(2) + '" style="width:140px; text-align:right;" /></td>' +
        '</tr>';
    });

    html += '</tbody></table>';
    document.getElementById("overrideInputsContainer").innerHTML = html;
  }

  /* ========================================================================
     5. MONTH-OVER-MONTH PDF PRINT HANDLER (NO SUBLINE, NO GL, NO VARIANCES)
     ======================================================================== */
  function triggerMomPdfPrint() {
    var state = App.getState();
    document.body.classList.add("print-mode-mom");
    document.body.classList.toggle("export-store-only", state.exportScope === "STORE_ONLY");
    document.getElementById("printTitle").textContent =
      "Sabino Canyon Spur - Income Statement " + formatFyLabel(selectedFyStartYear);
    App.switchTab("tab-mom");
    renderMoM();
    setTimeout(function () {
      window.print();
      setTimeout(function () {
        document.body.classList.remove("print-mode-mom");
      }, 300);
    }, 80);
  }

  /* ========================================================================
     6. EVENT WIRING
     ======================================================================== */
  function initMomEvents() {
    document.getElementById("momFySelect").addEventListener("change", function (e) {
      selectedFyStartYear = parseInt(e.target.value, 10);
      renderMoM();
    });

    document.getElementById("momDetailSelect").addEventListener("change", renderMoM);
    document.getElementById("momShowPctToggle").addEventListener("change", renderMoM);

    document.getElementById("btnMomManualOverrideModal").addEventListener("click", openMomOverrideModal);

    document.getElementById("overrideMonthSlotSelect").addEventListener("change", function (e) {
      renderOverrideInputsForSlot(e.target.value);
    });

    document.getElementById("btnSaveMonthOverride").addEventListener("click", function () {
      var ym = document.getElementById("overrideMonthSlotSelect").value;
      if (!ym) return;
      var overrides = Core.Store.loadMomOverrides();
      var entry = {};
      document.querySelectorAll("#overrideInputsContainer .mom-ov-input").forEach(function (inp) {
        var gl = inp.getAttribute("data-gl");
        entry[gl] = parseFloat(inp.value) || 0;
      });
      overrides[ym] = entry;
      Core.Store.saveMomOverrides(overrides);
      document.getElementById("momOverrideModal").classList.remove("open");
      renderMoM();
    });

    document.getElementById("btnClearMonthOverride").addEventListener("click", function () {
      var ym = document.getElementById("overrideMonthSlotSelect").value;
      if (!ym) return;
      var overrides = Core.Store.loadMomOverrides();
      delete overrides[ym];
      Core.Store.saveMomOverrides(overrides);
      renderOverrideInputsForSlot(ym);
      renderMoM();
    });

    document.getElementById("btnExportMomPdf").addEventListener("click", triggerMomPdfPrint);

    document.getElementById("btnExportMomXlsx").addEventListener("click", function () {
      if (window.SabinoExcel && typeof window.SabinoExcel.exportMomWorkbook === "function") {
        window.SabinoExcel.exportMomWorkbook();
      } else {
        alert("Excel export module is loading.");
      }
    });
  }

  window.SabinoMoM = {
    render: renderMoM,
    getActiveFyMatrix: function () {
      return buildFyMatrix(selectedFyStartYear);
    }
  };

  document.addEventListener("DOMContentLoaded", function () {
    initMomEvents();
    renderMoM();
  });

})(window);
