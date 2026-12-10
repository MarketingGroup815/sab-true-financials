/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER (APP 1)
   Stage 5: mom-view.js (Month-over-Month Financial Year P&L Comparison)
   ========================================================================== */

(function (window) {
  "use strict";

  var MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function buildFiscalYearMonths(fyStartYear) {
    var list = [];
    for (var i = 0; i < 12; i++) {
      var mNum = ((2 + i) % 12) + 1; /* Mar (3) .. Dec (12), Jan (1), Feb (2) */
      var yr = mNum >= 3 ? fyStartYear : (fyStartYear + 1);
      var ym = yr + "-" + (mNum < 10 ? ("0" + mNum) : String(mNum));
      list.push({
        ym: ym,
        label: MONTH_NAMES[mNum - 1] + " " + yr
      });
    }
    return list;
  }

  function getCombinedSnapshots(Core, state) {
    var snapshots = Core.Store.loadSnapshots();
    var combined = {};
    Object.keys(snapshots).forEach(function (ym) {
      combined[ym] = snapshots[ym];
    });
    if (state.reportingMonth && Array.isArray(state.transactions) && state.transactions.length > 0) {
      combined[state.reportingMonth] = {
        reportingMonth: state.reportingMonth,
        taxBasis: state.taxBasis,
        t1Cutoff: state.t1Cutoff,
        transactions: state.transactions
      };
    }
    return combined;
  }

  function detectAvailableFiscalYears(state, combinedSnapshots) {
    var fySet = {};
    var keys = Object.keys(combinedSnapshots);
    if (state.reportingMonth) keys.push(state.reportingMonth);

    keys.forEach(function (ym) {
      var parts = String(ym || "").split("-");
      var yr = parseInt(parts[0], 10);
      var mo = parseInt(parts[1], 10);
      if (!isNaN(yr) && !isNaN(mo)) {
        var fyStart = mo < 3 ? (yr - 1) : yr;
        fySet[fyStart] = true;
      }
    });

    var years = Object.keys(fySet).map(function (y) { return parseInt(y, 10); }).sort(function (a, b) { return b - a; });
    if (years.length === 0) years.push(2026);
    return years;
  }

  function renderMoMView() {
    var Core = window.SabinoCore;
    if (!Core) return;

    var state = (window.SabinoApp && typeof window.SabinoApp.getState === "function")
      ? window.SabinoApp.getState()
      : Core.Store.loadState();

    var combined = getCombinedSnapshots(Core, state);
    var fySelect = document.getElementById("momFySelect");
    var availableFys = detectAvailableFiscalYears(state, combined);
    var prevSelected = fySelect ? parseInt(fySelect.value, 10) : NaN;
    var activeFy = availableFys.indexOf(prevSelected) !== -1 ? prevSelected : availableFys[0];

    if (fySelect) {
      fySelect.innerHTML = availableFys.map(function (fy) {
        var label = "FY " + fy + "/" + String(fy + 1).slice(-2) + " (Mar " + fy + " – Feb " + (fy + 1) + ")";
        return '<option value="' + fy + '"' + (fy === activeFy ? " selected" : "") + '>' + escapeHtml(label) + '</option>';
      }).join("");
    }

    var fyMonths = buildFiscalYearMonths(activeFy);
    var loadedMonthsCount = 0;

    var monthlyPnLs = fyMonths.map(function (mObj) {
      var snap = combined[mObj.ym];
      if (!snap || !Array.isArray(snap.transactions) || snap.transactions.length === 0) {
        return null;
      }
      loadedMonthsCount++;
      return Core.computePnL(snap.transactions, {
        taxBasis: snap.taxBasis || state.taxBasis,
        t1Cutoff: snap.t1Cutoff !== undefined ? snap.t1Cutoff : state.t1Cutoff
      });
    });

    var isStoreOnly = state.exportScope === "STORE_ONLY";
    var hideZero = Boolean(state.hideZeroPnl);
    var fyLabel = "FY " + activeFy + "/" + String(activeFy + 1).slice(-2) + " (Mar " + activeFy + " – Feb " + (activeFy + 1) + ")";

    var summaryEl = document.getElementById("momSummaryStrip");
    if (summaryEl) {
      summaryEl.innerHTML =
        'Active Financial Year: <strong>' + escapeHtml(fyLabel) + '</strong> &bull; ' +
        'Months with Data: <strong>' + loadedMonthsCount + ' of 12</strong> &bull; ' +
        'View Scope: <strong>' + (isStoreOnly ? "Store Operating View" : "Owner True View (Incl. Owner 9000 & TDK)") + '</strong>';
    }

    var fyTotalRevenue = 0;
    monthlyPnLs.forEach(function (p) {
      if (p) fyTotalRevenue += p.totalRevenue;
    });

    function pctStr(val) {
      if (!fyTotalRevenue || Math.abs(fyTotalRevenue) < 0.01) return "—";
      return ((val / fyTotalRevenue) * 100).toFixed(1) + "%";
    }

    function renderMoMSection(secId, subtotalLabel, rowClass, subClass) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var out = '<tr class="pnl-cat-header ' + (rowClass || "") + '">' +
        '<td style="position:sticky; left:0; z-index:2; background:var(--mist-light);">' + escapeHtml(sec.title) + '</td>';
      for (var h = 0; h < 14; h++) out += '<td></td>';
      out += '</tr>';

      var secMonthTotals = new Array(12).fill(0);
      var secFyTotal = 0;

      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var rowVals = [];
        var rowFySum = 0;
        var rowAbsSum = 0;

        for (var m = 0; m < 12; m++) {
          var v = monthlyPnLs[m] ? (monthlyPnLs[m].glTotals[acc.code] || 0) : 0;
          rowVals.push(v);
          secMonthTotals[m] += v;
          rowFySum += v;
          rowAbsSum += Math.abs(v);
        }
        secFyTotal += rowFySum;

        if (hideZero && rowAbsSum < 0.005) return;

        out += '<tr class="' + (rowClass || "") + '">' +
          '<td style="position:sticky; left:0; z-index:1; background:inherit; white-space:nowrap;"><strong>' +
          escapeHtml(acc.code) + '</strong> — ' + escapeHtml(acc.name) + '</td>';

        for (var c = 0; c < 12; c++) {
          out += '<td class="num">' + (monthlyPnLs[c] ? Core.formatZAR(rowVals[c]) : '<span style="color:#a0aec0;">—</span>') + '</td>';
        }
        out += '<td class="num"><strong>' + Core.formatZAR(rowFySum) + '</strong></td>';
        out += '<td class="num">' + pctStr(rowFySum) + '</td>';
        out += '</tr>';
      });

      out += '<tr class="' + (subClass || "pnl-subtotal") + ' ' + (rowClass || "") + '">' +
        '<td style="position:sticky; left:0; z-index:1; background:inherit;">' + escapeHtml(subtotalLabel) + '</td>';
      for (var s = 0; s < 12; s++) {
        out += '<td class="num">' + (monthlyPnLs[s] ? Core.formatZAR(secMonthTotals[s]) : "—") + '</td>';
      }
      out += '<td class="num">' + Core.formatZAR(secFyTotal) + '</td>';
      out += '<td class="num">' + pctStr(secFyTotal) + '</td>';
      out += '</tr>';

      return out;
    }

    function renderMoMKpiRow(label, getterFn, rowClass, extraClass) {
      var fyTotal = 0;
      var out = '<tr class="' + rowClass + ' ' + (extraClass || "") + '">' +
        '<td style="position:sticky; left:0; z-index:1; background:inherit;">' + escapeHtml(label) + '</td>';

      for (var m = 0; m < 12; m++) {
        if (monthlyPnLs[m]) {
          var v = getterFn(monthlyPnLs[m]);
          fyTotal += v;
          out += '<td class="num">' + Core.formatZAR(v) + '</td>';
        } else {
          out += '<td class="num">—</td>';
        }
      }
      out += '<td class="num">' + Core.formatZAR(fyTotal) + '</td>';
      out += '<td class="num">' + pctStr(fyTotal) + '</td>';
      out += '</tr>';
      return out;
    }

    var html = '<table><thead><tr>' +
      '<th style="position:sticky; left:0; z-index:3; min-width:270px;">Account / Category</th>';
    fyMonths.forEach(function (mObj) {
      html += '<th class="num" style="min-width:118px;">' + escapeHtml(mObj.label) + '</th>';
    });
    html += '<th class="num" style="min-width:135px;">FY Total (ZAR)</th>';
    html += '<th class="num" style="min-width:95px;">% Turnover</th>';
    html += '</tr></thead><tbody>';

    html += renderMoMSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "", "");
    html += renderMoMSection("SEC_2", "TOTAL COST OF SALES", "", "");
    html += renderMoMKpiRow("GROSS PROFIT", function (p) { return p.grossProfit; }, "pnl-kpi-row", "");

    html += renderMoMSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "", "");
    html += renderMoMKpiRow("PRIME COST (COGS + LABOUR)", function (p) { return p.primeCost; }, "pnl-subtotal", "");

    html += renderMoMSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "", "");
    html += renderMoMKpiRow("CONTROLLABLE PROFIT", function (p) { return p.controllableProfit; }, "pnl-kpi-row", "");

    html += renderMoMSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "", "");
    html += renderMoMKpiRow("EBITDA", function (p) { return p.ebitda; }, "pnl-subtotal", "");

    html += renderMoMSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "", "");
    html += renderMoMKpiRow("NET PROFIT BEFORE TAX (Store Operating P&L)", function (p) { return p.storeNetProfit; }, "pnl-kpi-row", "");

    if (!isStoreOnly) {
      html += renderMoMSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "section-7-owner", "");
      html += renderMoMSection("SEC_TDK", "TOTAL TDK", "section-tdk", "pnl-tdk-total");
      html += renderMoMKpiRow("NET SURPLUS (AFTER OWNER & TDK)", function (p) { return p.trueNetSurplus; }, "pnl-owner-total", "section-7-owner section-tdk");
    }

    html += '</tbody></table>';
    var container = document.getElementById("momTableContainer");
    if (container) {
      container.innerHTML = html;
    }
  }

  function initMoMEvents() {
    var fySel = document.getElementById("momFySelect");
    if (fySel) {
      fySel.addEventListener("change", renderMoMView);
    }
    var refreshBtn = document.getElementById("btnRefreshMom");
    if (refreshBtn) {
      refreshBtn.addEventListener("click", renderMoMView);
    }
    var pdfBtn = document.getElementById("btnExportMomPdf");
    if (pdfBtn) {
      pdfBtn.addEventListener("click", function () {
        var Core = window.SabinoCore;
        var fySelect = document.getElementById("momFySelect");
        var fyLabel = fySelect && fySelect.options[fySelect.selectedIndex]
          ? fySelect.options[fySelect.selectedIndex].text
          : "Financial Year";

        document.body.classList.add("print-mode-mom");
        document.getElementById("printTitle").textContent =
          "Sabino Canyon Spur - Month-over-Month Income Statement (" + fyLabel + ")";
        document.getElementById("printSubline").textContent = Core ? Core.formatGeneratedDate() : "";

        if (window.SabinoApp && typeof window.SabinoApp.switchTab === "function") {
          window.SabinoApp.switchTab("tab-mom");
        }
        setTimeout(function () {
          window.print();
          document.body.classList.remove("print-mode-mom");
        }, 80);
      });
    }
    var xlsxBtn = document.getElementById("btnExportMomXlsx");
    if (xlsxBtn) {
      xlsxBtn.addEventListener("click", function () {
        if (window.SabinoExcel && typeof window.SabinoExcel.exportMomWorkbook === "function") {
          window.SabinoExcel.exportMomWorkbook();
        } else {
          alert("Excel export module is still loading.");
        }
      });
    }
  }

  window.SabinoMoM = {
    render: renderMoMView
  };

  document.addEventListener("DOMContentLoaded", function () {
    initMoMEvents();
    renderMoMView();
  });

})(window);
