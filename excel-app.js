/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 5: excel-app.js (Styled .XLSX Workbook Exports & Offline SW)
   ========================================================================== */

(function (window) {
  "use strict";

  var Core = window.SabinoCore;
  if (!Core) {
    console.error("SabinoCore must be loaded before excel-app.js");
    return;
  }

  /* ========================================================================
     1. PASTEL MALE EXCEL STYLING DEFINITIONS (XLSX-JS-STYLE)
     ======================================================================== */
  var ZAR_FORMAT = '"R "#,##0.00;-"R "#,##0.00;"R "0.00';
  var PCT_FORMAT = '0.0%';

  var STYLES = {
    title: {
      font: { name: "Calibri", sz: 15, bold: true, color: { rgb: "2B3D4D" } },
      alignment: { vertical: "center", horizontal: "left" }
    },
    subline: {
      font: { name: "Calibri", sz: 10, italic: true, color: { rgb: "5A6B7C" } },
      alignment: { vertical: "center", horizontal: "left" }
    },
    tableHeader: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "3B5266" } },
      alignment: { vertical: "center", horizontal: "left", wrapText: true },
      border: {
        top: { style: "thin", color: { rgb: "2B3D4D" } },
        bottom: { style: "thin", color: { rgb: "2B3D4D" } }
      }
    },
    tableHeaderNum: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "3B5266" } },
      alignment: { vertical: "center", horizontal: "right", wrapText: true },
      border: {
        top: { style: "thin", color: { rgb: "2B3D4D" } },
        bottom: { style: "thin", color: { rgb: "2B3D4D" } }
      }
    },
    tableHeaderDarkNum: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "2B3D4D" } },
      alignment: { vertical: "center", horizontal: "right", wrapText: true },
      border: {
        top: { style: "thin", color: { rgb: "2B3D4D" } },
        bottom: { style: "thin", color: { rgb: "2B3D4D" } }
      }
    },
    catHeader: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "2B3D4D" } },
      fill: { fgColor: { rgb: "DCE5EE" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: {
        top: { style: "thin", color: { rgb: "BFCDE0" } },
        bottom: { style: "thin", color: { rgb: "BFCDE0" } }
      }
    },
    dataText: {
      font: { name: "Calibri", sz: 10, color: { rgb: "1E293B" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: { bottom: { style: "thin", color: { rgb: "E6ECF2" } } }
    },
    dataCode: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "3B5266" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: { bottom: { style: "thin", color: { rgb: "E6ECF2" } } }
    },
    dataNum: {
      font: { name: "Calibri", sz: 10, color: { rgb: "1E293B" } },
      numFmt: ZAR_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: { bottom: { style: "thin", color: { rgb: "E6ECF2" } } }
    },
    dataPct: {
      font: { name: "Calibri", sz: 10, color: { rgb: "5A6B7C" } },
      numFmt: PCT_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: { bottom: { style: "thin", color: { rgb: "E6ECF2" } } }
    },
    subtotalText: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "3B5266" } },
      fill: { fgColor: { rgb: "EAF0F6" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: {
        top: { style: "thin", color: { rgb: "BFCDE0" } },
        bottom: { style: "thin", color: { rgb: "BFCDE0" } }
      }
    },
    subtotalNum: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "3B5266" } },
      fill: { fgColor: { rgb: "EAF0F6" } },
      numFmt: ZAR_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "thin", color: { rgb: "BFCDE0" } },
        bottom: { style: "thin", color: { rgb: "BFCDE0" } }
      }
    },
    subtotalPct: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "3B5266" } },
      fill: { fgColor: { rgb: "EAF0F6" } },
      numFmt: PCT_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "thin", color: { rgb: "BFCDE0" } },
        bottom: { style: "thin", color: { rgb: "BFCDE0" } }
      }
    },
    kpiText: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "234E36" } },
      fill: { fgColor: { rgb: "DDECE3" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: {
        top: { style: "medium", color: { rgb: "9EC4AE" } },
        bottom: { style: "medium", color: { rgb: "9EC4AE" } }
      }
    },
    kpiNum: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "234E36" } },
      fill: { fgColor: { rgb: "DDECE3" } },
      numFmt: ZAR_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "medium", color: { rgb: "9EC4AE" } },
        bottom: { style: "medium", color: { rgb: "9EC4AE" } }
      }
    },
    kpiPct: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "234E36" } },
      fill: { fgColor: { rgb: "DDECE3" } },
      numFmt: PCT_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "medium", color: { rgb: "9EC4AE" } },
        bottom: { style: "medium", color: { rgb: "9EC4AE" } }
      }
    },
    ownerText: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "33383F" } },
      fill: { fgColor: { rgb: "EFECE6" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: {
        top: { style: "medium", color: { rgb: "C9C1B4" } },
        bottom: { style: "medium", color: { rgb: "C9C1B4" } }
      }
    },
    ownerNum: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "33383F" } },
      fill: { fgColor: { rgb: "EFECE6" } },
      numFmt: ZAR_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "medium", color: { rgb: "C9C1B4" } },
        bottom: { style: "medium", color: { rgb: "C9C1B4" } }
      }
    },
    ownerPct: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "33383F" } },
      fill: { fgColor: { rgb: "EFECE6" } },
      numFmt: PCT_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "medium", color: { rgb: "C9C1B4" } },
        bottom: { style: "medium", color: { rgb: "C9C1B4" } }
      }
    },
    tdkText: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "29485C" } },
      fill: { fgColor: { rgb: "E1ECF2" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: {
        top: { style: "medium", color: { rgb: "B6CCD9" } },
        bottom: { style: "medium", color: { rgb: "B6CCD9" } }
      }
    },
    tdkNum: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "29485C" } },
      fill: { fgColor: { rgb: "E1ECF2" } },
      numFmt: ZAR_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "medium", color: { rgb: "B6CCD9" } },
        bottom: { style: "medium", color: { rgb: "B6CCD9" } }
      }
    },
    tdkPct: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "29485C" } },
      fill: { fgColor: { rgb: "E1ECF2" } },
      numFmt: PCT_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "medium", color: { rgb: "B6CCD9" } },
        bottom: { style: "medium", color: { rgb: "B6CCD9" } }
      }
    },
    reconText: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "334155" } },
      fill: { fgColor: { rgb: "ECEFF3" } },
      alignment: { vertical: "center", horizontal: "left" },
      border: {
        top: { style: "thin", color: { rgb: "CBD5E1" } },
        bottom: { style: "double", color: { rgb: "94A3B8" } }
      }
    },
    reconNum: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "334155" } },
      fill: { fgColor: { rgb: "ECEFF3" } },
      numFmt: ZAR_FORMAT,
      alignment: { vertical: "center", horizontal: "right" },
      border: {
        top: { style: "thin", color: { rgb: "CBD5E1" } },
        bottom: { style: "double", color: { rgb: "94A3B8" } }
      }
    }
  };

  function colLetter(zeroIdx) {
    var s = "";
    var n = zeroIdx + 1;
    while (n > 0) {
      var mod = (n - 1) % 26;
      s = String.fromCharCode(65 + mod) + s;
      n = Math.floor((n - mod) / 26);
    }
    return s;
  }

  function applyRowStyle(ws, rowIdx1Based, colCount, styleObj) {
    for (var c = 0; c < colCount; c++) {
      var addr = colLetter(c) + rowIdx1Based;
      if (!ws[addr]) ws[addr] = { t: "s", v: "" };
      ws[addr].s = styleObj;
    }
  }

  /* ========================================================================
     2. SINGLE-MONTH MULTI-TAB WORKBOOK EXPORT (WITH LIVE EXCEL FORMULAS)
     ======================================================================== */
  function exportSingleMonthWorkbook() {
    if (typeof window.XLSX === "undefined") {
      alert("Excel export library (xlsx-js-style) is still loading. Please try again in 2 seconds.");
      return;
    }

    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var pnl = Core.computePnL(appState.transactions, {
      taxBasis: appState.taxBasis,
      t1Cutoff: appState.t1Cutoff
    });
    var monthLabel = Core.formatMonthLabel(appState.reportingMonth);
    var genText = Core.formatGeneratedDate();
    var storeOnly = appState.exportScope === "STORE_ONLY";
    var hideZero = Boolean(appState.hideZeroPnl);

    var wb = window.XLSX.utils.book_new();

    /* ----------------------------------------------------------------------
       SHEET 2 DATA PREP: 2_Vendor_Mapping_Audit (Built first to get exact row count)
       ---------------------------------------------------------------------- */
    var auditRows = [
      ["Sabino Canyon Spur - Vendor Mapping & Ledger Audit (" + monthLabel + ")"],
      [genText + " | Basis: " + (appState.taxBasis === "EXCLUSIVE" ? "Excl. 15% VAT" : "Bank VAT Inclusive")],
      [],
      ["Date", "Bank Description", "Original Reference", "Effective Amount (ZAR)", "GL Code", "GL Account Name", "USAR Section", "Status", "VAT Rule", "Raw Bank Amount (ZAR)"]
    ];

    pnl.lines.forEach(function (ln) {
      var acc = Core.GL_MAP[ln.glCode] || { name: "Unclassified", section: "SEC_4" };
      var sec = Core.SECTIONS.find(function (s) { return s.id === acc.section; });
      auditRows.push([
        ln.date || "",
        ln.description || "",
        ln.originalDescription || "",
        Number((ln.effectiveAmount || 0).toFixed(2)),
        ln.glCode || "",
        acc.name,
        sec ? sec.title : "",
        ln.status || "MAPPED",
        ln.vatOverride || "AUTO",
        Number((ln.rawAmount || 0).toFixed(2))
      ]);
    });

    var lastAuditRow = Math.max(5, auditRows.length);
    var auditGlRange = "'2_Vendor_Mapping_Audit'!$E$5:$E$" + lastAuditRow;
    var auditEffRange = "'2_Vendor_Mapping_Audit'!$D$5:$D$" + lastAuditRow;
    var auditRawRange = "'2_Vendor_Mapping_Audit'!$J$5:$J$" + lastAuditRow;

    /* ----------------------------------------------------------------------
       SHEET 1: 1_2026_Income_Statement
       ---------------------------------------------------------------------- */
    var pnlAoA = [
      ["Sabino Canyon Spur - Income Statement " + monthLabel],
      [genText],
      [],
      ["GL Code", "Account / Category", "Amount (ZAR)", "% of Turnover"]
    ];
    var pnlMeta = [
      { kind: "title" },
      { kind: "subline" },
      { kind: "blank" },
      { kind: "header" }
    ];

    var revTotalRow = 5;

    function appendPnLSection(secId, subtotalLabel, customSubKind) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      pnlAoA.push([sec.codeRange, sec.title, "", ""]);
      pnlMeta.push({ kind: "cat" });

      var startRow = pnlAoA.length + 1;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var cachedVal = pnl.glTotals[acc.code] || 0;
        if (hideZero && Math.abs(cachedVal) < 0.005) return;

        var r1 = pnlAoA.length + 1;
        var formulaStr = secId === "SEC_1"
          ? ('SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"' + acc.code + '")')
          : ('-SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"' + acc.code + '")');

        pnlAoA.push([
          acc.code,
          acc.name,
          { t: "n", f: formulaStr, v: Number(cachedVal.toFixed(2)) },
          { t: "n", f: "IFERROR(C" + r1 + "/$C$" + revTotalRow + ",0)", v: pnl.totalRevenue ? (cachedVal / pnl.totalRevenue) : 0 }
        ]);
        pnlMeta.push({ kind: "account" });
      });

      var endRow = pnlAoA.length;
      var subRow = pnlAoA.length + 1;
      var secSumCached = 0;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section === secId) secSumCached += pnl.glTotals[acc.code] || 0;
      });

      var sumFormula = endRow >= startRow ? ("SUM(C" + startRow + ":C" + endRow + ")") : "0";
      pnlAoA.push([
        "",
        subtotalLabel,
        { t: "n", f: sumFormula, v: Number(secSumCached.toFixed(2)) },
        { t: "n", f: "IFERROR(C" + subRow + "/$C$" + revTotalRow + ",0)", v: pnl.totalRevenue ? (secSumCached / pnl.totalRevenue) : 0 }
      ]);
      pnlMeta.push({ kind: customSubKind || "subtotal" });
      return subRow;
    }

    function appendPnLKpi(label, formulaStr, cachedVal, kind) {
      var r1 = pnlAoA.length + 1;
      pnlAoA.push([
        "",
        label,
        { t: "n", f: formulaStr, v: Number(cachedVal.toFixed(2)) },
        { t: "n", f: "IFERROR(C" + r1 + "/$C$" + revTotalRow + ",0)", v: pnl.totalRevenue ? (cachedVal / pnl.totalRevenue) : 0 }
      ]);
      pnlMeta.push({ kind: kind || "kpi" });
      return r1;
    }

    /* Fix revenue total row index dynamically before rendering */
    var visibleRevCount = Core.CHART_OF_ACCOUNTS.filter(function (a) {
      return a.section === "SEC_1" && (!hideZero || Math.abs(pnl.glTotals[a.code] || 0) >= 0.005);
    }).length;
    revTotalRow = 4 + 1 + visibleRevCount + 1;

    var rRev = appendPnLSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)");
    var rCogs = appendPnLSection("SEC_2", "TOTAL COST OF SALES");
    var rGp = appendPnLKpi("GROSS PROFIT", "C" + rRev + "-C" + rCogs, pnl.grossProfit, "kpi");

    var rLab = appendPnLSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS");
    appendPnLKpi("PRIME COST (COGS + LABOUR)", "C" + rCogs + "+C" + rLab, pnl.primeCost, "subtotal");

    var rCtrl = appendPnLSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES");
    var rCp = appendPnLKpi("CONTROLLABLE PROFIT", "C" + rGp + "-C" + rLab + "-C" + rCtrl, pnl.controllableProfit, "kpi");

    var rOcc = appendPnLSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS");
    var rEbitda = appendPnLKpi("EBITDA", "C" + rCp + "-C" + rOcc, pnl.ebitda, "subtotal");

    var rNonOp = appendPnLSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS");
    var rNpbt = appendPnLKpi("NET PROFIT BEFORE TAX (Store Operating P&L)", "C" + rEbitda + "-C" + rNonOp, pnl.storeNetProfit, "kpi");

    var rOwner = null;
    var rTdk = null;
    var rSurplus = null;
    if (!storeOnly) {
      rOwner = appendPnLSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "subtotal");
      rTdk = appendPnLSection("SEC_TDK", "TOTAL TDK", "tdk");
      rSurplus = appendPnLKpi("NET SURPLUS (AFTER OWNER & TDK)", "C" + rNpbt + "-C" + rOwner + "-C" + rTdk, pnl.trueNetSurplus, "owner");
    }

    var wsPnl = window.XLSX.utils.aoa_to_sheet(pnlAoA);
    wsPnl["!cols"] = [{ wch: 12 }, { wch: 52 }, { wch: 18 }, { wch: 15 }];
    wsPnl["!rows"] = [{ hpt: 24 }, { hpt: 18 }, { hpt: 10 }, { hpt: 24 }];

    pnlMeta.forEach(function (m, idx) {
      var r = idx + 1;
      if (m.kind === "title") wsPnl["A" + r].s = STYLES.title;
      else if (m.kind === "subline") wsPnl["A" + r].s = STYLES.subline;
      else if (m.kind === "header") {
        wsPnl["A" + r].s = STYLES.tableHeader;
        wsPnl["B" + r].s = STYLES.tableHeader;
        wsPnl["C" + r].s = STYLES.tableHeaderNum;
        wsPnl["D" + r].s = STYLES.tableHeaderNum;
      } else if (m.kind === "cat") {
        applyRowStyle(wsPnl, r, 4, STYLES.catHeader);
      } else if (m.kind === "account") {
        wsPnl["A" + r].s = STYLES.dataCode;
        wsPnl["B" + r].s = STYLES.dataText;
        wsPnl["C" + r].s = STYLES.dataNum;
        wsPnl["D" + r].s = STYLES.dataPct;
      } else if (m.kind === "subtotal") {
        wsPnl["A" + r].s = STYLES.subtotalText;
        wsPnl["B" + r].s = STYLES.subtotalText;
        wsPnl["C" + r].s = STYLES.subtotalNum;
        wsPnl["D" + r].s = STYLES.subtotalPct;
      } else if (m.kind === "kpi") {
        wsPnl["A" + r].s = STYLES.kpiText;
        wsPnl["B" + r].s = STYLES.kpiText;
        wsPnl["C" + r].s = STYLES.kpiNum;
        wsPnl["D" + r].s = STYLES.kpiPct;
      } else if (m.kind === "tdk") {
        wsPnl["A" + r].s = STYLES.tdkText;
        wsPnl["B" + r].s = STYLES.tdkText;
        wsPnl["C" + r].s = STYLES.tdkNum;
        wsPnl["D" + r].s = STYLES.tdkPct;
      } else if (m.kind === "owner") {
        wsPnl["A" + r].s = STYLES.ownerText;
        wsPnl["B" + r].s = STYLES.ownerText;
        wsPnl["C" + r].s = STYLES.ownerNum;
        wsPnl["D" + r].s = STYLES.ownerPct;
      }
    });

    window.XLSX.utils.book_append_sheet(wb, wsPnl, "1_2026_Income_Statement");

    /* ----------------------------------------------------------------------
       SHEET 2: 2_Vendor_Mapping_Audit
       ---------------------------------------------------------------------- */
    var wsAudit = window.XLSX.utils.aoa_to_sheet(auditRows);
    wsAudit["!cols"] = [
      { wch: 13 }, { wch: 42 }, { wch: 34 }, { wch: 18 },
      { wch: 10 }, { wch: 36 }, { wch: 28 }, { wch: 15 }, { wch: 14 }, { wch: 18 }
    ];
    wsAudit["A1"].s = STYLES.title;
    wsAudit["A2"].s = STYLES.subline;
    for (var ac = 0; ac < 10; ac++) {
      var hAddr = colLetter(ac) + "4";
      wsAudit[hAddr].s = (ac === 3 || ac === 9) ? STYLES.tableHeaderNum : STYLES.tableHeader;
    }
    for (var ar = 5; ar <= auditRows.length; ar++) {
      wsAudit["A" + ar].s = STYLES.dataText;
      wsAudit["B" + ar].s = STYLES.dataText;
      wsAudit["C" + ar].s = STYLES.dataText;
      wsAudit["D" + ar].s = STYLES.dataNum;
      wsAudit["E" + ar].s = STYLES.dataCode;
      wsAudit["F" + ar].s = STYLES.dataText;
      wsAudit["G" + ar].s = STYLES.dataText;
      wsAudit["H" + ar].s = STYLES.dataText;
      wsAudit["I" + ar].s = STYLES.dataText;
      wsAudit["J" + ar].s = STYLES.dataNum;
    }
    window.XLSX.utils.book_append_sheet(wb, wsAudit, "2_Vendor_Mapping_Audit");

    /* ----------------------------------------------------------------------
       SHEET 3: 3_Bank_vs_2026_Comparison (RECONCILIATION BRIDGE)
       ---------------------------------------------------------------------- */
    var bridgeAoA = [
      ["Sabino Canyon Spur - Bank Statement vs. 2026 P&L Reconciliation (" + monthLabel + ")"],
      [genText],
      [],
      ["Reconciliation Bridge Step", "Amount (ZAR)"],
      ["A. Raw Bank Statement Cash Movement", ""],
      ["Total Bank Inflows (Deposits & Card Settlements)", { t: "n", f: 'SUMIF(' + auditRawRange + ',">0")', v: Number(pnl.rawInflows.toFixed(2)) }],
      ["Total Bank Outflows (Payments, Debit Orders & Fees)", { t: "n", f: 'SUMIF(' + auditRawRange + ',"<0")', v: Number(pnl.rawOutflows.toFixed(2)) }],
      ["Net Bank Cash Movement (Inflows less Outflows)", { t: "n", f: "B6+B7", v: Number(pnl.rawBankNetMovement.toFixed(2)) }],
      ["B. Tax & Balance Sheet / Non-P&L Adjustments", ""],
      ["Less: 15% Input/Output VAT Extracted", { t: "n", f: "SUM(" + auditEffRange + ")-B8", v: Number((-pnl.vatExtractedNet).toFixed(2)) }],
      ["Less: BS-VAT (SARS VAT201 Settlements)", { t: "n", f: '-SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"BS-VAT")', v: Number((-(pnl.glTotals["BS-VAT"] || 0)).toFixed(2)) }],
      ["Less: BS-CAP (Loans & CapEx)", { t: "n", f: '-SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"BS-CAP")', v: Number((-(pnl.glTotals["BS-CAP"] || 0)).toFixed(2)) }],
      ["Less: EXCLUDE (Waiter Tips / Advance X & Inter-Account Transfers)", { t: "n", f: '-SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"EXCLUDE")', v: Number((-(pnl.glTotals["EXCLUDE"] || 0)).toFixed(2)) }],
      ["NET SURPLUS (AFTER OWNER & TDK)", { t: "n", f: "B8+SUM(B10:B13)", v: Number(pnl.trueNetSurplus.toFixed(2)) }],
      ["C. Owner & TDK Expenditure Bridge (9010–9090 & TDK)", ""],
      ["Add Back: Total Owner Drawings & Personal Spend (9010–9090)", { t: "n", f: rOwner ? ("'1_2026_Income_Statement'!C" + rOwner) : Number(pnl.totalOwnerSpend.toFixed(2)), v: Number(pnl.totalOwnerSpend.toFixed(2)) }],
      ["Add Back: Total TDK Entries (Knysna / TDK)", { t: "n", f: rTdk ? ("'1_2026_Income_Statement'!C" + rTdk) : Number(pnl.totalTdk.toFixed(2)), v: Number(pnl.totalTdk.toFixed(2)) }],
      ["NET PROFIT BEFORE TAX (2026 Spur Store Operating P&L)", { t: "n", f: "B14+B16+B17", v: Number(pnl.storeNetProfit.toFixed(2)) }],
      ["Reconciliation Checksum Variance (Must Equal R 0.00)", { t: "n", f: "B18-'1_2026_Income_Statement'!C" + rNpbt, v: 0 }]
    ];

    var wsBridge = window.XLSX.utils.aoa_to_sheet(bridgeAoA);
    wsBridge["!cols"] = [{ wch: 62 }, { wch: 22 }];
    wsBridge["A1"].s = STYLES.title;
    wsBridge["A2"].s = STYLES.subline;
    wsBridge["A4"].s = STYLES.tableHeader;
    wsBridge["B4"].s = STYLES.tableHeaderNum;

    [5, 9, 15].forEach(function (r) { applyRowStyle(wsBridge, r, 2, STYLES.catHeader); });
    [6, 7, 10, 11, 12, 13, 16, 17].forEach(function (r) {
      wsBridge["A" + r].s = STYLES.dataText;
      wsBridge["B" + r].s = STYLES.dataNum;
    });
    wsBridge["A8"].s = STYLES.subtotalText; wsBridge["B8"].s = STYLES.subtotalNum;
    wsBridge["A14"].s = STYLES.ownerText; wsBridge["B14"].s = STYLES.ownerNum;
    wsBridge["A18"].s = STYLES.kpiText; wsBridge["B18"].s = STYLES.kpiNum;
    wsBridge["A19"].s = STYLES.reconText; wsBridge["B19"].s = STYLES.reconNum;

    window.XLSX.utils.book_append_sheet(wb, wsBridge, "3_Bank_vs_2026_Comparison");

    /* ----------------------------------------------------------------------
       SHEET 4: 4_GL_Codes_Reference
       ---------------------------------------------------------------------- */
    var refAoA = [
      ["Sabino Canyon Spur - 2026 USAR, Owner & TDK Chart of Accounts Reference"],
      [genText],
      [],
      ["GL Code", "USAR Section", "Account Name", "SARS VAT Rule", "Auto-Mapping Keywords", "Active Period Total (ZAR)"]
    ];

    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === acc.section; });
      var fStr = (acc.section === "SEC_1" || acc.section === "SEC_8")
        ? ('SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"' + acc.code + '")')
        : ('-SUMIFS(' + auditEffRange + ',' + auditGlRange + ',"' + acc.code + '")');

      refAoA.push([
        acc.code,
        sec ? sec.title : "",
        acc.name,
        acc.vatMode === "STD_15" ? "15% Standard Vatable" : "0% / Non-Vatable",
        acc.keywords,
        { t: "n", f: fStr, v: Number((pnl.glTotals[acc.code] || 0).toFixed(2)) }
      ]);
    });

    var wsRef = window.XLSX.utils.aoa_to_sheet(refAoA);
    wsRef["!cols"] = [{ wch: 11 }, { wch: 30 }, { wch: 44 }, { wch: 22 }, { wch: 48 }, { wch: 20 }];
    wsRef["A1"].s = STYLES.title;
    wsRef["A2"].s = STYLES.subline;
    for (var rc = 0; rc < 6; rc++) {
      wsRef[colLetter(rc) + "4"].s = rc === 5 ? STYLES.tableHeaderNum : STYLES.tableHeader;
    }
    for (var rr = 5; rr <= refAoA.length; rr++) {
      wsRef["A" + rr].s = STYLES.dataCode;
      wsRef["B" + rr].s = STYLES.dataText;
      wsRef["C" + rr].s = STYLES.dataText;
      wsRef["D" + rr].s = STYLES.dataText;
      wsRef["E" + rr].s = STYLES.dataText;
      wsRef["F" + rr].s = STYLES.dataNum;
    }
    window.XLSX.utils.book_append_sheet(wb, wsRef, "4_GL_Codes_Reference");

    var fileName = "Sabino_Canyon_Spur_2026_PnL_" + (appState.reportingMonth || "2026-09") + ".xlsx";
    window.XLSX.writeFile(wb, fileName);
  }

  /* ========================================================================
     3. MONTH-OVER-MONTH (MARCH – FEBRUARY FY) WORKBOOK EXPORT
     ======================================================================== */
  function exportMomWorkbook(fyStartYear) {
    if (typeof window.XLSX === "undefined") {
      alert("Excel export library (xlsx-js-style) is still loading. Please try again in 2 seconds.");
      return;
    }
    if (!window.SabinoMoM) {
      alert("Month-over-Month engine is not ready yet.");
      return;
    }

    var fy = fyStartYear || window.SabinoMoM.getSelectedFyStart();
    var matrix = window.SabinoMoM.buildFiscalYearMatrix(fy);
    var appState = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var storeOnly = appState.exportScope === "STORE_ONLY";
    var hideZero = Boolean(appState.hideZeroPnl);

    /* Title Row 1 ONLY (No Generated subline on MoM exports) */
    var headerRow = ["GL Code", "Account / Category"];
    matrix.months.forEach(function (m) { headerRow.push(m.shortLabel); });
    headerRow.push("FY YTD");

    var aoa = [
      ["Sabino Canyon Spur - Month-over-Month Income Statement (FY " + fy + "/" + (fy + 1) + ")"],
      [],
      headerRow
    ];
    var meta = [
      { kind: "title" },
      { kind: "blank" },
      { kind: "header" }
    ];

    function appendMomSection(secId, subtotalLabel, customSubKind) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var catRow = [sec.codeRange, sec.title];
      for (var i = 0; i < 13; i++) catRow.push("");
      aoa.push(catRow);
      meta.push({ kind: "cat" });

      var startRow = aoa.length + 1;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var ytdVal = matrix.ytd.glTotals[acc.code] || 0;
        var anyNonZero = matrix.months.some(function (m) { return Math.abs(m.glTotals[acc.code] || 0) >= 0.005; });
        if (hideZero && !anyNonZero && Math.abs(ytdVal) < 0.005) return;

        var r1 = aoa.length + 1;
        var row = [acc.code, acc.name];
        matrix.months.forEach(function (m) {
          row.push(Number((m.glTotals[acc.code] || 0).toFixed(2)));
        });
        row.push({ t: "n", f: "SUM(C" + r1 + ":N" + r1 + ")", v: Number(ytdVal.toFixed(2)) });
        aoa.push(row);
        meta.push({ kind: "account" });
      });

      var endRow = aoa.length;
      var subRow = aoa.length + 1;
      var sRow = ["", subtotalLabel];
      for (var c = 2; c <= 14; c++) {
        var col = colLetter(c);
        var fStr = endRow >= startRow ? ("SUM(" + col + startRow + ":" + col + endRow + ")") : "0";
        var cached = 0;
        if (c < 14) {
          Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
            if (acc.section === secId) cached += matrix.months[c - 2].glTotals[acc.code] || 0;
          });
        } else {
          Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
            if (acc.section === secId) cached += matrix.ytd.glTotals[acc.code] || 0;
          });
        }
        sRow.push({ t: "n", f: fStr, v: Number(cached.toFixed(2)) });
      }
      aoa.push(sRow);
      meta.push({ kind: customSubKind || "subtotal" });
      return subRow;
    }

    function appendMomKpi(label, buildFormulaFn, metricKey, kind) {
      var r1 = aoa.length + 1;
      var row = ["", label];
      for (var c = 2; c <= 14; c++) {
        var col = colLetter(c);
        var cached = c < 14 ? matrix.months[c - 2][metricKey] : matrix.ytd[metricKey];
        row.push({ t: "n", f: buildFormulaFn(col), v: Number((cached || 0).toFixed(2)) });
      }
      aoa.push(row);
      meta.push({ kind: kind || "kpi" });
      return r1;
    }

    var rRev = appendMomSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)");
    var rCogs = appendMomSection("SEC_2", "TOTAL COST OF SALES");
    var rGp = appendMomKpi("GROSS PROFIT", function (col) { return col + rRev + "-" + col + rCogs; }, "grossProfit", "kpi");

    var rLab = appendMomSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS");
    appendMomKpi("PRIME COST (COGS + LABOUR)", function (col) { return col + rCogs + "+" + col + rLab; }, "primeCost", "subtotal");

    var rCtrl = appendMomSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES");
    var rCp = appendMomKpi("CONTROLLABLE PROFIT", function (col) { return col + rGp + "-" + col + rLab + "-" + col + rCtrl; }, "controllableProfit", "kpi");

    var rOcc = appendMomSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS");
    var rEbitda = appendMomKpi("EBITDA", function (col) { return col + rCp + "-" + col + rOcc; }, "ebitda", "subtotal");

    var rNonOp = appendMomSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS");
    var rNpbt = appendMomKpi("NET PROFIT BEFORE TAX (Store Operating P&L)", function (col) { return col + rEbitda + "-" + col + rNonOp; }, "storeNetProfit", "kpi");

    if (!storeOnly) {
      var rOwner = appendMomSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "subtotal");
      var rTdk = appendMomSection("SEC_TDK", "TOTAL TDK", "tdk");
      appendMomKpi("NET SURPLUS (AFTER OWNER & TDK)", function (col) { return col + rNpbt + "-" + col + rOwner + "-" + col + rTdk; }, "trueNetSurplus", "owner");
    }

    var wb = window.XLSX.utils.book_new();
    var ws = window.XLSX.utils.aoa_to_sheet(aoa);
    var cols = [{ wch: 10 }, { wch: 44 }];
    for (var m = 0; m < 12; m++) cols.push({ wch: 14 });
    cols.push({ wch: 16 });
    ws["!cols"] = cols;

    meta.forEach(function (m, idx) {
      var r = idx + 1;
      if (m.kind === "title") ws["A" + r].s = STYLES.title;
      else if (m.kind === "header") {
        ws["A" + r].s = STYLES.tableHeader;
        ws["B" + r].s = STYLES.tableHeader;
        for (var c = 2; c < 14; c++) ws[colLetter(c) + r].s = STYLES.tableHeaderNum;
        ws["O" + r].s = STYLES.tableHeaderDarkNum;
      } else if (m.kind === "cat") {
        applyRowStyle(ws, r, 15, STYLES.catHeader);
      } else if (m.kind === "account") {
        ws["A" + r].s = STYLES.dataCode;
        ws["B" + r].s = STYLES.dataText;
        for (var c2 = 2; c2 <= 14; c2++) ws[colLetter(c2) + r].s = STYLES.dataNum;
      } else if (m.kind === "subtotal") {
        ws["A" + r].s = STYLES.subtotalText;
        ws["B" + r].s = STYLES.subtotalText;
        for (var c3 = 2; c3 <= 14; c3++) ws[colLetter(c3) + r].s = STYLES.subtotalNum;
      } else if (m.kind === "kpi") {
        ws["A" + r].s = STYLES.kpiText;
        ws["B" + r].s = STYLES.kpiText;
        for (var c4 = 2; c4 <= 14; c4++) ws[colLetter(c4) + r].s = STYLES.kpiNum;
      } else if (m.kind === "tdk") {
        ws["A" + r].s = STYLES.tdkText;
        ws["B" + r].s = STYLES.tdkText;
        for (var c5 = 2; c5 <= 14; c5++) ws[colLetter(c5) + r].s = STYLES.tdkNum;
      } else if (m.kind === "owner") {
        ws["A" + r].s = STYLES.ownerText;
        ws["B" + r].s = STYLES.ownerText;
        for (var c6 = 2; c6 <= 14; c6++) ws[colLetter(c6) + r].s = STYLES.ownerNum;
      }
    });

    window.XLSX.utils.book_append_sheet(wb, ws, "4_Month_over_Month_PnL");
    window.XLSX.writeFile(wb, "Sabino_Canyon_Spur_MoM_FY_" + fy + "_" + (fy + 1) + ".xlsx");
  }

  /* ========================================================================
     4. OFFLINE PWA SERVICE WORKER REGISTRATION (BLOB WORKER)
     ======================================================================== */
  function registerOfflineServiceWorker() {
    if (!("serviceWorker" in navigator)) return;
    try {
      var swCode = [
        "const CACHE_NAME = 'sabino-bank-pnl-cache-v1';",
        "self.addEventListener('install', (e) => { self.skipWaiting(); });",
        "self.addEventListener('activate', (e) => { e.waitUntil(self.clients.claim()); });",
        "self.addEventListener('fetch', (e) => {",
        "  if (e.request.method !== 'GET') return;",
        "  e.respondWith(",
        "    fetch(e.request).then((res) => {",
        "      const copy = res.clone();",
        "      caches.open(CACHE_NAME).then((cache) => cache.put(e.request, copy));",
        "      return res;",
        "    }).catch(() => caches.match(e.request))",
        "  );",
        "});"
      ].join("\n");

      var blob = new Blob([swCode], { type: "application/javascript" });
      var swUrl = URL.createObjectURL(blob);
      navigator.serviceWorker.register(swUrl).catch(function () {
        /* Fallback cleanly when hosted under strict CSP */
      });
    } catch (e) {
      /* Safe ignore on file:// protocol */
    }
  }

  window.SabinoExcel = {
    exportSingleMonthWorkbook: exportSingleMonthWorkbook,
    exportMomWorkbook: exportMomWorkbook
  };

  document.addEventListener("DOMContentLoaded", registerOfflineServiceWorker);

})(window);
