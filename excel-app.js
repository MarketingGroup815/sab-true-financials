/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 5: excel-app.js (Styled Formula-Driven Single-Month & MoM .XLSX)
   ========================================================================== */

(function (window) {
  "use strict";

  var Core = window.SabinoCore;
  var App = window.SabinoApp;

  if (!Core || !App) {
    console.error("SabinoCore and SabinoApp must be loaded before excel-app.js");
    return;
  }

  /* ========================================================================
     1. PASTEL MALE EXCEL STYLES (XLSX-JS-STYLE)
     ======================================================================== */
  var ZAR_FMT = '"R "#,##0.00;("R "#,##0.00);"-"';
  var PCT_FMT = "0.0%";

  var BORDER_THIN = {
    top: { style: "thin", color: { rgb: "D5DEE6" } },
    bottom: { style: "thin", color: { rgb: "D5DEE6" } },
    left: { style: "thin", color: { rgb: "D5DEE6" } },
    right: { style: "thin", color: { rgb: "D5DEE6" } }
  };

  var BORDER_SUBTOTAL = {
    top: { style: "thin", color: { rgb: "9FB1C2" } },
    bottom: { style: "double", color: { rgb: "3B5266" } },
    left: { style: "thin", color: { rgb: "D5DEE6" } },
    right: { style: "thin", color: { rgb: "D5DEE6" } }
  };

  var STYLES = {
    title: {
      font: { name: "Calibri", sz: 14, bold: true, color: { rgb: "3B5266" } },
      alignment: { vertical: "center", horizontal: "left" }
    },
    subline: {
      font: { name: "Calibri", sz: 10, italic: true, color: { rgb: "5A6B7C" } },
      alignment: { vertical: "center", horizontal: "left" }
    },
    tableHeader: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "3B5266" } },
      border: BORDER_THIN,
      alignment: { vertical: "center", horizontal: "left" }
    },
    tableHeaderRight: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "3B5266" } },
      border: BORDER_THIN,
      alignment: { vertical: "center", horizontal: "right" }
    },
    catHeader: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "1E293B" } },
      fill: { fgColor: { rgb: "DCE5EE" } },
      border: BORDER_THIN,
      alignment: { vertical: "center", horizontal: "left" }
    },
    dataText: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "1E293B" } },
      border: BORDER_THIN,
      alignment: { vertical: "center", horizontal: "left" }
    },
    dataCode: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "3B5266" } },
      border: BORDER_THIN,
      alignment: { vertical: "center", horizontal: "left" }
    },
    dataNum: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "1E293B" } },
      border: BORDER_THIN,
      numFmt: ZAR_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    dataPct: {
      font: { name: "Calibri", sz: 10, color: { rgb: "5A6B7C" } },
      border: BORDER_THIN,
      numFmt: PCT_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    pctSubText: {
      font: { name: "Calibri", sz: 9.5, italic: true, color: { rgb: "5A6B7C" } },
      fill: { fgColor: { rgb: "F8FAFC" } },
      border: BORDER_THIN,
      alignment: { vertical: "center", horizontal: "left" }
    },
    pctSubNum: {
      font: { name: "Calibri", sz: 9.5, italic: true, color: { rgb: "5A6B7C" } },
      fill: { fgColor: { rgb: "F8FAFC" } },
      border: BORDER_THIN,
      numFmt: PCT_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    subtotalText: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "3B5266" } },
      fill: { fgColor: { rgb: "EAF0F6" } },
      border: BORDER_SUBTOTAL,
      alignment: { vertical: "center", horizontal: "left" }
    },
    subtotalNum: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "3B5266" } },
      fill: { fgColor: { rgb: "EAF0F6" } },
      border: BORDER_SUBTOTAL,
      numFmt: ZAR_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    subtotalPct: {
      font: { name: "Calibri", sz: 10, bold: true, color: { rgb: "3B5266" } },
      fill: { fgColor: { rgb: "EAF0F6" } },
      border: BORDER_SUBTOTAL,
      numFmt: PCT_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    kpiSageText: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "234E36" } },
      fill: { fgColor: { rgb: "DDECE3" } },
      border: BORDER_SUBTOTAL,
      alignment: { vertical: "center", horizontal: "left" }
    },
    kpiSageNum: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "234E36" } },
      fill: { fgColor: { rgb: "DDECE3" } },
      border: BORDER_SUBTOTAL,
      numFmt: ZAR_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    kpiSagePct: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "234E36" } },
      fill: { fgColor: { rgb: "DDECE3" } },
      border: BORDER_SUBTOTAL,
      numFmt: PCT_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    ownerSandText: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "33383F" } },
      fill: { fgColor: { rgb: "EFECE6" } },
      border: BORDER_SUBTOTAL,
      alignment: { vertical: "center", horizontal: "left" }
    },
    ownerSandNum: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "33383F" } },
      fill: { fgColor: { rgb: "EFECE6" } },
      border: BORDER_SUBTOTAL,
      numFmt: ZAR_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    },
    ownerSandPct: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "33383F" } },
      fill: { fgColor: { rgb: "EFECE6" } },
      border: BORDER_SUBTOTAL,
      numFmt: PCT_FMT,
      alignment: { vertical: "center", horizontal: "right" }
    }
  };

  function colLetter(idx) {
    var s = "";
    var n = idx + 1;
    while (n > 0) {
      var mod = (n - 1) % 26;
      s = String.fromCharCode(65 + mod) + s;
      n = Math.floor((n - mod) / 26);
    }
    return s;
  }

  function cell(val, style, formula) {
    var c = { s: style };
    if (formula) {
      c.t = "n";
      c.f = formula;
      c.v = typeof val === "number" ? val : 0;
    } else if (typeof val === "number") {
      c.t = "n";
      c.v = val;
    } else {
      c.t = "s";
      c.v = val === null || val === undefined ? "" : String(val);
    }
    return c;
  }

  function buildSheetFromRows(rows, colWidths) {
    var ws = {};
    var maxCol = 0;
    rows.forEach(function (rArr, rIdx) {
      if (rArr.length > maxCol) maxCol = rArr.length;
      rArr.forEach(function (cObj, cIdx) {
        if (cObj !== null && cObj !== undefined) {
          ws[colLetter(cIdx) + (rIdx + 1)] = cObj;
        }
      });
    });
    ws["!ref"] = "A1:" + colLetter(Math.max(0, maxCol - 1)) + Math.max(1, rows.length);
    if (colWidths) {
      ws["!cols"] = colWidths.map(function (w) { return { wch: w }; });
    }
    return ws;
  }

  /* ========================================================================
     2. SINGLE-MONTH 3-TAB FORMULA-DRIVEN EXCEL WORKBOOK
     ======================================================================== */
  function exportSingleMonthWorkbook() {
    if (typeof window.XLSX === "undefined") {
      alert("Excel library (xlsx-js-style) is still loading. Please try again in 2 seconds.");
      return;
    }

    var state = App.getState();
    var pnl = App.getComputedPnL();
    var monthLabel = Core.formatMonthLabel(state.reportingMonth);
    var genSubline = Core.formatGeneratedDate();
    var includeOwner = state.exportScope !== "STORE_ONLY";
    var hideZero = Boolean(state.hideZeroPnl);

    /* ----------------------------------------------------------------------
       TAB 2 DATA FIRST (SO WE KNOW EXACT ROW BOUNDS FOR SUMIFS FORMULAS)
       ---------------------------------------------------------------------- */
    var auditRows = [];
    auditRows.push([cell("Sabino Canyon Spur - Vendor Mapping Audit (" + monthLabel + ")", STYLES.title)]);
    auditRows.push([cell(genSubline, STYLES.subline)]);
    auditRows.push([]);
    auditRows.push([
      cell("Date", STYLES.tableHeader),
      cell("Bank Description", STYLES.tableHeader),
      cell("Original Reference", STYLES.tableHeader),
      cell("Status", STYLES.tableHeader),
      cell("GL Code", STYLES.tableHeader),
      cell("Effective Amount (ZAR)", STYLES.tableHeaderRight),
      cell("Bank Raw Amount (ZAR)", STYLES.tableHeaderRight),
      cell("VAT Rule", STYLES.tableHeader)
    ]);

    var ledgerLines = pnl.lines || [];
    var auditStartRow = 5;
    if (ledgerLines.length === 0) {
      auditRows.push([
        cell("", STYLES.dataText),
        cell("No transactions loaded for this period", STYLES.dataText),
        cell("", STYLES.dataText),
        cell("EMPTY", STYLES.dataText),
        cell("7480", STYLES.dataCode),
        cell(0, STYLES.dataNum),
        cell(0, STYLES.dataNum),
        cell("AUTO", STYLES.dataText)
      ]);
    } else {
      ledgerLines.forEach(function (ln) {
        var acc = Core.GL_MAP[ln.glCode] || {};
        var vatLabel = (ln.vatOverride && ln.vatOverride !== "AUTO")
          ? ln.vatOverride
          : (acc.vatMode || "STD_15");
        auditRows.push([
          cell(ln.date, STYLES.dataText),
          cell(ln.description, STYLES.dataText),
          cell(ln.originalDescription || "", STYLES.dataText),
          cell(ln.isSplitChild ? "SPLIT" : ln.status, STYLES.dataText),
          cell(ln.glCode, STYLES.dataCode),
          cell(Number(ln.effectiveAmount.toFixed(2)), STYLES.dataNum),
          cell(Number(ln.rawAmount.toFixed(2)), STYLES.dataNum),
          cell(vatLabel, STYLES.dataText)
        ]);
      });
    }

    var auditEndRow = auditRows.length;
    var auditTotalRow = auditEndRow + 1;
    auditRows.push([
      cell("", STYLES.subtotalText),
      cell("TOTAL LEDGER MOVEMENTS", STYLES.subtotalText),
      cell("", STYLES.subtotalText),
      cell("", STYLES.subtotalText),
      cell("", STYLES.subtotalText),
      cell(pnl.rawBankNetMovement - pnl.vatExtractedNet, STYLES.subtotalNum, "SUM(F" + auditStartRow + ":F" + auditEndRow + ")"),
      cell(pnl.rawBankNetMovement, STYLES.subtotalNum, "SUM(G" + auditStartRow + ":G" + auditEndRow + ")"),
      cell("", STYLES.subtotalText)
    ]);

    var wsAudit = buildSheetFromRows(auditRows, [14, 44, 34, 15, 11, 22, 22, 14]);

    /* ----------------------------------------------------------------------
       TAB 1: 2026_Income_Statement (LIVE SUMIFS & SUBTOTAL FORMULAS)
       ---------------------------------------------------------------------- */
    var pnlRows = [];
    pnlRows.push([cell("Sabino Canyon Spur - Income Statement " + monthLabel, STYLES.title)]);
    pnlRows.push([cell(genSubline, STYLES.subline)]);
    pnlRows.push([]);
    pnlRows.push([
      cell("GL Code", STYLES.tableHeader),
      cell("Account / Category", STYLES.tableHeader),
      cell("Amount (ZAR)", STYLES.tableHeaderRight),
      cell("% Turnover", STYLES.tableHeaderRight)
    ]);

    /* Placeholder for revSubRow until Section 1 subtotal row is created */
    var revSubRow = 0;
    var pctCellsToPatch = [];

    function appendSection(secId, subtotalLabel, isRevenue) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      pnlRows.push([
        cell(sec.codeRange, STYLES.catHeader),
        cell(sec.title.toUpperCase(), STYLES.catHeader),
        cell("", STYLES.catHeader),
        cell("", STYLES.catHeader)
      ]);

      var firstItemRow = pnlRows.length + 1;
      var itemCount = 0;
      var secCachedSum = 0;

      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var val = pnl.glTotals[acc.code] || 0;
        var txList = pnl.glLines[acc.code] || [];
        if (hideZero && Math.abs(val) < 0.005 && txList.length === 0) return;

        itemCount++;
        secCachedSum += val;
        var r = pnlRows.length + 1;
        var signPrefix = isRevenue ? "" : "-";
        var sumIfsFormula = signPrefix + "SUMIFS('Vendor_Mapping_Audit'!$F$" + auditStartRow + ":$F$" + auditEndRow +
          ",'Vendor_Mapping_Audit'!$E$" + auditStartRow + ":$E$" + auditEndRow + ",A" + r + ")";

        var pctCell = cell(0, STYLES.dataPct, "");
        pctCellsToPatch.push({ row: r, cellObj: pctCell });

        pnlRows.push([
          cell(acc.code, STYLES.dataCode),
          cell(acc.name, STYLES.dataText),
          cell(Number(val.toFixed(2)), STYLES.dataNum, sumIfsFormula),
          pctCell
        ]);
      });

      var lastItemRow = pnlRows.length;
      var subRow = pnlRows.length + 1;
      var subFormula = itemCount > 0 ? ("SUM(C" + firstItemRow + ":C" + lastItemRow + ")") : "0";
      var subPctCell = cell(0, STYLES.subtotalPct, "");
      pctCellsToPatch.push({ row: subRow, cellObj: subPctCell });

      pnlRows.push([
        cell("", STYLES.subtotalText),
        cell(subtotalLabel, STYLES.subtotalText),
        cell(Number(secCachedSum.toFixed(2)), STYLES.subtotalNum, subFormula),
        subPctCell
      ]);

      return subRow;
    }

    function appendMetricRow(label, cachedVal, formulaStr, textStyle, numStyle, pctStyle) {
      var r = pnlRows.length + 1;
      var pCell = cell(0, pctStyle, "");
      pctCellsToPatch.push({ row: r, cellObj: pCell });
      pnlRows.push([
        cell("", textStyle),
        cell(label, textStyle),
        cell(Number(cachedVal.toFixed(2)), numStyle, formulaStr),
        pCell
      ]);
      return r;
    }

    revSubRow = appendSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", true);
    var cogsSubRow = appendSection("SEC_2", "TOTAL COST OF SALES", false);
    var gpRow = appendMetricRow(
      "GROSS PROFIT",
      pnl.grossProfit,
      "C" + revSubRow + "-C" + cogsSubRow,
      STYLES.kpiSageText,
      STYLES.kpiSageNum,
      STYLES.kpiSagePct
    );

    var labSubRow = appendSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", false);
    var primeRow = appendMetricRow(
      "PRIME COST (COGS + LABOUR)",
      pnl.primeCost,
      "C" + cogsSubRow + "+C" + labSubRow,
      STYLES.subtotalText,
      STYLES.subtotalNum,
      STYLES.subtotalPct
    );

    var opexSubRow = appendSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", false);
    var ctrlRow = appendMetricRow(
      "CONTROLLABLE PROFIT",
      pnl.controllableProfit,
      "C" + gpRow + "-C" + labSubRow + "-C" + opexSubRow,
      STYLES.kpiSageText,
      STYLES.kpiSageNum,
      STYLES.kpiSagePct
    );

    var occSubRow = appendSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", false);
    var ebitdaRow = appendMetricRow(
      "EBITDA",
      pnl.ebitda,
      "C" + ctrlRow + "-C" + occSubRow,
      STYLES.subtotalText,
      STYLES.subtotalNum,
      STYLES.subtotalPct
    );

    var nonOpSubRow = appendSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", false);
    var npbtRow = appendMetricRow(
      "NET PROFIT BEFORE TAX (Store Operating P&L)",
      pnl.storeNetProfit,
      "C" + ebitdaRow + "-C" + nonOpSubRow,
      STYLES.kpiSageText,
      STYLES.kpiSageNum,
      STYLES.kpiSagePct
    );

    var ownerSubRow = 0;
    var trueSurplusRow = 0;
    if (includeOwner) {
      ownerSubRow = appendSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", false);
      trueSurplusRow = appendMetricRow(
        "TRUE NET SURPLUS (AFTER OWNER SPEND)",
        pnl.trueNetSurplus,
        "C" + npbtRow + "-C" + ownerSubRow,
        STYLES.ownerSandText,
        STYLES.ownerSandNum,
        STYLES.ownerSandPct
      );
    }

    /* Patch % Turnover formulas now that revSubRow is known */
    pctCellsToPatch.forEach(function (item) {
      item.cellObj.f = "IF($C$" + revSubRow + "=0,0,C" + item.row + "/$C$" + revSubRow + ")";
    });

    var wsPnL = buildSheetFromRows(pnlRows, [12, 52, 20, 14]);

    /* ----------------------------------------------------------------------
       TAB 3: Bank_vs_2026_Comparison (FORMULA RECONCILIATION BRIDGE)
       ---------------------------------------------------------------------- */
    var bridgeRows = [];
    bridgeRows.push([cell("Sabino Canyon Spur - Bank vs. 2026 P&L Reconciliation (" + monthLabel + ")", STYLES.title)]);
    bridgeRows.push([cell(genSubline, STYLES.subline)]);
    bridgeRows.push([]);
    bridgeRows.push([
      cell("Reconciliation Bridge Step", STYLES.tableHeader),
      cell("Amount (ZAR)", STYLES.tableHeaderRight)
    ]);

    bridgeRows.push([cell("A. RAW BANK STATEMENT CASH MOVEMENT", STYLES.catHeader), cell("", STYLES.catHeader)]);
    /* Row 6: Inflows */
    bridgeRows.push([
      cell("Total Bank Inflows (Deposits & Card Settlements)", STYLES.dataText),
      cell(Number(pnl.rawInflows.toFixed(2)), STYLES.dataNum,
        "SUMIFS('Vendor_Mapping_Audit'!$G$" + auditStartRow + ":$G$" + auditEndRow + ",'Vendor_Mapping_Audit'!$G$" + auditStartRow + ":$G$" + auditEndRow + ",\">0\")")
    ]);
    /* Row 7: Outflows */
    bridgeRows.push([
      cell("Total Bank Outflows (Payments, Debit Orders & Fees)", STYLES.dataText),
      cell(Number(pnl.rawOutflows.toFixed(2)), STYLES.dataNum,
        "SUMIFS('Vendor_Mapping_Audit'!$G$" + auditStartRow + ":$G$" + auditEndRow + ",'Vendor_Mapping_Audit'!$G$" + auditStartRow + ":$G$" + auditEndRow + ",\"<0\")")
    ]);
    /* Row 8: Net Bank Cash */
    bridgeRows.push([
      cell("Net Bank Cash Movement (Inflows less Outflows)", STYLES.subtotalText),
      cell(Number(pnl.rawBankNetMovement.toFixed(2)), STYLES.subtotalNum, "B6+B7")
    ]);

    /* Row 9: Section B Header */
    bridgeRows.push([cell("B. TAX & BALANCE SHEET / NON-P&L ADJUSTMENTS", STYLES.catHeader), cell("", STYLES.catHeader)]);
    /* Row 10: VAT Extracted */
    bridgeRows.push([
      cell("Less: 15% Input/Output VAT Extracted (Excl. VAT Mode)", STYLES.dataText),
      cell(Number((-pnl.vatExtractedNet).toFixed(2)), STYLES.dataNum,
        "'Vendor_Mapping_Audit'!F" + auditTotalRow + "-'Vendor_Mapping_Audit'!G" + auditTotalRow)
    ]);
    /* Row 11: BS-VAT */
    bridgeRows.push([
      cell("Less: BS-VAT — VAT Control Account (SARS Settlement)", STYLES.dataText),
      cell(Number((-(pnl.glTotals["BS-VAT"] || 0)).toFixed(2)), STYLES.dataNum,
        "-SUMIFS('Vendor_Mapping_Audit'!$F$" + auditStartRow + ":$F$" + auditEndRow + ",'Vendor_Mapping_Audit'!$E$" + auditStartRow + ":$E$" + auditEndRow + ",\"BS-VAT\")")
    ]);
    /* Row 12: BS-CAP */
    bridgeRows.push([
      cell("Less: BS-CAP — Business Loan Principal & CapEx", STYLES.dataText),
      cell(Number((-(pnl.glTotals["BS-CAP"] || 0)).toFixed(2)), STYLES.dataNum,
        "-SUMIFS('Vendor_Mapping_Audit'!$F$" + auditStartRow + ":$F$" + auditEndRow + ",'Vendor_Mapping_Audit'!$E$" + auditStartRow + ":$E$" + auditEndRow + ",\"BS-CAP\")")
    ]);
    /* Row 13: EXCLUDE */
    bridgeRows.push([
      cell("Less: EXCLUDE — Waiter Tips / Inter-Account Transfers", STYLES.dataText),
      cell(Number((-(pnl.glTotals["EXCLUDE"] || 0)).toFixed(2)), STYLES.dataNum,
        "-SUMIFS('Vendor_Mapping_Audit'!$F$" + auditStartRow + ":$F$" + auditEndRow + ",'Vendor_Mapping_Audit'!$E$" + auditStartRow + ":$E$" + auditEndRow + ",\"EXCLUDE\")")
    ]);
    /* Row 14: True Net Surplus */
    bridgeRows.push([
      cell("TRUE NET SURPLUS (AFTER OWNER PERSONAL SPEND)", STYLES.ownerSandText),
      cell(Number(pnl.trueNetSurplus.toFixed(2)), STYLES.ownerSandNum, "B8+B10+B11+B12+B13")
    ]);

    /* Row 15: Section C Header */
    bridgeRows.push([cell("C. OWNER & PERSONAL EXPENDITURE BRIDGE (9010–9090)", STYLES.catHeader), cell("", STYLES.catHeader)]);
    /* Row 16: Add back Owner Spend */
    bridgeRows.push([
      cell("Add Back: Total Owner Drawings & Personal Spend (9010–9090)", STYLES.dataText),
      cell(Number(pnl.totalOwnerSpend.toFixed(2)), STYLES.dataNum,
        "-SUMIFS('Vendor_Mapping_Audit'!$F$" + auditStartRow + ":$F$" + auditEndRow + ",'Vendor_Mapping_Audit'!$E$" + auditStartRow + ":$E$" + auditEndRow + ",\"9*\")")
    ]);
    /* Row 17: Store NPBT */
    bridgeRows.push([
      cell("NET PROFIT BEFORE TAX (2026 Spur Store Operating P&L)", STYLES.kpiSageText),
      cell(Number(pnl.storeNetProfit.toFixed(2)), STYLES.kpiSageNum, "B14+B16")
    ]);
    /* Row 18: Checksum Variance */
    bridgeRows.push([
      cell("Reconciliation Checksum Variance vs. Income Statement (Must Equal R 0.00)", STYLES.subtotalText),
      cell(0, STYLES.subtotalNum, "B17-'2026_Income_Statement'!C" + npbtRow)
    ]);

    var wsBridge = buildSheetFromRows(bridgeRows, [62, 22]);

    /* Assemble Workbook */
    var wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, wsPnL, "2026_Income_Statement");
    window.XLSX.utils.book_append_sheet(wb, wsAudit, "Vendor_Mapping_Audit");
    window.XLSX.utils.book_append_sheet(wb, wsBridge, "Bank_vs_2026_Comparison");

    var safeMonth = (state.reportingMonth || "2026-09").replace(/[^0-9\-]/g, "");
    window.XLSX.writeFile(wb, "Sabino_Canyon_Spur_PnL_" + safeMonth + ".xlsx");
  }

  /* ========================================================================
     3. MONTH-OVER-MONTH EXCEL WORKBOOK (MARCH – FEBRUARY + FY YTD)
     ======================================================================== */
  function exportMomWorkbook() {
    if (typeof window.XLSX === "undefined") {
      alert("Excel library (xlsx-js-style) is still loading. Please try again in 2 seconds.");
      return;
    }
    if (!window.SabinoMoM || typeof window.SabinoMoM.getActiveFyMatrix !== "function") {
      alert("Month-over-Month view module is not ready.");
      return;
    }

    var state = App.getState();
    var matrix = window.SabinoMoM.getActiveFyMatrix();
    var detailMode = document.getElementById("momDetailSelect").value || "DETAILED";
    var showPct = document.getElementById("momShowPctToggle").checked;
    var includeOwner = state.exportScope !== "STORE_ONLY";

    var rows = [];
    /* Row 1: Title (No subline in MoM exports) */
    rows.push([cell("Sabino Canyon Spur - Income Statement " + matrix.fyLabel, STYLES.title)]);
    /* Row 2: Blank spacer */
    rows.push([]);

    /* Row 3: Column Headers (Account / Category + 12 Months + FY YTD — No GL or Variance columns) */
    var headerRow = [cell("Account / Category", STYLES.tableHeader)];
    matrix.slots.forEach(function (ym) {
      headerRow.push(cell(Core.formatShortMonth(ym), STYLES.tableHeaderRight));
    });
    headerRow.push(cell("FY YTD", STYLES.tableHeaderRight));
    rows.push(headerRow);

    var revSubRow = 0;
    var pctRowsToPatch = [];

    function addPctRow(label, targetRow, cachedValuesObj) {
      var r = rows.length + 1;
      var pRow = [cell(label, STYLES.pctSubText)];
      matrix.slots.forEach(function (ym, idx) {
        var cLet = colLetter(idx + 1);
        var val = cachedValuesObj[ym] || 0;
        pRow.push(cell(val, STYLES.pctSubNum, "IF(" + cLet + "$REV=0,0," + cLet + targetRow + "/" + cLet + "$REV)"));
      });
      var ytdVal = cachedValuesObj.ytd || 0;
      pRow.push(cell(ytdVal, STYLES.pctSubNum, "IF(N$REV=0,0,N" + targetRow + "/N$REV)"));
      rows.push(pRow);
      pctRowsToPatch.push(r);
    }

    function addMomSection(secId, subtotalLabel, summaryKey) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var catRow = [cell(sec.title.toUpperCase(), STYLES.catHeader)];
      for (var i = 0; i < 13; i++) {
        catRow.push(cell("", STYLES.catHeader));
      }
      rows.push(catRow);

      var itemRows = [];
      if (detailMode === "DETAILED") {
        Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
          if (acc.section !== secId) return;
          var r = rows.length + 1;
          itemRows.push(r);
          var rowArr = [cell(acc.name, STYLES.dataText)];
          var pctCache = {};

          matrix.slots.forEach(function (ym) {
            var v = Number((matrix.months[ym].glTotals[acc.code] || 0).toFixed(2));
            var rev = matrix.months[ym].totalRevenue || 0;
            pctCache[ym] = rev !== 0 ? (v / rev) : 0;
            rowArr.push(cell(v, STYLES.dataNum));
          });

          var ytdV = Number((matrix.ytd.glTotals[acc.code] || 0).toFixed(2));
          var ytdRev = matrix.ytd.totalRevenue || 0;
          pctCache.ytd = ytdRev !== 0 ? (ytdV / ytdRev) : 0;
          rowArr.push(cell(ytdV, STYLES.dataNum, "SUM(B" + r + ":M" + r + ")"));
          rows.push(rowArr);

          if (showPct) {
            addPctRow("   % of Turnover", r, pctCache);
          }
        });
      }

      /* Subtotal Row */
      var subR = rows.length + 1;
      var subArr = [cell(subtotalLabel, STYLES.subtotalText)];
      var subPctCache = {};

      matrix.slots.forEach(function (ym, idx) {
        var cLet = colLetter(idx + 1);
        var val = Number((matrix.months[ym][summaryKey] || 0).toFixed(2));
        var rev = matrix.months[ym].totalRevenue || 0;
        subPctCache[ym] = rev !== 0 ? (val / rev) : 0;

        if (detailMode === "DETAILED" && itemRows.length > 0) {
          var refs = itemRows.map(function (ir) { return cLet + ir; }).join(",");
          subArr.push(cell(val, STYLES.subtotalNum, "SUM(" + refs + ")"));
        } else {
          subArr.push(cell(val, STYLES.subtotalNum));
        }
      });

      var ytdSub = Number((matrix.ytd[summaryKey] || 0).toFixed(2));
      subPctCache.ytd = (matrix.ytd.totalRevenue || 0) !== 0 ? (ytdSub / matrix.ytd.totalRevenue) : 0;
      subArr.push(cell(ytdSub, STYLES.subtotalNum, "SUM(B" + subR + ":M" + subR + ")"));
      rows.push(subArr);

      if (showPct && secId !== "SEC_1") {
        addPctRow("   " + subtotalLabel + " (% Turnover)", subR, subPctCache);
      }

      return subR;
    }

    function addMomMetricRow(label, summaryKey, formulaBuilder, textStyle, numStyle) {
      var r = rows.length + 1;
      var mArr = [cell(label, textStyle)];
      var pctCache = {};

      matrix.slots.forEach(function (ym, idx) {
        var cLet = colLetter(idx + 1);
        var val = Number((matrix.months[ym][summaryKey] || 0).toFixed(2));
        var rev = matrix.months[ym].totalRevenue || 0;
        pctCache[ym] = rev !== 0 ? (val / rev) : 0;
        mArr.push(cell(val, numStyle, formulaBuilder(cLet)));
      });

      var ytdVal = Number((matrix.ytd[summaryKey] || 0).toFixed(2));
      pctCache.ytd = (matrix.ytd.totalRevenue || 0) !== 0 ? (ytdVal / matrix.ytd.totalRevenue) : 0;
      mArr.push(cell(ytdVal, numStyle, formulaBuilder("N")));
      rows.push(mArr);

      if (showPct) {
        addPctRow("   " + label + " (% Turnover)", r, pctCache);
      }
      return r;
    }

    revSubRow = addMomSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "totalRevenue");
    var cogsSubRow = addMomSection("SEC_2", "TOTAL COST OF SALES", "totalCogs");
    var gpRow = addMomMetricRow(
      "GROSS PROFIT",
      "grossProfit",
      function (c) { return c + revSubRow + "-" + c + cogsSubRow; },
      STYLES.kpiSageText,
      STYLES.kpiSageNum
    );

    var labSubRow = addMomSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "totalLabour");
    addMomMetricRow(
      "PRIME COST (COGS + LABOUR)",
      "primeCost",
      function (c) { return c + cogsSubRow + "+" + c + labSubRow; },
      STYLES.subtotalText,
      STYLES.subtotalNum
    );

    var opexSubRow = addMomSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "totalControllable");
    var ctrlRow = addMomMetricRow(
      "CONTROLLABLE PROFIT",
      "controllableProfit",
      function (c) { return c + gpRow + "-" + c + labSubRow + "-" + c + opexSubRow; },
      STYLES.kpiSageText,
      STYLES.kpiSageNum
    );

    var occSubRow = addMomSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "totalOccupancy");
    var ebitdaRow = addMomMetricRow(
      "EBITDA",
      "ebitda",
      function (c) { return c + ctrlRow + "-" + c + occSubRow; },
      STYLES.subtotalText,
      STYLES.subtotalNum
    );

    var nonOpSubRow = addMomSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "totalNonOperating");
    var npbtRow = addMomMetricRow(
      "NET PROFIT BEFORE TAX (Store Operating P&L)",
      "storeNetProfit",
      function (c) { return c + ebitdaRow + "-" + c + nonOpSubRow; },
      STYLES.kpiSageText,
      STYLES.kpiSageNum
    );

    if (includeOwner) {
      var ownerSubRow = addMomSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "totalOwnerSpend");
      addMomMetricRow(
        "TRUE NET SURPLUS (AFTER OWNER SPEND)",
        "trueNetSurplus",
        function (c) { return c + npbtRow + "-" + c + ownerSubRow; },
        STYLES.ownerSandText,
        STYLES.ownerSandNum
      );
    }

    /* Replace $REV placeholder with actual revSubRow */
    pctRowsToPatch.forEach(function (rIdx) {
      var rowCells = rows[rIdx - 1];
      for (var c = 1; c < rowCells.length; c++) {
        if (rowCells[c] && rowCells[c].f) {
          rowCells[c].f = rowCells[c].f.replace(/\$REV/g, "$" + revSubRow);
        }
      }
    });

    var widths = [46];
    for (var m = 0; m < 12; m++) widths.push(15);
    widths.push(18);

    var wsMom = buildSheetFromRows(rows, widths);
    var wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, wsMom, "Month_over_Month_PnL");

    var fyTag = "FY" + matrix.fyStartYear + "_" + (matrix.fyStartYear + 1);
    window.XLSX.writeFile(wb, "Sabino_Canyon_Spur_MoM_" + fyTag + ".xlsx");
  }

  window.SabinoExcel = {
    exportSingleMonthWorkbook: exportSingleMonthWorkbook,
    exportMomWorkbook: exportMomWorkbook
  };

})(window);
