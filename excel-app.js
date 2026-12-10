/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER (APP 1)
   Stage 4: excel-app.js (Spur Pegasus Excel Exports — No GL Code Column)
   ========================================================================== */

(function (window) {
  "use strict";

  var FONT_FAMILY = "Calibri";

  var PALETTE = {
    NAVY_HEADER: "1B365D",
    GOLD_ACCENT: "C59B27",
    MIST_SUBHEADER: "EEF3F7",
    SUBTOTAL_FILL: "F6F8FB",
    KPI_GOLD_FILL: "F9F3DF",
    OWNER_FILL: "F6F2FA",
    OWNER_TOTAL_FILL: "E6DCF2",
    OWNER_TEXT: "361D54",
    TDK_FILL: "EEF7F6",
    TDK_TOTAL_FILL: "D9ECEA",
    TDK_TEXT: "1D4044",
    WHITE: "FFFFFF",
    TEXT_DARK: "1C2833",
    TEXT_MUTED: "5D6D7E",
    BORDER_LIGHT: "D5DEE6",
    BORDER_MED: "9DB3C7"
  };

  var CURRENCY_FMT = '"R "#,##0.00;-"R "#,##0.00;"R 0.00"';
  var PCT_FMT = "0.0%";

  function styleCell(ws, addr, styleObj) {
    if (!ws[addr]) ws[addr] = { t: "s", v: "" };
    ws[addr].s = styleObj;
  }

  function makeBorders(topStyle, bottomStyle, sideColor) {
    var sc = sideColor || PALETTE.BORDER_LIGHT;
    return {
      top: { style: topStyle || "thin", color: { rgb: topStyle === "medium" || topStyle === "double" ? PALETTE.NAVY_HEADER : sc } },
      bottom: { style: bottomStyle || "thin", color: { rgb: bottomStyle === "medium" || bottomStyle === "double" ? PALETTE.NAVY_HEADER : sc } },
      left: { style: "thin", color: { rgb: sc } },
      right: { style: "thin", color: { rgb: sc } }
    };
  }

  function getStyles() {
    return {
      title: {
        font: { name: FONT_FAMILY, sz: 15, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        alignment: { vertical: "center", horizontal: "left" }
      },
      subline: {
        font: { name: FONT_FAMILY, sz: 10, italic: true, color: { rgb: PALETTE.TEXT_MUTED } },
        alignment: { vertical: "center", horizontal: "left" }
      },
      tblHeaderLeft: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.WHITE } },
        fill: { fgColor: { rgb: PALETTE.NAVY_HEADER } },
        border: {
          top: { style: "thin", color: { rgb: PALETTE.NAVY_HEADER } },
          bottom: { style: "medium", color: { rgb: PALETTE.GOLD_ACCENT } },
          left: { style: "thin", color: { rgb: PALETTE.NAVY_HEADER } },
          right: { style: "thin", color: { rgb: PALETTE.NAVY_HEADER } }
        },
        alignment: { vertical: "center", horizontal: "left" }
      },
      tblHeaderRight: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.WHITE } },
        fill: { fgColor: { rgb: PALETTE.NAVY_HEADER } },
        border: {
          top: { style: "thin", color: { rgb: PALETTE.NAVY_HEADER } },
          bottom: { style: "medium", color: { rgb: PALETTE.GOLD_ACCENT } },
          left: { style: "thin", color: { rgb: PALETTE.NAVY_HEADER } },
          right: { style: "thin", color: { rgb: PALETTE.NAVY_HEADER } }
        },
        alignment: { vertical: "center", horizontal: "right" }
      },
      catHeader: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.MIST_SUBHEADER } },
        border: makeBorders("thin", "thin", PALETTE.BORDER_MED),
        alignment: { vertical: "center", horizontal: "left" }
      },
      dataText: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: false, color: { rgb: PALETTE.TEXT_DARK } },
        fill: { fgColor: { rgb: PALETTE.WHITE } },
        border: makeBorders("thin", "thin"),
        alignment: { vertical: "center", horizontal: "left" }
      },
      dataNum: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: false, color: { rgb: PALETTE.TEXT_DARK } },
        fill: { fgColor: { rgb: PALETTE.WHITE } },
        border: makeBorders("thin", "thin"),
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      dataPct: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: false, color: { rgb: PALETTE.TEXT_MUTED } },
        fill: { fgColor: { rgb: PALETTE.WHITE } },
        border: makeBorders("thin", "thin"),
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      subtotalText: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.SUBTOTAL_FILL } },
        border: makeBorders("thin", "medium", PALETTE.BORDER_MED),
        alignment: { vertical: "center", horizontal: "left" }
      },
      subtotalNum: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.SUBTOTAL_FILL } },
        border: makeBorders("thin", "medium", PALETTE.BORDER_MED),
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      subtotalPct: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.SUBTOTAL_FILL } },
        border: makeBorders("thin", "medium", PALETTE.BORDER_MED),
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      kpiText: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.KPI_GOLD_FILL } },
        border: {
          top: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } },
          bottom: { style: "double", color: { rgb: PALETTE.GOLD_ACCENT } },
          left: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } },
          right: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } }
        },
        alignment: { vertical: "center", horizontal: "left" }
      },
      kpiNum: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.KPI_GOLD_FILL } },
        border: {
          top: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } },
          bottom: { style: "double", color: { rgb: PALETTE.GOLD_ACCENT } },
          left: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } },
          right: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } }
        },
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      kpiPct: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.NAVY_HEADER } },
        fill: { fgColor: { rgb: PALETTE.KPI_GOLD_FILL } },
        border: {
          top: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } },
          bottom: { style: "double", color: { rgb: PALETTE.GOLD_ACCENT } },
          left: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } },
          right: { style: "thin", color: { rgb: PALETTE.GOLD_ACCENT } }
        },
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      ownerDataText: {
        font: { name: FONT_FAMILY, sz: 10.5, color: { rgb: PALETTE.OWNER_TEXT } },
        fill: { fgColor: { rgb: PALETTE.OWNER_FILL } },
        border: makeBorders("thin", "thin"),
        alignment: { vertical: "center", horizontal: "left" }
      },
      ownerDataNum: {
        font: { name: FONT_FAMILY, sz: 10.5, color: { rgb: PALETTE.OWNER_TEXT } },
        fill: { fgColor: { rgb: PALETTE.OWNER_FILL } },
        border: makeBorders("thin", "thin"),
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      ownerDataPct: {
        font: { name: FONT_FAMILY, sz: 10.5, color: { rgb: PALETTE.OWNER_TEXT } },
        fill: { fgColor: { rgb: PALETTE.OWNER_FILL } },
        border: makeBorders("thin", "thin"),
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      ownerTotalText: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.OWNER_TEXT } },
        fill: { fgColor: { rgb: PALETTE.OWNER_TOTAL_FILL } },
        border: makeBorders("medium", "double"),
        alignment: { vertical: "center", horizontal: "left" }
      },
      ownerTotalNum: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.OWNER_TEXT } },
        fill: { fgColor: { rgb: PALETTE.OWNER_TOTAL_FILL } },
        border: makeBorders("medium", "double"),
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      ownerTotalPct: {
        font: { name: FONT_FAMILY, sz: 11, bold: true, color: { rgb: PALETTE.OWNER_TEXT } },
        fill: { fgColor: { rgb: PALETTE.OWNER_TOTAL_FILL } },
        border: makeBorders("medium", "double"),
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      tdkDataText: {
        font: { name: FONT_FAMILY, sz: 10.5, color: { rgb: PALETTE.TDK_TEXT } },
        fill: { fgColor: { rgb: PALETTE.TDK_FILL } },
        border: makeBorders("thin", "thin"),
        alignment: { vertical: "center", horizontal: "left" }
      },
      tdkDataNum: {
        font: { name: FONT_FAMILY, sz: 10.5, color: { rgb: PALETTE.TDK_TEXT } },
        fill: { fgColor: { rgb: PALETTE.TDK_FILL } },
        border: makeBorders("thin", "thin"),
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      tdkDataPct: {
        font: { name: FONT_FAMILY, sz: 10.5, color: { rgb: PALETTE.TDK_TEXT } },
        fill: { fgColor: { rgb: PALETTE.TDK_FILL } },
        border: makeBorders("thin", "thin"),
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      tdkTotalText: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.TDK_TEXT } },
        fill: { fgColor: { rgb: PALETTE.TDK_TOTAL_FILL } },
        border: makeBorders("thin", "medium"),
        alignment: { vertical: "center", horizontal: "left" }
      },
      tdkTotalNum: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.TDK_TEXT } },
        fill: { fgColor: { rgb: PALETTE.TDK_TOTAL_FILL } },
        border: makeBorders("thin", "medium"),
        numFmt: CURRENCY_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      },
      tdkTotalPct: {
        font: { name: FONT_FAMILY, sz: 10.5, bold: true, color: { rgb: PALETTE.TDK_TEXT } },
        fill: { fgColor: { rgb: PALETTE.TDK_TOTAL_FILL } },
        border: makeBorders("thin", "medium"),
        numFmt: PCT_FMT,
        alignment: { vertical: "center", horizontal: "right" }
      }
    };
  }

  /* ========================================================================
     1. SINGLE-MONTH WORKBOOK EXPORT (3 COLUMNS: ACCOUNT, AMOUNT, % TURNOVER)
     ======================================================================== */
  function exportSingleMonthWorkbook() {
    if (typeof window.XLSX === "undefined") {
      alert("Excel library is still loading. Please try again in 2 seconds.");
      return;
    }

    var Core = window.SabinoCore;
    var state = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    if (!state.transactions || state.transactions.length === 0) {
      alert("Please load a bank statement before exporting to Excel.");
      return;
    }

    var pnl = Core.computePnL(state.transactions, {
      taxBasis: state.taxBasis,
      t1Cutoff: state.t1Cutoff
    });

    var isStoreOnly = state.exportScope === "STORE_ONLY";
    var S = getStyles();
    var wb = window.XLSX.utils.book_new();

    /* Build Supporting Sheet: Transactions_Data (P&L items only, SEC_8 excluded) */
    var txRows = [
      ["Effective Date", "Bank Description", "Reference", "GL Code", "Account Name", "Section", "VAT Rule", "P&L Amount (ZAR)"]
    ];

    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      if (acc.section === "SEC_8") return;
      if (isStoreOnly && (acc.section === "SEC_7" || acc.section === "SEC_TDK")) return;

      var lines = pnl.glLines[acc.code] || [];
      lines.forEach(function (ln) {
        var pnlVal = acc.section === "SEC_1" ? ln.effectiveAmount : -ln.effectiveAmount;
        var effVat = (ln.vatOverride && ln.vatOverride !== "AUTO") ? ln.vatOverride : acc.vatMode;
        txRows.push([
          ln.date,
          ln.description,
          ln.originalDescription || "",
          acc.code,
          acc.name,
          acc.section,
          effVat === "STD_15" ? "15% VAT" : "0% / Exempt",
          Number(pnlVal.toFixed(2))
        ]);
      });
    });

    var lastTxRow = Math.max(2, txRows.length);
    var wsTx = window.XLSX.utils.aoa_to_sheet(txRows);
    wsTx["!cols"] = [
      { wch: 13 }, { wch: 38 }, { wch: 28 }, { wch: 10 },
      { wch: 38 }, { wch: 12 }, { wch: 14 }, { wch: 18 }
    ];
    for (var c = 0; c < 8; c++) {
      var hAddr = window.XLSX.utils.encode_cell({ r: 0, c: c });
      styleCell(wsTx, hAddr, c === 7 ? S.tblHeaderRight : S.tblHeaderLeft);
    }
    for (var tr = 1; tr < txRows.length; tr++) {
      for (var tc = 0; tc < 8; tc++) {
        var cAddr = window.XLSX.utils.encode_cell({ r: tr, c: tc });
        styleCell(wsTx, cAddr, tc === 7 ? S.dataNum : S.dataText);
      }
    }

    /* Build Main Sheet: Income_Statement (No GL Code Column — 3 Columns Only) */
    var shortMo = Core.formatShortMonth(state.reportingMonth);
    var headingText = "SAB - True Income Statement " + shortMo + " (Bank Figures)";
    var sublineText = Core.formatGeneratedDate();

    var ws = {};
    var rowIdx = 0;
    var rowHeights = [];

    function writeTitleRow(text, style, hpt) {
      var addr = window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 });
      ws[addr] = { t: "s", v: text, s: style };
      rowHeights[rowIdx] = { hpt: hpt || 22 };
      rowIdx++;
    }

    writeTitleRow(headingText, S.title, 24);
    writeTitleRow(sublineText, S.subline, 18);
    rowHeights[rowIdx] = { hpt: 10 };
    rowIdx++;

    /* Table Header Row (Col A: Account / Category, Col B: Amount (ZAR), Col C: % Turnover) */
    var headerRowNum = rowIdx;
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: "Account / Category", s: S.tblHeaderLeft };
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 1 })] = { t: "s", v: "Amount (ZAR)", s: S.tblHeaderRight };
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 2 })] = { t: "s", v: "% Turnover", s: S.tblHeaderRight };
    rowHeights[rowIdx] = { hpt: 22 };
    rowIdx++;

    var pctPlaceholderRows = [];
    var revTotalExcelRow = 0;

    function addSectionToSheet(secId, subtotalLabel, theme) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var catStyle = S.catHeader;
      var dText = theme === "OWNER" ? S.ownerDataText : theme === "TDK" ? S.tdkDataText : S.dataText;
      var dNum = theme === "OWNER" ? S.ownerDataNum : theme === "TDK" ? S.tdkDataNum : S.dataNum;
      var dPct = theme === "OWNER" ? S.ownerDataPct : theme === "TDK" ? S.tdkDataPct : S.dataPct;
      var sText = theme === "OWNER" ? S.subtotalText : theme === "TDK" ? S.tdkTotalText : S.subtotalText;
      var sNum = theme === "OWNER" ? S.subtotalNum : theme === "TDK" ? S.tdkTotalNum : S.subtotalNum;
      var sPct = theme === "OWNER" ? S.subtotalPct : theme === "TDK" ? S.tdkTotalPct : S.subtotalPct;

      /* Section Header */
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: sec.title, s: catStyle };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 1 })] = { t: "s", v: "", s: catStyle };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 2 })] = { t: "s", v: "", s: catStyle };
      rowHeights[rowIdx] = { hpt: 20 };
      rowIdx++;

      var firstItemExcelRow = rowIdx + 1;
      var itemCount = 0;
      var secCachedSum = 0;

      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var val = pnl.glTotals[acc.code] || 0;
        /* Always omit R 0.00 rows on Excel export */
        if (Math.abs(val) < 0.005) return;

        secCachedSum += val;
        itemCount++;
        var excelR = rowIdx + 1;
        var sumifsFormula = 'SUMIFS(Transactions_Data!$H$2:$H$' + lastTxRow + ',Transactions_Data!$D$2:$D$' + lastTxRow + ',"' + acc.code + '")';

        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: acc.name, s: dText };
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 1 })] = { t: "n", v: Number(val.toFixed(2)), f: sumifsFormula, s: dNum };
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 2 })] = { t: "n", v: 0, s: dPct };
        pctPlaceholderRows.push({ excelRow: excelR, cachedVal: val });
        rowHeights[rowIdx] = { hpt: 19 };
        rowIdx++;
      });

      var lastItemExcelRow = rowIdx;
      var subExcelRow = rowIdx + 1;
      var subFormula = itemCount > 0
        ? ("SUM(B" + firstItemExcelRow + ":B" + lastItemExcelRow + ")")
        : "0";

      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: subtotalLabel, s: sText };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 1 })] = { t: "n", v: Number(secCachedSum.toFixed(2)), f: subFormula, s: sNum };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 2 })] = { t: "n", v: 0, s: sPct };
      pctPlaceholderRows.push({ excelRow: subExcelRow, cachedVal: secCachedSum });
      rowHeights[rowIdx] = { hpt: 20 };
      rowIdx++;

      return subExcelRow;
    }

    function addKpiRowToSheet(label, cachedVal, formulaStr, styleSet) {
      var excelR = rowIdx + 1;
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: label, s: styleSet.t };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 1 })] = { t: "n", v: Number(cachedVal.toFixed(2)), f: formulaStr, s: styleSet.n };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 2 })] = { t: "n", v: 0, s: styleSet.p };
      pctPlaceholderRows.push({ excelRow: excelR, cachedVal: cachedVal });
      rowHeights[rowIdx] = { hpt: 21 };
      rowIdx++;
      return excelR;
    }

    var kpiStyle = { t: S.kpiText, n: S.kpiNum, p: S.kpiPct };
    var subStyle = { t: S.subtotalText, n: S.subtotalNum, p: S.subtotalPct };
    var ownerTotalStyle = { t: S.ownerTotalText, n: S.ownerTotalNum, p: S.ownerTotalPct };

    revTotalExcelRow = addSectionToSheet("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "STD");
    var cogsRow = addSectionToSheet("SEC_2", "TOTAL COST OF SALES", "STD");
    var gpRow = addKpiRowToSheet("GROSS PROFIT", pnl.grossProfit, "B" + revTotalExcelRow + "-B" + cogsRow, kpiStyle);

    var labourRow = addSectionToSheet("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "STD");
    addKpiRowToSheet("PRIME COST (COGS + LABOUR)", pnl.primeCost, "B" + cogsRow + "+B" + labourRow, subStyle);

    var contrRow = addSectionToSheet("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "STD");
    var cpRow = addKpiRowToSheet("CONTROLLABLE PROFIT", pnl.controllableProfit, "B" + gpRow + "-B" + labourRow + "-B" + contrRow, kpiStyle);

    var occRow = addSectionToSheet("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "STD");
    var ebitdaRow = addKpiRowToSheet("EBITDA", pnl.ebitda, "B" + cpRow + "-B" + occRow, subStyle);

    var nonOpRow = addSectionToSheet("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "STD");
    var npbtRow = addKpiRowToSheet("NET PROFIT BEFORE TAX (Store Operating P&L)", pnl.storeNetProfit, "B" + ebitdaRow + "-B" + nonOpRow, kpiStyle);

    if (!isStoreOnly) {
      var ownerRow = addSectionToSheet("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "OWNER");
      var tdkRow = addSectionToSheet("SEC_TDK", "TOTAL TDK", "TDK");
      addKpiRowToSheet(
        "NET SURPLUS (AFTER OWNER & TDK)",
        pnl.trueNetSurplus,
        "B" + npbtRow + "-B" + ownerRow + "-B" + tdkRow,
        ownerTotalStyle
      );
    }

    /* Populate % Turnover column formulas once revTotalExcelRow is known */
    var revTotalVal = pnl.totalRevenue;
    pctPlaceholderRows.forEach(function (item) {
      var cellAddr = "C" + item.excelRow;
      var cachedPct = (revTotalVal && Math.abs(revTotalVal) >= 0.01) ? (item.cachedVal / revTotalVal) : 0;
      if (ws[cellAddr]) {
        ws[cellAddr].v = Number(cachedPct.toFixed(4));
        ws[cellAddr].f = "IF($B$" + revTotalExcelRow + "=0,0,B" + item.excelRow + "/$B$" + revTotalExcelRow + ")";
      }
    });

    ws["!ref"] = window.XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rowIdx - 1, c: 2 } });
    ws["!cols"] = [
      { wch: 56 }, /* Account / Category */
      { wch: 20 }, /* Amount (ZAR) */
      { wch: 15 }  /* % Turnover */
    ];
    ws["!rows"] = rowHeights;
    ws["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 2 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 2 } }
    ];
    ws["!views"] = [{ state: "frozen", ySplit: headerRowNum + 1 }];

    window.XLSX.utils.book_append_sheet(wb, ws, "Income_Statement");
    window.XLSX.utils.book_append_sheet(wb, wsTx, "Transactions_Data");

    var safeSlug = shortMo.replace(/\s+/g, "_");
    window.XLSX.writeFile(wb, "SAB_True_Income_Statement_" + safeSlug + "_Bank_Figures.xlsx");
  }

  /* ========================================================================
     2. MONTH-OVER-MONTH WORKBOOK EXPORT (NO GL CODE COLUMN)
     ======================================================================== */
  function exportMomWorkbook() {
    if (typeof window.XLSX === "undefined") {
      alert("Excel library is still loading. Please try again in 2 seconds.");
      return;
    }

    var Core = window.SabinoCore;
    var state = window.SabinoApp ? window.SabinoApp.getState() : Core.Store.loadState();
    var snapshots = Core.Store.loadSnapshots();
    var combined = {};
    Object.keys(snapshots).forEach(function (ym) { combined[ym] = snapshots[ym]; });
    if (state.reportingMonth && state.transactions && state.transactions.length > 0) {
      combined[state.reportingMonth] = {
        reportingMonth: state.reportingMonth,
        taxBasis: state.taxBasis,
        t1Cutoff: state.t1Cutoff,
        transactions: state.transactions
      };
    }

    var fySelect = document.getElementById("momFySelect");
    var activeFy = fySelect && fySelect.value ? parseInt(fySelect.value, 10) : 2026;
    var monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    var fyMonths = [];
    for (var i = 0; i < 12; i++) {
      var mNum = ((2 + i) % 12) + 1;
      var yr = mNum >= 3 ? activeFy : (activeFy + 1);
      var ym = yr + "-" + (mNum < 10 ? ("0" + mNum) : String(mNum));
      fyMonths.push({ ym: ym, label: monthNames[mNum - 1] + " " + yr });
    }

    var monthlyPnLs = fyMonths.map(function (mObj) {
      var snap = combined[mObj.ym];
      if (!snap || !Array.isArray(snap.transactions) || snap.transactions.length === 0) return null;
      return Core.computePnL(snap.transactions, {
        taxBasis: snap.taxBasis || state.taxBasis,
        t1Cutoff: snap.t1Cutoff !== undefined ? snap.t1Cutoff : state.t1Cutoff
      });
    });

    var isStoreOnly = state.exportScope === "STORE_ONLY";
    var S = getStyles();
    var wb = window.XLSX.utils.book_new();
    var ws = {};
    var rowIdx = 0;
    var totalCols = 15; /* Col 0: Account, Col 1..12: Months, Col 13: FY Total, Col 14: % Turnover */

    var fyLabel = "FY " + activeFy + "/" + String(activeFy + 1).slice(-2);
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = {
      t: "s",
      v: "SAB - True Income Statement Month-over-Month (" + fyLabel + " - Bank Figures)",
      s: S.title
    };
    rowIdx++;
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: Core.formatGeneratedDate(), s: S.subline };
    rowIdx += 2;

    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: "Account / Category", s: S.tblHeaderLeft };
    fyMonths.forEach(function (mObj, idx) {
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: idx + 1 })] = { t: "s", v: mObj.label, s: S.tblHeaderRight };
    });
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 13 })] = { t: "s", v: "FY Total (ZAR)", s: S.tblHeaderRight };
    ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 14 })] = { t: "s", v: "% Turnover", s: S.tblHeaderRight };
    rowIdx++;

    var fyTotalRev = 0;
    monthlyPnLs.forEach(function (p) { if (p) fyTotalRev += p.totalRevenue; });

    function addMomSection(secId, subtotalLabel, theme) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var dText = theme === "OWNER" ? S.ownerDataText : theme === "TDK" ? S.tdkDataText : S.dataText;
      var dNum = theme === "OWNER" ? S.ownerDataNum : theme === "TDK" ? S.tdkDataNum : S.dataNum;
      var dPct = theme === "OWNER" ? S.ownerDataPct : theme === "TDK" ? S.tdkDataPct : S.dataPct;
      var sText = theme === "OWNER" ? S.subtotalText : theme === "TDK" ? S.tdkTotalText : S.subtotalText;
      var sNum = theme === "OWNER" ? S.subtotalNum : theme === "TDK" ? S.tdkTotalNum : S.subtotalNum;
      var sPct = theme === "OWNER" ? S.subtotalPct : theme === "TDK" ? S.tdkTotalPct : S.subtotalPct;

      for (var hc = 0; hc < totalCols; hc++) {
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: hc })] = { t: "s", v: hc === 0 ? sec.title : "", s: S.catHeader };
      }
      rowIdx++;

      var secMonthTotals = new Array(12).fill(0);
      var secFySum = 0;

      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var vals = [];
        var rowSum = 0;
        var rowAbs = 0;
        for (var m = 0; m < 12; m++) {
          var v = monthlyPnLs[m] ? (monthlyPnLs[m].glTotals[acc.code] || 0) : 0;
          vals.push(v);
          secMonthTotals[m] += v;
          rowSum += v;
          rowAbs += Math.abs(v);
        }
        secFySum += rowSum;
        if (rowAbs < 0.005) return;

        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: acc.name, s: dText };
        for (var c = 0; c < 12; c++) {
          ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: c + 1 })] = { t: "n", v: Number(vals[c].toFixed(2)), s: dNum };
        }
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 13 })] = { t: "n", v: Number(rowSum.toFixed(2)), s: dNum };
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 14 })] = {
          t: "n",
          v: fyTotalRev ? Number((rowSum / fyTotalRev).toFixed(4)) : 0,
          s: dPct
        };
        rowIdx++;
      });

      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: subtotalLabel, s: sText };
      for (var sc = 0; sc < 12; sc++) {
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: sc + 1 })] = { t: "n", v: Number(secMonthTotals[sc].toFixed(2)), s: sNum };
      }
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 13 })] = { t: "n", v: Number(secFySum.toFixed(2)), s: sNum };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 14 })] = {
        t: "n",
        v: fyTotalRev ? Number((secFySum / fyTotalRev).toFixed(4)) : 0,
        s: sPct
      };
      rowIdx++;
    }

    function addMomKpi(label, getter, st) {
      var fySum = 0;
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 0 })] = { t: "s", v: label, s: st.t };
      for (var m = 0; m < 12; m++) {
        var v = monthlyPnLs[m] ? getter(monthlyPnLs[m]) : 0;
        fySum += v;
        ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: m + 1 })] = { t: "n", v: Number(v.toFixed(2)), s: st.n };
      }
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 13 })] = { t: "n", v: Number(fySum.toFixed(2)), s: st.n };
      ws[window.XLSX.utils.encode_cell({ r: rowIdx, c: 14 })] = {
        t: "n",
        v: fyTotalRev ? Number((fySum / fyTotalRev).toFixed(4)) : 0,
        s: st.p
      };
      rowIdx++;
    }

    var kpiStyle = { t: S.kpiText, n: S.kpiNum, p: S.kpiPct };
    var subStyle = { t: S.subtotalText, n: S.subtotalNum, p: S.subtotalPct };
    var ownerTotalStyle = { t: S.ownerTotalText, n: S.ownerTotalNum, p: S.ownerTotalPct };

    addMomSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "STD");
    addMomSection("SEC_2", "TOTAL COST OF SALES", "STD");
    addMomKpi("GROSS PROFIT", function (p) { return p.grossProfit; }, kpiStyle);

    addMomSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "STD");
    addMomKpi("PRIME COST (COGS + LABOUR)", function (p) { return p.primeCost; }, subStyle);

    addMomSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "STD");
    addMomKpi("CONTROLLABLE PROFIT", function (p) { return p.controllableProfit; }, kpiStyle);

    addMomSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "STD");
    addMomKpi("EBITDA", function (p) { return p.ebitda; }, subStyle);

    addMomSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "STD");
    addMomKpi("NET PROFIT BEFORE TAX (Store Operating P&L)", function (p) { return p.storeNetProfit; }, kpiStyle);

    if (!isStoreOnly) {
      addMomSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "OWNER");
      addMomSection("SEC_TDK", "TOTAL TDK", "TDK");
      addMomKpi("NET SURPLUS (AFTER OWNER & TDK)", function (p) { return p.trueNetSurplus; }, ownerTotalStyle);
    }

    ws["!ref"] = window.XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rowIdx - 1, c: totalCols - 1 } });
    var cols = [{ wch: 48 }];
    for (var mc = 0; mc < 12; mc++) cols.push({ wch: 15 });
    cols.push({ wch: 18 }, { wch: 13 });
    ws["!cols"] = cols;
    ws["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: totalCols - 1 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: totalCols - 1 } }
    ];

    window.XLSX.utils.book_append_sheet(wb, ws, "MoM_Income_Statement");
    window.XLSX.writeFile(wb, "SAB_True_Income_Statement_MoM_" + activeFy + "_" + (activeFy + 1) + "_Bank_Figures.xlsx");
  }

  window.SabinoExcel = {
    exportSingleMonthWorkbook: exportSingleMonthWorkbook,
    exportMomWorkbook: exportMomWorkbook
  };

})(window);
