/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 4: excel-app.js (Formula-Driven Single-Month & MoM Excel Exports)
   ========================================================================== */

(function (window) {
  "use strict";

  /* ========================================================================
     1. SPUR PEGASUS STYLING PALETTE & WORKBOOK HELPERS
     ======================================================================== */
  var ZAR_FMT = '"R" #,##0.00;("R" #,##0.00);"-"';
  var PCT_FMT = "0.0%";

  var STYLES = {
    titleBanner: {
      font: { name: "Calibri", sz: 14, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "1B365D" } },
      alignment: { horizontal: "left", vertical: "center" }
    },
    subline: {
      font: { name: "Calibri", sz: 10, italic: true, color: { rgb: "4A5568" } },
      fill: { fgColor: { rgb: "F7FAFC" } },
      alignment: { horizontal: "left", vertical: "center" }
    },
    tableHeader: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "1B365D" } },
      alignment: { horizontal: "left", vertical: "center", wrapText: true },
      border: {
        top: { style: "thin", color: { rgb: "1B365D" } },
        bottom: { style: "medium", color: { rgb: "C59B27" } }
      }
    },
    tableHeaderNum: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "FFFFFF" } },
      fill: { fgColor: { rgb: "1B365D" } },
      alignment: { horizontal: "right", vertical: "center", wrapText: true },
      border: {
        top: { style: "thin", color: { rgb: "1B365D" } },
        bottom: { style: "medium", color: { rgb: "C59B27" } }
      }
    },
    catHeader: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "E6ECF5" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "CBD5E0" } },
        bottom: { style: "thin", color: { rgb: "CBD5E0" } }
      }
    },
    dataText: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "1A202C" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        bottom: { style: "hair", color: { rgb: "E2E8F0" } }
      }
    },
    dataCode: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "2D3748" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        bottom: { style: "hair", color: { rgb: "E2E8F0" } }
      }
    },
    dataNum: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "1A202C" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        bottom: { style: "hair", color: { rgb: "E2E8F0" } }
      }
    },
    dataPct: {
      font: { name: "Calibri", sz: 10, color: { rgb: "4A5568" } },
      numFmt: PCT_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        bottom: { style: "hair", color: { rgb: "E2E8F0" } }
      }
    },
    subtotalText: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "F2F5F9" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "A0AEC0" } },
        bottom: { style: "thin", color: { rgb: "A0AEC0" } }
      }
    },
    subtotalNum: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "F2F5F9" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "A0AEC0" } },
        bottom: { style: "thin", color: { rgb: "A0AEC0" } }
      }
    },
    subtotalPct: {
      font: { name: "Calibri", sz: 10.5, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "F2F5F9" } },
      numFmt: PCT_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "A0AEC0" } },
        bottom: { style: "thin", color: { rgb: "A0AEC0" } }
      }
    },
    kpiText: {
      font: { name: "Calibri", sz: 11.5, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "F9F3DF" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "C59B27" } },
        bottom: { style: "double", color: { rgb: "C59B27" } }
      }
    },
    kpiNum: {
      font: { name: "Calibri", sz: 11.5, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "F9F3DF" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "C59B27" } },
        bottom: { style: "double", color: { rgb: "C59B27" } }
      }
    },
    kpiPct: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "1B365D" } },
      fill: { fgColor: { rgb: "F9F3DF" } },
      numFmt: PCT_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "C59B27" } },
        bottom: { style: "double", color: { rgb: "C59B27" } }
      }
    },
    ownerRowText: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "2D1B4E" } },
      fill: { fgColor: { rgb: "F6F2FA" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: { bottom: { style: "hair", color: { rgb: "E2E8F0" } } }
    },
    ownerRowNum: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "2D1B4E" } },
      fill: { fgColor: { rgb: "F6F2FA" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: { bottom: { style: "hair", color: { rgb: "E2E8F0" } } }
    },
    ownerRowPct: {
      font: { name: "Calibri", sz: 10, color: { rgb: "553C9A" } },
      fill: { fgColor: { rgb: "F6F2FA" } },
      numFmt: PCT_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: { bottom: { style: "hair", color: { rgb: "E2E8F0" } } }
    },
    tdkRowText: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "1D4044" } },
      fill: { fgColor: { rgb: "EEF7F6" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: { bottom: { style: "hair", color: { rgb: "E2E8F0" } } }
    },
    tdkRowNum: {
      font: { name: "Calibri", sz: 10.5, color: { rgb: "1D4044" } },
      fill: { fgColor: { rgb: "EEF7F6" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: { bottom: { style: "hair", color: { rgb: "E2E8F0" } } }
    },
    tdkRowPct: {
      font: { name: "Calibri", sz: 10, color: { rgb: "285E61" } },
      fill: { fgColor: { rgb: "EEF7F6" } },
      numFmt: PCT_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: { bottom: { style: "hair", color: { rgb: "E2E8F0" } } }
    },
    surplusText: {
      font: { name: "Calibri", sz: 11.5, bold: true, color: { rgb: "361D54" } },
      fill: { fgColor: { rgb: "E6DCF2" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "9F7AEA" } },
        bottom: { style: "double", color: { rgb: "9F7AEA" } }
      }
    },
    surplusNum: {
      font: { name: "Calibri", sz: 11.5, bold: true, color: { rgb: "361D54" } },
      fill: { fgColor: { rgb: "E6DCF2" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "9F7AEA" } },
        bottom: { style: "double", color: { rgb: "9F7AEA" } }
      }
    },
    surplusPct: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "361D54" } },
      fill: { fgColor: { rgb: "E6DCF2" } },
      numFmt: PCT_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "9F7AEA" } },
        bottom: { style: "double", color: { rgb: "9F7AEA" } }
      }
    },
    reconText: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "1E6B3B" } },
      fill: { fgColor: { rgb: "EAF5EE" } },
      alignment: { horizontal: "left", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "48BB78" } },
        bottom: { style: "double", color: { rgb: "48BB78" } }
      }
    },
    reconNum: {
      font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "1E6B3B" } },
      fill: { fgColor: { rgb: "EAF5EE" } },
      numFmt: ZAR_FMT,
      alignment: { horizontal: "right", vertical: "center" },
      border: {
        top: { style: "thin", color: { rgb: "48BB78" } },
        bottom: { style: "double", color: { rgb: "48BB78" } }
      }
    }
  };

  function colIdxToLetter(idx) {
    var letter = "";
    var temp = idx;
    while (temp >= 0) {
      letter = String.fromCharCode((temp % 26) + 65) + letter;
      temp = Math.floor(temp / 26) - 1;
    }
    return letter;
  }

  function applyRowStyle(ws, rowIndex1Based, colCount, styleObj) {
    for (var c = 0; c < colCount; c++) {
      var addr = colIdxToLetter(c) + rowIndex1Based;
      if (!ws[addr]) {
        ws[addr] = { t: "s", v: "" };
      }
      ws[addr].s = styleObj;
    }
  }

  function setFormulaCell(ws, cellAddr, formulaStr, fallbackNum, styleObj) {
    ws[cellAddr] = {
      t: "n",
      f: formulaStr,
      v: typeof fallbackNum === "number" && !isNaN(fallbackNum) ? fallbackNum : 0,
      s: styleObj || STYLES.dataNum
    };
  }

  function getCoreAndState() {
    var Core = window.SabinoCore;
    if (!Core) {
      alert("Core engine not loaded yet.");
      return null;
    }
    var state = (window.SabinoApp && typeof window.SabinoApp.getState === "function")
      ? window.SabinoApp.getState()
      : Core.Store.loadState();
    return { Core: Core, state: state };
  }

  /* ========================================================================
     2. FLATTEN TRANSACTIONS FOR VENDOR_MAPPING_AUDIT (EXPANSIVE SPLITS)
     ======================================================================== */
  function buildAuditEntries(Core, state) {
    var entries = [];
    var isExclusive = state.taxBasis === "EXCLUSIVE";
    var useT1 = state.t1Cutoff !== false;

    (state.transactions || []).forEach(function (tx) {
      var effDate = useT1 ? (tx.tradingDate || tx.postingDate) : tx.postingDate;
      var hasSplits = Array.isArray(tx.splits) && tx.splits.length > 0;

      if (hasSplits) {
        tx.splits.forEach(function (sp, idx) {
          var acc = Core.GL_MAP[sp.glCode] || { name: "Unmapped", section: "SEC_8", vatMode: "ZERO_EXEMPT" };
          var effVatMode = (sp.vatOverride && sp.vatOverride !== "AUTO") ? sp.vatOverride : acc.vatMode;
          var isVatable = effVatMode === "STD_15" && acc.section !== "SEC_8";
          var bankAmt = Number(sp.amount) || 0;
          var vatAmt = (isExclusive && isVatable) ? (bankAmt - bankAmt / 1.15) : 0;
          var netAmt = bankAmt - vatAmt;

          entries.push({
            effDate: effDate || "",
            postingDate: tx.postingDate || "",
            description: tx.description + (sp.note ? (" — " + sp.note) : (" (Split #" + (idx + 1) + ")")),
            originalDescription: tx.originalDescription || "",
            status: "Split",
            glCode: sp.glCode,
            glName: acc.name,
            section: acc.section,
            vatLabel: isVatable ? "15% VAT" : "0% / Exempt",
            bankAmount: bankAmt,
            vatAmount: vatAmt,
            netAmount: netAmt
          });
        });
      } else {
        var accSingle = Core.GL_MAP[tx.glCode] || { name: "Unmapped", section: "SEC_8", vatMode: "ZERO_EXEMPT" };
        var effVatSingle = (tx.vatOverride && tx.vatOverride !== "AUTO") ? tx.vatOverride : accSingle.vatMode;
        var isVatableSingle = effVatSingle === "STD_15" && accSingle.section !== "SEC_8";
        var bankAmtSingle = Number(tx.amount) || 0;
        var vatAmtSingle = (isExclusive && isVatableSingle) ? (bankAmtSingle - bankAmtSingle / 1.15) : 0;
        var netAmtSingle = bankAmtSingle - vatAmtSingle;

        entries.push({
          effDate: effDate || "",
          postingDate: tx.postingDate || "",
          description: tx.description || "",
          originalDescription: tx.originalDescription || "",
          status: tx.isManual ? "Manual" : (tx.status === "NEEDS_REVIEW" ? "Needs Review" : "Mapped"),
          glCode: tx.glCode,
          glName: accSingle.name,
          section: accSingle.section,
          vatLabel: isVatableSingle ? "15% VAT" : "0% / Exempt",
          bankAmount: bankAmtSingle,
          vatAmount: vatAmtSingle,
          netAmount: netAmtSingle
        });
      }
    });

    return entries;
  }

  /* ========================================================================
     3. SINGLE-MONTH FORMULA-DRIVEN 3-TAB WORKBOOK EXPORT
     ======================================================================== */
  function exportSingleMonthWorkbook() {
    if (typeof window.XLSX === "undefined") {
      alert("Excel export library is still loading. Please try again in 2 seconds.");
      return;
    }

    var ctx = getCoreAndState();
    if (!ctx) return;
    var Core = ctx.Core;
    var state = ctx.state;

    if (!state.transactions || state.transactions.length === 0) {
      alert("Please load a bank statement before exporting to Excel.");
      return;
    }

    var pnl = Core.computePnL(state.transactions, {
      taxBasis: state.taxBasis,
      t1Cutoff: state.t1Cutoff
    });
    var auditEntries = buildAuditEntries(Core, state);
    var isStoreOnly = state.exportScope === "STORE_ONLY";
    var hideZero = Boolean(state.hideZeroPnl);
    var isExclusive = state.taxBasis === "EXCLUSIVE";
    var monthLabel = Core.formatMonthLabel(state.reportingMonth);
    var genDate = Core.formatGeneratedDate();

    var wb = window.XLSX.utils.book_new();

    /* --------------------------------------------------------------------
       SHEET 2 PREP: Vendor_Mapping_Audit (Built first so ranges are exact)
       -------------------------------------------------------------------- */
    var auditRows = [
      ["Sabino Canyon Spur - Vendor Mapping Audit (" + monthLabel + ")", "", "", "", "", "", "", "", "", "", "", ""],
      [genDate, "", "", "", "", "", "", "", "", "", "", ""],
      ["", "", "", "", "", "", "", "", "", "", "", ""],
      [
        "Effective Date",
        "Posting Date",
        "Bank Description",
        "Original Reference",
        "Status",
        "GL Code",
        "2026 GL Account Name",
        "Section",
        "VAT Rule",
        "Bank Amount (ZAR)",
        "VAT Extracted (ZAR)",
        "Effective Net Amount (ZAR)"
      ]
    ];

    var AUDIT_START_ROW = 5;
    auditEntries.forEach(function (item) {
      auditRows.push([
        item.effDate,
        item.postingDate,
        item.description,
        item.originalDescription,
        item.status,
        item.glCode,
        item.glName,
        item.section,
        item.vatLabel,
        item.bankAmount,
        item.vatAmount,
        item.netAmount
      ]);
    });

    var AUDIT_END_ROW = Math.max(AUDIT_START_ROW, auditRows.length);
    var auditTotalRow = auditRows.length + 1;
    auditRows.push([
      "",
      "",
      "TOTAL BANK STATEMENT ENTRIES (" + auditEntries.length + " lines)",
      "",
      "",
      "",
      "",
      "",
      "",
      0,
      0,
      0
    ]);

    var wsAudit = window.XLSX.utils.aoa_to_sheet(auditRows);
    wsAudit["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 11 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 11 } }
    ];
    applyRowStyle(wsAudit, 1, 12, STYLES.titleBanner);
    applyRowStyle(wsAudit, 2, 12, STYLES.subline);
    for (var ac = 0; ac < 12; ac++) {
      var hAddr = colIdxToLetter(ac) + "4";
      if (wsAudit[hAddr]) {
        wsAudit[hAddr].s = ac >= 9 ? STYLES.tableHeaderNum : STYLES.tableHeader;
      }
    }

    for (var ar = AUDIT_START_ROW; ar <= AUDIT_END_ROW; ar++) {
      var entry = auditEntries[ar - AUDIT_START_ROW];
      if (!entry) continue;
      for (var cIdx = 0; cIdx < 9; cIdx++) {
        var cellA = colIdxToLetter(cIdx) + ar;
        if (wsAudit[cellA]) {
          wsAudit[cellA].s = cIdx === 5 ? STYLES.dataCode : STYLES.dataText;
        }
      }
      var jAddr = "J" + ar;
      if (wsAudit[jAddr]) wsAudit[jAddr].s = STYLES.dataNum;

      var vatFormula = isExclusive
        ? ('IF(AND($H' + ar + '<>"SEC_8",$I' + ar + '="15% VAT"),J' + ar + '-(J' + ar + '/1.15),0)')
        : "0";
      setFormulaCell(wsAudit, "K" + ar, vatFormula, entry.vatAmount, STYLES.dataNum);
      setFormulaCell(wsAudit, "L" + ar, "J" + ar + "-K" + ar, entry.netAmount, STYLES.dataNum);
    }

    applyRowStyle(wsAudit, auditTotalRow, 12, STYLES.subtotalText);
    if (auditEntries.length > 0) {
      setFormulaCell(wsAudit, "J" + auditTotalRow, "SUM(J" + AUDIT_START_ROW + ":J" + AUDIT_END_ROW + ")", pnl.rawBankNetMovement, STYLES.subtotalNum);
      setFormulaCell(wsAudit, "K" + auditTotalRow, "SUM(K" + AUDIT_START_ROW + ":K" + AUDIT_END_ROW + ")", pnl.vatExtractedNet, STYLES.subtotalNum);
      setFormulaCell(wsAudit, "L" + auditTotalRow, "SUM(L" + AUDIT_START_ROW + ":L" + AUDIT_END_ROW + ")", pnl.rawBankNetMovement - pnl.vatExtractedNet, STYLES.subtotalNum);
    }

    wsAudit["!cols"] = [
      { wch: 14 }, { wch: 14 }, { wch: 38 }, { wch: 32 },
      { wch: 14 }, { wch: 11 }, { wch: 34 }, { wch: 11 },
      { wch: 13 }, { wch: 18 }, { wch: 18 }, { wch: 20 }
    ];
    wsAudit["!rows"] = [{ hpt: 28 }, { hpt: 20 }, { hpt: 10 }, { hpt: 24 }];

    /* --------------------------------------------------------------------
       SHEET 1: 2026_Income_Statement (Live SUMIFS Formulas, Excludes SEC_8)
       -------------------------------------------------------------------- */
    var pnlRows = [
      ["Sabino Canyon Spur - Income Statement " + monthLabel, "", "", ""],
      [genDate, "", "", ""],
      ["", "", "", ""],
      ["GL Code", "Account / Category", "Amount (ZAR)", "% Turnover"]
    ];

    var pnlMeta = [];
    var revTotalRow = 5;

    function addPnLSection(secId, subtotalLabel, themeType) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var catRowIdx = pnlRows.length + 1;
      pnlRows.push([sec.codeRange, sec.title, "", ""]);
      pnlMeta.push({ row: catRowIdx, kind: "CAT" });

      var firstAccRow = pnlRows.length + 1;
      var lastAccRow = firstAccRow - 1;
      var secFallbackTotal = 0;

      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var val = pnl.glTotals[acc.code] || 0;
        secFallbackTotal += val;
        var txList = pnl.glLines[acc.code] || [];
        if (hideZero && Math.abs(val) < 0.005 && txList.length === 0) return;

        var rIdx = pnlRows.length + 1;
        lastAccRow = rIdx;
        pnlRows.push([acc.code, acc.name, 0, 0]);
        pnlMeta.push({
          row: rIdx,
          kind: "ACC",
          secId: secId,
          glCode: acc.code,
          fallbackVal: val,
          theme: themeType
        });
      });

      var subRowIdx = pnlRows.length + 1;
      pnlRows.push(["", subtotalLabel, 0, 0]);
      pnlMeta.push({
        row: subRowIdx,
        kind: "SUB",
        firstAccRow: firstAccRow,
        lastAccRow: lastAccRow,
        fallbackVal: secFallbackTotal,
        theme: themeType
      });
      return subRowIdx;
    }

    function addPnLKpi(label, fallbackVal, kind) {
      var rIdx = pnlRows.length + 1;
      pnlRows.push(["", label, 0, 0]);
      pnlMeta.push({
        row: rIdx,
        kind: kind,
        fallbackVal: fallbackVal
      });
      return rIdx;
    }

    revTotalRow = addPnLSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "STD");
    var cogsTotalRow = addPnLSection("SEC_2", "TOTAL COST OF SALES", "STD");
    var gpRow = addPnLKpi("GROSS PROFIT", pnl.grossProfit, "KPI_GP");

    var labourTotalRow = addPnLSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "STD");
    var primeRow = addPnLKpi("PRIME COST (COGS + LABOUR)", pnl.primeCost, "SUB_PRIME");

    var ctrlTotalRow = addPnLSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "STD");
    var cpRow = addPnLKpi("CONTROLLABLE PROFIT", pnl.controllableProfit, "KPI_CP");

    var occTotalRow = addPnLSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "STD");
    var ebitdaRow = addPnLKpi("EBITDA", pnl.ebitda, "SUB_EBITDA");

    var nonOpTotalRow = addPnLSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "STD");
    var npbtRow = addPnLKpi("NET PROFIT BEFORE TAX (Store Operating P&L)", pnl.storeNetProfit, "KPI_NPBT");

    var ownerTotalRow = -1;
    var tdkTotalRow = -1;
    var trueSurplusRow = -1;

    if (!isStoreOnly) {
      ownerTotalRow = addPnLSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "OWNER");
      tdkTotalRow = addPnLSection("SEC_TDK", "TOTAL TDK", "TDK");
      trueSurplusRow = addPnLKpi("NET SURPLUS (AFTER OWNER & TDK)", pnl.trueNetSurplus, "SURPLUS");
    }

    var wsPnL = window.XLSX.utils.aoa_to_sheet(pnlRows);
    wsPnL["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 3 } }
    ];
    applyRowStyle(wsPnL, 1, 4, STYLES.titleBanner);
    applyRowStyle(wsPnL, 2, 4, STYLES.subline);
    wsPnL["A4"].s = STYLES.tableHeader;
    wsPnL["B4"].s = STYLES.tableHeader;
    wsPnL["C4"].s = STYLES.tableHeaderNum;
    wsPnL["D4"].s = STYLES.tableHeaderNum;

    var auditGlRange = "'Vendor_Mapping_Audit'!$F$" + AUDIT_START_ROW + ":$F$" + AUDIT_END_ROW;
    var auditNetRange = "'Vendor_Mapping_Audit'!$L$" + AUDIT_START_ROW + ":$L$" + AUDIT_END_ROW;

    pnlMeta.forEach(function (m) {
      var r = m.row;
      var pctFormula = "IF($C$" + revTotalRow + "=0,0,C" + r + "/$C$" + revTotalRow + ")";
      var pctFallback = pnl.totalRevenue ? (m.fallbackVal / pnl.totalRevenue) : 0;

      if (m.kind === "CAT") {
        applyRowStyle(wsPnL, r, 4, STYLES.catHeader);
      } else if (m.kind === "ACC") {
        var tStyle = m.theme === "OWNER" ? STYLES.ownerRowText
          : m.theme === "TDK" ? STYLES.tdkRowText
          : STYLES.dataText;
        var nStyle = m.theme === "OWNER" ? STYLES.ownerRowNum
          : m.theme === "TDK" ? STYLES.tdkRowNum
          : STYLES.dataNum;
        var pStyle = m.theme === "OWNER" ? STYLES.ownerRowPct
          : m.theme === "TDK" ? STYLES.tdkRowPct
          : STYLES.dataPct;

        wsPnL["A" + r].s = m.theme === "STD" ? STYLES.dataCode : tStyle;
        wsPnL["B" + r].s = tStyle;

        var sumFormula = auditEntries.length > 0
          ? ((m.secId === "SEC_1" ? "" : "-") + "SUMIFS(" + auditNetRange + "," + auditGlRange + ",A" + r + ")")
          : "0";
        setFormulaCell(wsPnL, "C" + r, sumFormula, m.fallbackVal, nStyle);
        setFormulaCell(wsPnL, "D" + r, pctFormula, pctFallback, pStyle);
      } else if (m.kind === "SUB") {
        wsPnL["A" + r].s = STYLES.subtotalText;
        wsPnL["B" + r].s = STYLES.subtotalText;
        var subSumFormula = (m.lastAccRow >= m.firstAccRow)
          ? ("SUM(C" + m.firstAccRow + ":C" + m.lastAccRow + ")")
          : "0";
        setFormulaCell(wsPnL, "C" + r, subSumFormula, m.fallbackVal, STYLES.subtotalNum);
        setFormulaCell(wsPnL, "D" + r, pctFormula, pctFallback, STYLES.subtotalPct);
      } else if (m.kind === "KPI_GP" || m.kind === "KPI_CP" || m.kind === "KPI_NPBT") {
        wsPnL["A" + r].s = STYLES.kpiText;
        wsPnL["B" + r].s = STYLES.kpiText;
        var kpiF = m.kind === "KPI_GP"
          ? ("C" + revTotalRow + "-C" + cogsTotalRow)
          : m.kind === "KPI_CP"
          ? ("C" + gpRow + "-C" + labourTotalRow + "-C" + ctrlTotalRow)
          : ("C" + ebitdaRow + "-C" + nonOpTotalRow);
        setFormulaCell(wsPnL, "C" + r, kpiF, m.fallbackVal, STYLES.kpiNum);
        setFormulaCell(wsPnL, "D" + r, pctFormula, pctFallback, STYLES.kpiPct);
      } else if (m.kind === "SUB_PRIME" || m.kind === "SUB_EBITDA") {
        wsPnL["A" + r].s = STYLES.subtotalText;
        wsPnL["B" + r].s = STYLES.subtotalText;
        var subKpiF = m.kind === "SUB_PRIME"
          ? ("C" + cogsTotalRow + "+C" + labourTotalRow)
          : ("C" + cpRow + "-C" + occTotalRow);
        setFormulaCell(wsPnL, "C" + r, subKpiF, m.fallbackVal, STYLES.subtotalNum);
        setFormulaCell(wsPnL, "D" + r, pctFormula, pctFallback, STYLES.subtotalPct);
      } else if (m.kind === "SURPLUS") {
        wsPnL["A" + r].s = STYLES.surplusText;
        wsPnL["B" + r].s = STYLES.surplusText;
        var surpF = "C" + npbtRow + "-C" + ownerTotalRow + "-C" + tdkTotalRow;
        setFormulaCell(wsPnL, "C" + r, surpF, m.fallbackVal, STYLES.surplusNum);
        setFormulaCell(wsPnL, "D" + r, pctFormula, pctFallback, STYLES.surplusPct);
      }
    });

    wsPnL["!cols"] = [
      { wch: 13 },
      { wch: 52 },
      { wch: 20 },
      { wch: 14 }
    ];
    wsPnL["!rows"] = [{ hpt: 28 }, { hpt: 20 }, { hpt: 10 }, { hpt: 24 }];

    /* --------------------------------------------------------------------
       SHEET 3: Bank_vs_2026_Comparison (Cross-Sheet Formula Bridge)
       -------------------------------------------------------------------- */
    var bridgeRows = [
      ["Sabino Canyon Spur - Bank Statement vs 2026 P&L Bridge (" + monthLabel + ")", ""],
      [genDate, ""],
      ["", ""],
      ["Reconciliation Bridge Step", "Amount (ZAR)"]
    ];

    var bMeta = [];
    function addBridgeCat(label) {
      var r = bridgeRows.length + 1;
      bridgeRows.push([label, ""]);
      bMeta.push({ row: r, kind: "CAT" });
      return r;
    }
    function addBridgeLine(label, kind, formula, fallback) {
      var r = bridgeRows.length + 1;
      bridgeRows.push([label, 0]);
      bMeta.push({ row: r, kind: kind, formula: formula, fallback: fallback });
      return r;
    }

    var auditBankRange = "'Vendor_Mapping_Audit'!$J$" + AUDIT_START_ROW + ":$J$" + AUDIT_END_ROW;
    var auditVatRange = "'Vendor_Mapping_Audit'!$K$" + AUDIT_START_ROW + ":$K$" + AUDIT_END_ROW;
    var auditSecRange = "'Vendor_Mapping_Audit'!$H$" + AUDIT_START_ROW + ":$H$" + AUDIT_END_ROW;

    addBridgeCat("A. Raw Bank Statement Cash Movement");
    var rInflows = addBridgeLine(
      "Total Bank Inflows (Deposits & Card Settlements)",
      "DATA",
      auditEntries.length > 0 ? ('SUMIFS(' + auditBankRange + ',' + auditBankRange + ',">0")') : "0",
      pnl.rawInflows
    );
    var rOutflows = addBridgeLine(
      "Total Bank Outflows (Payments, Debit Orders & Fees)",
      "DATA",
      auditEntries.length > 0 ? ('SUMIFS(' + auditBankRange + ',' + auditBankRange + ',"<0")') : "0",
      pnl.rawOutflows
    );
    var rNetBank = addBridgeLine(
      "Net Bank Cash Movement (Inflows less Outflows)",
      "SUB",
      "C" + rInflows + "+C" + rOutflows,
      pnl.rawBankNetMovement
    );

    addBridgeCat("B. Tax & Balance Sheet / Non-P&L Adjustments");
    var rVatAdj = addBridgeLine(
      "Less: 15% Input/Output VAT Extracted (when Excl. VAT basis active)",
      "DATA",
      auditEntries.length > 0 ? ("-SUM(" + auditVatRange + ")") : "0",
      -pnl.vatExtractedNet
    );
    var rSec8Adj = addBridgeLine(
      "Less: Non-P&L / Balance Sheet Cash Items (BS-VAT, BS-CAP, EXCLUDE)",
      "DATA",
      auditEntries.length > 0 ? ('-SUMIFS(' + auditNetRange + ',' + auditSecRange + ',"SEC_8")') : "0",
      -pnl.sec8NetCash
    );
    var rBridgeSurplus = addBridgeLine(
      "NET SURPLUS (AFTER OWNER & TDK)",
      "SURPLUS",
      "C" + rNetBank + "+C" + rVatAdj + "+C" + rSec8Adj,
      pnl.trueNetSurplus
    );

    addBridgeCat("C. Owner & TDK Expenditure Bridge (9010-9090 & TDK)");
    var rOwnerAdd = addBridgeLine(
      "Add Back: Total Owner Drawings & Personal Spend (9010-9090)",
      "DATA",
      auditEntries.length > 0 ? ('-SUMIFS(' + auditNetRange + ',' + auditSecRange + ',"SEC_7")') : "0",
      pnl.totalOwnerSpend
    );
    var rTdkAdd = addBridgeLine(
      "Add Back: Total TDK Entries (Knysna / TDK)",
      "DATA",
      auditEntries.length > 0 ? ('-SUMIFS(' + auditNetRange + ',' + auditSecRange + ',"SEC_TDK")') : "0",
      pnl.totalTdk
    );
    var rBridgeNpbt = addBridgeLine(
      "NET PROFIT BEFORE TAX (2026 Spur Store Operating P&L)",
      "KPI",
      "C" + rBridgeSurplus + "+C" + rOwnerAdd + "+C" + rTdkAdd,
      pnl.storeNetProfit
    );
    addBridgeLine(
      "Reconciliation Checksum Variance (Must Equal R 0.00)",
      "RECON",
      "B" + rBridgeNpbt + "-'2026_Income_Statement'!C" + npbtRow,
      0
    );

    /* Fix column references on Bridge sheet (Col B is Amount) */
    bMeta.forEach(function (bm) {
      if (bm.formula) {
        bm.formula = bm.formula.replace(/\bC(\d+)/g, "B$1");
      }
    });

    var wsBridge = window.XLSX.utils.aoa_to_sheet(bridgeRows);
    wsBridge["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 1 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 1 } }
    ];
    applyRowStyle(wsBridge, 1, 2, STYLES.titleBanner);
    applyRowStyle(wsBridge, 2, 2, STYLES.subline);
    wsBridge["A4"].s = STYLES.tableHeader;
    wsBridge["B4"].s = STYLES.tableHeaderNum;

    bMeta.forEach(function (bm) {
      var r = bm.row;
      if (bm.kind === "CAT") {
        applyRowStyle(wsBridge, r, 2, STYLES.catHeader);
      } else {
        var tS = bm.kind === "SUB" ? STYLES.subtotalText
          : bm.kind === "KPI" ? STYLES.kpiText
          : bm.kind === "SURPLUS" ? STYLES.surplusText
          : bm.kind === "RECON" ? STYLES.reconText
          : STYLES.dataText;
        var nS = bm.kind === "SUB" ? STYLES.subtotalNum
          : bm.kind === "KPI" ? STYLES.kpiNum
          : bm.kind === "SURPLUS" ? STYLES.surplusNum
          : bm.kind === "RECON" ? STYLES.reconNum
          : STYLES.dataNum;

        wsBridge["A" + r].s = tS;
        setFormulaCell(wsBridge, "B" + r, bm.formula, bm.fallback, nS);
      }
    });

    wsBridge["!cols"] = [{ wch: 64 }, { wch: 22 }];
    wsBridge["!rows"] = [{ hpt: 28 }, { hpt: 20 }, { hpt: 10 }, { hpt: 24 }];

    window.XLSX.utils.book_append_sheet(wb, wsPnL, "2026_Income_Statement");
    window.XLSX.utils.book_append_sheet(wb, wsAudit, "Vendor_Mapping_Audit");
    window.XLSX.utils.book_append_sheet(wb, wsBridge, "Bank_vs_2026_Comparison");

    var safeYm = (state.reportingMonth || "2026").replace(/[^0-9\-]/g, "");
    window.XLSX.writeFile(wb, "Sabino_Canyon_Spur_2026_PnL_" + safeYm + ".xlsx");
  }

  /* ========================================================================
     4. MONTH-OVER-MONTH WORKBOOK EXPORT (MARCH–FEBRUARY FY, NO GL/VAR COLS)
     ======================================================================== */
  function resolveFiscalYearStart(state, snapshots) {
    var fySelect = document.getElementById("momFySelect");
    if (fySelect && fySelect.value) {
      var parsedSel = parseInt(fySelect.value, 10);
      if (!isNaN(parsedSel)) return parsedSel;
    }

    var refYm = state.reportingMonth;
    if (!refYm) {
      var keys = Object.keys(snapshots).sort().reverse();
      refYm = keys[0] || "2026-03";
    }
    var parts = String(refYm).split("-");
    var yr = parseInt(parts[0], 10) || 2026;
    var mo = parseInt(parts[1], 10) || 3;
    return mo < 3 ? (yr - 1) : yr;
  }

  function buildFiscalYearMonths(fyStartYear) {
    var monthNames = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    var list = [];
    for (var i = 0; i < 12; i++) {
      var mNum = ((2 + i) % 12) + 1; /* 3..12, then 1..2 */
      var yr = mNum >= 3 ? fyStartYear : (fyStartYear + 1);
      var ym = yr + "-" + (mNum < 10 ? ("0" + mNum) : String(mNum));
      list.push({
        ym: ym,
        label: monthNames[mNum - 1] + " " + yr
      });
    }
    return list;
  }

  function exportMomWorkbook(explicitFyStartYear) {
    if (typeof window.XLSX === "undefined") {
      alert("Excel export library is still loading. Please try again in 2 seconds.");
      return;
    }

    var ctx = getCoreAndState();
    if (!ctx) return;
    var Core = ctx.Core;
    var state = ctx.state;

    var snapshots = Core.Store.loadSnapshots();
    var allMonthsData = {};
    Object.keys(snapshots).forEach(function (ym) {
      allMonthsData[ym] = snapshots[ym];
    });

    /* Include active unsaved workspace state for its reportingMonth */
    if (state.reportingMonth && Array.isArray(state.transactions) && state.transactions.length > 0) {
      allMonthsData[state.reportingMonth] = {
        reportingMonth: state.reportingMonth,
        taxBasis: state.taxBasis,
        t1Cutoff: state.t1Cutoff,
        transactions: state.transactions
      };
    }

    var fyStart = typeof explicitFyStartYear === "number"
      ? explicitFyStartYear
      : resolveFiscalYearStart(state, allMonthsData);
    var fyMonths = buildFiscalYearMonths(fyStart);
    var fyLabel = "FY " + fyStart + "/" + String(fyStart + 1).slice(-2) + " (Mar " + fyStart + " – Feb " + (fyStart + 1) + ")";

    var monthlyPnLs = fyMonths.map(function (mObj) {
      var snap = allMonthsData[mObj.ym];
      if (!snap || !Array.isArray(snap.transactions) || snap.transactions.length === 0) {
        return null;
      }
      return Core.computePnL(snap.transactions, {
        taxBasis: snap.taxBasis || state.taxBasis,
        t1Cutoff: snap.t1Cutoff !== undefined ? snap.t1Cutoff : state.t1Cutoff
      });
    });

    var isStoreOnly = state.exportScope === "STORE_ONLY";
    var hideZero = Boolean(state.hideZeroPnl);
    var genDate = Core.formatGeneratedDate();

    /* Columns: A = Account/Category | B..M = 12 FY Months | N = FY Total (ZAR) | O = % Turnover
       (GL Code column and Month-to-Month Variance columns intentionally excluded) */
    var totalCols = 15;
    var headerRow = ["Account / Category"];
    fyMonths.forEach(function (mObj) {
      headerRow.push(mObj.label);
    });
    headerRow.push("FY Total (ZAR)");
    headerRow.push("% Turnover");

    var momRows = [
      ["Sabino Canyon Spur - Month-over-Month Income Statement (" + fyLabel + ")", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
      [genDate, "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
      ["", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
      headerRow
    ];

    var momMeta = [];
    var revTotalRow = 5;

    function addMoMSection(secId, subtotalLabel, themeType) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var catR = momRows.length + 1;
      var emptyCat = new Array(totalCols).fill("");
      emptyCat[0] = sec.title;
      momRows.push(emptyCat);
      momMeta.push({ row: catR, kind: "CAT" });

      var firstAccR = momRows.length + 1;
      var lastAccR = firstAccR - 1;
      var secMonthTotals = new Array(12).fill(0);

      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;

        var monthVals = [];
        var rowAbsSum = 0;
        for (var m = 0; m < 12; m++) {
          var v = monthlyPnLs[m] ? (monthlyPnLs[m].glTotals[acc.code] || 0) : 0;
          monthVals.push(v);
          secMonthTotals[m] += v;
          rowAbsSum += Math.abs(v);
        }

        if (hideZero && rowAbsSum < 0.005) return;

        var rIdx = momRows.length + 1;
        lastAccR = rIdx;
        var rowArr = [acc.name];
        for (var k = 0; k < 12; k++) {
          rowArr.push(monthVals[k]);
        }
        rowArr.push(0); /* N: FY Total formula */
        rowArr.push(0); /* O: % Turnover formula */
        momRows.push(rowArr);

        momMeta.push({
          row: rIdx,
          kind: "ACC",
          monthVals: monthVals,
          theme: themeType
        });
      });

      var subR = momRows.length + 1;
      var subArr = [subtotalLabel];
      for (var s = 0; s < 12; s++) {
        subArr.push(0);
      }
      subArr.push(0);
      subArr.push(0);
      momRows.push(subArr);

      momMeta.push({
        row: subR,
        kind: "SUB",
        firstAccRow: firstAccR,
        lastAccRow: lastAccR,
        monthTotals: secMonthTotals,
        theme: themeType
      });

      return subR;
    }

    function addMoMKpi(label, kind, fallbackGetter) {
      var rIdx = momRows.length + 1;
      var arr = [label];
      var mFallbacks = [];
      for (var m = 0; m < 12; m++) {
        arr.push(0);
        mFallbacks.push(monthlyPnLs[m] ? fallbackGetter(monthlyPnLs[m]) : 0);
      }
      arr.push(0);
      arr.push(0);
      momRows.push(arr);
      momMeta.push({
        row: rIdx,
        kind: kind,
        monthFallbacks: mFallbacks
      });
      return rIdx;
    }

    revTotalRow = addMoMSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "STD");
    var cogsTotalRow = addMoMSection("SEC_2", "TOTAL COST OF SALES", "STD");
    var gpRow = addMoMKpi("GROSS PROFIT", "KPI_GP", function (p) { return p.grossProfit; });

    var labourTotalRow = addMoMSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "STD");
    var primeRow = addMoMKpi("PRIME COST (COGS + LABOUR)", "SUB_PRIME", function (p) { return p.primeCost; });

    var ctrlTotalRow = addMoMSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "STD");
    var cpRow = addMoMKpi("CONTROLLABLE PROFIT", "KPI_CP", function (p) { return p.controllableProfit; });

    var occTotalRow = addMoMSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "STD");
    var ebitdaRow = addMoMKpi("EBITDA", "SUB_EBITDA", function (p) { return p.ebitda; });

    var nonOpTotalRow = addMoMSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "STD");
    var npbtRow = addMoMKpi("NET PROFIT BEFORE TAX (Store Operating P&L)", "KPI_NPBT", function (p) { return p.storeNetProfit; });

    var ownerTotalRow = -1;
    var tdkTotalRow = -1;
    if (!isStoreOnly) {
      ownerTotalRow = addMoMSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "OWNER");
      tdkTotalRow = addMoMSection("SEC_TDK", "TOTAL TDK", "TDK");
      addMoMKpi("NET SURPLUS (AFTER OWNER & TDK)", "SURPLUS", function (p) { return p.trueNetSurplus; });
    }

    var wsMoM = window.XLSX.utils.aoa_to_sheet(momRows);
    wsMoM["!merges"] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: totalCols - 1 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: totalCols - 1 } }
    ];
    applyRowStyle(wsMoM, 1, totalCols, STYLES.titleBanner);
    applyRowStyle(wsMoM, 2, totalCols, STYLES.subline);

    for (var hc = 0; hc < totalCols; hc++) {
      var addrH = colIdxToLetter(hc) + "4";
      if (wsMoM[addrH]) {
        wsMoM[addrH].s = hc === 0 ? STYLES.tableHeader : STYLES.tableHeaderNum;
      }
    }

    momMeta.forEach(function (m) {
      var r = m.row;
      if (m.kind === "CAT") {
        applyRowStyle(wsMoM, r, totalCols, STYLES.catHeader);
        return;
      }

      var tStyle = m.kind === "ACC"
        ? (m.theme === "OWNER" ? STYLES.ownerRowText : m.theme === "TDK" ? STYLES.tdkRowText : STYLES.dataText)
        : (m.kind === "KPI_GP" || m.kind === "KPI_CP" || m.kind === "KPI_NPBT") ? STYLES.kpiText
        : m.kind === "SURPLUS" ? STYLES.surplusText
        : STYLES.subtotalText;

      var nStyle = m.kind === "ACC"
        ? (m.theme === "OWNER" ? STYLES.ownerRowNum : m.theme === "TDK" ? STYLES.tdkRowNum : STYLES.dataNum)
        : (m.kind === "KPI_GP" || m.kind === "KPI_CP" || m.kind === "KPI_NPBT") ? STYLES.kpiNum
        : m.kind === "SURPLUS" ? STYLES.surplusNum
        : STYLES.subtotalNum;

      var pStyle = m.kind === "ACC"
        ? (m.theme === "OWNER" ? STYLES.ownerRowPct : m.theme === "TDK" ? STYLES.tdkRowPct : STYLES.dataPct)
        : (m.kind === "KPI_GP" || m.kind === "KPI_CP" || m.kind === "KPI_NPBT") ? STYLES.kpiPct
        : m.kind === "SURPLUS" ? STYLES.surplusPct
        : STYLES.subtotalPct;

      wsMoM["A" + r].s = tStyle;

      var fySumFallback = 0;
      for (var c = 1; c <= 12; c++) {
        var colLet = colIdxToLetter(c);
        var cellA = colLet + r;

        if (m.kind === "ACC") {
          var vAcc = m.monthVals[c - 1] || 0;
          fySumFallback += vAcc;
          if (wsMoM[cellA]) wsMoM[cellA].s = nStyle;
        } else if (m.kind === "SUB") {
          var vSub = m.monthTotals[c - 1] || 0;
          fySumFallback += vSub;
          var fSub = (m.lastAccRow >= m.firstAccRow)
            ? ("SUM(" + colLet + m.firstAccRow + ":" + colLet + m.lastAccRow + ")")
            : "0";
          setFormulaCell(wsMoM, cellA, fSub, vSub, nStyle);
        } else {
          var vKpi = m.monthFallbacks[c - 1] || 0;
          fySumFallback += vKpi;
          var fKpi = m.kind === "KPI_GP"
            ? (colLet + revTotalRow + "-" + colLet + cogsTotalRow)
            : m.kind === "SUB_PRIME"
            ? (colLet + cogsTotalRow + "+" + colLet + labourTotalRow)
            : m.kind === "KPI_CP"
            ? (colLet + gpRow + "-" + colLet + labourTotalRow + "-" + colLet + ctrlTotalRow)
            : m.kind === "SUB_EBITDA"
            ? (colLet + cpRow + "-" + colLet + occTotalRow)
            : m.kind === "KPI_NPBT"
            ? (colLet + ebitdaRow + "-" + colLet + nonOpTotalRow)
            : (colLet + npbtRow + "-" + colLet + ownerTotalRow + "-" + colLet + tdkTotalRow);
          setFormulaCell(wsMoM, cellA, fKpi, vKpi, nStyle);
        }
      }

      /* Column N: FY Total (ZAR) */
      setFormulaCell(wsMoM, "N" + r, "SUM(B" + r + ":M" + r + ")", fySumFallback, nStyle);

      /* Column O: % of FY Turnover */
      setFormulaCell(
        wsMoM,
        "O" + r,
        "IF($N$" + revTotalRow + "=0,0,N" + r + "/$N$" + revTotalRow + ")",
        0,
        pStyle
      );
    });

    var colsMeta = [{ wch: 48 }];
    for (var w = 0; w < 12; w++) colsMeta.push({ wch: 15 });
    colsMeta.push({ wch: 18 });
    colsMeta.push({ wch: 13 });
    wsMoM["!cols"] = colsMeta;
    wsMoM["!rows"] = [{ hpt: 28 }, { hpt: 20 }, { hpt: 10 }, { hpt: 24 }];

    window.XLSX.utils.book_append_sheet(wb, wsMoM, "MoM_Income_Statement");
    window.XLSX.writeFile(wb, "Sabino_Canyon_Spur_MoM_FY" + fyStart + "_" + (fyStart + 1) + ".xlsx");
  }

  /* ========================================================================
     5. EXPOSE GLOBAL CONTROLLER FOR UI-TABS.JS & MOM-VIEW.JS
     ======================================================================== */
  window.SabinoExcel = {
    exportSingleMonthWorkbook: exportSingleMonthWorkbook,
    exportMomWorkbook: exportMomWorkbook,
    exportMoMWorkbook: exportMomWorkbook
  };

})(window);
