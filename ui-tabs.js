/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 3: ui-tabs.js (Dashboard, P&L Drill-Downs, Audit, Split, Bridge, GL Ref)
   ========================================================================== */

(function (window) {
  "use strict";

  var Core = window.SabinoCore;
  if (!Core) {
    console.error("SabinoCore must be loaded before ui-tabs.js");
    return;
  }

  var state = Core.Store.loadState();
  var expandedGlCodes = {};
  var activeSplitTxId = null;
  var lastVisibleReviewIds = [];
  var pendingQbPrompt = null;

  var GENERIC_FEE_REGEX = /^(standing order fee|external payment fee|monthly account fee|cash deposit fee|notification fee|debit order fee|service fee|admin fee)$/i;

  /* ========================================================================
     1. SHARED APPLICATION CONTROLLER (USED BY MOM-VIEW & EXCEL-APP)
     ======================================================================== */
  function getComputedPnL() {
    return Core.computePnL(state.transactions, {
      taxBasis: state.taxBasis,
      t1Cutoff: state.t1Cutoff
    });
  }

  function persistAndRefresh() {
    Core.Store.saveState(state);
    refreshAll();
  }

  function switchTab(tabId) {
    var tabs = document.querySelectorAll(".nav-tab");
    var panels = document.querySelectorAll(".tab-panel");
    tabs.forEach(function (btn) {
      btn.classList.toggle("active", btn.getAttribute("data-tab") === tabId);
    });
    panels.forEach(function (panel) {
      panel.classList.toggle("active", panel.id === tabId);
    });
    if (tabId === "tab-mom" && window.SabinoMoM && typeof window.SabinoMoM.render === "function") {
      window.SabinoMoM.render();
    }
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function buildGlSelectOptions(selectedCode) {
    var html = "";
    Core.SECTIONS.forEach(function (sec) {
      var groupLabel = sec.codeRange === sec.title
        ? sec.title
        : (sec.title + " (" + sec.codeRange + ")");
      html += '<optgroup label="' + escapeHtml(groupLabel) + '">';
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section === sec.id) {
          var sel = acc.code === selectedCode ? " selected" : "";
          html += '<option value="' + escapeHtml(acc.code) + '"' + sel + '>' +
            escapeHtml(acc.code + " — " + acc.name) + "</option>";
        }
      });
      html += "</optgroup>";
    });
    return html;
  }

  /* ========================================================================
     2. FILE UPLOADER (CSV + XLSX/XLS) & RE-CLASSIFICATION
     ======================================================================== */
  function ingestParsedResult(parsed) {
    pendingQbPrompt = null;
    state.fileName = parsed.fileName;
    state.transactions = parsed.transactions;
    state.skippedSummaryCount = parsed.skippedSummaryCount || 0;
    state.balanceAudit = parsed.balanceAudit || { hasBalanceCol: false, verified: true, checkedCount: 0, discrepancies: [] };
    if (parsed.inferredMonth) {
      state.reportingMonth = parsed.inferredMonth;
    }
    persistAndRefresh();
  }

  function handleBankFile(file) {
    if (!file) return;
    var name = file.name || "Statement";
    var lower = name.toLowerCase();
    var customRules = Core.Store.loadCustomRules();

    if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
      if (typeof window.XLSX === "undefined") {
        alert("Excel parser library is still loading. Please try again in 2 seconds.");
        return;
      }
      var readerX = new FileReader();
      readerX.onload = function (e) {
        try {
          var wb = window.XLSX.read(new Uint8Array(e.target.result), { type: "array" });
          var firstSheet = wb.Sheets[wb.SheetNames[0]];
          var grid = window.XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "" });
          var parsed = Core.parseBankGrid(grid, name, customRules);
          ingestParsedResult(parsed);
        } catch (err) {
          alert("Could not parse Excel bank statement: " + err.message);
        }
      };
      readerX.readAsArrayBuffer(file);
    } else {
      var readerC = new FileReader();
      readerC.onload = function (e) {
        try {
          var grid = Core.parseCsvTextToGrid(e.target.result || "");
          var parsed = Core.parseBankGrid(grid, name, customRules);
          ingestParsedResult(parsed);
        } catch (err) {
          alert("Could not parse CSV bank statement: " + err.message);
        }
      };
      readerC.readAsText(file);
    }
  }

  function loadSampleCsv() {
    var customRules = Core.Store.loadCustomRules();
    var grid = Core.parseCsvTextToGrid(Core.SAMPLE_CAPITEC_CSV);
    var parsed = Core.parseBankGrid(grid, "Capitec_Business_Sample_Sep2026.csv", customRules);
    ingestParsedResult(parsed);
  }

  function reapplyRulesToUnmapped() {
    var customRules = Core.Store.loadCustomRules();
    var updatedCount = 0;
    state.transactions.forEach(function (tx) {
      if (tx.status === "NEEDS_REVIEW" && (!tx.splits || tx.splits.length === 0) && !tx.isManual) {
        var res = Core.classifyTransaction(tx.description, tx.originalDescription, tx.amount, customRules);
        if (res.status === "MAPPED") {
          tx.glCode = res.glCode;
          tx.status = "MAPPED";
          tx.ruleSource = res.ruleSource;
          updatedCount++;
        }
      }
    });
    persistAndRefresh();
    return updatedCount;
  }

  /* ========================================================================
     3. TAB 0: DASHBOARD, RUNNING BALANCE RECONCILIATION & KPI CARDS
     ======================================================================== */
  function analyzeStatementBalance() {
    var bankRows = [];
    var manualSum = 0;
    var manualCount = 0;

    (state.transactions || []).forEach(function (tx) {
      if (tx.isManual) {
        manualSum += Number(tx.amount) || 0;
        manualCount++;
      } else {
        bankRows.push(tx);
      }
    });

    var validBalRows = bankRows.filter(function (tx) {
      return typeof tx.balance === "number" && !isNaN(tx.balance);
    });

    if (validBalRows.length < 2) {
      var fallback = state.balanceAudit || {};
      return {
        hasBalanceCol: Boolean(fallback.hasBalanceCol),
        netReconciled: Boolean(fallback.verified),
        rawVariance: 0,
        remainingVariance: 0,
        manualCount: manualCount,
        gaps: fallback.discrepancies || [],
        impliedOpening: NaN,
        closingBalance: NaN
      };
    }

    /* Detect Ascending (oldest-first) vs Descending (newest-first) order */
    var ascHits = 0;
    var descHits = 0;
    for (var i = 1; i < validBalRows.length; i++) {
      var prev = validBalRows[i - 1];
      var curr = validBalRows[i];
      if (Math.abs((prev.balance + curr.amount) - curr.balance) < 0.02) ascHits++;
      if (Math.abs((curr.balance + prev.amount) - prev.balance) < 0.02) descHits++;
    }
    var isDescending = descHits > ascHits;

    var impliedOpening = isDescending
      ? (validBalRows[validBalRows.length - 1].balance - validBalRows[validBalRows.length - 1].amount)
      : (validBalRows[0].balance - validBalRows[0].amount);

    var closingBalance = isDescending
      ? validBalRows[0].balance
      : validBalRows[validBalRows.length - 1].balance;

    var expectedNetChange = closingBalance - impliedOpening;
    var importedBankSum = 0;
    bankRows.forEach(function (tx) {
      importedBankSum += Number(tx.amount) || 0;
    });

    var rawVariance = Number((expectedNetChange - importedBankSum).toFixed(2));
    var remainingVariance = Number((rawVariance - manualSum).toFixed(2));

    var gaps = [];
    for (var j = 1; j < validBalRows.length; j++) {
      var p = validBalRows[j - 1];
      var c = validBalRows[j];
      var stepDiff = isDescending
        ? Number((p.balance - (c.balance + p.amount)).toFixed(2))
        : Number((c.balance - (p.balance + c.amount)).toFixed(2));
      if (Math.abs(stepDiff) >= 0.02) {
        gaps.push({
          rowNum: c.rowIndex || (j + 1),
          date: c.postingDate || "",
          desc: c.description || "",
          stepDiff: stepDiff
        });
      }
    }

    return {
      hasBalanceCol: true,
      netReconciled: Math.abs(remainingVariance) < 0.02,
      rawVariance: rawVariance,
      remainingVariance: remainingVariance,
      manualCount: manualCount,
      gaps: gaps,
      impliedOpening: impliedOpening,
      closingBalance: closingBalance
    };
  }

  function renderDashboard(pnl) {
    var periodText = state.transactions.length > 0
      ? ("Period: " + Core.formatMonthLabel(state.reportingMonth))
      : "Period: Not Loaded";
    document.getElementById("headerPeriodBadge").textContent = periodText;

    document.getElementById("reportingMonthInput").value = state.reportingMonth || "2026-09";
    document.getElementById("taxBasisSelect").value = state.taxBasis || "INCLUSIVE";
    document.getElementById("t1CutoffToggle").checked = state.t1Cutoff !== false;
    document.getElementById("exportScopeSelect").value = state.exportScope || "OWNER_TRUE_VIEW";
    document.body.classList.toggle("export-store-only", state.exportScope === "STORE_ONLY");

    /* Review Badge on Tab 2 */
    var revBadge = document.getElementById("needsReviewBadge");
    revBadge.textContent = String(pnl.needsReviewCount);
    revBadge.classList.toggle("zero", pnl.needsReviewCount === 0);

    /* Automated Opening-to-Closing Balance Continuity Audit */
    var auditBadge = document.getElementById("balanceAuditBadge");
    var balCheck = analyzeStatementBalance();

    if (state.transactions.length === 0) {
      auditBadge.className = "audit-badge ok";
      auditBadge.textContent = "Ready for Statement";
    } else if (balCheck.hasBalanceCol && balCheck.netReconciled) {
      auditBadge.className = "audit-badge ok";
      if (Math.abs(balCheck.rawVariance) >= 0.02 && balCheck.manualCount > 0) {
        auditBadge.textContent = "Verified: Reconciled with Manual Entry (R 0.00 variance)";
      } else if (balCheck.gaps.length > 0) {
        auditBadge.textContent = "Verified: Opening to Closing Reconciled (" + balCheck.gaps.length + " same-day order shift" + (balCheck.gaps.length === 1 ? "" : "s") + ")";
      } else {
        auditBadge.textContent = "Verified: 100% Balance Continuity";
      }
    } else if (balCheck.hasBalanceCol && !balCheck.netReconciled) {
      var absRem = Math.abs(balCheck.remainingVariance);
      auditBadge.className = "audit-badge warn";
      auditBadge.textContent = balCheck.remainingVariance < 0
        ? ("Missing " + Core.formatZAR(absRem) + " Outflow (Needs -" + absRem.toFixed(2) + ")")
        : ("Missing " + Core.formatZAR(absRem) + " Inflow (Needs +" + absRem.toFixed(2) + ")");
    } else {
      auditBadge.className = "audit-badge ok";
      auditBadge.textContent = "Loaded (" + state.transactions.length + " rows)";
    }

    /* Status Strip */
    var statusText = document.getElementById("fileStatusText");
    var rowSummary = document.getElementById("fileRowSummary");
    if (state.transactions.length === 0) {
      statusText.innerHTML = 'No statement loaded yet. Drop a CSV/XLSX above or click <strong>Load Sample Capitec CSV</strong> in the top bar.';
      rowSummary.textContent = "";
    } else {
      var detailHtml = "";
      if (balCheck.hasBalanceCol && balCheck.netReconciled) {
        if (!isNaN(balCheck.impliedOpening) && !isNaN(balCheck.closingBalance)) {
          detailHtml = ' | <span style="color:var(--sage-text); font-weight:600;">Open ' +
            Core.formatZAR(balCheck.impliedOpening) + ' &rarr; Close ' + Core.formatZAR(balCheck.closingBalance) +
            ' (Net variance R 0.00)</span>';
        }
      } else if (balCheck.hasBalanceCol && !balCheck.netReconciled) {
        var signedStr = (balCheck.remainingVariance > 0 ? "+" : "") + balCheck.remainingVariance.toFixed(2);
        var nearInfo = balCheck.gaps[0]
          ? (' near Row ' + balCheck.gaps[0].rowNum + ' (' + escapeHtml(balCheck.gaps[0].desc) + ')')
          : "";
        var suggestedDate = (balCheck.gaps[0] && balCheck.gaps[0].date) ? balCheck.gaps[0].date : ((state.reportingMonth || "2026-09") + "-15");

        detailHtml = ' | <span style="color:var(--terracotta-text); font-weight:700;">Variance: ' +
          Core.formatZAR(balCheck.remainingVariance) + nearInfo + '</span> ' +
          '<button type="button" class="btn btn-sm btn-primary" id="btnQuickAddVariance" ' +
          'data-var-amt="' + balCheck.remainingVariance.toFixed(2) + '" ' +
          'data-var-date="' + escapeHtml(suggestedDate) + '" ' +
          'style="margin-left:6px; padding:2px 8px; font-size:11px;">+ Add Manual Entry (' + signedStr + ')</button>';
      }

      statusText.innerHTML = 'Active File: <strong>' + escapeHtml(state.fileName) + '</strong>' +
        (state.skippedSummaryCount ? (' (Ignored ' + state.skippedSummaryCount + ' balance summary rows)') : "") + detailHtml;
      rowSummary.textContent = state.transactions.length + " bank entries | " + pnl.needsReviewCount + " need review";
    }

    /* Populate Snapshot Select */
    var snapSelect = document.getElementById("snapshotSelect");
    var currentVal = snapSelect.value;
    var snapshots = Core.Store.loadSnapshots();
    var snapKeys = Object.keys(snapshots).sort().reverse();
    var snapHtml = '<option value="">-- Saved Months (' + snapKeys.length + ') --</option>';
    snapKeys.forEach(function (ym) {
      var sel = (ym === currentVal || ym === state.reportingMonth) ? " selected" : "";
      snapHtml += '<option value="' + escapeHtml(ym) + '"' + sel + '>' +
        escapeHtml(ym + " (" + Core.formatShortMonth(ym) + ")") + "</option>";
    });
    snapSelect.innerHTML = snapHtml;

    /* 6 Executive KPI Cards */
    document.getElementById("kpiTurnover").textContent = Core.formatZAR(pnl.totalRevenue);
    document.getElementById("kpiTurnoverSub").textContent =
      (state.taxBasis === "EXCLUSIVE" ? "Excl. 15% VAT" : "Bank Incl. Basis") + " | Revenue (4010–4090)";

    document.getElementById("kpiGrossProfit").textContent = Core.formatZAR(pnl.grossProfit);
    document.getElementById("kpiGrossMargin").textContent =
      "GP Margin: " + pnl.grossMarginPct.toFixed(1) + "% (COGS: " + Core.formatZAR(pnl.totalCogs) + ")";

    document.getElementById("kpiPrimeCost").textContent = Core.formatZAR(pnl.primeCost);
    document.getElementById("kpiPrimePct").textContent =
      pnl.primeCostPct.toFixed(1) + "% of Turnover (Labour: " + Core.formatZAR(pnl.totalLabour) + ")";

    var storeNetCard = document.getElementById("kpiStoreNetCard");
    storeNetCard.className = "kpi-card " + (pnl.storeNetProfit >= 0 ? "kpi-sage" : "kpi-terracotta");
    document.getElementById("kpiStoreNetProfit").textContent = Core.formatZAR(pnl.storeNetProfit);
    document.getElementById("kpiStoreNetMargin").textContent =
      "Store Net Margin: " + pnl.storeNetMarginPct.toFixed(1) + "%";

    var combinedOwnerTdk = pnl.totalOwnerSpend + pnl.totalTdk;
    document.getElementById("kpiOwnerSpend").textContent = Core.formatZAR(combinedOwnerTdk);
    document.getElementById("kpiOwnerSpendSub").textContent =
      "Owner: " + Core.formatZAR(pnl.totalOwnerSpend) + " | TDK: " + Core.formatZAR(pnl.totalTdk);

    var trueCard = document.getElementById("kpiTrueSurplusCard");
    trueCard.className = "kpi-card " + (pnl.trueNetSurplus >= 0 ? "kpi-mist" : "kpi-terracotta");
    document.getElementById("kpiTrueSurplus").textContent = Core.formatZAR(pnl.trueNetSurplus);
    document.getElementById("kpiTrueSurplusSub").textContent =
      "Store NPBT (" + Core.formatZAR(pnl.storeNetProfit) + ") less Owner & TDK";
  }

  /* ========================================================================
     4. TAB 1: 2026_INCOME_STATEMENT (WITH EXPANDABLE DRILL-DOWNS)
     ======================================================================== */
  function renderPnLTable(pnl) {
    var hideZero = Boolean(state.hideZeroPnl);
    document.getElementById("toggleHideZeroPnl").checked = hideZero;
    document.getElementById("pnlHeadingTitle").textContent =
      "Sabino Canyon Spur - Income Statement " + Core.formatMonthLabel(state.reportingMonth);

    var rev = pnl.totalRevenue;
    function pctStr(val) {
      if (!rev || Math.abs(rev) < 0.01) return "—";
      return ((val / rev) * 100).toFixed(1) + "%";
    }

    function renderSectionBlock(secId, subtotalLabel, secClass, customSubRowClass) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var rangeBadge = sec.codeRange === sec.title
        ? ""
        : (' <span class="gl-range-tag" style="font-weight:500; opacity:0.8;">(' + escapeHtml(sec.codeRange) + ')</span>');

      var rowsHtml = '<tr class="pnl-cat-header ' + (secClass || "") + '">' +
        '<td class="col-gl">' + escapeHtml(sec.codeRange) + '</td>' +
        '<td>' + escapeHtml(sec.title) + rangeBadge + '</td>' +
        '<td class="num"></td>' +
        '<td class="num col-pct"></td>' +
        '</tr>';

      var secTotal = 0;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var val = pnl.glTotals[acc.code] || 0;
        secTotal += val;
        var txList = pnl.glLines[acc.code] || [];
        if (hideZero && Math.abs(val) < 0.005 && txList.length === 0) return;

        var isExpanded = Boolean(expandedGlCodes[acc.code]);
        var chevron = txList.length > 0 ? (isExpanded ? "▼ " : "▶ ") : "• ";

        rowsHtml += '<tr class="pnl-account-row ' + (secClass || "") + '" data-toggle-gl="' + escapeHtml(acc.code) + '">' +
          '<td class="col-gl"><strong>' + escapeHtml(acc.code) + '</strong></td>' +
          '<td><span class="drill-chevron" style="color:var(--steel-accent); font-weight:700;">' + chevron + '</span>' +
          escapeHtml(acc.name) +
          (txList.length > 0 ? (' <span class="no-print" style="font-size:11px; color:var(--text-muted);">(' + txList.length + ')</span>') : "") +
          '</td>' +
          '<td class="num">' + Core.formatZAR(val) + '</td>' +
          '<td class="num col-pct">' + (secId === "SEC_8" ? "—" : pctStr(val)) + '</td>' +
          '</tr>';

        if (isExpanded && txList.length > 0) {
          rowsHtml += '<tr class="drill-rows ' + (secClass || "") + '"><td colspan="4"><div class="drill-inner">' +
            '<table class="drill-table"><thead><tr>' +
            '<th>Date</th><th>Bank Description</th><th class="num">Effective ZAR</th><th>Quick Reassign GL</th>' +
            '</tr></thead><tbody>';

          txList.forEach(function (ln) {
            var dispVal = (secId === "SEC_1" || secId === "SEC_8") ? ln.effectiveAmount : -ln.effectiveAmount;
            rowsHtml += '<tr>' +
              '<td style="white-space:nowrap;">' + escapeHtml(ln.date) + '</td>' +
              '<td>' + escapeHtml(ln.description) + '</td>' +
              '<td class="num">' + Core.formatZAR(dispVal) + '</td>' +
              '<td><select class="drill-gl-select" data-tx-id="' + escapeHtml(ln.txId) + '" data-split-idx="' + ln.splitIndex + '" style="font-size:11.5px; padding:3px 6px; max-width:260px;">' +
              buildGlSelectOptions(ln.glCode) + '</select></td>' +
              '</tr>';
          });

          rowsHtml += '</tbody></table></div></td></tr>';
        }
      });

      var subCls = customSubRowClass || "pnl-subtotal";
      rowsHtml += '<tr class="' + subCls + ' ' + (secClass || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + escapeHtml(subtotalLabel) + '</td>' +
        '<td class="num">' + Core.formatZAR(secTotal) + '</td>' +
        '<td class="num col-pct">' + (secId === "SEC_8" ? "—" : pctStr(secTotal)) + '</td>' +
        '</tr>';

      return rowsHtml;
    }

    function renderKpiRow(label, amount, rowClass, extraSecClass) {
      return '<tr class="' + rowClass + ' ' + (extraSecClass || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + escapeHtml(label) + '</td>' +
        '<td class="num">' + Core.formatZAR(amount) + '</td>' +
        '<td class="num col-pct">' + pctStr(amount) + '</td>' +
        '</tr>';
    }

    var html = '<table><thead><tr>' +
      '<th class="col-gl" style="width:90px;">GL Code</th>' +
      '<th>Account / Category</th>' +
      '<th class="num" style="width:170px;">Amount (ZAR)</th>' +
      '<th class="num col-pct" style="width:110px;">% Turnover</th>' +
      '</tr></thead><tbody>';

    html += renderSectionBlock("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "", "");
    html += renderSectionBlock("SEC_2", "TOTAL COST OF SALES", "", "");
    html += renderKpiRow("GROSS PROFIT", pnl.grossProfit, "pnl-kpi-row", "");

    html += renderSectionBlock("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "", "");
    html += renderKpiRow("PRIME COST (COGS + LABOUR)", pnl.primeCost, "pnl-subtotal", "");

    html += renderSectionBlock("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "", "");
    html += renderKpiRow("CONTROLLABLE PROFIT", pnl.controllableProfit, "pnl-kpi-row", "");

    html += renderSectionBlock("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "", "");
    html += renderKpiRow("EBITDA", pnl.ebitda, "pnl-subtotal", "");

    html += renderSectionBlock("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "", "");
    html += renderKpiRow("NET PROFIT BEFORE TAX (Store Operating P&L)", pnl.storeNetProfit, "pnl-kpi-row", "");

    /* Section 7: Owner & Personal Expenditure (9010-9090) */
    html += renderSectionBlock("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "section-7-owner", "");

    /* Section TDK: Dedicated Knysna / TDK Category */
    html += renderSectionBlock("SEC_TDK", "TOTAL TDK", "section-tdk", "pnl-tdk-total");

    /* Combined True Net Surplus after Owner & TDK */
    html += renderKpiRow("NET SURPLUS (AFTER OWNER & TDK)", pnl.trueNetSurplus, "pnl-owner-total", "section-7-owner section-tdk");

    /* Section 8: Balance Sheet & Technical Exclusions (In-App Only) */
    html += renderSectionBlock("SEC_8", "TOTAL NON-P&L / BALANCE SHEET CASH ITEMS", "section-8-recon", "");
    html += '<tr class="pnl-recon-row section-8-recon">' +
      '<td class="col-gl"></td>' +
      '<td>RECONCILED BANK NET CASH MOVEMENT (In-App Checksum)</td>' +
      '<td class="num">' + Core.formatZAR(pnl.trueNetSurplus + pnl.sec8NetCash) + '</td>' +
      '<td class="num col-pct">—</td>' +
      '</tr>';

    html += '</tbody></table>';
    document.getElementById("pnlTableContainer").innerHTML = html;
  }

  /* ========================================================================
     5. TAB 2: VENDOR_MAPPING_AUDIT & SELECTIVE QUICKBOOKS-STYLE RULE PROMPT
     ======================================================================== */
  function populateAuditGlFilter() {
    var sel = document.getElementById("auditGlFilterSelect");
    var prev = sel.value;
    var html = '<option value="ALL">All GL Accounts</option>';
    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      html += '<option value="' + escapeHtml(acc.code) + '">' +
        escapeHtml(acc.code + " — " + acc.name) + "</option>";
    });
    sel.innerHTML = html;
    if (prev) sel.value = prev;
  }

  function findMatchingTransactions(keyword, targetGlCode, excludeTxId) {
    var cleanKw = String(keyword || "").toLowerCase().replace(/\s+/g, " ").trim();
    if (cleanKw.length < 3) return [];

    return state.transactions.filter(function (other) {
      if (other.id === excludeTxId) return false;
      if (Array.isArray(other.splits) && other.splits.length > 0) return false;
      if (other.isManual) return false;
      if (GENERIC_FEE_REGEX.test(String(other.description || "").trim())) return false;
      if (other.status !== "NEEDS_REVIEW" && other.glCode === targetGlCode) return false;

      var otherCombined = (other.description + " | " + (other.originalDescription || "")).toLowerCase().replace(/\s+/g, " ");
      var otherFp = Core.normalizeFingerprint(other.description, other.originalDescription);
      return Core.matchesVendorPattern(otherCombined, otherFp, cleanKw);
    });
  }

  function ensureQbPromptContainer() {
    var container = document.getElementById("qbRulePromptContainer");
    if (!container) {
      var auditTable = document.getElementById("auditTableContainer");
      if (auditTable && auditTable.parentNode) {
        container = document.createElement("div");
        container.id = "qbRulePromptContainer";
        auditTable.parentNode.insertBefore(container, auditTable);
      }
    }
    return container;
  }

  function buildQbDynamicHtml() {
    if (!pendingQbPrompt) return "";
    var matches = findMatchingTransactions(
      pendingQbPrompt.keyword,
      pendingQbPrompt.glCode,
      pendingQbPrompt.sourceTxId
    );

    if (!pendingQbPrompt.selectedIds) pendingQbPrompt.selectedIds = {};
    var selectedMatches = [];
    matches.forEach(function (m) {
      if (pendingQbPrompt.selectedIds[m.id] === undefined) {
        pendingQbPrompt.selectedIds[m.id] = true;
      }
      if (pendingQbPrompt.selectedIds[m.id]) {
        selectedMatches.push(m);
      }
    });

    var selCount = selectedMatches.length;
    var applyOnlyBtnHtml = matches.length > 0
      ? ('<button type="button" class="btn btn-primary btn-sm" id="btnQbApplySelectedOnly"' +
         (selCount === 0 ? ' disabled style="opacity:0.5; cursor:not-allowed;"' : '') +
         '>Apply to Selected (' + selCount + ')</button>')
      : "";

    var saveRuleBtnLabel = selCount > 0
      ? ("Apply to Selected (" + selCount + ") & Save Rule")
      : "Save Rule for Future Months";

    var checklistHtml = "";
    if (matches.length > 0) {
      checklistHtml +=
        '<div style="display:flex; align-items:center; justify-content:space-between; font-size:11.5px; color:var(--text-muted); margin-top:8px; padding-top:8px; border-top:1px solid var(--border-subtle);">' +
          '<span>Tick which matching transactions to update (<strong>' + selCount + ' of ' + matches.length + '</strong> selected):</span>' +
          '<span class="inline-row" style="gap:6px;">' +
            '<button type="button" class="btn btn-sm" id="btnQbSelectAll" style="padding:2px 8px; font-size:11px;">Select All</button>' +
            '<button type="button" class="btn btn-sm" id="btnQbSelectNone" style="padding:2px 8px; font-size:11px;">Deselect All</button>' +
          '</span>' +
        '</div>' +
        '<div style="max-height:195px; overflow-y:auto; margin-top:6px; border:1px solid var(--border-subtle); border-radius:6px; background:#fff;">';

      matches.forEach(function (m) {
        var isChecked = Boolean(pendingQbPrompt.selectedIds[m.id]);
        var effDate = state.t1Cutoff ? (m.tradingDate || m.postingDate) : m.postingDate;
        var amtColor = m.amount >= 0 ? "var(--sage-text)" : "var(--text-main)";
        var curStatusBadge = m.status === "NEEDS_REVIEW"
          ? '<span class="pill-tag pill-review" style="font-size:10px; padding:1px 6px;">Needs Review</span>'
          : ('<span class="pill-tag pill-ok" style="font-size:10px; padding:1px 6px;">Currently ' + escapeHtml(m.glCode) + '</span>');

        checklistHtml +=
          '<label class="qb-match-row" style="display:flex; align-items:center; justify-content:space-between; gap:10px; padding:6px 10px; border-bottom:1px solid var(--border-subtle); cursor:pointer; background:' + (isChecked ? '#f6fbf7' : '#ffffff') + '; font-size:12px;">' +
            '<span style="display:flex; align-items:center; gap:8px; min-width:0; flex:1;">' +
              '<input type="checkbox" class="qb-match-chk" data-tx-id="' + escapeHtml(m.id) + '"' + (isChecked ? ' checked' : '') + ' style="width:15px; height:15px; accent-color:var(--sage-accent); flex-shrink:0;" />' +
              '<span style="white-space:nowrap; color:var(--text-muted); font-weight:600;">' + escapeHtml(effDate) + '</span>' +
              '<span style="overflow:hidden; text-overflow:ellipsis; white-space:nowrap; font-weight:600; color:var(--text-main);" title="' + escapeHtml(m.description + (m.originalDescription ? ' | ' + m.originalDescription : '')) + '">' +
                escapeHtml(m.description) +
                (m.originalDescription && m.originalDescription !== m.description
                  ? (' <span style="font-weight:400; color:var(--text-muted);">(' + escapeHtml(m.originalDescription) + ')</span>')
                  : '') +
              '</span>' +
            '</span>' +
            '<span style="display:flex; align-items:center; gap:10px; flex-shrink:0;">' +
              curStatusBadge +
              '<strong style="min-width:92px; text-align:right; color:' + amtColor + ';">' + Core.formatZAR(m.amount) + '</strong>' +
            '</span>' +
          '</label>';
      });

      checklistHtml += '</div>';
    } else {
      checklistHtml =
        '<div style="font-size:11.5px; color:var(--text-muted); margin-top:6px;">No other unmapped or different-GL transactions match this keyword in the current statement.</div>';
    }

    return checklistHtml +
      '<div class="inline-row" style="justify-content:flex-end; margin-top:8px;">' +
        applyOnlyBtnHtml +
        '<button type="button" class="btn btn-sage btn-sm" id="btnQbApplyAndSaveRule">' + escapeHtml(saveRuleBtnLabel) + '</button>' +
        '<button type="button" class="btn btn-sm" id="btnQbJustOne">Just This One</button>' +
      '</div>';
  }

  function renderQbPromptBanner() {
    var container = ensureQbPromptContainer();
    if (!container) return;

    if (!pendingQbPrompt) {
      container.innerHTML = "";
      return;
    }

    var acc = Core.GL_MAP[pendingQbPrompt.glCode];
    if (!acc) {
      pendingQbPrompt = null;
      container.innerHTML = "";
      return;
    }

    var glLabel = acc.code + " — " + acc.name;
    container.innerHTML =
      '<div style="background:var(--mist-light); border:1.5px solid var(--steel-accent); border-radius:8px; padding:10px 14px; margin-bottom:10px;">' +
        '<div style="display:flex; flex-wrap:wrap; align-items:center; gap:8px;">' +
          '<span class="pill-tag pill-split">QuickBooks Match</span>' +
          '<span style="font-size:12.5px; color:var(--text-main);">' +
            'Assign <strong>' + escapeHtml(glLabel) + '</strong> to other transactions matching:' +
          '</span>' +
          '<input type="text" id="qbPromptKeywordInput" value="' + escapeHtml(pendingQbPrompt.keyword) + '" ' +
            'title="Edit vendor keyword to broaden or narrow matches" ' +
            'style="font-size:12.5px; font-weight:600; padding:4px 8px; border:1px solid var(--steel-accent); border-radius:5px; min-width:220px; background:#fff;" />' +
        '</div>' +
        '<div id="qbPromptDynamicZone">' + buildQbDynamicHtml() + '</div>' +
      '</div>';
  }

  function refreshQbDynamicZoneOnly() {
    var zone = document.getElementById("qbPromptDynamicZone");
    if (zone) {
      zone.innerHTML = buildQbDynamicHtml();
    } else {
      renderQbPromptBanner();
    }
  }

  function renderAuditTable(pnl) {
    renderQbPromptBanner();

    var search = (document.getElementById("auditSearchInput").value || "").toLowerCase().trim();
    var statusFilter = document.getElementById("auditFilterSelect").value || "ALL";
    var glFilter = document.getElementById("auditGlFilterSelect").value || "ALL";
    var collapseFees = Boolean(state.collapseMicroFees);
    document.getElementById("toggleCollapseMicroFees").checked = collapseFees;

    var collapsedFeeCount = 0;
    var collapsedFeeSum = 0;

    var visibleTxs = state.transactions.filter(function (tx) {
      var isSplit = Array.isArray(tx.splits) && tx.splits.length > 0;
      var acc = Core.GL_MAP[tx.glCode] || {};

      if (collapseFees && !isSplit && tx.glCode === "7460" && Math.abs(tx.amount) < 5) {
        collapsedFeeCount++;
        collapsedFeeSum += tx.amount;
        return false;
      }

      if (statusFilter === "NEEDS_REVIEW" && (tx.status !== "NEEDS_REVIEW" || isSplit)) return false;
      if (statusFilter === "MAPPED" && (tx.status === "NEEDS_REVIEW" && !isSplit)) return false;
      if (statusFilter === "OWNER_9000") {
        var hasOwner = isSplit
          ? tx.splits.some(function (s) { return (Core.GL_MAP[s.glCode] || {}).section === "SEC_7"; })
          : (acc.section === "SEC_7");
        if (!hasOwner) return false;
      }
      if (statusFilter === "TDK_ONLY") {
        var hasTdk = isSplit
          ? tx.splits.some(function (s) { return s.glCode === "TDK"; })
          : (tx.glCode === "TDK");
        if (!hasTdk) return false;
      }
      if (statusFilter === "SPLIT" && !isSplit) return false;
      if (statusFilter === "EXCLUDED") {
        var hasExcl = isSplit
          ? tx.splits.some(function (s) { return (Core.GL_MAP[s.glCode] || {}).section === "SEC_8"; })
          : (acc.section === "SEC_8");
        if (!hasExcl) return false;
      }

      if (glFilter !== "ALL") {
        var matchGl = isSplit
          ? tx.splits.some(function (s) { return s.glCode === glFilter; })
          : (tx.glCode === glFilter);
        if (!matchGl) return false;
      }

      if (search) {
        var hay = (tx.description + " " + (tx.originalDescription || "") + " " + tx.postingDate + " " + tx.amount.toFixed(2) + " " + tx.glCode).toLowerCase();
        if (hay.indexOf(search) === -1) return false;
      }

      return true;
    });

    lastVisibleReviewIds = visibleTxs
      .filter(function (tx) { return tx.status === "NEEDS_REVIEW" && (!tx.splits || tx.splits.length === 0); })
      .map(function (tx) { return tx.id; });

    var bulkConfirmBtn = (statusFilter === "NEEDS_REVIEW" && lastVisibleReviewIds.length > 0)
      ? (' <button type="button" class="btn btn-sage btn-sm" id="btnApproveVisibleReview">Confirm All Visible (' + lastVisibleReviewIds.length + ')</button>')
      : "";

    document.getElementById("auditSummaryStrip").innerHTML =
      '<span>Showing <strong>' + visibleTxs.length + '</strong> of <strong>' + state.transactions.length + '</strong> transactions' +
      (collapsedFeeCount > 0 ? (' (Collapsed ' + collapsedFeeCount + ' sub-R5 bank fees totaling ' + Core.formatZAR(collapsedFeeSum) + ')') : '') +
      '</span>' +
      '<span class="inline-row">Needs Review: <strong style="color:var(--terracotta-text);">' + pnl.needsReviewCount + '</strong>' + bulkConfirmBtn + '</span>';

    if (state.transactions.length === 0) {
      document.getElementById("auditTableContainer").innerHTML =
        '<div style="padding:24px; text-align:center; color:var(--text-muted);">No bank transactions loaded yet. Upload a CSV/XLSX or load the sample statement on the Dashboard.</div>';
      return;
    }

    var html = '<table><thead><tr>' +
      '<th style="width:105px;">Date</th>' +
      '<th>Bank Description &amp; Original Reference</th>' +
      '<th style="width:120px;">Status</th>' +
      '<th class="num" style="width:130px;">Bank Amount</th>' +
      '<th style="width:310px;">2026 GL Account</th>' +
      '<th style="width:95px;">VAT Rule</th>' +
      '<th style="width:135px;">Actions</th>' +
      '</tr></thead><tbody>';

    if (collapsedFeeCount > 0) {
      html += '<tr style="background-color:var(--mist-light);">' +
        '<td>Various</td>' +
        '<td><strong>Collapsed Sub-R5 Bank Fees (' + collapsedFeeCount + ' entries)</strong> — Standing Order &amp; External Payment Fees</td>' +
        '<td><span class="pill-tag pill-ok">7460 Grouped</span></td>' +
        '<td class="num"><strong>' + Core.formatZAR(collapsedFeeSum) + '</strong></td>' +
        '<td>7460 — Bank Account Charges &amp; Cash Handling</td>' +
        '<td>15% Std</td>' +
        '<td><button type="button" class="btn btn-sm" id="btnUncollapseFeesInline">Expand</button></td>' +
        '</tr>';
    }

    visibleTxs.forEach(function (tx) {
      var isSplit = Array.isArray(tx.splits) && tx.splits.length > 0;
      var effDate = state.t1Cutoff ? (tx.tradingDate || tx.postingDate) : tx.postingDate;
      var dateNote = (tx.tradingDate && tx.tradingDate !== tx.postingDate)
        ? ('<div style="font-size:10.5px; color:var(--steel-accent);">Post: ' + escapeHtml(tx.postingDate) + '</div>')
        : "";

      var acc = Core.GL_MAP[tx.glCode] || {};
      var badgeHtml = "";
      if (isSplit) {
        badgeHtml = '<span class="pill-tag pill-split">Split (' + tx.splits.length + ')</span>';
      } else if (tx.status === "NEEDS_REVIEW") {
        badgeHtml = '<span class="pill-tag pill-review">Needs Review</span>';
      } else if (acc.section === "SEC_TDK") {
        badgeHtml = '<span class="pill-tag pill-tdk">TDK</span>';
      } else if (acc.section === "SEC_7") {
        badgeHtml = '<span class="pill-tag pill-owner">Owner 9000</span>';
      } else {
        badgeHtml = '<span class="pill-tag pill-ok">' + escapeHtml(tx.ruleSource || "Mapped") + '</span>';
      }

      var glCellHtml = "";
      if (isSplit) {
        glCellHtml = '<div style="font-size:12px;">' + tx.splits.map(function (sp) {
          var sAcc = Core.GL_MAP[sp.glCode];
          return '<div><strong>' + escapeHtml(sp.glCode) + '</strong> ' +
            escapeHtml(sAcc ? sAcc.name : "") + ': <strong>' + Core.formatZAR(sp.amount) + '</strong></div>';
        }).join("") + '</div>';
      } else {
        glCellHtml = '<select class="audit-gl-select" data-tx-id="' + escapeHtml(tx.id) + '" style="width:100%; max-width:300px;">' +
          buildGlSelectOptions(tx.glCode) + '</select>';
      }

      var vatCellHtml = isSplit
        ? '<span style="font-size:11.5px; color:var(--text-muted);">Per Split</span>'
        : ('<select class="audit-vat-select" data-tx-id="' + escapeHtml(tx.id) + '" style="font-size:12px; padding:4px 6px;">' +
            '<option value="AUTO"' + (tx.vatOverride === "AUTO" ? " selected" : "") + '>GL Default</option>' +
            '<option value="STD_15"' + (tx.vatOverride === "STD_15" ? " selected" : "") + '>15% VAT</option>' +
            '<option value="ZERO_EXEMPT"' + (tx.vatOverride === "ZERO_EXEMPT" ? " selected" : "") + '>0% / Exempt</option>' +
          '</select>');

      var amtColor = tx.amount >= 0 ? "var(--sage-text)" : "var(--text-main)";
      var approveBtnHtml = (!isSplit && tx.status === "NEEDS_REVIEW")
        ? ('<button type="button" class="btn btn-sage btn-sm btn-approve-tx" data-tx-id="' + escapeHtml(tx.id) + '" title="Confirm suggested GL &amp; check for matching transactions">&#10003;</button>')
        : "";

      html += '<tr>' +
        '<td><strong>' + escapeHtml(effDate) + '</strong>' + dateNote + '</td>' +
        '<td><div style="font-weight:600;">' + escapeHtml(tx.description) + '</div>' +
        (tx.originalDescription && tx.originalDescription !== tx.description
          ? ('<div style="font-size:11.5px; color:var(--text-muted);">Ref: ' + escapeHtml(tx.originalDescription) + '</div>')
          : "") +
        '</td>' +
        '<td>' + badgeHtml + '</td>' +
        '<td class="num" style="font-weight:700; color:' + amtColor + ';">' + Core.formatZAR(tx.amount) + '</td>' +
        '<td>' + glCellHtml + '</td>' +
        '<td>' + vatCellHtml + '</td>' +
        '<td><div class="inline-row">' +
        approveBtnHtml +
        '<button type="button" class="btn btn-sm btn-open-split" data-tx-id="' + escapeHtml(tx.id) + '">Split</button>' +
        (tx.isManual ? ('<button type="button" class="btn btn-danger btn-sm btn-del-manual" data-tx-id="' + escapeHtml(tx.id) + '">Del</button>') : "") +
        '</div></td>' +
        '</tr>';
    });

    html += '</tbody></table>';
    document.getElementById("auditTableContainer").innerHTML = html;
  }

  function applyVendorRuleSweep(fp, newGlCode, excludeTxId) {
    var cleanFp = String(fp || "").toLowerCase().replace(/\s+/g, " ").trim();
    if (!cleanFp || cleanFp.length < 3 || !Core.GL_MAP[newGlCode]) return 0;

    Core.Store.addCustomRule(cleanFp, newGlCode);
    var matches = findMatchingTransactions(cleanFp, newGlCode, excludeTxId);
    matches.forEach(function (other) {
      other.glCode = newGlCode;
      other.status = "MAPPED";
      other.ruleSource = "Custom Rule";
    });
    return matches.length;
  }

  function handleInlineGlReassign(txId, newGlCode, splitIdx) {
    var tx = state.transactions.find(function (t) { return t.id === txId; });
    if (!tx || !Core.GL_MAP[newGlCode]) return;

    if (typeof splitIdx === "number" && splitIdx >= 0 && Array.isArray(tx.splits) && tx.splits[splitIdx]) {
      tx.splits[splitIdx].glCode = newGlCode;
      persistAndRefresh();
      return;
    }

    tx.glCode = newGlCode;
    tx.status = "MAPPED";
    tx.ruleSource = "Manual";

    var fp = Core.normalizeFingerprint(tx.description, tx.originalDescription);
    var isGenericFee = GENERIC_FEE_REGEX.test(String(tx.description || "").trim()) || GENERIC_FEE_REGEX.test(fp);

    if (fp && fp.length >= 3 && !isGenericFee && !tx.isManual) {
      var initialMatches = findMatchingTransactions(fp, newGlCode, tx.id);
      var selMap = {};
      initialMatches.forEach(function (m) {
        selMap[m.id] = true;
      });
      pendingQbPrompt = {
        sourceTxId: tx.id,
        keyword: fp,
        glCode: newGlCode,
        selectedIds: selMap
      };
    } else {
      pendingQbPrompt = null;
    }

    persistAndRefresh();
  }

  /* ========================================================================
     6. TAB 3: BANK_VS_2026_COMPARISON (VARIANCE BRIDGE)
     ======================================================================== */
  function renderBridgeTable(pnl) {
    var sec8Breakdown = [];
    ["BS-VAT", "BS-CAP", "EXCLUDE"].forEach(function (code) {
      var val = pnl.glTotals[code] || 0;
      if (Math.abs(val) > 0.004) {
        sec8Breakdown.push({
          label: code + " — " + Core.GL_MAP[code].name,
          amount: -val
        });
      }
    });

    var reconciledSurplus = pnl.trueNetSurplus;
    var checkVariance = (pnl.rawBankNetMovement - pnl.vatExtractedNet - pnl.sec8NetCash) - reconciledSurplus;

    var rows = [
      { type: "cat", label: "A. Raw Bank Statement Cash Movement" },
      { type: "row", label: "Total Bank Inflows (Deposits & Card Settlements)", amt: pnl.rawInflows },
      { type: "row", label: "Total Bank Outflows (Payments, Debit Orders & Fees)", amt: pnl.rawOutflows },
      { type: "sub", label: "Net Bank Cash Movement (Inflows less Outflows)", amt: pnl.rawBankNetMovement },

      { type: "cat", label: "B. Tax & Balance Sheet / Non-P&L Adjustments" },
      { type: "row", label: "Less: 15% Input/Output VAT Extracted (when Excl. VAT basis active)", amt: -pnl.vatExtractedNet }
    ];

    if (sec8Breakdown.length === 0) {
      rows.push({ type: "row", label: "Less: Balance Sheet & Excluded Items (BS-VAT, BS-CAP, EXCLUDE)", amt: 0 });
    } else {
      sec8Breakdown.forEach(function (item) {
        rows.push({ type: "row", label: "Less: " + item.label, amt: item.amount });
      });
    }

    rows.push({ type: "owner", label: "NET SURPLUS (AFTER OWNER & TDK)", amt: pnl.trueNetSurplus });

    rows.push({ type: "cat", label: "C. Owner & TDK Expenditure Bridge (9010–9090 & TDK)" });
    rows.push({ type: "row", label: "Add Back: Total Owner Drawings & Personal Spend (9010–9090)", amt: pnl.totalOwnerSpend });
    rows.push({ type: "row", label: "Add Back: Total TDK Entries (Knysna / TDK)", amt: pnl.totalTdk });
    rows.push({ type: "kpi", label: "NET PROFIT BEFORE TAX (2026 Spur Store Operating P&L)", amt: pnl.storeNetProfit });
    rows.push({ type: "recon", label: "Reconciliation Checksum Variance (Must Equal R 0.00)", amt: checkVariance });

    var html = '<table><thead><tr>' +
      '<th>Reconciliation Bridge Step</th>' +
      '<th class="num" style="width:200px;">Amount (ZAR)</th>' +
      '</tr></thead><tbody>';

    rows.forEach(function (r) {
      if (r.type === "cat") {
        html += '<tr class="pnl-cat-header"><td colspan="2">' + escapeHtml(r.label) + '</td></tr>';
      } else {
        var cls = r.type === "sub" ? "pnl-subtotal"
          : r.type === "kpi" ? "pnl-kpi-row"
          : r.type === "owner" ? "pnl-owner-total"
          : r.type === "recon" ? "pnl-recon-row"
          : "";
        html += '<tr class="' + cls + '"><td>' + escapeHtml(r.label) + '</td><td class="num">' + Core.formatZAR(r.amt) + '</td></tr>';
      }
    });

    html += '</tbody></table>';
    document.getElementById("bridgeTableContainer").innerHTML = html;
  }

  /* ========================================================================
     7. TAB 5: GL_CODES_REFERENCE
     ======================================================================== */
  function renderGlReferenceTable(pnl) {
    var query = (document.getElementById("glRefSearchInput").value || "").toLowerCase().trim();
    var html = '<table><thead><tr>' +
      '<th style="width:90px;">GL Code</th>' +
      '<th style="width:220px;">USAR Section</th>' +
      '<th>Account Name</th>' +
      '<th style="width:135px;">SARS VAT Rule</th>' +
      '<th>Auto-Mapping Keywords</th>' +
      '<th class="num" style="width:150px;">Active Period Total</th>' +
      '</tr></thead><tbody>';

    Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === acc.section; });
      var hay = (acc.code + " " + acc.name + " " + (sec ? sec.title : "") + " " + acc.keywords).toLowerCase();
      if (query && hay.indexOf(query) === -1) return;

      var vatBadge = acc.vatMode === "STD_15"
        ? '<span class="pill-tag pill-split">15% Vatable</span>'
        : '<span class="pill-tag pill-owner">0% / Non-Vatable</span>';

      html += '<tr>' +
        '<td><strong>' + escapeHtml(acc.code) + '</strong></td>' +
        '<td>' + escapeHtml(sec ? sec.title : "") + '</td>' +
        '<td><strong>' + escapeHtml(acc.name) + '</strong></td>' +
        '<td>' + vatBadge + '</td>' +
        '<td style="font-size:12px; color:var(--text-muted);">' + escapeHtml(acc.keywords) + '</td>' +
        '<td class="num"><strong>' + Core.formatZAR(pnl.glTotals[acc.code] || 0) + '</strong></td>' +
        '</tr>';
    });

    html += '</tbody></table>';
    document.getElementById("glRefTableContainer").innerHTML = html;
  }

  /* ========================================================================
     8. SPLIT TRANSACTION & RECURRING SPLIT TEMPLATES MODAL
     ======================================================================== */
  function addSplitRowDom(glCode, amount, vatOverride, note) {
    var container = document.getElementById("splitRowsContainer");
    var row = document.createElement("div");
    row.className = "split-row";
    row.innerHTML =
      '<select class="sp-gl">' + buildGlSelectOptions(glCode || "7480") + '</select>' +
      '<input type="number" step="0.01" class="sp-amt" placeholder="Signed Amt" value="' + (amount !== undefined && amount !== "" ? Number(amount).toFixed(2) : "") + '" />' +
      '<select class="sp-vat">' +
        '<option value="AUTO"' + (vatOverride === "AUTO" ? " selected" : "") + '>GL VAT</option>' +
        '<option value="STD_15"' + (vatOverride === "STD_15" ? " selected" : "") + '>15% VAT</option>' +
        '<option value="ZERO_EXEMPT"' + (vatOverride === "ZERO_EXEMPT" ? " selected" : "") + '>0% VAT</option>' +
      '</select>' +
      '<input type="text" class="sp-note" placeholder="Line note" value="' + escapeHtml(note || "") + '" />' +
      '<button type="button" class="btn btn-danger btn-sm sp-remove">&times;</button>';
    container.appendChild(row);
    updateSplitRemaining();
  }

  function updateSplitRemaining() {
    var tx = state.transactions.find(function (t) { return t.id === activeSplitTxId; });
    if (!tx) return;
    var sum = 0;
    document.querySelectorAll("#splitRowsContainer .sp-amt").forEach(function (inp) {
      sum += parseFloat(inp.value) || 0;
    });
    var rem = tx.amount - sum;
    var remEl = document.getElementById("splitRemainingAmount");
    remEl.textContent = Core.formatZAR(rem);
    remEl.style.color = Math.abs(rem) < 0.01 ? "var(--sage-text)" : "var(--terracotta-text)";
  }

  function openSplitModal(txId) {
    var tx = state.transactions.find(function (t) { return t.id === txId; });
    if (!tx) return;
    activeSplitTxId = txId;

    document.getElementById("splitOrigDesc").textContent = tx.description;
    document.getElementById("splitOrigDate").textContent = "Posting Date: " + tx.postingDate;
    document.getElementById("splitOrigAmount").textContent = Core.formatZAR(tx.amount);
    document.getElementById("saveAsTemplateCheck").checked = false;
    document.getElementById("splitTemplateNameInput").value = "";

    var templates = Core.Store.loadTemplates();
    var tplSel = document.getElementById("splitTemplateSelect");
    tplSel.innerHTML = '<option value="">-- Apply Recurring Split Template (' + templates.length + ') --</option>' +
      templates.map(function (t, i) {
        return '<option value="' + i + '">' + escapeHtml(t.name) + '</option>';
      }).join("");

    var container = document.getElementById("splitRowsContainer");
    container.innerHTML = "";
    if (Array.isArray(tx.splits) && tx.splits.length > 0) {
      tx.splits.forEach(function (sp) {
        addSplitRowDom(sp.glCode, sp.amount, sp.vatOverride || "AUTO", sp.note || "");
      });
    } else {
      addSplitRowDom(tx.glCode, tx.amount, tx.vatOverride || "AUTO", "");
      addSplitRowDom("7480", 0, "AUTO", "");
    }
    updateSplitRemaining();
    document.getElementById("splitModal").classList.add("open");
  }

  /* ========================================================================
     9. SAVED VENDOR RULES & TEMPLATES MANAGER MODAL
     ======================================================================== */
  function openRulesManagerModal(mode) {
    var titleEl = document.getElementById("rulesModalTitle");
    var bodyEl = document.getElementById("rulesModalBody");

    if (mode === "TEMPLATES") {
      titleEl.textContent = "Saved Recurring Split Templates";
      var templates = Core.Store.loadTemplates();
      if (templates.length === 0) {
        bodyEl.innerHTML = '<p style="color:var(--text-muted);">No recurring split templates saved yet. Create one inside any transaction\'s Split modal.</p>';
      } else {
        var htmlT = '<table><thead><tr><th>Template Name</th><th>Split Allocation Ratios</th><th style="width:80px;">Action</th></tr></thead><tbody>';
        templates.forEach(function (tpl, idx) {
          var desc = tpl.lines.map(function (l) {
            return l.glCode + " (" + (l.ratio * 100).toFixed(1) + "%)";
          }).join(", ");
          htmlT += '<tr><td><strong>' + escapeHtml(tpl.name) + '</strong></td><td>' + escapeHtml(desc) + '</td>' +
            '<td><button type="button" class="btn btn-danger btn-sm btn-del-tpl" data-idx="' + idx + '">Delete</button></td></tr>';
        });
        htmlT += '</tbody></table>';
        bodyEl.innerHTML = htmlT;
      }
    } else {
      titleEl.textContent = "Saved Custom Vendor Auto-Mapping Rules";
      var rules = Core.Store.loadCustomRules();
      var addBarHtml =
        '<div class="control-box" style="margin-bottom:8px;">' +
          '<div class="inline-row" style="justify-content:space-between;">' +
            '<span class="control-label">Add Custom Vendor Keyword (Ignores Invoice Numbers)</span>' +
            '<button type="button" class="btn btn-sage btn-sm" id="btnReapplyRulesNow">Re-Apply Rules to Unmapped</button>' +
          '</div>' +
          '<div class="inline-row">' +
            '<input type="text" id="newRulePatternInput" placeholder="e.g. boland cold storage" style="flex:1; min-width:170px;" />' +
            '<select id="newRuleGlSelect" style="flex:1.2; min-width:200px;">' + buildGlSelectOptions("5010") + '</select>' +
            '<button type="button" class="btn btn-primary btn-sm" id="btnAddManualRule">+ Add Rule</button>' +
          '</div>' +
        '</div>';

      if (rules.length === 0) {
        bodyEl.innerHTML = addBarHtml +
          '<p style="color:var(--text-muted);">No custom vendor rules saved yet. Confirming or reassigning any GL code in the Audit tab lets you select matching transactions and optionally save a permanent rule.</p>';
      } else {
        var htmlR = addBarHtml +
          '<table><thead><tr><th>Vendor Keyword Pattern</th><th>Mapped GL Account</th><th style="width:80px;">Action</th></tr></thead><tbody>';
        rules.forEach(function (r, idx) {
          var acc = Core.GL_MAP[r.glCode];
          htmlR += '<tr><td><code>' + escapeHtml(r.pattern) + '</code></td>' +
            '<td><strong>' + escapeHtml(r.glCode) + '</strong> — ' + escapeHtml(acc ? acc.name : "") + '</td>' +
            '<td><button type="button" class="btn btn-danger btn-sm btn-del-rule" data-idx="' + idx + '">Delete</button></td></tr>';
        });
        htmlR += '</tbody></table>';
        bodyEl.innerHTML = htmlR;
      }
    }
    document.getElementById("rulesModal").classList.add("open");
  }

  /* ========================================================================
     10. SINGLE-MONTH PDF PRINT & INTERACTIVE STANDALONE HTML EXPORT
     ======================================================================== */
  function triggerSinglePdfPrint() {
    document.body.classList.remove("print-mode-mom");
    document.body.classList.toggle("export-store-only", state.exportScope === "STORE_ONLY");
    document.getElementById("printTitle").textContent =
      "Sabino Canyon Spur - Income Statement " + Core.formatMonthLabel(state.reportingMonth);
    document.getElementById("printSubline").textContent = Core.formatGeneratedDate();
    switchTab("tab-pnl");
    setTimeout(function () {
      window.print();
    }, 80);
  }

  function exportInteractivePnLHtml() {
    if (!state.transactions || state.transactions.length === 0) {
      alert("Please load a bank statement before exporting the interactive HTML Income Statement.");
      return;
    }

    var pnl = getComputedPnL();
    var isStoreOnly = state.exportScope === "STORE_ONLY";
    var hideZero = Boolean(state.hideZeroPnl);
    var monthLabel = Core.formatMonthLabel(state.reportingMonth);
    var genDate = Core.formatGeneratedDate();
    var basisLabel = state.taxBasis === "EXCLUSIVE" ? "Excl. 15% VAT" : "Incl. 15% VAT (Bank Basis)";
    var cutoffLabel = state.t1Cutoff !== false ? "T-1 Card Cutoff Active" : "Bank Posting Date";
    var scopeLabel = isStoreOnly ? "Store Operating View" : "Owner True View (Incl. 9000 & TDK)";
    var rev = pnl.totalRevenue;

    function pctStr(val) {
      if (!rev || Math.abs(rev) < 0.01) return "—";
      return ((val / rev) * 100).toFixed(1) + "%";
    }

    function buildExportSection(secId, subtotalLabel, rowThemeClass, subThemeClass) {
      var sec = Core.SECTIONS.find(function (s) { return s.id === secId; });
      var rangeBadge = sec.codeRange === sec.title ? "" : (" (" + sec.codeRange + ")");
      var out = '<tr class="cat-header ' + (rowThemeClass || "") + '">' +
        '<td class="col-gl">' + escapeHtml(sec.codeRange) + '</td>' +
        '<td>' + escapeHtml(sec.title + rangeBadge) + '</td>' +
        '<td class="num"></td>' +
        '<td class="num col-pct"></td>' +
        '</tr>';

      var secTotal = 0;
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section !== secId) return;
        var val = pnl.glTotals[acc.code] || 0;
        secTotal += val;
        var txList = pnl.glLines[acc.code] || [];
        if (hideZero && Math.abs(val) < 0.005 && txList.length === 0) return;

        var hasTx = txList.length > 0;
        var rowCls = "acc-row " + (rowThemeClass || "") + (hasTx ? " has-tx" : "");
        var arrowHtml = hasTx
          ? '<span class="arrow-icon">&#9654;</span>'
          : '<span class="bullet-icon">&bull;</span>';
        var countHtml = hasTx
          ? (' <span class="tx-count">(' + txList.length + ')</span>')
          : "";

        out += '<tr class="' + rowCls + '" data-gl="' + escapeHtml(acc.code) + '"' + (hasTx ? ' tabindex="0" role="button" aria-expanded="false"' : '') + '>' +
          '<td class="col-gl"><strong>' + escapeHtml(acc.code) + '</strong></td>' +
          '<td>' + arrowHtml + '<span class="acc-name">' + escapeHtml(acc.name) + '</span>' + countHtml + '</td>' +
          '<td class="num">' + Core.formatZAR(val) + '</td>' +
          '<td class="num col-pct">' + (secId === "SEC_8" ? "—" : pctStr(val)) + '</td>' +
          '</tr>';

        if (hasTx) {
          out += '<tr class="drill-row ' + (rowThemeClass || "") + '" data-parent-gl="' + escapeHtml(acc.code) + '">' +
            '<td colspan="4">' +
              '<div class="drill-box">' +
                '<table class="drill-tbl">' +
                  '<thead><tr>' +
                    '<th style="width:105px;">Date</th>' +
                    '<th>Bank Description &amp; Reference</th>' +
                    '<th style="width:110px;">VAT Rule</th>' +
                    '<th class="num" style="width:145px;">Effective ZAR</th>' +
                  '</tr></thead><tbody>';

          txList.forEach(function (ln) {
            var dispVal = (secId === "SEC_1" || secId === "SEC_8") ? ln.effectiveAmount : -ln.effectiveAmount;
            var effVat = (ln.vatOverride && ln.vatOverride !== "AUTO") ? ln.vatOverride : acc.vatMode;
            var vatText = effVat === "STD_15" ? "15% VAT" : "0% / Exempt";
            var refSub = (ln.originalDescription && ln.originalDescription !== ln.description)
              ? (' <span class="ref-sub">(Ref: ' + escapeHtml(ln.originalDescription) + ')</span>')
              : "";

            out += '<tr class="tx-line">' +
              '<td style="white-space:nowrap;">' + escapeHtml(ln.date) + '</td>' +
              '<td>' + escapeHtml(ln.description) + refSub + '</td>' +
              '<td>' + vatText + '</td>' +
              '<td class="num">' + Core.formatZAR(dispVal) + '</td>' +
              '</tr>';
          });

          out += '</tbody></table></div></td></tr>';
        }
      });

      out += '<tr class="' + (subThemeClass || "sub-row") + ' ' + (rowThemeClass || "") + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + escapeHtml(subtotalLabel) + '</td>' +
        '<td class="num">' + Core.formatZAR(secTotal) + '</td>' +
        '<td class="num col-pct">' + (secId === "SEC_8" ? "—" : pctStr(secTotal)) + '</td>' +
        '</tr>';

      return out;
    }

    function buildExportKpiRow(label, amount, cls) {
      return '<tr class="' + cls + '">' +
        '<td class="col-gl"></td>' +
        '<td>' + escapeHtml(label) + '</td>' +
        '<td class="num">' + Core.formatZAR(amount) + '</td>' +
        '<td class="num col-pct">' + pctStr(amount) + '</td>' +
        '</tr>';
    }

    var tbodyHtml = "";
    tbodyHtml += buildExportSection("SEC_1", "TOTAL REVENUE (NET TURNOVER)", "", "");
    tbodyHtml += buildExportSection("SEC_2", "TOTAL COST OF SALES", "", "");
    tbodyHtml += buildExportKpiRow("GROSS PROFIT", pnl.grossProfit, "kpi-row");

    tbodyHtml += buildExportSection("SEC_3", "TOTAL LABOUR & PEOPLE COSTS", "", "");
    tbodyHtml += buildExportKpiRow("PRIME COST (COGS + LABOUR)", pnl.primeCost, "sub-row");

    tbodyHtml += buildExportSection("SEC_4", "TOTAL CONTROLLABLE OPERATING EXPENSES", "", "");
    tbodyHtml += buildExportKpiRow("CONTROLLABLE PROFIT", pnl.controllableProfit, "kpi-row");

    tbodyHtml += buildExportSection("SEC_5", "TOTAL OCCUPANCY & FIXED OVERHEADS", "", "");
    tbodyHtml += buildExportKpiRow("EBITDA", pnl.ebitda, "sub-row");

    tbodyHtml += buildExportSection("SEC_6", "TOTAL NON-OPERATING & FINANCE COSTS", "", "");
    tbodyHtml += buildExportKpiRow("NET PROFIT BEFORE TAX (Store Operating P&L)", pnl.storeNetProfit, "kpi-row");

    if (!isStoreOnly) {
      tbodyHtml += buildExportSection("SEC_7", "TOTAL OWNER & PERSONAL EXPENDITURE", "sec-owner", "");
      tbodyHtml += buildExportSection("SEC_TDK", "TOTAL TDK", "sec-tdk", "sub-tdk");
      tbodyHtml += buildExportKpiRow("NET SURPLUS (AFTER OWNER & TDK)", pnl.trueNetSurplus, "owner-total-row");

      tbodyHtml += buildExportSection("SEC_8", "TOTAL NON-P&L / BALANCE SHEET CASH ITEMS", "sec-recon", "");
      tbodyHtml += '<tr class="recon-total-row sec-recon">' +
        '<td class="col-gl"></td>' +
        '<td>RECONCILED BANK NET CASH MOVEMENT (In-App Checksum)</td>' +
        '<td class="num">' + Core.formatZAR(pnl.trueNetSurplus + pnl.sec8NetCash) + '</td>' +
        '<td class="num col-pct">—</td>' +
        '</tr>';
    } else {
      tbodyHtml += buildExportSection("SEC_8", "TOTAL NON-P&L / BALANCE SHEET CASH ITEMS", "sec-recon", "");
    }

    var combinedOwnerTdk = pnl.totalOwnerSpend + pnl.totalTdk;
    var kpiCardsHtml =
      '<div class="kpi-grid">' +
        '<div class="kpi-box"><div class="kpi-lbl">Net Turnover</div><div class="kpi-val">' + Core.formatZAR(pnl.totalRevenue) + '</div><div class="kpi-sub">' + escapeHtml(basisLabel) + '</div></div>' +
        '<div class="kpi-box"><div class="kpi-lbl">Gross Profit</div><div class="kpi-val">' + Core.formatZAR(pnl.grossProfit) + '</div><div class="kpi-sub">GP Margin: ' + pnl.grossMarginPct.toFixed(1) + '%</div></div>' +
        '<div class="kpi-box"><div class="kpi-lbl">Prime Cost</div><div class="kpi-val">' + Core.formatZAR(pnl.primeCost) + '</div><div class="kpi-sub">' + pnl.primeCostPct.toFixed(1) + '% of Turnover</div></div>' +
        '<div class="kpi-box ' + (pnl.storeNetProfit >= 0 ? 'kpi-pos' : 'kpi-neg') + '"><div class="kpi-lbl">Store Net Profit (NPBT)</div><div class="kpi-val">' + Core.formatZAR(pnl.storeNetProfit) + '</div><div class="kpi-sub">Net Margin: ' + pnl.storeNetMarginPct.toFixed(1) + '%</div></div>' +
        (!isStoreOnly
          ? ('<div class="kpi-box"><div class="kpi-lbl">Owner &amp; TDK Spend</div><div class="kpi-val">' + Core.formatZAR(combinedOwnerTdk) + '</div><div class="kpi-sub">Owner: ' + Core.formatZAR(pnl.totalOwnerSpend) + ' | TDK: ' + Core.formatZAR(pnl.totalTdk) + '</div></div>' +
             '<div class="kpi-box ' + (pnl.trueNetSurplus >= 0 ? 'kpi-pos' : 'kpi-neg') + '"><div class="kpi-lbl">Net Surplus (After Owner &amp; TDK)</div><div class="kpi-val">' + Core.formatZAR(pnl.trueNetSurplus) + '</div><div class="kpi-sub">Store NPBT less Owner &amp; TDK</div></div>')
          : '') +
      '</div>';

    var docTitle = "Sabino Canyon Spur - Income Statement " + monthLabel;
    var fullHtml =
      '<!DOCTYPE html>\n' +
      '<html lang="en">\n' +
      '<head>\n' +
      '<meta charset="UTF-8" />\n' +
      '<meta name="viewport" content="width=device-width, initial-scale=1.0" />\n' +
      '<title>' + escapeHtml(docTitle) + '</title>\n' +
      '<style>\n' +
      '  :root {\n' +
      '    --navy: #1f3347; --steel: #3a6073; --mist: #eef3f7; --border: #d5dee6;\n' +
      '    --text: #1c2833; --muted: #5d6d7e; --sage-bg: #eaf5ee; --sage-txt: #1e6b3b;\n' +
      '    --terra-bg: #fdf0ed; --terra-txt: #9e2a1c; --owner-bg: #f6f2fa; --tdk-bg: #eef7f6;\n' +
      '    --recon-bg: #f4f6f8;\n' +
      '  }\n' +
      '  * { box-sizing: border-box; }\n' +
      '  body { margin: 0; padding: 20px; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; background: #f4f6f9; color: var(--text); font-size: 13.5px; }\n' +
      '  .wrap { max-width: 1120px; margin: 0 auto; background: #fff; border: 1px solid var(--border); border-radius: 10px; box-shadow: 0 2px 10px rgba(0,0,0,0.05); overflow: hidden; }\n' +
      '  .top-banner { background: linear-gradient(135deg, #1b2d3e, #2d4c68); color: #fff; padding: 18px 24px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px; }\n' +
      '  .top-banner h1 { margin: 0; font-size: 20px; font-weight: 700; letter-spacing: 0.2px; }\n' +
      '  .top-banner .sub { margin-top: 4px; font-size: 12px; opacity: 0.88; }\n' +
      '  .meta-pills { display: flex; flex-wrap: wrap; gap: 6px; }\n' +
      '  .meta-pill { background: rgba(255,255,255,0.14); border: 1px solid rgba(255,255,255,0.25); padding: 4px 10px; border-radius: 999px; font-size: 11.5px; font-weight: 600; }\n' +
      '  .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(165px, 1fr)); gap: 10px; padding: 16px 24px; background: #fafbfd; border-bottom: 1px solid var(--border); }\n' +
      '  .kpi-box { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 10px 12px; }\n' +
      '  .kpi-box.kpi-pos { background: var(--sage-bg); border-color: #b7dfc5; }\n' +
      '  .kpi-box.kpi-neg { background: var(--terra-bg); border-color: #f0bdb6; }\n' +
      '  .kpi-lbl { font-size: 11px; text-transform: uppercase; letter-spacing: 0.4px; color: var(--muted); font-weight: 700; }\n' +
      '  .kpi-val { font-size: 17px; font-weight: 800; margin-top: 3px; color: var(--navy); }\n' +
      '  .kpi-pos .kpi-val { color: var(--sage-txt); }\n' +
      '  .kpi-neg .kpi-val { color: var(--terra-txt); }\n' +
      '  .kpi-sub { font-size: 11px; color: var(--muted); margin-top: 2px; }\n' +
      '  .toolbar { padding: 12px 24px; background: #fff; border-bottom: 1px solid var(--border); display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; }\n' +
      '  .toolbar-left, .toolbar-right { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }\n' +
      '  .hint { font-size: 12px; color: var(--steel); font-weight: 600; }\n' +
      '  .btn { border: 1px solid var(--border); background: #fff; color: var(--text); padding: 6px 12px; border-radius: 6px; font-size: 12px; font-weight: 600; cursor: pointer; }\n' +
      '  .btn:hover { background: var(--mist); }\n' +
      '  .btn-primary { background: var(--navy); color: #fff; border-color: var(--navy); }\n' +
      '  .btn-primary:hover { background: #29435c; }\n' +
      '  .search-inp { padding: 6px 10px; border: 1px solid var(--border); border-radius: 6px; font-size: 12.5px; min-width: 230px; }\n' +
      '  .tbl-wrap { padding: 0 24px 24px 24px; overflow-x: auto; }\n' +
      '  table.pnl-tbl { width: 100%; border-collapse: collapse; margin-top: 12px; }\n' +
      '  table.pnl-tbl th { background: var(--navy); color: #fff; text-align: left; padding: 9px 10px; font-size: 12px; letter-spacing: 0.3px; }\n' +
      '  table.pnl-tbl td { padding: 7px 10px; border-bottom: 1px solid #e6ecf1; }\n' +
      '  .num { text-align: right !important; font-variant-numeric: tabular-nums; }\n' +
      '  .col-gl { width: 95px; }\n' +
      '  .col-pct { width: 110px; }\n' +
      '  tr.cat-header td { background: var(--mist); font-weight: 700; color: var(--navy); padding-top: 10px; padding-bottom: 10px; border-top: 1.5px solid #c3d0dc; }\n' +
      '  tr.acc-row.has-tx { cursor: pointer; }\n' +
      '  tr.acc-row.has-tx:hover td { background: #f3f8fc; }\n' +
      '  .arrow-icon { display: inline-block; width: 16px; color: var(--steel); font-size: 11px; transition: transform 0.15s ease; }\n' +
      '  tr.acc-row.open .arrow-icon { transform: rotate(90deg); }\n' +
      '  .bullet-icon { display: inline-block; width: 16px; color: #9aa8b6; }\n' +
      '  .tx-count { font-size: 11.5px; color: var(--steel); font-weight: 600; }\n' +
      '  tr.sub-row td { background: #f8fafc; font-weight: 700; border-top: 1px solid #b8c7d4; border-bottom: 1.5px solid #b8c7d4; }\n' +
      '  tr.kpi-row td { background: #e3edf5; font-weight: 800; color: var(--navy); border-top: 1.5px solid #9db3c7; border-bottom: 2px solid #9db3c7; font-size: 13.5px; }\n' +
      '  tr.sec-owner td { background-color: var(--owner-bg); }\n' +
      '  tr.sec-tdk td { background-color: var(--tdk-bg); }\n' +
      '  tr.sec-recon td { background-color: var(--recon-bg); }\n' +
      '  tr.owner-total-row td { background: #e6dcf2; font-weight: 800; color: #361d54; border-top: 2px solid #b9a2d6; border-bottom: 2px solid #b9a2d6; }\n' +
      '  tr.recon-total-row td { background: #e8edf2; font-weight: 800; color: var(--navy); border-top: 1.5px solid #b8c7d4; border-bottom: 2px solid #9db3c7; }\n' +
      '  tr.drill-row { display: none; }\n' +
      '  tr.drill-row.open { display: table-row; }\n' +
      '  tr.drill-row > td { padding: 0 10px 12px 34px; background: #fbfcfe; }\n' +
      '  .drill-box { border: 1px solid #cfdbe5; border-radius: 6px; overflow: hidden; background: #fff; margin-top: 4px; }\n' +
      '  table.drill-tbl { width: 100%; border-collapse: collapse; font-size: 12px; }\n' +
      '  table.drill-tbl th { background: #eef3f7; color: var(--navy); padding: 6px 9px; font-size: 11px; border-bottom: 1px solid #cfdbe5; }\n' +
      '  table.drill-tbl td { padding: 5px 9px; border-bottom: 1px solid #eef2f6; }\n' +
      '  table.drill-tbl tr:last-child td { border-bottom: none; }\n' +
      '  .ref-sub { color: var(--muted); font-size: 11px; }\n' +
      '  .hidden-by-search { display: none !important; }\n' +
      '  @media print {\n' +
      '    body { background: #fff; padding: 0; }\n' +
      '    .wrap { border: none; box-shadow: none; max-width: 100%; }\n' +
      '    .toolbar, .hint { display: none !important; }\n' +
      '  }\n' +
      '</style>\n' +
      '</head>\n' +
      '<body>\n' +
      '<div class="wrap">\n' +
      '  <div class="top-banner">\n' +
      '    <div>\n' +
      '      <h1>' + escapeHtml(docTitle) + '</h1>\n' +
      '      <div class="sub">' + escapeHtml(genDate) + ' &bull; Interactive Drill-Down Report</div>\n' +
      '    </div>\n' +
      '    <div class="meta-pills">\n' +
      '      <span class="meta-pill">' + escapeHtml(basisLabel) + '</span>\n' +
      '      <span class="meta-pill">' + escapeHtml(cutoffLabel) + '</span>\n' +
      '      <span class="meta-pill">' + escapeHtml(scopeLabel) + '</span>\n' +
      '    </div>\n' +
      '  </div>\n' +
      kpiCardsHtml +
      '  <div class="toolbar">\n' +
      '    <div class="toolbar-left">\n' +
      '      <span class="hint">&#9654; Click any GL account row with a count to view underlying bank transactions</span>\n' +
      '    </div>\n' +
      '    <div class="toolbar-right">\n' +
      '      <input type="text" id="searchBox" class="search-inp" placeholder="Search GL, vendor or reference..." />\n' +
      '      <button type="button" class="btn" id="btnExpandAll">Expand All</button>\n' +
      '      <button type="button" class="btn" id="btnCollapseAll">Collapse All</button>\n' +
      '      <button type="button" class="btn btn-primary" onclick="window.print()">Print / Save PDF</button>\n' +
      '    </div>\n' +
      '  </div>\n' +
      '  <div class="tbl-wrap">\n' +
      '    <table class="pnl-tbl">\n' +
      '      <thead><tr>\n' +
      '        <th class="col-gl">GL Code</th>\n' +
      '        <th>Account / Category</th>\n' +
      '        <th class="num" style="width:170px;">Amount (ZAR)</th>\n' +
      '        <th class="num col-pct">% Turnover</th>\n' +
      '      </tr></thead>\n' +
      '      <tbody>' + tbodyHtml + '</tbody>\n' +
      '    </table>\n' +
      '  </div>\n' +
      '</div>\n' +
      '<script>\n' +
      '(function(){\n' +
      '  function toggleGl(glCode, forceState) {\n' +
      '    var accRow = document.querySelector(\'tr.acc-row[data-gl="\' + glCode + \'"]\');\n' +
      '    var drillRow = document.querySelector(\'tr.drill-row[data-parent-gl="\' + glCode + \'"]\');\n' +
      '    if (!accRow || !drillRow) return;\n' +
      '    var nextOpen = (typeof forceState === "boolean") ? forceState : !drillRow.classList.contains("open");\n' +
      '    accRow.classList.toggle("open", nextOpen);\n' +
      '    accRow.setAttribute("aria-expanded", nextOpen ? "true" : "false");\n' +
      '    drillRow.classList.toggle("open", nextOpen);\n' +
      '  }\n' +
      '  document.querySelectorAll("tr.acc-row.has-tx").forEach(function(row) {\n' +
      '    row.addEventListener("click", function() { toggleGl(row.getAttribute("data-gl")); });\n' +
      '    row.addEventListener("keydown", function(e) {\n' +
      '      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); toggleGl(row.getAttribute("data-gl")); }\n' +
      '    });\n' +
      '  });\n' +
      '  document.getElementById("btnExpandAll").addEventListener("click", function() {\n' +
      '    document.querySelectorAll("tr.acc-row.has-tx").forEach(function(r) { toggleGl(r.getAttribute("data-gl"), true); });\n' +
      '  });\n' +
      '  document.getElementById("btnCollapseAll").addEventListener("click", function() {\n' +
      '    document.querySelectorAll("tr.acc-row.has-tx").forEach(function(r) { toggleGl(r.getAttribute("data-gl"), false); });\n' +
      '  });\n' +
      '  document.getElementById("searchBox").addEventListener("input", function(e) {\n' +
      '    var q = (e.target.value || "").toLowerCase().trim();\n' +
      '    document.querySelectorAll("tr.acc-row").forEach(function(accRow) {\n' +
      '      var gl = accRow.getAttribute("data-gl");\n' +
      '      var drillRow = document.querySelector(\'tr.drill-row[data-parent-gl="\' + gl + \'"]\');\n' +
      '      if (!q) {\n' +
      '        accRow.classList.remove("hidden-by-search");\n' +
      '        if (drillRow) {\n' +
      '          drillRow.classList.remove("hidden-by-search");\n' +
      '          drillRow.querySelectorAll("tr.tx-line").forEach(function(tr) { tr.classList.remove("hidden-by-search"); });\n' +
      '        }\n' +
      '        return;\n' +
      '      }\n' +
      '      var accMatch = accRow.textContent.toLowerCase().indexOf(q) !== -1;\n' +
      '      var txMatched = false;\n' +
      '      if (drillRow) {\n' +
      '        drillRow.querySelectorAll("tr.tx-line").forEach(function(tr) {\n' +
      '          var hit = accMatch || tr.textContent.toLowerCase().indexOf(q) !== -1;\n' +
      '          tr.classList.toggle("hidden-by-search", !hit);\n' +
      '          if (tr.textContent.toLowerCase().indexOf(q) !== -1) txMatched = true;\n' +
      '        });\n' +
      '      }\n' +
      '      var showRow = accMatch || txMatched;\n' +
      '      accRow.classList.toggle("hidden-by-search", !showRow);\n' +
      '      if (drillRow) {\n' +
      '        drillRow.classList.toggle("hidden-by-search", !showRow);\n' +
      '        if (txMatched) toggleGl(gl, true);\n' +
      '      }\n' +
      '    });\n' +
      '  });\n' +
      '})();\n' +
      '<' + '/script>\n' +
      '</body>\n' +
      '</html>';

    var blob = new Blob([fullHtml], { type: "text/html;charset=utf-8" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    var safeYm = (state.reportingMonth || "2026").replace(/[^0-9\-]/g, "");
    a.href = url;
    a.download = "Sabino_Canyon_Spur_Income_Statement_" + safeYm + "_Interactive.html";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  /* ========================================================================
     11. MASTER REFRESH & EVENT WIRING
     ======================================================================== */
  function refreshAll() {
    var pnl = getComputedPnL();
    renderDashboard(pnl);
    renderPnLTable(pnl);
    renderAuditTable(pnl);
    renderBridgeTable(pnl);
    renderGlReferenceTable(pnl);
    if (window.SabinoMoM && typeof window.SabinoMoM.render === "function") {
      window.SabinoMoM.render();
    }
  }

  function applySelectedFromQbPrompt(shouldSaveRule) {
    if (!pendingQbPrompt) return;
    var kw = String(pendingQbPrompt.keyword || "").trim().toLowerCase();
    var targetGl = pendingQbPrompt.glCode;
    var matches = findMatchingTransactions(kw, targetGl, pendingQbPrompt.sourceTxId);

    matches.forEach(function (m) {
      if (pendingQbPrompt.selectedIds && pendingQbPrompt.selectedIds[m.id]) {
        m.glCode = targetGl;
        m.status = "MAPPED";
        m.ruleSource = shouldSaveRule ? "Custom Rule" : "Batch Assign";
      }
    });

    if (shouldSaveRule) {
      if (kw.length < 3) {
        alert("Please enter a vendor keyword of at least 3 characters to save a rule.");
        return;
      }
      Core.Store.addCustomRule(kw, targetGl);
      var srcTx = state.transactions.find(function (t) { return t.id === pendingQbPrompt.sourceTxId; });
      if (srcTx) srcTx.ruleSource = "Custom Rule";
    }

    pendingQbPrompt = null;
    persistAndRefresh();
  }

  function openPrefilledManualLineModal(dateStr, descStr, amountStr) {
    document.getElementById("manualLineDate").value = dateStr || ((state.reportingMonth || "2026-09") + "-15");
    document.getElementById("manualLineDesc").value = descStr || "";
    document.getElementById("manualLineAmount").value = amountStr || "";
    document.getElementById("manualLineGl").innerHTML = buildGlSelectOptions("4020");
    document.getElementById("manualLineVat").value = "AUTO";
    document.getElementById("addLineModal").classList.add("open");
  }

  function initEvents() {
    /* Navigation Tabs */
    document.getElementById("mainNav").addEventListener("click", function (e) {
      var btn = e.target.closest(".nav-tab");
      if (btn) switchTab(btn.getAttribute("data-tab"));
    });

    /* Top Header Buttons */
    document.getElementById("btnLoadSample").addEventListener("click", loadSampleCsv);
    document.getElementById("btnExportJson").addEventListener("click", Core.Store.exportFullBackupJson);
    document.getElementById("btnImportJson").addEventListener("click", function () {
      document.getElementById("jsonRestoreInput").click();
    });
    document.getElementById("jsonRestoreInput").addEventListener("change", function (e) {
      var f = e.target.files[0];
      if (!f) return;
      var reader = new FileReader();
      reader.onload = function (ev) {
        try {
          Core.Store.importFullBackupJson(ev.target.result);
          state = Core.Store.loadState();
          pendingQbPrompt = null;
          refreshAll();
          alert("Backup restored successfully.");
        } catch (err) {
          alert("Restore failed: " + err.message);
        }
      };
      reader.readAsText(f);
      e.target.value = "";
    });

    document.getElementById("btnResetAll").addEventListener("click", function () {
      if (confirm("Clear all loaded statements, snapshots, and custom rules for this app?")) {
        Core.Store.resetAll();
        state = Core.Store.loadState();
        pendingQbPrompt = null;
        refreshAll();
      }
    });

    /* Dropzone & File Picker */
    var dropZone = document.getElementById("csvDropZone");
    var fileInput = document.getElementById("bankFileInput");
    dropZone.addEventListener("click", function () { fileInput.click(); });
    fileInput.addEventListener("change", function (e) {
      if (e.target.files[0]) handleBankFile(e.target.files[0]);
      e.target.value = "";
    });
    dropZone.addEventListener("dragover", function (e) {
      e.preventDefault();
      dropZone.classList.add("dragover");
    });
    dropZone.addEventListener("dragleave", function () {
      dropZone.classList.remove("dragover");
    });
    dropZone.addEventListener("drop", function (e) {
      e.preventDefault();
      dropZone.classList.remove("dragover");
      if (e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleBankFile(e.dataTransfer.files[0]);
      }
    });

    /* Quick Manual Variance Button inside Status Strip */
    document.getElementById("fileStatusText").addEventListener("click", function (e) {
      var btn = e.target.closest("#btnQuickAddVariance");
      if (btn) {
        var amt = btn.getAttribute("data-var-amt");
        var dt = btn.getAttribute("data-var-date");
        openPrefilledManualLineModal(dt, "Statement Balance Reconciliation Adjustment", amt);
      }
    });

    /* Dashboard Controls */
    document.getElementById("reportingMonthInput").addEventListener("change", function (e) {
      state.reportingMonth = e.target.value;
      persistAndRefresh();
    });

    document.getElementById("taxBasisSelect").addEventListener("change", function (e) {
      state.taxBasis = e.target.value;
      persistAndRefresh();
    });

    document.getElementById("t1CutoffToggle").addEventListener("change", function (e) {
      state.t1Cutoff = e.target.checked;
      persistAndRefresh();
    });

    document.getElementById("exportScopeSelect").addEventListener("change", function (e) {
      state.exportScope = e.target.value;
      persistAndRefresh();
    });

    /* Snapshot Save / Load / Delete */
    document.getElementById("btnSaveSnapshot").addEventListener("click", function () {
      if (!state.reportingMonth) {
        alert("Please select a Reporting Month (YYYY-MM) first.");
        return;
      }
      Core.Store.saveSnapshot(state.reportingMonth, state);
      refreshAll();
      alert("Saved snapshot for " + Core.formatMonthLabel(state.reportingMonth) + ".");
    });

    document.getElementById("btnLoadSnapshot").addEventListener("click", function () {
      var ym = document.getElementById("snapshotSelect").value;
      if (!ym) return;
      var all = Core.Store.loadSnapshots();
      if (!all[ym]) return;
      var snap = all[ym];
      pendingQbPrompt = null;
      state.reportingMonth = snap.reportingMonth;
      state.fileName = snap.fileName;
      state.taxBasis = snap.taxBasis || state.taxBasis;
      state.t1Cutoff = snap.t1Cutoff !== false;
      state.transactions = snap.transactions || [];
      state.balanceAudit = snap.balanceAudit || { hasBalanceCol: false, verified: true, checkedCount: 0, discrepancies: [] };
      persistAndRefresh();
    });

    document.getElementById("btnDeleteSnapshot").addEventListener("click", function () {
      var ym = document.getElementById("snapshotSelect").value;
      if (!ym) return;
      if (confirm("Delete saved snapshot for " + ym + "?")) {
        Core.Store.deleteSnapshot(ym);
        refreshAll();
      }
    });

    /* Quick Action Shortcuts */
    document.getElementById("btnQuickJumpReview").addEventListener("click", function () {
      document.getElementById("auditFilterSelect").value = "NEEDS_REVIEW";
      switchTab("tab-audit");
      refreshAll();
    });

    document.getElementById("btnExportSinglePdf").addEventListener("click", triggerSinglePdfPrint);
    document.getElementById("btnPnlPdf").addEventListener("click", triggerSinglePdfPrint);

    /* Inject Interactive HTML Export Button on Income Statement Tab Only */
    var pnlPdfBtn = document.getElementById("btnPnlPdf");
    if (pnlPdfBtn && pnlPdfBtn.parentNode && !document.getElementById("btnPnlHtml")) {
      var htmlBtn = document.createElement("button");
      htmlBtn.type = "button";
      htmlBtn.id = "btnPnlHtml";
      htmlBtn.className = "btn btn-sm";
      htmlBtn.textContent = "Export Interactive HTML";
      htmlBtn.title = "Download standalone interactive HTML Income Statement with clickable drill-down arrows";
      pnlPdfBtn.parentNode.insertBefore(htmlBtn, pnlPdfBtn.nextSibling);
      htmlBtn.addEventListener("click", exportInteractivePnLHtml);
    }

    function triggerExcelSingle() {
      if (window.SabinoExcel && typeof window.SabinoExcel.exportSingleMonthWorkbook === "function") {
        window.SabinoExcel.exportSingleMonthWorkbook();
      } else {
        alert("Excel export module is loading.");
      }
    }
    document.getElementById("btnExportSingleXlsx").addEventListener("click", triggerExcelSingle);
    document.getElementById("btnPnlExcel").addEventListener("click", triggerExcelSingle);
    document.getElementById("btnBridgeExcel").addEventListener("click", triggerExcelSingle);

    /* Tab 1: P&L Controls & Drill-Down Delegation */
    document.getElementById("toggleHideZeroPnl").addEventListener("change", function (e) {
      state.hideZeroPnl = e.target.checked;
      persistAndRefresh();
    });

    document.getElementById("btnExpandAllPnl").addEventListener("click", function () {
      Core.CHART_OF_ACCOUNTS.forEach(function (acc) { expandedGlCodes[acc.code] = true; });
      refreshAll();
    });

    document.getElementById("btnCollapseAllPnl").addEventListener("click", function () {
      expandedGlCodes = {};
      refreshAll();
    });

    document.getElementById("pnlTableContainer").addEventListener("click", function (e) {
      if (e.target.closest("select")) return;
      var row = e.target.closest("tr.pnl-account-row");
      if (row) {
        var code = row.getAttribute("data-toggle-gl");
        expandedGlCodes[code] = !expandedGlCodes[code];
        refreshAll();
      }
    });

    document.getElementById("pnlTableContainer").addEventListener("change", function (e) {
      if (e.target.classList.contains("drill-gl-select")) {
        var txId = e.target.getAttribute("data-tx-id");
        var splitIdx = parseInt(e.target.getAttribute("data-split-idx"), 10);
        handleInlineGlReassign(txId, e.target.value, splitIdx);
      }
    });

    /* Tab 2: QuickBooks-Style Selective Prompt Banner Delegation */
    var qbContainer = ensureQbPromptContainer();
    if (qbContainer) {
      qbContainer.addEventListener("input", function (e) {
        if (e.target.id === "qbPromptKeywordInput" && pendingQbPrompt) {
          pendingQbPrompt.keyword = e.target.value;
          refreshQbDynamicZoneOnly();
        }
      });

      qbContainer.addEventListener("change", function (e) {
        if (e.target.classList.contains("qb-match-chk") && pendingQbPrompt) {
          var mId = e.target.getAttribute("data-tx-id");
          if (!pendingQbPrompt.selectedIds) pendingQbPrompt.selectedIds = {};
          pendingQbPrompt.selectedIds[mId] = e.target.checked;
          refreshQbDynamicZoneOnly();
        }
      });

      qbContainer.addEventListener("click", function (e) {
        if (!pendingQbPrompt) return;

        if (e.target.id === "btnQbSelectAll") {
          var allMatches = findMatchingTransactions(pendingQbPrompt.keyword, pendingQbPrompt.glCode, pendingQbPrompt.sourceTxId);
          pendingQbPrompt.selectedIds = {};
          allMatches.forEach(function (m) { pendingQbPrompt.selectedIds[m.id] = true; });
          refreshQbDynamicZoneOnly();
          return;
        }
        if (e.target.id === "btnQbSelectNone") {
          var noneMatches = findMatchingTransactions(pendingQbPrompt.keyword, pendingQbPrompt.glCode, pendingQbPrompt.sourceTxId);
          pendingQbPrompt.selectedIds = {};
          noneMatches.forEach(function (m) { pendingQbPrompt.selectedIds[m.id] = false; });
          refreshQbDynamicZoneOnly();
          return;
        }
        if (e.target.id === "btnQbApplySelectedOnly") {
          applySelectedFromQbPrompt(false);
          return;
        }
        if (e.target.id === "btnQbApplyAndSaveRule") {
          applySelectedFromQbPrompt(true);
          return;
        }
        if (e.target.id === "btnQbJustOne") {
          pendingQbPrompt = null;
          renderQbPromptBanner();
        }
      });
    }

    /* Tab 2: Audit Search, Filters & Inline Edits */
    document.getElementById("auditSearchInput").addEventListener("input", function () {
      renderAuditTable(getComputedPnL());
    });
    document.getElementById("auditFilterSelect").addEventListener("change", function () {
      renderAuditTable(getComputedPnL());
    });
    document.getElementById("auditGlFilterSelect").addEventListener("change", function () {
      renderAuditTable(getComputedPnL());
    });
    document.getElementById("toggleCollapseMicroFees").addEventListener("change", function (e) {
      state.collapseMicroFees = e.target.checked;
      persistAndRefresh();
    });

    document.getElementById("auditSummaryStrip").addEventListener("click", function (e) {
      if (e.target.id === "btnApproveVisibleReview" && lastVisibleReviewIds.length > 0) {
        if (!confirm("Confirm the currently selected GL accounts for all " + lastVisibleReviewIds.length + " visible transactions?")) {
          return;
        }
        var idSet = {};
        lastVisibleReviewIds.forEach(function (id) { idSet[id] = true; });
        state.transactions.forEach(function (tx) {
          if (idSet[tx.id]) {
            tx.status = "MAPPED";
            tx.ruleSource = "Confirmed";
            var fp = Core.normalizeFingerprint(tx.description, tx.originalDescription);
            var isGenericFee = GENERIC_FEE_REGEX.test(String(tx.description || "").trim()) || GENERIC_FEE_REGEX.test(fp);
            if (fp && fp.length >= 3 && !isGenericFee && !tx.isManual) {
              applyVendorRuleSweep(fp, tx.glCode, tx.id);
            }
          }
        });
        pendingQbPrompt = null;
        persistAndRefresh();
      }
    });

    document.getElementById("auditTableContainer").addEventListener("change", function (e) {
      var txId = e.target.getAttribute("data-tx-id");
      if (!txId) return;
      if (e.target.classList.contains("audit-gl-select")) {
        handleInlineGlReassign(txId, e.target.value, -1);
      } else if (e.target.classList.contains("audit-vat-select")) {
        var tx = state.transactions.find(function (t) { return t.id === txId; });
        if (tx) {
          tx.vatOverride = e.target.value;
          persistAndRefresh();
        }
      }
    });

    document.getElementById("auditTableContainer").addEventListener("click", function (e) {
      if (e.target.id === "btnUncollapseFeesInline") {
        state.collapseMicroFees = false;
        persistAndRefresh();
        return;
      }
      var approveBtn = e.target.closest(".btn-approve-tx");
      if (approveBtn) {
        var appId = approveBtn.getAttribute("data-tx-id");
        var appTx = state.transactions.find(function (t) { return t.id === appId; });
        if (appTx) {
          handleInlineGlReassign(appTx.id, appTx.glCode, -1);
        }
        return;
      }
      var splitBtn = e.target.closest(".btn-open-split");
      if (splitBtn) {
        openSplitModal(splitBtn.getAttribute("data-tx-id"));
        return;
      }
      var delBtn = e.target.closest(".btn-del-manual");
      if (delBtn) {
        var delId = delBtn.getAttribute("data-tx-id");
        state.transactions = state.transactions.filter(function (t) { return t.id !== delId; });
        persistAndRefresh();
      }
    });

    /* Split Modal Controls */
    document.getElementById("btnAddSplitRow").addEventListener("click", function () {
      addSplitRowDom("7480", 0, "AUTO", "");
    });

    document.getElementById("splitRowsContainer").addEventListener("input", function (e) {
      if (e.target.classList.contains("sp-amt")) updateSplitRemaining();
    });

    document.getElementById("splitRowsContainer").addEventListener("click", function (e) {
      if (e.target.classList.contains("sp-remove")) {
        var rows = document.querySelectorAll("#splitRowsContainer .split-row");
        if (rows.length > 1) {
          e.target.closest(".split-row").remove();
          updateSplitRemaining();
        }
      }
    });

    document.getElementById("btnApplySplitTemplate").addEventListener("click", function () {
      var idx = document.getElementById("splitTemplateSelect").value;
      var tx = state.transactions.find(function (t) { return t.id === activeSplitTxId; });
      if (idx === "" || !tx) return;
      var templates = Core.Store.loadTemplates();
      var tpl = templates[parseInt(idx, 10)];
      if (!tpl) return;

      var container = document.getElementById("splitRowsContainer");
      container.innerHTML = "";
      var allocated = 0;
      tpl.lines.forEach(function (line, i) {
        var amt = (i === tpl.lines.length - 1)
          ? Number((tx.amount - allocated).toFixed(2))
          : Number((tx.amount * line.ratio).toFixed(2));
        allocated += amt;
        addSplitRowDom(line.glCode, amt, line.vatOverride || "AUTO", line.note || "");
      });
    });

    document.getElementById("btnSaveSplit").addEventListener("click", function () {
      var tx = state.transactions.find(function (t) { return t.id === activeSplitTxId; });
      if (!tx) return;
      var rowEls = document.querySelectorAll("#splitRowsContainer .split-row");
      var splits = [];
      var sum = 0;
      rowEls.forEach(function (rEl) {
        var amt = parseFloat(rEl.querySelector(".sp-amt").value) || 0;
        if (Math.abs(amt) >= 0.005) {
          splits.push({
            glCode: rEl.querySelector(".sp-gl").value,
            amount: amt,
            vatOverride: rEl.querySelector(".sp-vat").value,
            note: rEl.querySelector(".sp-note").value.trim()
          });
          sum += amt;
        }
      });

      if (splits.length < 2) {
        alert("Please enter at least 2 non-zero split lines.");
        return;
      }
      if (Math.abs(tx.amount - sum) >= 0.02) {
        alert("Split lines must equal the original bank amount (" + Core.formatZAR(tx.amount) + "). Remaining: " + Core.formatZAR(tx.amount - sum));
        return;
      }

      if (document.getElementById("saveAsTemplateCheck").checked) {
        var tplName = document.getElementById("splitTemplateNameInput").value.trim() || ("Split: " + tx.description.slice(0, 28));
        var templates = Core.Store.loadTemplates();
        templates.push({
          name: tplName,
          lines: splits.map(function (s) {
            return {
              glCode: s.glCode,
              ratio: tx.amount !== 0 ? (s.amount / tx.amount) : 0,
              vatOverride: s.vatOverride,
              note: s.note
            };
          })
        });
        Core.Store.saveTemplates(templates);
      }

      tx.splits = splits;
      tx.status = "MAPPED";
      document.getElementById("splitModal").classList.remove("open");
      persistAndRefresh();
    });

    document.getElementById("btnClearSplit").addEventListener("click", function () {
      var tx = state.transactions.find(function (t) { return t.id === activeSplitTxId; });
      if (tx) {
        tx.splits = null;
        document.getElementById("splitModal").classList.remove("open");
        persistAndRefresh();
      }
    });

    /* Add Manual Line Modal */
    document.getElementById("btnOpenAddLineModal").addEventListener("click", function () {
      openPrefilledManualLineModal((state.reportingMonth || "2026-09") + "-15", "", "");
    });

    document.getElementById("btnSaveManualLine").addEventListener("click", function () {
      var d = document.getElementById("manualLineDate").value;
      var desc = document.getElementById("manualLineDesc").value.trim();
      var amt = parseFloat(document.getElementById("manualLineAmount").value);
      var gl = document.getElementById("manualLineGl").value;
      var vat = document.getElementById("manualLineVat").value;

      if (!d || !desc || isNaN(amt) || amt === 0) {
        alert("Please provide a valid date, description, and non-zero signed amount.");
        return;
      }

      state.transactions.unshift({
        id: "manual_" + Date.now(),
        rowIndex: 0,
        postingDate: d,
        tradingDate: d,
        description: desc,
        originalDescription: "Manual Journal Entry",
        parentCategory: "Manual",
        category: "Manual",
        amount: amt,
        balance: NaN,
        glCode: gl,
        status: "MAPPED",
        ruleSource: "Manual Line",
        vatOverride: vat,
        splits: null,
        isManual: true
      });

      document.getElementById("addLineModal").classList.remove("open");
      persistAndRefresh();
    });

    /* Rules & Templates Manager Modals */
    document.getElementById("btnManageRulesModal").addEventListener("click", function () {
      openRulesManagerModal("RULES");
    });
    document.getElementById("btnManageTemplatesModal").addEventListener("click", function () {
      openRulesManagerModal("TEMPLATES");
    });
    document.getElementById("rulesModalBody").addEventListener("click", function (e) {
      if (e.target.id === "btnAddManualRule") {
        var patInp = document.getElementById("newRulePatternInput");
        var glSel = document.getElementById("newRuleGlSelect");
        var rawPat = (patInp.value || "").trim().toLowerCase();
        var glCode = glSel.value;
        if (rawPat.length < 3) {
          alert("Please enter a vendor keyword of at least 3 characters.");
          return;
        }
        applyVendorRuleSweep(rawPat, glCode, "");
        persistAndRefresh();
        openRulesManagerModal("RULES");
        return;
      }
      if (e.target.id === "btnReapplyRulesNow") {
        var count = reapplyRulesToUnmapped();
        openRulesManagerModal("RULES");
        alert("Re-applied saved rules: " + count + " unmapped transaction(s) automatically categorized.");
        return;
      }
      if (e.target.classList.contains("btn-del-rule")) {
        var idxR = parseInt(e.target.getAttribute("data-idx"), 10);
        var rules = Core.Store.loadCustomRules();
        rules.splice(idxR, 1);
        Core.Store.saveCustomRules(rules);
        openRulesManagerModal("RULES");
      } else if (e.target.classList.contains("btn-del-tpl")) {
        var idxT = parseInt(e.target.getAttribute("data-idx"), 10);
        var tpls = Core.Store.loadTemplates();
        tpls.splice(idxT, 1);
        Core.Store.saveTemplates(tpls);
        openRulesManagerModal("TEMPLATES");
      }
    });

    /* Tab 5: GL Reference Search */
    document.getElementById("glRefSearchInput").addEventListener("input", function () {
      renderGlReferenceTable(getComputedPnL());
    });

    /* Universal Modal Close Buttons */
    document.addEventListener("click", function (e) {
      var closeTarget = e.target.getAttribute("data-close-modal");
      if (closeTarget) {
        var m = document.getElementById(closeTarget);
        if (m) m.classList.remove("open");
      }
    });
  }

  /* Expose shared interface for mom-view.js and excel-app.js */
  window.SabinoApp = {
    getState: function () { return state; },
    getComputedPnL: getComputedPnL,
    refreshAll: refreshAll,
    switchTab: switchTab,
    escapeHtml: escapeHtml,
    triggerSinglePdfPrint: triggerSinglePdfPrint
  };

  /* Bootstrap on DOMContentLoaded */
  document.addEventListener("DOMContentLoaded", function () {
    populateAuditGlFilter();
    initEvents();
    refreshAll();
  });

})(window);
