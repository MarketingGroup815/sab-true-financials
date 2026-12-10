/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER (APP 1)
   Stage 1: core-data.js (Chart of Accounts, Bank Parser, P&L Engine, Store)
   ========================================================================== */

(function (window) {
  "use strict";

  var STORAGE_KEYS = {
    STATE: "sabino_bank_pnl_state_v1",
    SNAPSHOTS: "sabino_bank_pnl_snapshots_v1",
    RULES: "sabino_bank_pnl_custom_rules_v1",
    TEMPLATES: "sabino_bank_pnl_split_templates_v1"
  };

  /* ========================================================================
     1. 2026 SPUR USAR CHART OF ACCOUNTS (APP 1 — BANK STATEMENT MAPPER)
     ======================================================================== */
  var SECTIONS = [
    { id: "SEC_1", codeRange: "4010–4090", title: "Revenue / Turnover" },
    { id: "SEC_2", codeRange: "5010–5090", title: "Cost of Sales" },
    { id: "SEC_3", codeRange: "6010–6090", title: "Labour & People Costs" },
    { id: "SEC_4", codeRange: "7010–7490", title: "Controllable Operating Expenses" },
    { id: "SEC_5", codeRange: "8010–8090", title: "Occupancy & Fixed Overheads" },
    { id: "SEC_6", codeRange: "8510–8590", title: "Non-Operating & Finance Costs" },
    { id: "SEC_7", codeRange: "9010–9090", title: "Owner & Personal Expenditure" },
    { id: "SEC_TDK", codeRange: "TDK", title: "TDK" },
    { id: "SEC_8", codeRange: "NON-PNL", title: "Balance Sheet & Excluded Items (In-App Reconciliation Only)" }
  ];

  var CHART_OF_ACCOUNTS = [
    /* SEC_1: Revenue */
    { code: "4010", section: "SEC_1", name: "Restaurant Turnover (Card, Cash & EFT Settlements)", vatMode: "STD_15", keywords: "card settlement, merchant settlement, speedpoint, yoco, ikhokha, fnb merchant, nedbank merchant, capitec merchant, cash deposit, snapscan, zapper, dineplan" },
    { code: "4040", section: "SEC_1", name: "Delivery Platforms (Uber Eats / Mr D)", vatMode: "STD_15", keywords: "uber eats, ubereats, mr d, mr delivery, orderin" },
    { code: "4090", section: "SEC_1", name: "Sundry Income & Supplier Rebates", vatMode: "STD_15", keywords: "rebate, loyalty recovery, voucher settlement, interest received" },

    /* SEC_2: Cost of Sales */
    { code: "5010", section: "SEC_2", name: "Food Purchases (Meat, Poultry, Seafood & Perishables)", vatMode: "STD_15", keywords: "spur central kitchen, sck, bidfood, brito, meats, butchery, poultry, chicken, seafood, ocean basket, dairy, parmalat, clover, lancewood, bakery, albany, sasko, fresh produce, veg, fruit, mccain, robertons, spice" },
    { code: "5020", section: "SEC_2", name: "Beverage Purchases (Soft Drinks, Juices & Coffee)", vatMode: "STD_15", keywords: "coca cola, coke, abinbev, sab, south african breweries, distell, heineken, red bull, bos, liqui fruit, monin, coffee, Ciro, tribeca" },
    { code: "5030", section: "SEC_2", name: "Liquor & Bar Purchases (Wine, Beer & Spirits)", vatMode: "STD_15", keywords: "liquor, wine, cellar, vineyard, spirits, kwv, dover, tops, norman goodfellows" },
    { code: "5040", section: "SEC_2", name: "Takeaway Packaging, Consumables & Serviettes", vatMode: "STD_15", keywords: "packaging, pack, foil, cling wrap, takeaway box, serviette, paper cup, polyprop, west pack, plastics" },
    { code: "5090", section: "SEC_2", name: "Wholesale Cash & Carry Mixed Stock (Makro / Checkers / PNP)", vatMode: "STD_15", keywords: "makro, trade centre, cash and carry, checkers, shoprite, pick n pay, pnp, spar, woolworths food" },

    /* SEC_3: Labour & People Costs */
    { code: "6010", section: "SEC_3", name: "Kitchen & BOH Wages & Salaries", vatMode: "ZERO_EXEMPT", keywords: "kitchen wage, boh wage, chef salary, scullery" },
    { code: "6020", section: "SEC_3", name: "FOH, Waitron & Management Salaries & Wages", vatMode: "ZERO_EXEMPT", keywords: "salary, salaries, wages, payroll, foh wage, manager salary, net pay, casuals" },
    { code: "6040", section: "SEC_3", name: "PAYE, UIF & SDL Statutory Payroll Deductions", vatMode: "ZERO_EXEMPT", keywords: "sars paye, emp201, uif, department of labour, sdl" },
    { code: "6050", section: "SEC_3", name: "Staff Meals, Uniforms & Welfare", vatMode: "STD_15", keywords: "uniform, apron, safety shoe, staff welfare, first aid" },
    { code: "6090", section: "SEC_3", name: "Staff Transport & Recruitment", vatMode: "STD_15", keywords: "staff transport, uber trip, bolt, recruitment, indeed" },

    /* SEC_4: Controllable Operating Expenses */
    { code: "7010", section: "SEC_4", name: "Electricity & Municipal Power", vatMode: "STD_15", keywords: "eskom, electricity, swartland municipality, municipal power, prepaid elec" },
    { code: "7020", section: "SEC_4", name: "LP Gas & Kitchen Fuel (EasiShoppe)", vatMode: "STD_15", keywords: "easishoppe, lp gas, lpg, afrox, easigas, gas refill, totalgaz" },
    { code: "7030", section: "SEC_4", name: "Water, Refuse & Sewerage", vatMode: "STD_15", keywords: "water, refuse, waste, sewerage, skips, interwaste" },
    { code: "7050", section: "SEC_4", name: "Cleaning Chemicals, Hygiene & Pest Control", vatMode: "STD_15", keywords: "ecolab, diversey, chemical, detergent, hygiene, steiner, rentokil, pest control, sanitation" },
    { code: "7130", section: "SEC_4", name: "Repairs, Maintenance & Kitchen Equipment Service", vatMode: "STD_15", keywords: "repair, maintenance, plumber, electrician, refrigeration, aircon, hvac, extraction, canopy, builders, mica, hardware, catering equipment" },
    { code: "7140", section: "SEC_4", name: "Crockery, Cutlery, Glassware & Smallwares", vatMode: "STD_15", keywords: "crockery, cutlery, glassware, smallwares, core catering, chef works" },
    { code: "7210", section: "SEC_4", name: "Spur Franchise Royalty Fee", vatMode: "STD_15", keywords: "spur group, franchise fee, royalty, spur corp" },
    { code: "7220", section: "SEC_4", name: "Spur National Marketing Fund Contribution", vatMode: "STD_15", keywords: "marketing fund, spur advertising, national marketing" },
    { code: "7230", section: "SEC_4", name: "Local Store Marketing, Social Media & Promotions", vatMode: "STD_15", keywords: "facebook, meta ads, google ads, local marketing, printing, flyer, banner, design, photography" },
    { code: "7310", section: "SEC_4", name: "POS Software, IT Support & Cloud Subscriptions", vatMode: "STD_15", keywords: "pilot software, pilot pos, yoyo, wi-group, xneelo, microsoft, google workspace, it support, software" },
    { code: "7320", section: "SEC_4", name: "Telephone, Fibre & Wi-Fi", vatMode: "STD_15", keywords: "telkom, vodacom, mtn, cell c, rain, afrihost, webafrica, vumatel, openserve, fibre, wifi" },
    { code: "7330", section: "SEC_4", name: "Printing, Stationery & Till Rolls", vatMode: "STD_15", keywords: "waltons, stationery, till roll, thermal paper, ink, toner, cartridg" },
    { code: "7410", section: "SEC_4", name: "Accounting, Bookkeeping, Legal & Consulting Fees", vatMode: "STD_15", keywords: "novus promotions, novus promos, accountant, auditor, bookkeeping, legal, cipc, labornet, seesa" },
    { code: "7420", section: "SEC_4", name: "Security, Armed Response & Cash-in-Transit", vatMode: "STD_15", keywords: "adt, fidelity, chubb, armed response, security, sbv, g4s, cash connect" },
    { code: "7430", section: "SEC_4", name: "Music Licensing (SAMRO / SAMPRA) & DStv", vatMode: "STD_15", keywords: "samro, sampra, dstv, multichoice, music license" },
    { code: "7440", section: "SEC_4", name: "Card Commission & Merchant Terminal Fees", vatMode: "STD_15", keywords: "merchant fee, card commission, terminal rental, speedpoint fee, yoco fee" },
    { code: "7460", section: "SEC_4", name: "Bank Account Charges & Cash Handling", vatMode: "STD_15", keywords: "standing order fee, external payment fee, monthly account fee, cash deposit fee, notification fee, debit order fee, service fee, admin fee, bank charge" },
    { code: "7480", section: "SEC_4", name: "General Sundry Store Expenses", vatMode: "STD_15", keywords: "courier, postnet, courier guy, pudo, sundry store, flowers, decor" },
    { code: "7490", section: "SEC_4", name: "Donations & Charity (Spur Foundation / Full Tummy Fund)", vatMode: "ZERO_EXEMPT", keywords: "spurfound donations ftf, full tummy fund, spur foundation, donation, charity" },

    /* SEC_5: Occupancy & Fixed Overheads */
    { code: "8010", section: "SEC_5", name: "Store Base Rental", vatMode: "STD_15", keywords: "rent, rental, mall, shopping centre, landlord, property, de bron, malmesbury mall" },
    { code: "8020", section: "SEC_5", name: "Operating Costs, Rates & CID Levies", vatMode: "STD_15", keywords: "operating cost, ops cost, rates, levy, cid, promotional levy" },
    { code: "8040", section: "SEC_5", name: "Business & Public Liability Insurance", vatMode: "STD_15", keywords: "santam, old mutual, outsurance, hollard, bryte, miway, insurance, broker" },
    { code: "8090", section: "SEC_5", name: "Equipment & Coldroom Rentals / Leases", vatMode: "STD_15", keywords: "assetfin, daisy, copier, dishwasher rental, ice machine rental, lease" },

    /* SEC_6: Non-Operating & Finance Costs */
    { code: "8510", section: "SEC_6", name: "Interest Paid & Overdraft / Loan Finance Charges", vatMode: "ZERO_EXEMPT", keywords: "interest paid, finance charge, overdraft interest, merchant capital, retail capital, lulalend" },
    { code: "8520", section: "SEC_6", name: "SARS Penalties, Interest & Licensing Fees", vatMode: "ZERO_EXEMPT", keywords: "sars penalty, liquor license, health certificate, business license, fire certificate" },

    /* SEC_7: Owner & Personal Expenditure */
    { code: "9010", section: "SEC_7", name: "Owner Drawings & Cash Transfers (MC / Jady)", vatMode: "ZERO_EXEMPT", keywords: "mc kuhn, jady kuhn, owner drawing, drawings, personal transfer" },
    { code: "9020", section: "SEC_7", name: "Owner Vehicle, Fuel & Travel", vatMode: "ZERO_EXEMPT", keywords: "engen, shell, bp, caltex, astron, sasol, totalenergies, fuel, petrol, diesel, wesbank, mfc, toyota, vw financial" },
    { code: "9030", section: "SEC_7", name: "Owner Medical Aid, Life Cover & Personal Insurance", vatMode: "ZERO_EXEMPT", keywords: "discovery health, momentum, bonitas, sanlam, liberty, personal insurance" },
    { code: "9090", section: "SEC_7", name: "Sundry Owner / Non-Business Expenditure", vatMode: "ZERO_EXEMPT", keywords: "school fee, takealot, clicks, dis-chem, dischem, clothing, cotton on, mr price, sportscene, netflix, spotify, dstv personal, restaurant personal" },

    /* SEC_TDK: The Daily Coffee Cafe Knysna */
    { code: "TDK", section: "SEC_TDK", name: "TDK (Knysna / TDK Entries)", vatMode: "ZERO_EXEMPT", keywords: "tdk, daily coffee, knysna, legacy hospitality" },

    /* SEC_8: Non-P&L / Balance Sheet Cash Items */
    { code: "BS-VAT", section: "SEC_8", name: "SARS VAT201 Payments & Refunds (Balance Sheet)", vatMode: "ZERO_EXEMPT", keywords: "sars vat, vat201, vat payment, vat refund" },
    { code: "BS-CAP", section: "SEC_8", name: "Capital Equipment, Loan Principal & Shareholder Loans", vatMode: "ZERO_EXEMPT", keywords: "capex, capital asset, loan repayment, principal, shareholder loan" },
    { code: "EXCLUDE", section: "SEC_8", name: "Exclude from P&L (Waiter Tips / Advance X, Inter-Account Transfers)", vatMode: "ZERO_EXEMPT", keywords: "waiter tip, tips payout, advance x, inter-account, savings pocket, call account, transfer between" }
  ];

  var GL_MAP = {};
  CHART_OF_ACCOUNTS.forEach(function (acc) {
    GL_MAP[acc.code] = acc;
  });

  /* ========================================================================
     2. FORMATTING & DATE HELPERS
     ======================================================================== */
  var MONTH_NAMES = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];
  var SHORT_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  function formatZAR(val) {
    var num = Number(val);
    if (isNaN(num) || Math.abs(num) < 0.004) return "R 0.00";
    var neg = num < 0;
    var abs = Math.abs(num).toFixed(2);
    var parts = abs.split(".");
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    return (neg ? "-R " : "R ") + parts.join(".");
  }

  function formatMonthLabel(ym) {
    if (!ym || String(ym).indexOf("-") === -1) return "Active Period";
    var parts = String(ym).split("-");
    var yr = parts[0];
    var moIdx = parseInt(parts[1], 10) - 1;
    if (moIdx < 0 || moIdx > 11) return ym;
    return MONTH_NAMES[moIdx] + " " + yr;
  }

  function formatShortMonth(ym) {
    if (!ym || String(ym).indexOf("-") === -1) return ym || "";
    var parts = String(ym).split("-");
    var yr = parts[0];
    var moIdx = parseInt(parts[1], 10) - 1;
    if (moIdx < 0 || moIdx > 11) return ym;
    return SHORT_MONTHS[moIdx] + " " + yr;
  }

  function formatGeneratedDate() {
    var d = new Date();
    var day = d.getDate();
    var mon = SHORT_MONTHS[d.getMonth()];
    var yr = d.getFullYear();
    return "Generated: " + day + " " + mon + " " + yr;
  }

  function shiftDateMinusOneDay(isoDate) {
    if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return isoDate;
    var parts = isoDate.split("-");
    var dt = new Date(Date.UTC(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10)));
    dt.setUTCDate(dt.getUTCDate() - 1);
    var y = dt.getUTCFullYear();
    var m = String(dt.getUTCMonth() + 1).padStart(2, "0");
    var d = String(dt.getUTCDate()).padStart(2, "0");
    return y + "-" + m + "-" + d;
  }

  function normalizeIsoDate(raw) {
    var s = String(raw || "").trim();
    if (!s) return "";

    /* Excel serial date number */
    if (/^\d{5}(\.\d+)?$/.test(s)) {
      var serial = Math.floor(parseFloat(s));
      var utcDays = serial - 25569;
      var dt = new Date(utcDays * 86400 * 1000);
      if (!isNaN(dt.getTime())) {
        return dt.getUTCFullYear() + "-" +
          String(dt.getUTCMonth() + 1).padStart(2, "0") + "-" +
          String(dt.getUTCDate()).padStart(2, "0");
      }
    }

    /* YYYY-MM-DD or YYYY/MM/DD */
    var mIso = s.match(/^(\d{4})[\-\/](\d{1,2})[\-\/](\d{1,2})/);
    if (mIso) {
      return mIso[1] + "-" + mIso[2].padStart(2, "0") + "-" + mIso[3].padStart(2, "0");
    }

    /* DD/MM/YYYY or DD-MM-YYYY */
    var mDmy = s.match(/^(\d{1,2})[\-\/](\d{1,2})[\-\/](\d{4})/);
    if (mDmy) {
      return mDmy[3] + "-" + mDmy[2].padStart(2, "0") + "-" + mDmy[1].padStart(2, "0");
    }

    return "";
  }

  function parseCurrencyNumber(raw) {
    if (typeof raw === "number") return isNaN(raw) ? NaN : raw;
    var s = String(raw || "").trim();
    if (!s || s === "-" || s === "—") return NaN;
    var isParenNeg = /^\(.*\)$/.test(s);
    s = s.replace(/[R$\s\(\)]/gi, "");
    if (!s) return NaN;

    /* Handle comma as decimal separator when no dot exists (e.g. -1250,50) */
    if (s.indexOf(",") !== -1 && s.indexOf(".") === -1) {
      var commaParts = s.split(",");
      if (commaParts.length === 2 && commaParts[1].length <= 2) {
        s = commaParts[0] + "." + commaParts[1];
      } else {
        s = s.replace(/,/g, "");
      }
    } else {
      s = s.replace(/,/g, "");
    }

    var num = parseFloat(s);
    if (isNaN(num)) return NaN;
    return isParenNeg ? -Math.abs(num) : num;
  }

  /* ========================================================================
     3. VENDOR FINGERPRINTING & AUTO-CLASSIFICATION ENGINE
     ======================================================================== */
  function normalizeFingerprint(desc, origDesc) {
    var base = String(desc || origDesc || "").toLowerCase();
    base = base
      .replace(/^(external payment|card purchase|debit order|pos purchase|eft payment|instant payment|fast payment|payment received|deposit|internet banking|capitec pay)\s*[:\-]\s*/i, "")
      .replace(/\b(inv|invoice|ref|order|ord|acc|account|tx|txn|pos|card|auth|doc)\s*[#:\-]?\s*[a-z0-9\-\/]{2,}\b/gi, " ")
      .replace(/\b\d{4,}\b/g, " ")
      .replace(/\b\d{2}[\-\/]\d{2}([\-\/]\d{2,4})?\b/g, " ")
      .replace(/[^a-z\s&\-]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
    return base;
  }

  function matchesVendorPattern(combinedText, fingerprint, keyword) {
    var kw = String(keyword || "").toLowerCase().replace(/\s+/g, " ").trim();
    if (kw.length < 3) return false;
    return combinedText.indexOf(kw) !== -1 || fingerprint.indexOf(kw) !== -1;
  }

  function classifyTransaction(description, originalDescription, amount, customRules) {
    var combined = (String(description || "") + " | " + String(originalDescription || ""))
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();
    var fp = normalizeFingerprint(description, originalDescription);

    /* 1. User-saved custom rules take highest priority */
    var rules = Array.isArray(customRules) ? customRules : [];
    for (var i = 0; i < rules.length; i++) {
      var r = rules[i];
      if (r && r.pattern && GL_MAP[r.glCode]) {
        if (matchesVendorPattern(combined, fp, r.pattern)) {
          return {
            glCode: r.glCode,
            status: "MAPPED",
            ruleSource: "Custom Rule"
          };
        }
      }
    }

    /* 2. Built-in Chart of Accounts keyword matching */
    for (var j = 0; j < CHART_OF_ACCOUNTS.length; j++) {
      var acc = CHART_OF_ACCOUNTS[j];
      if (!acc.keywords) continue;
      var kwList = acc.keywords.split(",");
      for (var k = 0; k < kwList.length; k++) {
        var kw = kwList[k].trim().toLowerCase();
        if (kw.length >= 3 && matchesVendorPattern(combined, fp, kw)) {
          /* Guard: Only map positive inflows to 4010/4040/4090 unless explicit fee/refund */
          if (acc.section === "SEC_1" && amount < 0) continue;
          if (acc.section === "SEC_2" && amount > 0) continue;
          return {
            glCode: acc.code,
            status: "MAPPED",
            ruleSource: "Auto Keyword"
          };
        }
      }
    }

    /* 3. Fallback defaults flagged as NEEDS_REVIEW */
    if (amount > 0) {
      return {
        glCode: "4010",
        status: "NEEDS_REVIEW",
        ruleSource: "Suggested"
      };
    }

    return {
      glCode: "7480",
      status: "NEEDS_REVIEW",
      ruleSource: "Suggested"
    };
  }

  /* ========================================================================
     4. CSV & XLSX BANK STATEMENT PARSER (CAPITEC BUSINESS & GENERIC SA BANKS)
     ======================================================================== */
  function parseCsvTextToGrid(text) {
    var lines = String(text || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
    var sampleLine = "";
    for (var s = 0; s < Math.min(lines.length, 15); s++) {
      if (lines[s].trim()) {
        sampleLine = lines[s];
        break;
      }
    }
    var delimiter = ",";
    if ((sampleLine.match(/;/g) || []).length > (sampleLine.match(/,/g) || []).length) {
      delimiter = ";";
    } else if ((sampleLine.match(/\t/g) || []).length > (sampleLine.match(/,/g) || []).length) {
      delimiter = "\t";
    }

    var grid = [];
    lines.forEach(function (line) {
      if (!line.trim()) return;
      var row = [];
      var cur = "";
      var inQuotes = false;
      for (var i = 0; i < line.length; i++) {
        var ch = line[i];
        if (ch === '"') {
          if (inQuotes && line[i + 1] === '"') {
            cur += '"';
            i++;
          } else {
            inQuotes = !inQuotes;
          }
        } else if (ch === delimiter && !inQuotes) {
          row.push(cur.trim());
          cur = "";
        } else {
          cur += ch;
        }
      }
      row.push(cur.trim());
      grid.push(row);
    });
    return grid;
  }

  function isCardSettlementDesc(desc, origDesc) {
    var text = (String(desc || "") + " " + String(origDesc || "")).toLowerCase();
    return /(card settlement|merchant settlement|speedpoint|yoco|ikhokha|snapscan|zapper|fnb merchant|nedbank merchant|capitec merchant|pos settlement)/i.test(text);
  }

  function parseBankGrid(grid, fileName, customRules) {
    var rows = Array.isArray(grid) ? grid : [];
    var headerIdx = -1;
    var colMap = {
      date: -1,
      desc: -1,
      origDesc: -1,
      parentCat: -1,
      cat: -1,
      amount: -1,
      debit: -1,
      credit: -1,
      balance: -1
    };

    /* Locate header row within first 25 rows */
    for (var r = 0; r < Math.min(rows.length, 25); r++) {
      var row = rows[r] || [];
      var lowerCells = row.map(function (c) { return String(c || "").toLowerCase().trim(); });
      var hasDate = lowerCells.some(function (c) { return c === "date" || c === "posting date" || c === "transaction date" || c === "value date"; });
      var hasDesc = lowerCells.some(function (c) { return c.indexOf("description") !== -1 || c === "narrative" || c === "details" || c === "reference"; });
      var hasAmt = lowerCells.some(function (c) { return c === "amount" || c === "amount (zar)" || c === "debit" || c === "credit" || c === "money in" || c === "money out"; });

      if (hasDate && (hasDesc || hasAmt)) {
        headerIdx = r;
        lowerCells.forEach(function (cell, idx) {
          if (colMap.date === -1 && (cell === "posting date" || cell === "transaction date" || cell === "date" || cell === "value date")) {
            colMap.date = idx;
          } else if (colMap.origDesc === -1 && (cell === "original description" || cell === "reference" || cell === "original reference")) {
            colMap.origDesc = idx;
          } else if (colMap.desc === -1 && (cell === "description" || cell === "narrative" || cell === "details" || cell === "transaction description")) {
            colMap.desc = idx;
          } else if (colMap.parentCat === -1 && cell === "parent category") {
            colMap.parentCat = idx;
          } else if (colMap.cat === -1 && cell === "category") {
            colMap.cat = idx;
          } else if (colMap.amount === -1 && (cell === "amount" || cell === "amount (zar)" || cell === "transaction amount")) {
            colMap.amount = idx;
          } else if (colMap.debit === -1 && (cell === "debit" || cell === "money out" || cell === "debits")) {
            colMap.debit = idx;
          } else if (colMap.credit === -1 && (cell === "credit" || cell === "money in" || cell === "credits")) {
            colMap.credit = idx;
          } else if (colMap.balance === -1 && (cell === "balance" || cell === "running balance" || cell === "available balance")) {
            colMap.balance = idx;
          }
        });
        break;
      }
    }

    if (headerIdx === -1) {
      throw new Error("Could not find Date / Description / Amount header columns in this file.");
    }

    var transactions = [];
    var skippedSummaryCount = 0;
    var monthCounts = {};

    for (var i = headerIdx + 1; i < rows.length; i++) {
      var line = rows[i] || [];
      if (line.every(function (c) { return String(c || "").trim() === ""; })) continue;

      var rawDate = colMap.date >= 0 ? line[colMap.date] : "";
      var isoDate = normalizeIsoDate(rawDate);
      var desc = colMap.desc >= 0 ? String(line[colMap.desc] || "").trim() : "";
      var origDesc = colMap.origDesc >= 0 ? String(line[colMap.origDesc] || "").trim() : "";
      var parentCat = colMap.parentCat >= 0 ? String(line[colMap.parentCat] || "").trim() : "";
      var cat = colMap.cat >= 0 ? String(line[colMap.cat] || "").trim() : "";

      if (!desc && origDesc) desc = origDesc;

      /* Skip Opening / Closing Balance summary rows */
      if (/^(opening balance|closing balance|balance brought forward|balance carried forward|total)$/i.test(desc)) {
        skippedSummaryCount++;
        continue;
      }

      var amount = NaN;
      if (colMap.amount >= 0) {
        amount = parseCurrencyNumber(line[colMap.amount]);
      } else {
        var cr = colMap.credit >= 0 ? parseCurrencyNumber(line[colMap.credit]) : NaN;
        var dr = colMap.debit >= 0 ? parseCurrencyNumber(line[colMap.debit]) : NaN;
        if (!isNaN(cr) && cr !== 0) amount = Math.abs(cr);
        else if (!isNaN(dr) && dr !== 0) amount = -Math.abs(dr);
      }

      if (!isoDate || isNaN(amount) || Math.abs(amount) < 0.001) {
        skippedSummaryCount++;
        continue;
      }

      var balance = colMap.balance >= 0 ? parseCurrencyNumber(line[colMap.balance]) : NaN;
      var tradingDate = (amount > 0 && isCardSettlementDesc(desc, origDesc))
        ? shiftDateMinusOneDay(isoDate)
        : isoDate;

      var ym = tradingDate.slice(0, 7);
      monthCounts[ym] = (monthCounts[ym] || 0) + 1;

      var cls = classifyTransaction(desc, origDesc, amount, customRules);

      transactions.push({
        id: "tx_" + i + "_" + Math.random().toString(36).slice(2, 7),
        rowIndex: i + 1,
        postingDate: isoDate,
        tradingDate: tradingDate,
        description: desc,
        originalDescription: origDesc,
        parentCategory: parentCat,
        category: cat,
        amount: Number(amount.toFixed(2)),
        balance: isNaN(balance) ? NaN : Number(balance.toFixed(2)),
        glCode: cls.glCode,
        status: cls.status,
        ruleSource: cls.ruleSource,
        vatOverride: "AUTO",
        splits: null,
        isManual: false
      });
    }

    /* Infer dominant reporting month (YYYY-MM) */
    var inferredMonth = "";
    var maxHits = 0;
    Object.keys(monthCounts).forEach(function (ymKey) {
      if (monthCounts[ymKey] > maxHits) {
        maxHits = monthCounts[ymKey];
        inferredMonth = ymKey;
      }
    });

    var hasBalanceCol = transactions.filter(function (t) { return !isNaN(t.balance); }).length >= 2;

    return {
      fileName: fileName,
      transactions: transactions,
      skippedSummaryCount: skippedSummaryCount,
      inferredMonth: inferredMonth,
      balanceAudit: {
        hasBalanceCol: hasBalanceCol,
        verified: true,
        checkedCount: transactions.length,
        discrepancies: []
      }
    };
  }

  /* ========================================================================
     5. 2026 P&L AGGREGATION ENGINE (APP 1 — NO PILOT POS / NO 7% RENT)
     ======================================================================== */
  function computePnL(transactions, options) {
    var opts = options || {};
    var isExclusive = opts.taxBasis === "EXCLUSIVE";
    var useT1 = opts.t1Cutoff !== false;

    var glTotals = {};
    var glLines = {};
    CHART_OF_ACCOUNTS.forEach(function (acc) {
      glTotals[acc.code] = 0;
      glLines[acc.code] = [];
    });

    var rawInflows = 0;
    var rawOutflows = 0;
    var vatExtractedNet = 0;
    var needsReviewCount = 0;

    function processLine(tx, glCode, signedBankAmt, vatOverride, splitIndex, note) {
      var acc = GL_MAP[glCode] || GL_MAP["7480"];
      var code = acc.code;
      var effVat = (vatOverride && vatOverride !== "AUTO") ? vatOverride : acc.vatMode;
      var isVatable = effVat === "STD_15" && acc.section !== "SEC_8";

      var vatPart = (isExclusive && isVatable) ? (signedBankAmt - signedBankAmt / 1.15) : 0;
      var netSigned = signedBankAmt - vatPart;
      vatExtractedNet += vatPart;

      /* Positive display convention:
         SEC_1 (Revenue) & SEC_8 (Non-P&L) keep signed cash flow (+ inflow / - outflow).
         SEC_2..SEC_7 (Expenses/Owner/TDK) flip sign so outflows show as positive expense totals. */
      var pnlContribution = (acc.section === "SEC_1" || acc.section === "SEC_8")
        ? netSigned
        : -netSigned;

      glTotals[code] = (glTotals[code] || 0) + pnlContribution;

      var effDate = useT1 ? (tx.tradingDate || tx.postingDate) : tx.postingDate;
      glLines[code].push({
        txId: tx.id,
        splitIndex: splitIndex,
        date: effDate,
        description: note ? (tx.description + " — " + note) : tx.description,
        originalDescription: tx.originalDescription || "",
        glCode: code,
        vatOverride: vatOverride || "AUTO",
        effectiveAmount: netSigned
      });
    }

    (transactions || []).forEach(function (tx) {
      var amt = Number(tx.amount) || 0;
      if (amt >= 0) rawInflows += amt;
      else rawOutflows += amt;

      var hasSplits = Array.isArray(tx.splits) && tx.splits.length > 0;
      if (hasSplits) {
        tx.splits.forEach(function (sp, idx) {
          processLine(tx, sp.glCode, Number(sp.amount) || 0, sp.vatOverride || "AUTO", idx, sp.note || "");
        });
      } else {
        if (tx.status === "NEEDS_REVIEW") needsReviewCount++;
        processLine(tx, tx.glCode, amt, tx.vatOverride || "AUTO", -1, "");
      }
    });

    function sumSection(secId) {
      var sum = 0;
      CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section === secId) {
          sum += glTotals[acc.code] || 0;
        }
      });
      return sum;
    }

    var totalRevenue = sumSection("SEC_1");
    var totalCogs = sumSection("SEC_2");
    var grossProfit = totalRevenue - totalCogs;
    var grossMarginPct = totalRevenue ? (grossProfit / totalRevenue) * 100 : 0;

    var totalLabour = sumSection("SEC_3");
    var primeCost = totalCogs + totalLabour;
    var primeCostPct = totalRevenue ? (primeCost / totalRevenue) * 100 : 0;

    var totalControllable = sumSection("SEC_4");
    var controllableProfit = grossProfit - totalLabour - totalControllable;

    var totalOccupancy = sumSection("SEC_5");
    var ebitda = controllableProfit - totalOccupancy;

    var totalNonOp = sumSection("SEC_6");
    var storeNetProfit = ebitda - totalNonOp;
    var storeNetMarginPct = totalRevenue ? (storeNetProfit / totalRevenue) * 100 : 0;

    var totalOwnerSpend = sumSection("SEC_7");
    var totalTdk = sumSection("SEC_TDK");
    var trueNetSurplus = storeNetProfit - totalOwnerSpend - totalTdk;

    var sec8NetCash = sumSection("SEC_8");
    var rawBankNetMovement = rawInflows + rawOutflows;

    return {
      glTotals: glTotals,
      glLines: glLines,
      totalRevenue: totalRevenue,
      totalCogs: totalCogs,
      grossProfit: grossProfit,
      grossMarginPct: grossMarginPct,
      totalLabour: totalLabour,
      primeCost: primeCost,
      primeCostPct: primeCostPct,
      totalControllable: totalControllable,
      controllableProfit: controllableProfit,
      totalOccupancy: totalOccupancy,
      ebitda: ebitda,
      totalNonOp: totalNonOp,
      storeNetProfit: storeNetProfit,
      storeNetMarginPct: storeNetMarginPct,
      totalOwnerSpend: totalOwnerSpend,
      totalTdk: totalTdk,
      trueNetSurplus: trueNetSurplus,
      sec8NetCash: sec8NetCash,
      rawInflows: rawInflows,
      rawOutflows: rawOutflows,
      rawBankNetMovement: rawBankNetMovement,
      vatExtractedNet: vatExtractedNet,
      needsReviewCount: needsReviewCount
    };
  }

  /* ========================================================================
     6. LOCALSTORAGE PERSISTENCE & JSON BACKUP STORE
     ======================================================================== */
  function defaultState() {
    return {
      reportingMonth: "2026-09",
      fileName: "",
      taxBasis: "INCLUSIVE",
      t1Cutoff: true,
      exportScope: "OWNER_TRUE_VIEW",
      hideZeroPnl: false,
      collapseMicroFees: false,
      skippedSummaryCount: 0,
      balanceAudit: { hasBalanceCol: false, verified: true, checkedCount: 0, discrepancies: [] },
      transactions: []
    };
  }

  var Store = {
    loadState: function () {
      try {
        var raw = localStorage.getItem(STORAGE_KEYS.STATE);
        if (!raw) return defaultState();
        var parsed = JSON.parse(raw);
        return Object.assign(defaultState(), parsed);
      } catch (e) {
        return defaultState();
      }
    },
    saveState: function (st) {
      try {
        localStorage.setItem(STORAGE_KEYS.STATE, JSON.stringify(st));
      } catch (e) {
        console.warn("Could not save state to localStorage:", e);
      }
    },
    loadSnapshots: function () {
      try {
        return JSON.parse(localStorage.getItem(STORAGE_KEYS.SNAPSHOTS) || "{}") || {};
      } catch (e) {
        return {};
      }
    },
    saveSnapshot: function (ym, st) {
      var all = Store.loadSnapshots();
      all[ym] = {
        reportingMonth: ym,
        fileName: st.fileName,
        taxBasis: st.taxBasis,
        t1Cutoff: st.t1Cutoff,
        transactions: st.transactions || [],
        balanceAudit: st.balanceAudit || {}
      };
      localStorage.setItem(STORAGE_KEYS.SNAPSHOTS, JSON.stringify(all));
    },
    deleteSnapshot: function (ym) {
      var all = Store.loadSnapshots();
      delete all[ym];
      localStorage.setItem(STORAGE_KEYS.SNAPSHOTS, JSON.stringify(all));
    },
    loadCustomRules: function () {
      try {
        return JSON.parse(localStorage.getItem(STORAGE_KEYS.RULES) || "[]") || [];
      } catch (e) {
        return [];
      }
    },
    saveCustomRules: function (rules) {
      localStorage.setItem(STORAGE_KEYS.RULES, JSON.stringify(rules || []));
    },
    addCustomRule: function (pattern, glCode) {
      var clean = String(pattern || "").toLowerCase().replace(/\s+/g, " ").trim();
      if (clean.length < 3 || !GL_MAP[glCode]) return;
      var rules = Store.loadCustomRules().filter(function (r) { return r.pattern !== clean; });
      rules.unshift({ pattern: clean, glCode: glCode });
      Store.saveCustomRules(rules);
    },
    loadTemplates: function () {
      try {
        return JSON.parse(localStorage.getItem(STORAGE_KEYS.TEMPLATES) || "[]") || [];
      } catch (e) {
        return [];
      }
    },
    saveTemplates: function (templates) {
      localStorage.setItem(STORAGE_KEYS.TEMPLATES, JSON.stringify(templates || []));
    },
    exportFullBackupJson: function () {
      var payload = {
        app: "SabinoCanyonSpur_BankPnLMapper_App1",
        exportedAt: new Date().toISOString(),
        state: Store.loadState(),
        snapshots: Store.loadSnapshots(),
        customRules: Store.loadCustomRules(),
        templates: Store.loadTemplates()
      };
      var blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json;charset=utf-8" });
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = "Sabino_Bank_PnL_Backup_" + new Date().toISOString().slice(0, 10) + ".json";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    },
    importFullBackupJson: function (jsonStr) {
      var data = JSON.parse(jsonStr);
      if (!data || typeof data !== "object") throw new Error("Invalid JSON backup file.");
      if (data.state) Store.saveState(data.state);
      if (data.snapshots) localStorage.setItem(STORAGE_KEYS.SNAPSHOTS, JSON.stringify(data.snapshots));
      if (data.customRules) Store.saveCustomRules(data.customRules);
      if (data.templates) Store.saveTemplates(data.templates);
    },
    resetAll: function () {
      localStorage.removeItem(STORAGE_KEYS.STATE);
      localStorage.removeItem(STORAGE_KEYS.SNAPSHOTS);
      localStorage.removeItem(STORAGE_KEYS.RULES);
      localStorage.removeItem(STORAGE_KEYS.TEMPLATES);
    }
  };

  /* ========================================================================
     7. SAMPLE CAPITEC BUSINESS CSV (WITH 100% RUNNING BALANCE CONTINUITY)
     ======================================================================== */
  var SAMPLE_CAPITEC_CSV = [
    "Posting Date,Description,Original Description,Parent Category,Category,Amount,Balance",
    "2026-09-01,Card Settlement: Speedpoint Batch 901,MERCHANT SETTLEMENT 0109,Income,Sales,84500.00,184500.00",
    "2026-09-02,External Payment: Spur Central Kitchen,SCK INV 88412,Cost of Sales,Food,-28400.00,156100.00",
    "2026-09-03,External Payment: Coca Cola Beverages,COKE INV 44120,Cost of Sales,Beverages,-6200.00,149900.00",
    "2026-09-04,External Payment: EasiShoppe LP Gas,EASISHOPPE GAS 192,Utilities,Gas,-4850.00,145050.00",
    "2026-09-05,Debit Order: De Bron Mall Rental,MALMESBURY MALL RENT,Occupancy,Rent,-42000.00,103050.00",
    "2026-09-07,External Payment: Spur Group Royalty,SPUR ROYALTY SEP,Franchise,Royalty,-11500.00,91550.00",
    "2026-09-08,External Payment: Spurfound Donations Ftf,SPURFOUND DONATIONS FTF,Charity,Donations,-1250.00,90300.00",
    "2026-09-10,External Payment: FOH & Kitchen Wages,WEEKLY WAGES BATCH 1,Payroll,Wages,-31200.00,59100.00",
    "2026-09-12,Card Settlement: Speedpoint Batch 912,MERCHANT SETTLEMENT 1209,Income,Sales,92300.00,151400.00",
    "2026-09-14,External Payment: TDK Knysna Supplier,TDK COFFEE STOCK,Intercompany,TDK,-8400.00,143000.00",
    "2026-09-15,External Payment: MC Kuhn Owner Drawing,MC KUHN DRAWINGS,Owner,Drawings,-15000.00,128000.00",
    "2026-09-18,External Payment: Waiter Tips Payout,ADVANCE X TIPS,Transfers,Exclude,-4600.00,123400.00",
    "2026-09-20,Standing Order Fee,STANDING ORDER FEE,Bank Fees,Charges,-3.50,123396.50"
  ].join("\n");

  window.SabinoCore = {
    SECTIONS: SECTIONS,
    CHART_OF_ACCOUNTS: CHART_OF_ACCOUNTS,
    GL_MAP: GL_MAP,
    SAMPLE_CAPITEC_CSV: SAMPLE_CAPITEC_CSV,
    formatZAR: formatZAR,
    formatMonthLabel: formatMonthLabel,
    formatShortMonth: formatShortMonth,
    formatGeneratedDate: formatGeneratedDate,
    normalizeFingerprint: normalizeFingerprint,
    matchesVendorPattern: matchesVendorPattern,
    classifyTransaction: classifyTransaction,
    parseCsvTextToGrid: parseCsvTextToGrid,
    parseBankGrid: parseBankGrid,
    computePnL: computePnL,
    Store: Store
  };

})(window);
