/* ==========================================================================
   SABINO CANYON SPUR — 2026 BANK STATEMENT P&L MAPPER
   Stage 2: core-data.js (Chart of Accounts, Bank Parser, Rules, P&L Engine)
   ========================================================================== */

(function (window) {
  "use strict";

  var STORAGE_PREFIX = "sabino_bank_pnl_v1_";
  var KEYS = {
    STATE: STORAGE_PREFIX + "state",
    RULES: STORAGE_PREFIX + "rules",
    TEMPLATES: STORAGE_PREFIX + "templates",
    SNAPSHOTS: STORAGE_PREFIX + "snapshots",
    MOM_OVERRIDES: STORAGE_PREFIX + "mom_overrides"
  };

  /* ========================================================================
     1. FULL 2026 SPUR USAR + OWNER + TDK + RECONCILIATION CHART OF ACCOUNTS
     ======================================================================== */
  var SECTIONS = [
    { id: "SEC_1", codeRange: "4000–4999", title: "Revenue", type: "REVENUE", exportable: true },
    { id: "SEC_2", codeRange: "5000–5999", title: "Cost of Sales / COGS", type: "EXPENSE", exportable: true },
    { id: "SEC_3", codeRange: "6000–6999", title: "Labour & People Costs", type: "EXPENSE", exportable: true },
    { id: "SEC_4", codeRange: "7000–7999", title: "Controllable Operating Expenses", type: "EXPENSE", exportable: true },
    { id: "SEC_5", codeRange: "8000–8499", title: "Occupancy & Fixed Overheads", type: "EXPENSE", exportable: true },
    { id: "SEC_6", codeRange: "8500–8999", title: "Non-Operating & Finance Costs", type: "EXPENSE", exportable: true },
    { id: "SEC_7", codeRange: "9000–9499", title: "Owner & Personal Expenditure", type: "OWNER", exportable: "OWNER_ONLY" },
    { id: "SEC_TDK", codeRange: "TDK", title: "TDK", type: "TDK", exportable: "OWNER_ONLY" },
    { id: "SEC_8", codeRange: "NON-PNL", title: "Balance Sheet & Excluded Items (In-App Reconciliation Only)", type: "RECON", exportable: false }
  ];

  var CHART_OF_ACCOUNTS = [
    /* SECTION 1: REVENUE (4000-4999) */
    { code: "4010", name: "Food & Beverage Sales (POS / Card Settlements)", section: "SEC_1", vatMode: "STD_15", keywords: "Capitec Card Machine Sales, PosSettle, Speedpoint, Yoco, Ikokha" },
    { code: "4020", name: "Cash Sales & Banking", section: "SEC_1", vatMode: "STD_15", keywords: "Cash Deposit, Branch Cash Deposit, Safe Drop, ATM Cash Dep" },
    { code: "4030", name: "Delivery App Sales (Mr D / Uber Eats)", section: "SEC_1", vatMode: "STD_15", keywords: "Mr D Food, Uber Eats, Bolt Food, Takealot Delivery" },
    { code: "4040", name: "Promotions, Vouchers & Discounts Redeemed", section: "SEC_1", vatMode: "STD_15", keywords: "Voucher Settlement, WiCode, Zapper, SnapScan Promo" },
    { code: "4090", name: "Sundry Other Income", section: "SEC_1", vatMode: "STD_15", keywords: "Interest Received, Supplier Rebate, Scrap Oil Income" },

    /* SECTION 2: COST OF SALES / COGS (5000-5999) */
    { code: "5010", name: "Cost of Sales – Food (Proteins, Dry & Groceries)", section: "SEC_2", vatMode: "STD_15", keywords: "De Zwartland Market, Spur Central Kitchen, Bidfood, Sysco, Karan Beef, Brito, Chipkins, Catercorp" },
    { code: "5020", name: "Fresh Produce, Fruit & Veg", section: "SEC_2", vatMode: "ZERO_EXEMPT", keywords: "Food Lovers, Freshmark, Fruit & Veg, Farm Fresh, Boland Produce" },
    { code: "5030", name: "Beverages, Coffee & Bar Stock", section: "SEC_2", vatMode: "STD_15", keywords: "ABI, Coca-Cola, SAB, Distell, Heineken, Ciro Coffee, Sir Fruit, Bos Ice Tea" },
    { code: "5040", name: "Takeaway Packaging & Consumables", section: "SEC_2", vatMode: "STD_15", keywords: "Huhtamaki, Mpact, Packit, Polyfoam, Takeaway Boxes, Serviettes" },
    { code: "5050", name: "Stock Variances & Wastage", section: "SEC_2", vatMode: "STD_15", keywords: "Stock Adjustment, Spoilage, Wastage Write-Off" },

    /* SECTION 3: LABOUR & PEOPLE COSTS (6000-6999) */
    { code: "6010", name: "Management Salaries", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Manager Salary, GM Salary, Management Payroll" },
    { code: "6020", name: "FOH & BOH Wages & Payroll Batch", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Wages, Staff Payroll, Salary Batch, Kitchen Wages, Waiter Basic" },
    { code: "6030", name: "Casual & Overtime Wages", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Casual Wages, Overtime, Relief Staff" },
    { code: "6040", name: "Operator / Admin & Management Retainer", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Legacy Hospitality, Admin Retainer, Management Fee, Bookkeeping Retainer" },
    { code: "6050", name: "Staff Bonuses & Shift Incentives", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Staff Bonus, Shift Incentive, Attendance Bonus" },
    { code: "6110", name: "Statutory Payroll Levies – UIF & SDL", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "SARS EMP201, UIF, SDL, PAYE, Compensation Commissioner, COIDA" },
    { code: "6120", name: "Bargaining Council / MIBCO / Pension & Medical Contributions", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Bargaining Council, MIBCO, Hospitality Council, Provident Fund" },
    { code: "6210", name: "Staff Meals & Refreshments", section: "SEC_3", vatMode: "STD_15", keywords: "Staff Meals, Kitchen Rations, Staff Coffee" },
    { code: "6220", name: "Staff Transport & Night-Shift Taxis", section: "SEC_3", vatMode: "ZERO_EXEMPT", keywords: "Staff Taxi, Night Shift Transport, Uber Staff" },
    { code: "6230", name: "Staff Uniforms & Kitchen PPE", section: "SEC_3", vatMode: "STD_15", keywords: "Spur Uniforms, Chef Jackets, Aprons, Safety Shoes, PPE" },
    { code: "6240", name: "Staff Training, LMS & First Aid", section: "SEC_3", vatMode: "STD_15", keywords: "Staff Training, First Aid, Health & Safety Training, Spur LMS" },

    /* SECTION 4: CONTROLLABLE OPERATING EXPENSES (7000-7999) */
    { code: "7010", name: "Spur Franchise Royalty Fees", section: "SEC_4", vatMode: "STD_15", keywords: "Spur Group Royalty, Spur Corp Royalty, Franchise Fee" },
    { code: "7020", name: "Spur National Marketing Fund", section: "SEC_4", vatMode: "STD_15", keywords: "Spur Marketing Fund, National Marketing, Spur Ad Fund" },
    { code: "7030", name: "Local Store Marketing (LSM), Radio & Sponsorships", section: "SEC_4", vatMode: "STD_15", keywords: "LSM, Local Marketing, School Sponsorship, Facebook Ads, Meta Ads, Flyer Print" },
    { code: "7040", name: "Kids' Entertainment & Table Decor", section: "SEC_4", vatMode: "STD_15", keywords: "Kids Balloons, Crayons, Play Canyon, Table Decor, Birthday Packs" },
    { code: "7110", name: "Speedpoint / Merchant Card Commission", section: "SEC_4", vatMode: "STD_15", keywords: "Merchant Commission, Card Fee, Pos Commission, Acquiring Fee" },
    { code: "7120", name: "Delivery App Commissions", section: "SEC_4", vatMode: "STD_15", keywords: "Mr D Commission, Uber Eats Fee, Delivery Commission" },
    { code: "7210", name: "Electricity & Municipal Power", section: "SEC_4", vatMode: "STD_15", keywords: "Eskom, Swartland Municipality Elec, City of Cape Town Elec, Prepaid Electricity" },
    { code: "7220", name: "LP Gas", section: "SEC_4", vatMode: "STD_15", keywords: "EasiShoppe, Easigas, Afrox, LP Gas, Bulk Gas" },
    { code: "7230", name: "Water, Sewerage & Refuse Removal", section: "SEC_4", vatMode: "STD_15", keywords: "Water Levy, Sewerage, Refuse Removal, Waste Management, Interwaste" },
    { code: "7240", name: "Security, Armed Response & Pest Control", section: "SEC_4", vatMode: "STD_15", keywords: "ADT, Fidelity, Armed Response, Rentokil, Flick Pest, Pest Control" },
    { code: "7310", name: "Kitchen & Refrigeration Repairs & Maintenance", section: "SEC_4", vatMode: "STD_15", keywords: "Fridge Repair, Cold Room, Extractor Canopy, Vulcan, Grill Repair, Refrigeration" },
    { code: "7320", name: "Building, Play Area & General Maintenance", section: "SEC_4", vatMode: "STD_15", keywords: "Plumbing, Electrical Repair, Handyman, Paint, Play Area Maintenance" },
    { code: "7330", name: "Cutlery, Crockery, Glassware & Smallwares", section: "SEC_4", vatMode: "STD_15", keywords: "Core Catering, Continental China, Glassware, Steak Knives, Smallwares" },
    { code: "7340", name: "Cleaning Chemicals & Hygiene", section: "SEC_4", vatMode: "STD_15", keywords: "Ecolab, Diversey, Bidvest Steiner, Hygiene, Dishwash Chemical, Sanitiser" },
    { code: "7410", name: "POS Software, Cloud, IT & Hosting", section: "SEC_4", vatMode: "STD_15", keywords: "Pilot Spu152, Pilot Software, Xneelo, Microsoft 365, Google Workspace, POS Support" },
    { code: "7420", name: "Telephone, Fibre & Wi-Fi", section: "SEC_4", vatMode: "STD_15", keywords: "Telkom, Vox, Vodacom, MTN, Afrihost, Fibre, Wi-Fi" },
    { code: "7430", name: "Printing, Stationery & Till Rolls", section: "SEC_4", vatMode: "STD_15", keywords: "Waltons, Thermal Rolls, Till Rolls, Stationery, Ink Cartridges" },
    { code: "7440", name: "Accounting, Bookkeeping & Payroll Fees", section: "SEC_4", vatMode: "STD_15", keywords: "Accountant, Auditors, Sage Payroll, SimplePay, Zoho Books, CIPC" },
    { code: "7450", name: "Legal, Licenses & Compliance Certificates", section: "SEC_4", vatMode: "STD_15", keywords: "Liquor Board, Liquor License, SAMRO, SAMPRA, Health Certificate, Fire Certificate" },
    { code: "7460", name: "Bank Account Charges & Cash Handling", section: "SEC_4", vatMode: "STD_15", keywords: "Standing Order Fee, External Payment Fee, Monthly Account Fee, Cash Deposit Fee, Service Fee" },
    { code: "7470", name: "Delivery / Store Vehicle Lease & Fuel", section: "SEC_4", vatMode: "STD_15", keywords: "Engen, Shell, BP, Astron, Caltex, Store Bakkie, Vehicle Lease" },
    { code: "7480", name: "Sundry & Unverified Vendor Payments", section: "SEC_4", vatMode: "STD_15", keywords: "Unclassified, Sundry Expense, Miscellaneous" },
    { code: "7490", name: "Donations & Charity – Spur Foundation / Full Tummy Fund", section: "SEC_4", vatMode: "ZERO_EXEMPT", keywords: "Spurfound Donations Ftf, Spur Foundation, Full Tummy Fund, Charity Donation" },

    /* SECTION 5: OCCUPANCY & FIXED OVERHEADS (8000-8499) */
    { code: "8010", name: "Base Store Rental", section: "SEC_5", vatMode: "STD_15", keywords: "Base Rent, Store Rental, Lease Rental, Landlord Rent" },
    { code: "8020", name: "Turnover Rent & Centre Operating Costs", section: "SEC_5", vatMode: "STD_15", keywords: "TO Rent, Turnover Rent, Centre Levy, Operating Costs" },
    { code: "8030", name: "Rates, Taxes & CID Levies", section: "SEC_5", vatMode: "ZERO_EXEMPT", keywords: "Municipal Rates, Property Rates, CID Levy, Assessment Rates" },
    { code: "8040", name: "Commercial & Group Risk Insurance", section: "SEC_5", vatMode: "STD_15", keywords: "Santam, Hollard, Old Mutual Insure, Business Insurance, Glass Insurance" },
    { code: "8050", name: "Equipment Rental & Operating Leases", section: "SEC_5", vatMode: "STD_15", keywords: "Dishwasher Rental, Coffee Machine Lease, Ice Machine Rental, Speedpoint Rental" },

    /* SECTION 6: NON-OPERATING & FINANCE COSTS (8500-8999) */
    { code: "8510", name: "Interest Paid & Bank Overdraft Finance", section: "SEC_6", vatMode: "ZERO_EXEMPT", keywords: "Interest Paid, Overdraft Interest, Debit Interest, Finance Charge" },
    { code: "8520", name: "Depreciation & Amortization", section: "SEC_6", vatMode: "ZERO_EXEMPT", keywords: "Depreciation, Amortization, Asset Write-Down" },
    { code: "8590", name: "Abnormal / Once-Off Non-Operating Items", section: "SEC_6", vatMode: "STD_15", keywords: "Insurance Excess, Once-Off Settlement, Legal Settlement" },

    /* SECTION 7: OWNER & PERSONAL EXPENDITURE (9000-9499 — TRUE OWNER VIEW) */
    { code: "9010", name: "Owner Drawings & Personal Savings Transfers", section: "SEC_7", vatMode: "ZERO_EXEMPT", keywords: "Recurring Payment to 1054709947, Sav, Owner Drawings, Personal Transfer, MC Kuhn" },
    { code: "9020", name: "Personal Groceries, Household & Family Expenses", section: "SEC_7", vatMode: "ZERO_EXEMPT", keywords: "Checkers Sixty60, Woolworths Food, Pick n Pay, School Fees, Household" },
    { code: "9030", name: "Personal Vehicle, Fuel & Private Insurance", section: "SEC_7", vatMode: "ZERO_EXEMPT", keywords: "Personal Car, WesBank Private, Discovery Insure, Private Fuel" },
    { code: "9040", name: "Personal Medical, Fitness & Lifestyle", section: "SEC_7", vatMode: "ZERO_EXEMPT", keywords: "Discovery Health, Planet Fitness, Virgin Active, Pharmacy, Doctor" },
    { code: "9050", name: "Personal Travel, Dining & Retail Spend", section: "SEC_7", vatMode: "ZERO_EXEMPT", keywords: "LekkeSlaap, Takealot, Restaurants, Wine Farm, Clothing" },
    { code: "9090", name: "Sundry Owner / Non-Business Expenditure", section: "SEC_7", vatMode: "ZERO_EXEMPT", keywords: "Personal Sundry, Private Expense" },

    /* SECTION TDK: DEDICATED KNYSNA / TDK CATEGORY */
    { code: "TDK", name: "TDK (Knysna / TDK Entries)", section: "SEC_TDK", vatMode: "ZERO_EXEMPT", keywords: "TDK, Knysna, The Rex Ext TDK" },

    /* SECTION 8: BALANCE SHEET & EXCLUDED ITEMS (IN-APP RECONCILIATION ONLY) */
    { code: "BS-VAT", name: "VAT Control Account – SARS Settlement", section: "SEC_8", vatMode: "ZERO_EXEMPT", keywords: "SARS VAT201, VAT Payment, VAT Refund" },
    { code: "BS-CAP", name: "Business Loan Principal & Capital Equipment (CapEx)", section: "SEC_8", vatMode: "ZERO_EXEMPT", keywords: "Loan Repayment, CapEx, Kitchen Equipment Purchase, Asset Purchase" },
    { code: "EXCLUDE", name: "Exclude from P&L (Waiter Tips / Advance X, Inter-Account Transfers)", section: "SEC_8", vatMode: "ZERO_EXEMPT", keywords: "Advance X, Waiter Tips, Tip Payout, Inter-Account Transfer, Contra" }
  ];

  var GL_MAP = {};
  CHART_OF_ACCOUNTS.forEach(function (item) {
    GL_MAP[item.code] = item;
  });

  /* ========================================================================
     2. STRICT BANK-FEE & TDK PRECEDENCE + DEFAULT SA / CAPITEC RULES
     ======================================================================== */
  var BANK_FEE_PATTERNS = [
    /^standing order fee$/i,
    /^external payment fee$/i,
    /^monthly account fee$/i,
    /^cash deposit fee$/i,
    /^notification fee$/i,
    /^debit order fee$/i,
    /^service fee$/i,
    /^admin fee$/i,
    /bank charges/i
  ];

  var TDK_PRIORITY_PATTERN = /(knysna|\btdk\b)/i;

  var DEFAULT_VENDOR_RULES = [
    /* TDK / Knysna */
    { pattern: "knysna", glCode: "TDK", source: "TDK Rule" },
    { pattern: "tdk", glCode: "TDK", source: "TDK Rule" },

    /* Revenue */
    { pattern: "capitec card machine sales", glCode: "4010", source: "Built-in" },
    { pattern: "possettle", glCode: "4010", source: "Built-in" },
    { pattern: "cash deposit", glCode: "4020", source: "Built-in" },
    { pattern: "mr d food", glCode: "4030", source: "Built-in" },
    { pattern: "uber eats", glCode: "4030", source: "Built-in" },

    /* COGS */
    { pattern: "de zwartland market", glCode: "5010", source: "Built-in" },
    { pattern: "spur central", glCode: "5010", source: "Built-in" },
    { pattern: "bidfood", glCode: "5010", source: "Built-in" },
    { pattern: "karan beef", glCode: "5010", source: "Built-in" },
    { pattern: "food lovers", glCode: "5020", source: "Built-in" },
    { pattern: "freshmark", glCode: "5020", source: "Built-in" },
    { pattern: "coca-cola", glCode: "5030", source: "Built-in" },
    { pattern: "abi bottling", glCode: "5030", source: "Built-in" },
    { pattern: "sab miller", glCode: "5030", source: "Built-in" },
    { pattern: "distell", glCode: "5030", source: "Built-in" },
    { pattern: "huhtamaki", glCode: "5040", source: "Built-in" },
    { pattern: "mpact", glCode: "5040", source: "Built-in" },

    /* Labour */
    { pattern: "management sal", glCode: "6010", source: "Built-in" },
    { pattern: "staff wages", glCode: "6020", source: "Built-in" },
    { pattern: "payroll batch", glCode: "6020", source: "Built-in" },
    { pattern: "legacy hospitality", glCode: "6040", source: "Built-in" },
    { pattern: "sars emp201", glCode: "6110", source: "Built-in" },
    { pattern: "uif", glCode: "6110", source: "Built-in" },
    { pattern: "bargaining council", glCode: "6120", source: "Built-in" },

    /* Controllable Operating */
    { pattern: "spur group royalty", glCode: "7010", source: "Built-in" },
    { pattern: "spur corp royalty", glCode: "7010", source: "Built-in" },
    { pattern: "spur marketing", glCode: "7020", source: "Built-in" },
    { pattern: "eskom", glCode: "7210", source: "Built-in" },
    { pattern: "swartland mun", glCode: "7210", source: "Built-in" },
    { pattern: "easishoppe", glCode: "7220", source: "Built-in" },
    { pattern: "afrox", glCode: "7220", source: "Built-in" },
    { pattern: "rentokil", glCode: "7240", source: "Built-in" },
    { pattern: "adt security", glCode: "7240", source: "Built-in" },
    { pattern: "ecolab", glCode: "7340", source: "Built-in" },
    { pattern: "pilot spu152", glCode: "7410", source: "Built-in" },
    { pattern: "pilot", glCode: "7410", source: "Built-in" },
    { pattern: "telkom", glCode: "7420", source: "Built-in" },
    { pattern: "vox telecom", glCode: "7420", source: "Built-in" },
    { pattern: "spurfound donations ftf", glCode: "7490", source: "Built-in" },
    { pattern: "spur foundation", glCode: "7490", source: "Built-in" },
    { pattern: "full tummy fund", glCode: "7490", source: "Built-in" },

    /* Occupancy (Turnover Rent evaluated before general Rent) */
    { pattern: "to rent", glCode: "8020", source: "Built-in" },
    { pattern: "turnover rent", glCode: "8020", source: "Built-in" },
    { pattern: "store rental", glCode: "8010", source: "Built-in" },
    { pattern: "base rent", glCode: "8010", source: "Built-in" },
    { pattern: "santam", glCode: "8040", source: "Built-in" },

    /* Finance */
    { pattern: "interest paid", glCode: "8510", source: "Built-in" },
    { pattern: "overdraft interest", glCode: "8510", source: "Built-in" },

    /* Owner & Personal (9010-9090) */
    { pattern: "1054709947", glCode: "9010", source: "Built-in" },
    { pattern: "(sav)", glCode: "9010", source: "Built-in" },
    { pattern: "owner drawings", glCode: "9010", source: "Built-in" },
    { pattern: "checkers sixty60", glCode: "9020", source: "Built-in" },
    { pattern: "woolworths", glCode: "9020", source: "Built-in" },
    { pattern: "planet fitness", glCode: "9040", source: "Built-in" },
    { pattern: "discovery health", glCode: "9040", source: "Built-in" },
    { pattern: "lekkeslaap", glCode: "9050", source: "Built-in" },

    /* Balance Sheet & Exclusions */
    { pattern: "sars vat", glCode: "BS-VAT", source: "Built-in" },
    { pattern: "vat201", glCode: "BS-VAT", source: "Built-in" },
    { pattern: "advance x", glCode: "EXCLUDE", source: "Built-in" },
    { pattern: "waiter tips", glCode: "EXCLUDE", source: "Built-in" },
    { pattern: "daily group fran fee", glCode: "EXCLUDE", source: "Built-in" }
  ];

  /* ========================================================================
     3. BUILT-IN REALISTIC CAPITEC SAMPLE CSV
     ======================================================================== */
  var SAMPLE_CAPITEC_CSV = [
    "Nr,Account,Posting Date,Transaction Date,Description,Original Description,Parent Category,Category,Amount,Balance",
    "1,1054708812,2026/09/07,2026/09/07 02:05,Recurring Payment to 1054709947 (Sav),Sav,Miscellaneous,Digital Payments,-2500.00,-107249.00",
    "2,1054708812,2026/09/07,2026/09/07 02:05,Standing Order Fee,Standing Order Fee,Fees,Fees,-1.00,-107250.00",
    "3,1054708812,2026/09/07,2026/09/07 02:08,Debit Order: Pilot Spu152 260907,PILOT   SPU152      260907,Uncategorised,Uncategorised,-1633.00,-108883.00",
    "4,1054708812,2026/09/07,2026/09/07 02:08,External Payment Fee,External Payment Fee,Fees,Fees,-3.00,-108886.00",
    "5,1054708812,2026/09/07,2026/09/07 07:18,Capitec Card Machine Sales for 2026/09/06,CAPITEC  0709PosSettle 260906,Sales & Revenue,Card Machine Sales,63648.73,-45237.27",
    "6,1054708812,2026/09/07,2026/09/07 09:30,External Payment: De Zwartland market MEDEZWDZMSAB,De Zwartland market MEDEZWDZMSAB,Miscellaneous,Digital Payments,-42003.60,-87240.87",
    "7,1054708812,2026/09/07,2026/09/07 09:30,External Payment Fee,External Payment Fee,Fees,Fees,-2.00,-87242.87",
    "8,1054708812,2026/09/07,2026/09/07 09:32,External Payment: The Rex Ext TDK TO Rent 11559 TO Rent,The Rex Ext TDK TO Rent 11559 TO Rent,Household,Rent,-3345.12,-90587.99",
    "9,1054708812,2026/09/07,2026/09/07 09:32,External Payment Fee,External Payment Fee,Fees,Fees,-2.00,-90589.99",
    "10,1054708812,2026/09/07,2026/09/07 09:34,External Payment: Daily Group Fran Fee DKNYSN Fr Fee,Daily Group Fran Fee DKNYSN Fr Fee,Miscellaneous,Digital Payments,-7890.05,-98480.04",
    "11,1054708812,2026/09/08,2026/09/08 07:14,Capitec Card Machine Sales for 2026/09/07,CAPITEC  0809PosSettle 260907,Sales & Revenue,Card Machine Sales,58410.50,-40069.54",
    "12,1054708812,2026/09/09,2026/09/09 10:15,External Payment: EasiShoppe LP Gas Bulk Refill,EASISHOPPE GAS 260909,Utilities,Gas,-6840.00,-46909.54",
    "13,1054708812,2026/09/09,2026/09/09 10:15,External Payment Fee,External Payment Fee,Fees,Fees,-2.00,-46911.54",
    "14,1054708812,2026/09/10,2026/09/10 11:00,External Payment: Spur Corp Royalty & Marketing Aug,SPUR GROUP ROYALTY 260910,Business,Franchise,-28450.00,-75361.54",
    "15,1054708812,2026/09/11,2026/09/11 08:40,Debit Order: Eskom Direct Malmesbury,ESKOM DIRECT 260911,Utilities,Electricity,-18920.40,-94281.94",
    "16,1054708812,2026/09/12,2026/09/12 14:22,External Payment: Spurfound Donations Ftf Aug,SPURFOUND DONATIONS FTF,Charity,Donations,-1450.00,-95731.94",
    "17,1054708812,2026/09/14,2026/09/14 07:19,Capitec Card Machine Sales for 2026/09/13,CAPITEC  1409PosSettle 260913,Sales & Revenue,Card Machine Sales,112890.25,17158.31",
    "18,1054708812,2026/09/15,2026/09/15 12:05,External Payment: Staff Wages Fortnight 1,STAFF WAGES BATCH 01,Payroll,Wages,-34200.00,-17041.69",
    "19,1054708812,2026/09/15,2026/09/15 12:08,External Payment: Advance X Waiter Tips Payout,ADVANCE X WAITER TIPS,Payroll,Tips,-4850.00,-21891.69",
    "20,1054708812,2026/09/16,2026/09/16 09:45,External Payment: SARS EMP201 UIF & SDL,SARS EMP201 260916,Tax,Payroll Tax,-4120.00,-26011.69",
    "21,1054708812,2026/09/18,2026/09/18 16:30,Card Purchase: Checkers Sixty60 Brackenfell,CHECKERS SIXTY60 260918,Groceries,Personal,-1845.60,-27857.29",
    "22,1054708812,2026/09/20,2026/09/20 11:12,External Payment: Boland Cold Storage 88412,BOLAND COLD STORAGE 88412,Uncategorised,Uncategorised,-9650.00,-37507.29",
    "23,1054708812,2026/09/25,2026/09/25 10:00,External Payment: SARS VAT201 Settlement,SARS VAT201 260925,Tax,VAT,-14200.00,-51707.29",
    "24,1054708812,2026/09/28,2026/09/28 15:10,External Payment: Knysna Supplier Deposit Ref 901,KNYSNA SUPPLIER 901,Uncategorised,Uncategorised,-1290.00,-52997.29",
    "25,1054708812,2026/10/01,2026/10/01 07:15,Capitec Card Machine Sales for 2026/09/30,CAPITEC  0110PosSettle 260930,Sales & Revenue,Card Machine Sales,49820.00,-3177.29"
  ].join("\n");

  /* ========================================================================
     4. FORMATTING, DATE & INVOICE-STRIPPING FINGERPRINT HELPERS
     ======================================================================== */
  function formatZAR(val) {
    var num = Number(val) || 0;
    var isNeg = num < -0.004;
    var abs = Math.abs(num);
    var parts = abs.toFixed(2).split(".");
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    return (isNeg ? "-R " : "R ") + parts.join(".");
  }

  function formatMonthLabel(ym) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return ym || "Unknown Period";
    var months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    var parts = ym.split("-");
    var idx = parseInt(parts[1], 10) - 1;
    return (months[idx] || parts[1]) + " " + parts[0];
  }

  function formatShortMonth(ym) {
    if (!ym || !/^\d{4}-\d{2}$/.test(ym)) return ym || "";
    var months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    var parts = ym.split("-");
    var idx = parseInt(parts[1], 10) - 1;
    return (months[idx] || parts[1]) + " " + parts[0].slice(2);
  }

  function formatGeneratedDate() {
    var d = new Date();
    var months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    var day = String(d.getDate()).padStart(2, "0");
    return "Generated: " + day + " " + months[d.getMonth()] + " " + d.getFullYear();
  }

  function normalizeDateStr(raw) {
    if (!raw) return "";
    var s = String(raw).trim();
    var m1 = s.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (m1) {
      return m1[1] + "-" + String(m1[2]).padStart(2, "0") + "-" + String(m1[3]).padStart(2, "0");
    }
    var m2 = s.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
    if (m2) {
      return m2[3] + "-" + String(m2[2]).padStart(2, "0") + "-" + String(m2[1]).padStart(2, "0");
    }
    return s.slice(0, 10);
  }

  function extractCardTradingDate(desc, origDesc, fallbackPostingDate) {
    var combined = (desc || "") + " " + (origDesc || "");
    if (!/(card machine sales|possettle|speedpoint)/i.test(combined)) {
      return fallbackPostingDate;
    }
    var mFull = combined.match(/(\d{4})[\/\-](\d{2})[\/\-](\d{2})/);
    if (mFull) {
      return mFull[1] + "-" + mFull[2] + "-" + mFull[3];
    }
    var mShort = combined.match(/possettle\s+(\d{2})(\d{2})(\d{2})/i);
    if (mShort) {
      return "20" + mShort[1] + "-" + mShort[2] + "-" + mShort[3];
    }
    return fallbackPostingDate;
  }

  /* Smart Vendor Fingerprint: strips changing invoice numbers, dates, and batch refs */
  function normalizeFingerprint(desc, origDesc) {
    var d1 = String(desc || "").trim();
    var d2 = String(origDesc || "").trim();

    /* Preserve destination account number on recurring transfers (e.g. Recurring Payment to 1054709947) */
    var recMatch = (d1 + " " + d2).match(/recurring payment to\s+(\d{7,12})/i);
    if (recMatch) {
      return "recurring payment to " + recMatch[1];
    }

    var base = d1 || d2;
    if (d2 && d2.length >= 4 && !/^(sav|uncategorised|fees|digital payments|miscellaneous)$/i.test(d2)) {
      base = d2;
    }

    /* Strip trailing 6+ char uppercase reference codes on mixed-case lines (e.g. MEDEZWDZMSAB) */
    base = base.replace(/\s+[A-Z0-9]{6,}$/, "");

    var clean = base
      .toLowerCase()
      .replace(/^(external payment:|debit order:|recurring payment to|card purchase:|payment received:|immediate payment:|instant payment:|eft payment:|pos purchase:|online purchase:|scheduled payment:)\s*/i, "")
      .replace(/\b\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}\b/g, " ")
      .replace(/\b\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}\b/g, " ")
      .replace(/\b\d{6,8}\b/g, " ")
      .replace(/\b(?:ref|reference|inv|invoice|ord|order|po|acc|account|doc|stmt|statement|no|nr)[:.\-\s#]*[a-z0-9\-\/]+/gi, " ")
      .replace(/#[a-z0-9\-\/]+/gi, " ")
      .replace(/\s+/g, " ")
      .trim();

    /* Repeatedly strip trailing invoice/reference tokens containing digits (e.g. "88412", "inv-901", "spu152") */
    var stripped = clean.replace(/(?:\s+[-/#]?\s*(?=[a-z0-9]*\d)[a-z0-9\-\/]+)+\s*$/i, "").trim();
    if (stripped.length >= 3) {
      clean = stripped;
    }

    /* Strip isolated trailing marker words left behind (e.g. "ref", "inv", "no") */
    clean = clean.replace(/\s+(?:ref|inv|invoice|ord|order|no|nr|acc)\s*$/i, "").trim();

    return clean;
  }

  function parseNumericCell(val) {
    if (val === null || val === undefined || val === "") return NaN;
    if (typeof val === "number") return val;
    var str = String(val).trim();
    if (!str) return NaN;
    var isParenNeg = /^\(.*\)$/.test(str);
    var isCr = /\bCR$/i.test(str);
    var isDr = /\bDR$/i.test(str);
    var cleaned = str.replace(/[R$,\s()]/gi, "").replace(/(CR|DR)$/i, "");
    var num = parseFloat(cleaned);
    if (isNaN(num)) return NaN;
    if (isParenNeg || isDr) num = -Math.abs(num);
    if (isCr) num = Math.abs(num);
    return num;
  }

  /* ========================================================================
     5. SMART CSV & XLSX BANK STATEMENT PARSER + BALANCE AUDIT
     ======================================================================== */
  function parseCsvTextToGrid(text) {
    var rows = [];
    var row = [];
    var field = "";
    var inQuotes = false;
    var firstLine = text.split(/\r?\n/)[0] || "";
    var delim = (firstLine.split(";").length > firstLine.split(",").length) ? ";" : ",";

    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      var next = text[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') {
          field += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          field += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === delim) {
          row.push(field.trim());
          field = "";
        } else if (ch === "\r" && next === "\n") {
          row.push(field.trim());
          rows.push(row);
          row = [];
          field = "";
          i++;
        } else if (ch === "\n" || ch === "\r") {
          row.push(field.trim());
          rows.push(row);
          row = [];
          field = "";
        } else {
          field += ch;
        }
      }
    }
    if (field.length > 0 || row.length > 0) {
      row.push(field.trim());
      rows.push(row);
    }
    return rows.filter(function (r) {
      return r.some(function (cell) { return cell !== ""; });
    });
  }

  function detectHeaderRow(grid) {
    for (var r = 0; r < Math.min(grid.length, 35); r++) {
      var lowerCells = grid[r].map(function (c) { return String(c || "").toLowerCase().trim(); });
      var hasDate = lowerCells.some(function (c) { return c.indexOf("date") !== -1; });
      var hasDesc = lowerCells.some(function (c) { return c.indexOf("description") !== -1 || c.indexOf("narrative") !== -1 || c.indexOf("reference") !== -1; });
      var hasAmt = lowerCells.some(function (c) { return c === "amount" || c.indexOf("debit") !== -1 || c.indexOf("credit") !== -1 || c.indexOf("money in") !== -1 || c.indexOf("money out") !== -1; });
      if (hasDate && (hasDesc || hasAmt)) {
        return r;
      }
    }
    return 0;
  }

  function mapColumns(headerRow) {
    var cols = {
      postingDate: -1,
      txDate: -1,
      desc: -1,
      origDesc: -1,
      parentCat: -1,
      category: -1,
      amount: -1,
      debit: -1,
      credit: -1,
      balance: -1
    };

    headerRow.forEach(function (raw, idx) {
      var h = String(raw || "").toLowerCase().trim();
      if (h === "posting date" || h === "post date") cols.postingDate = idx;
      else if (h === "transaction date" || h === "date" || h === "value date") {
        if (cols.txDate === -1) cols.txDate = idx;
      } else if (h === "description" || h === "narrative" || h === "details") {
        if (cols.desc === -1) cols.desc = idx;
      } else if (h === "original description" || h === "reference" || h === "bank reference") {
        cols.origDesc = idx;
      } else if (h === "parent category") {
        cols.parentCat = idx;
      } else if (h === "category") {
        cols.category = idx;
      } else if (h === "amount" || h === "transaction amount" || h === "value") {
        cols.amount = idx;
      } else if (h.indexOf("debit") !== -1 || h.indexOf("money out") !== -1 || h.indexOf("outflow") !== -1) {
        cols.debit = idx;
      } else if (h.indexOf("credit") !== -1 || h.indexOf("money in") !== -1 || h.indexOf("inflow") !== -1) {
        cols.credit = idx;
      } else if (h.indexOf("balance") !== -1) {
        cols.balance = idx;
      }
    });

    if (cols.postingDate === -1) cols.postingDate = cols.txDate;
    if (cols.txDate === -1) cols.txDate = cols.postingDate;
    return cols;
  }

  function auditRunningBalances(transactions) {
    var withBal = transactions.filter(function (t) { return !isNaN(t.balance); });
    if (withBal.length < 2) {
      return { hasBalanceCol: false, verified: true, checkedCount: 0, discrepancies: [] };
    }

    var ascMatches = 0;
    var descMatches = 0;
    for (var i = 1; i < Math.min(withBal.length, 15); i++) {
      if (Math.abs((withBal[i - 1].balance + withBal[i].amount) - withBal[i].balance) < 0.02) ascMatches++;
      if (Math.abs((withBal[i].balance + withBal[i - 1].amount) - withBal[i - 1].balance) < 0.02) descMatches++;
    }
    var isAscending = ascMatches >= descMatches;
    var discrepancies = [];

    for (var j = 1; j < withBal.length; j++) {
      var prev = withBal[j - 1];
      var curr = withBal[j];
      var expected = isAscending ? (prev.balance + curr.amount) : (curr.balance + prev.amount);
      var actual = isAscending ? curr.balance : prev.balance;
      if (Math.abs(expected - actual) >= 0.02) {
        discrepancies.push({
          rowNum: curr.rowIndex,
          date: curr.postingDate,
          desc: curr.description,
          expected: expected,
          actual: actual
        });
      }
    }

    return {
      hasBalanceCol: true,
      verified: discrepancies.length === 0,
      checkedCount: withBal.length - 1,
      discrepancies: discrepancies
    };
  }

  function parseBankGrid(grid, fileName, customRules) {
    var headerIdx = detectHeaderRow(grid);
    var cols = mapColumns(grid[headerIdx] || []);
    var transactions = [];
    var skippedSummaryCount = 0;

    for (var r = headerIdx + 1; r < grid.length; r++) {
      var row = grid[r];
      if (!row || row.length === 0) continue;

      var rawPostDate = cols.postingDate >= 0 ? row[cols.postingDate] : "";
      var rawTxDate = cols.txDate >= 0 ? row[cols.txDate] : rawPostDate;
      var desc = cols.desc >= 0 ? String(row[cols.desc] || "").trim() : "";
      var origDesc = cols.origDesc >= 0 ? String(row[cols.origDesc] || "").trim() : "";
      var parentCat = cols.parentCat >= 0 ? String(row[cols.parentCat] || "").trim() : "";
      var category = cols.category >= 0 ? String(row[cols.category] || "").trim() : "";
      var combinedText = (desc + " " + origDesc).trim();

      if (/^(opening balance|closing balance|balance brought forward|balance carried forward|brought forward|carried forward|subtotal|total)/i.test(desc) ||
          /^(opening balance|closing balance|balance brought forward|balance carried forward)/i.test(origDesc)) {
        skippedSummaryCount++;
        continue;
      }

      var amount = NaN;
      if (cols.amount >= 0) {
        amount = parseNumericCell(row[cols.amount]);
      } else {
        var dr = cols.debit >= 0 ? parseNumericCell(row[cols.debit]) : NaN;
        var cr = cols.credit >= 0 ? parseNumericCell(row[cols.credit]) : NaN;
        if (!isNaN(cr) && cr !== 0) amount = Math.abs(cr);
        else if (!isNaN(dr) && dr !== 0) amount = -Math.abs(dr);
        else if (!isNaN(cr) || !isNaN(dr)) amount = 0;
      }

      if (isNaN(amount) || (!combinedText && amount === 0)) {
        continue;
      }

      var postingDate = normalizeDateStr(rawPostDate || rawTxDate);
      var tradingDate = extractCardTradingDate(desc, origDesc, postingDate);
      var balance = cols.balance >= 0 ? parseNumericCell(row[cols.balance]) : NaN;

      var classification = classifyTransaction(desc, origDesc, amount, customRules);

      transactions.push({
        id: "tx_" + r + "_" + Math.random().toString(36).slice(2, 7),
        rowIndex: r + 1,
        postingDate: postingDate,
        tradingDate: tradingDate,
        description: desc || origDesc || "Bank Entry",
        originalDescription: origDesc,
        parentCategory: parentCat,
        category: category,
        amount: amount,
        balance: balance,
        glCode: classification.glCode,
        status: classification.status,
        ruleSource: classification.ruleSource,
        vatOverride: "AUTO",
        splits: null,
        isManual: false
      });
    }

    var balanceAudit = auditRunningBalances(transactions);
    var inferredMonth = inferReportingMonth(transactions);

    return {
      fileName: fileName || "Uploaded Statement",
      transactions: transactions,
      skippedSummaryCount: skippedSummaryCount,
      balanceAudit: balanceAudit,
      inferredMonth: inferredMonth
    };
  }

  function inferReportingMonth(transactions) {
    var counts = {};
    transactions.forEach(function (t) {
      var d = t.tradingDate || t.postingDate;
      if (d && d.length >= 7) {
        var ym = d.slice(0, 7);
        counts[ym] = (counts[ym] || 0) + 1;
      }
    });
    var bestYm = "";
    var bestCount = -1;
    Object.keys(counts).forEach(function (ym) {
      if (counts[ym] > bestCount) {
        bestCount = counts[ym];
        bestYm = ym;
      }
    });
    return bestYm || "2026-09";
  }

  /* ========================================================================
     6. BANK-FEE & TDK PRECEDENCE + INVOICE-AGNOSTIC RULE MATCHING
     ======================================================================== */
  function matchesVendorPattern(combinedLower, txFp, rawRulePattern) {
    var patRaw = String(rawRulePattern || "").toLowerCase().replace(/\s+/g, " ").trim();
    if (!patRaw) return false;
    if (combinedLower.indexOf(patRaw) !== -1) return true;
    if (txFp && txFp.indexOf(patRaw) !== -1) return true;

    /* Retroactively strip trailing invoice/reference numbers from older saved rules */
    var patClean = normalizeFingerprint(patRaw, "");
    if (patClean && patClean.length >= 3) {
      if (combinedLower.indexOf(patClean) !== -1) return true;
      if (txFp && txFp.indexOf(patClean) !== -1) return true;
    }
    return false;
  }

  function classifyTransaction(desc, origDesc, amount, customRules) {
    var d1 = String(desc || "").trim();
    var d2 = String(origDesc || "").trim();
    var combined = (d1 + " | " + d2).toLowerCase().replace(/\s+/g, " ");
    var txFp = normalizeFingerprint(d1, d2);

    /* Step 1: Strict Bank-Fee Precedence BEFORE vendor substring rules */
    for (var i = 0; i < BANK_FEE_PATTERNS.length; i++) {
      if (BANK_FEE_PATTERNS[i].test(d1) || BANK_FEE_PATTERNS[i].test(d2)) {
        return { glCode: "7460", status: "MAPPED", ruleSource: "Bank Fee Rule" };
      }
    }

    /* Step 2: Dedicated TDK / Knysna Rule */
    if (TDK_PRIORITY_PATTERN.test(d1) || TDK_PRIORITY_PATTERN.test(d2)) {
      return { glCode: "TDK", status: "MAPPED", ruleSource: "TDK Rule" };
    }

    /* Step 3: User-saved custom vendor rules (invoice/reference-agnostic) */
    var userRules = Array.isArray(customRules) ? customRules : [];
    for (var u = 0; u < userRules.length; u++) {
      if (GL_MAP[userRules[u].glCode] && matchesVendorPattern(combined, txFp, userRules[u].pattern)) {
        return { glCode: userRules[u].glCode, status: "MAPPED", ruleSource: "Custom Rule" };
      }
    }

    /* Step 4: Built-in South African & Capitec restaurant rules */
    for (var b = 0; b < DEFAULT_VENDOR_RULES.length; b++) {
      var patB = DEFAULT_VENDOR_RULES[b].pattern.toLowerCase();
      if (combined.indexOf(patB) !== -1 && GL_MAP[DEFAULT_VENDOR_RULES[b].glCode]) {
        return { glCode: DEFAULT_VENDOR_RULES[b].glCode, status: "MAPPED", ruleSource: DEFAULT_VENDOR_RULES[b].source || "Auto Rule" };
      }
    }

    /* Step 5: Unrecognized -> Flag as Needs Review */
    var fallbackGl = amount > 0 ? "4090" : "7480";
    return { glCode: fallbackGl, status: "NEEDS_REVIEW", ruleSource: "Needs Review" };
  }

  /* ========================================================================
     7. VAT EXTRACTION & P&L + OWNER + TDK SURPLUS AGGREGATOR
     ======================================================================== */
  function getEffectiveAmount(rawAmount, glCode, vatOverride, taxBasis) {
    var amt = Number(rawAmount) || 0;
    if (taxBasis !== "EXCLUSIVE") return amt;
    var glObj = GL_MAP[glCode];
    var mode = (vatOverride && vatOverride !== "AUTO") ? vatOverride : (glObj ? glObj.vatMode : "STD_15");
    if (mode === "STD_15") {
      return amt / 1.15;
    }
    return amt;
  }

  function expandLedgerLines(transactions, taxBasis, t1Cutoff) {
    var lines = [];
    (transactions || []).forEach(function (tx) {
      var effDate = t1Cutoff ? (tx.tradingDate || tx.postingDate) : tx.postingDate;
      if (Array.isArray(tx.splits) && tx.splits.length > 0) {
        tx.splits.forEach(function (sp, idx) {
          var rawAmt = Number(sp.amount) || 0;
          var effAmt = getEffectiveAmount(rawAmt, sp.glCode, sp.vatOverride || "AUTO", taxBasis);
          lines.push({
            txId: tx.id,
            splitIndex: idx,
            isSplitChild: true,
            date: effDate,
            postingDate: tx.postingDate,
            description: sp.note ? (tx.description + " — " + sp.note) : tx.description,
            originalDescription: tx.originalDescription,
            rawAmount: rawAmt,
            effectiveAmount: effAmt,
            glCode: sp.glCode,
            status: "MAPPED",
            vatOverride: sp.vatOverride || "AUTO"
          });
        });
      } else {
        var rawA = Number(tx.amount) || 0;
        var effA = getEffectiveAmount(rawA, tx.glCode, tx.vatOverride || "AUTO", taxBasis);
        lines.push({
          txId: tx.id,
          splitIndex: -1,
          isSplitChild: false,
          date: effDate,
          postingDate: tx.postingDate,
          description: tx.description,
          originalDescription: tx.originalDescription,
          rawAmount: rawA,
          effectiveAmount: effA,
          glCode: tx.glCode,
          status: tx.status,
          vatOverride: tx.vatOverride || "AUTO"
        });
      }
    });
    return lines;
  }

  function computePnL(transactions, options) {
    var opts = options || {};
    var taxBasis = opts.taxBasis || "INCLUSIVE";
    var t1Cutoff = opts.t1Cutoff !== false;
    var lines = expandLedgerLines(transactions, taxBasis, t1Cutoff);

    var glTotals = {};
    var glLines = {};
    CHART_OF_ACCOUNTS.forEach(function (acc) {
      glTotals[acc.code] = 0;
      glLines[acc.code] = [];
    });

    var rawInflows = 0;
    var rawOutflows = 0;
    var needsReviewCount = 0;

    (transactions || []).forEach(function (tx) {
      var a = Number(tx.amount) || 0;
      if (a >= 0) rawInflows += a;
      else rawOutflows += a;
      if (tx.status === "NEEDS_REVIEW" && (!tx.splits || tx.splits.length === 0)) {
        needsReviewCount++;
      }
    });

    lines.forEach(function (ln) {
      var acc = GL_MAP[ln.glCode] || GL_MAP["7480"];
      glLines[acc.code].push(ln);
      if (acc.section === "SEC_1") {
        glTotals[acc.code] += ln.effectiveAmount;
      } else if (acc.section === "SEC_8") {
        glTotals[acc.code] += ln.effectiveAmount;
      } else {
        glTotals[acc.code] += -ln.effectiveAmount;
      }
    });

    function sumSection(secId) {
      var s = 0;
      CHART_OF_ACCOUNTS.forEach(function (acc) {
        if (acc.section === secId) s += glTotals[acc.code];
      });
      return s;
    }

    var totalRevenue = sumSection("SEC_1");
    var totalCogs = sumSection("SEC_2");
    var grossProfit = totalRevenue - totalCogs;
    var grossMarginPct = totalRevenue !== 0 ? (grossProfit / totalRevenue) * 100 : 0;

    var totalLabour = sumSection("SEC_3");
    var primeCost = totalCogs + totalLabour;
    var primeCostPct = totalRevenue !== 0 ? (primeCost / totalRevenue) * 100 : 0;

    var totalControllable = sumSection("SEC_4");
    var controllableProfit = grossProfit - totalLabour - totalControllable;

    var totalOccupancy = sumSection("SEC_5");
    var ebitda = controllableProfit - totalOccupancy;

    var totalNonOperating = sumSection("SEC_6");
    var storeNetProfit = ebitda - totalNonOperating;
    var storeNetMarginPct = totalRevenue !== 0 ? (storeNetProfit / totalRevenue) * 100 : 0;

    var totalOwnerSpend = sumSection("SEC_7");
    var totalTdk = sumSection("SEC_TDK");
    var trueNetSurplus = storeNetProfit - totalOwnerSpend - totalTdk;

    var sec8NetCash = sumSection("SEC_8");
    var rawBankNetMovement = rawInflows + rawOutflows;
    var vatExtractedNet = rawBankNetMovement - (trueNetSurplus + sec8NetCash);

    return {
      taxBasis: taxBasis,
      t1Cutoff: t1Cutoff,
      lines: lines,
      glTotals: glTotals,
      glLines: glLines,
      needsReviewCount: needsReviewCount,
      rawInflows: rawInflows,
      rawOutflows: rawOutflows,
      rawBankNetMovement: rawBankNetMovement,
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
      totalNonOperating: totalNonOperating,
      storeNetProfit: storeNetProfit,
      storeNetMarginPct: storeNetMarginPct,
      totalOwnerSpend: totalOwnerSpend,
      totalTdk: totalTdk,
      trueNetSurplus: trueNetSurplus,
      sec8NetCash: sec8NetCash,
      vatExtractedNet: vatExtractedNet
    };
  }

  /* ========================================================================
     8. ISOLATED LOCALSTORAGE PERSISTENCE & JSON BACKUP / RESTORE
     ======================================================================== */
  function readJson(key, fallback) {
    try {
      var raw = window.localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch (e) {
      return fallback;
    }
  }

  function writeJson(key, val) {
    try {
      window.localStorage.setItem(key, JSON.stringify(val));
      return true;
    } catch (e) {
      alert("Browser localStorage quota reached. Please download a JSON backup and delete old snapshots.");
      return false;
    }
  }

  function getDefaultState() {
    return {
      fileName: "",
      reportingMonth: "2026-09",
      taxBasis: "INCLUSIVE",
      t1Cutoff: true,
      exportScope: "OWNER_TRUE_VIEW",
      hideZeroPnl: false,
      collapseMicroFees: false,
      transactions: [],
      skippedSummaryCount: 0,
      balanceAudit: { hasBalanceCol: false, verified: true, checkedCount: 0, discrepancies: [] }
    };
  }

  var Store = {
    loadState: function () {
      var saved = readJson(KEYS.STATE, null);
      return Object.assign(getDefaultState(), saved || {});
    },
    saveState: function (state) {
      writeJson(KEYS.STATE, state);
    },
    loadCustomRules: function () {
      return readJson(KEYS.RULES, []);
    },
    saveCustomRules: function (rules) {
      writeJson(KEYS.RULES, rules);
    },
    addCustomRule: function (pattern, glCode) {
      var clean = String(pattern || "").trim().toLowerCase();
      if (!clean || !GL_MAP[glCode]) return;
      var rules = Store.loadCustomRules();
      var existingIdx = rules.findIndex(function (r) { return r.pattern === clean; });
      if (existingIdx >= 0) {
        rules[existingIdx].glCode = glCode;
      } else {
        rules.unshift({ pattern: clean, glCode: glCode, source: "Custom Rule" });
      }
      Store.saveCustomRules(rules);
    },
    loadTemplates: function () {
      return readJson(KEYS.TEMPLATES, []);
    },
    saveTemplates: function (list) {
      writeJson(KEYS.TEMPLATES, list);
    },
    loadSnapshots: function () {
      return readJson(KEYS.SNAPSHOTS, {});
    },
    saveSnapshot: function (ym, stateObj) {
      if (!ym) return;
      var all = Store.loadSnapshots();
      all[ym] = {
        savedAt: new Date().toISOString(),
        reportingMonth: ym,
        fileName: stateObj.fileName || ("Snapshot " + ym),
        taxBasis: stateObj.taxBasis,
        t1Cutoff: stateObj.t1Cutoff,
        transactions: stateObj.transactions,
        balanceAudit: stateObj.balanceAudit
      };
      writeJson(KEYS.SNAPSHOTS, all);
    },
    deleteSnapshot: function (ym) {
      var all = Store.loadSnapshots();
      delete all[ym];
      writeJson(KEYS.SNAPSHOTS, all);
    },
    loadMomOverrides: function () {
      return readJson(KEYS.MOM_OVERRIDES, {});
    },
    saveMomOverrides: function (overrides) {
      writeJson(KEYS.MOM_OVERRIDES, overrides);
    },
    exportFullBackupJson: function () {
      var payload = {
        app: "Sabino Canyon Spur — 2026 Bank Statement P&L Mapper",
        exportedAt: new Date().toISOString(),
        state: Store.loadState(),
        rules: Store.loadCustomRules(),
        templates: Store.loadTemplates(),
        snapshots: Store.loadSnapshots(),
        momOverrides: Store.loadMomOverrides()
      };
      var blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = "Sabino_Bank_PnL_Backup_" + new Date().toISOString().slice(0, 10) + ".json";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    },
    importFullBackupJson: function (jsonText) {
      var parsed = JSON.parse(jsonText);
      if (!parsed || !parsed.state) {
        throw new Error("Invalid backup JSON file.");
      }
      writeJson(KEYS.STATE, parsed.state);
      if (Array.isArray(parsed.rules)) writeJson(KEYS.RULES, parsed.rules);
      if (Array.isArray(parsed.templates)) writeJson(KEYS.TEMPLATES, parsed.templates);
      if (parsed.snapshots) writeJson(KEYS.SNAPSHOTS, parsed.snapshots);
      if (parsed.momOverrides) writeJson(KEYS.MOM_OVERRIDES, parsed.momOverrides);
    },
    resetAll: function () {
      Object.keys(KEYS).forEach(function (k) {
        window.localStorage.removeItem(KEYS[k]);
      });
    }
  };

  window.SabinoCore = {
    SECTIONS: SECTIONS,
    CHART_OF_ACCOUNTS: CHART_OF_ACCOUNTS,
    GL_MAP: GL_MAP,
    DEFAULT_VENDOR_RULES: DEFAULT_VENDOR_RULES,
    SAMPLE_CAPITEC_CSV: SAMPLE_CAPITEC_CSV,
    formatZAR: formatZAR,
    formatMonthLabel: formatMonthLabel,
    formatShortMonth: formatShortMonth,
    formatGeneratedDate: formatGeneratedDate,
    normalizeFingerprint: normalizeFingerprint,
    matchesVendorPattern: matchesVendorPattern,
    parseCsvTextToGrid: parseCsvTextToGrid,
    parseBankGrid: parseBankGrid,
    classifyTransaction: classifyTransaction,
    getEffectiveAmount: getEffectiveAmount,
    expandLedgerLines: expandLedgerLines,
    computePnL: computePnL,
    Store: Store
  };

})(window);
