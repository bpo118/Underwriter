// ============================================================
// Belmar NJ Short-Term Rental Underwriting Spreadsheet
// Google Apps Script — run createUnderwritingSheet() once
// ============================================================

function createUnderwritingSheet() {
  const ss = SpreadsheetApp.create('Belmar STR Underwriter');

  // Remove default blank sheet after we build everything
  const defaultSheet = ss.getSheets()[0];

  createReadmeTab(ss);
  createInputsTab(ss);
  createRevenueTab(ss);
  createExpensesTab(ss);
  createScenarioTab(ss, 'Scenario A', 0);
  createScenarioTab(ss, 'Scenario B', 1);
  createScenarioTab(ss, 'Scenario C', 2);
  createSummaryTab(ss);

  ss.deleteSheet(defaultSheet);

  const url = ss.getUrl();
  Logger.log('Spreadsheet created: ' + url);
  SpreadsheetApp.getUi().alert('Done! Spreadsheet created:\n' + url);
}

// ============================================================
// HELPERS
// ============================================================

function sectionHeader(sheet, row, label, bg) {
  bg = bg || '#37474F';
  const r = sheet.getRange(row, 1, 1, 8);
  r.merge();
  r.setValue(label);
  r.setBackground(bg);
  r.setFontColor('#FFFFFF');
  r.setFontWeight('bold');
  r.setFontSize(10);
}

function colHeader(sheet, row, col, label, bg) {
  bg = bg || '#ECEFF1';
  const c = sheet.getRange(row, col);
  c.setValue(label);
  c.setBackground(bg);
  c.setFontWeight('bold');
  c.setFontSize(9);
}

function inputLabel(sheet, row, col, label) {
  const c = sheet.getRange(row, col);
  c.setValue(label);
  c.setFontSize(9);
}

function inputCell(sheet, row, col, value) {
  const c = sheet.getRange(row, col);
  if (typeof value === 'string' && value.startsWith('=')) {
    c.setFormula(value);
  } else {
    c.setValue(value);
  }
  c.setBackground('#FFFDE7');
  c.setFontSize(9);
}

function formulaCell(sheet, row, col, formula) {
  const c = sheet.getRange(row, col);
  c.setFormula(formula);
  c.setBackground('#F5F5F5');
  c.setFontSize(9);
}

function noteCell(sheet, row, col, note) {
  sheet.getRange(row, col).setValue(note).setFontColor('#9E9E9E').setFontSize(8).setFontStyle('italic');
}

function fmtCurrency(sheet, row, col, numRows, numCols) {
  numRows = numRows || 1;
  numCols = numCols || 1;
  sheet.getRange(row, col, numRows, numCols).setNumberFormat('$#,##0');
}

function fmtPercent(sheet, row, col, numRows, numCols) {
  numRows = numRows || 1;
  numCols = numCols || 1;
  sheet.getRange(row, col, numRows, numCols).setNumberFormat('0.00%');
}

function fmtNumber(sheet, row, col, numRows, numCols) {
  numRows = numRows || 1;
  numCols = numCols || 1;
  sheet.getRange(row, col, numRows, numCols).setNumberFormat('#,##0');
}

function boldRow(sheet, row, numCols) {
  sheet.getRange(row, 1, 1, numCols || 8).setFontWeight('bold');
}

function freezeAndResize(sheet, frozenRows, colWidths) {
  sheet.setFrozenRows(frozenRows || 1);
  colWidths.forEach(function(w, i) {
    sheet.setColumnWidth(i + 1, w);
  });
}

// ============================================================
// README TAB
// ============================================================

function createReadmeTab(ss) {
  const sh = ss.insertSheet('README');
  sh.setTabColor('#9E9E9E');

  const lines = [
    ['Belmar NJ Short-Term Rental Underwriter', ''],
    ['', ''],
    ['HOW TO USE THIS SPREADSHEET', ''],
    ['', ''],
    ['1. Go to the Inputs tab (blue).', ''],
    ['   • Fill in your property address, number of units, and purchase price.', ''],
    ['   • Adjust the renovation CapEx for each scenario (A = light, B = medium, C = full gut).', ''],
    ['   • Set financing terms for both Conventional and DSCR loans.', ''],
    ['   • Review summer weekly rates and occupancy % by month — adjust to your expectations.', ''],
    ['   • Set off-season monthly rents and expense assumptions.', ''],
    ['', ''],
    ['2. Review the Revenue tab (green) — auto-calculated from Inputs.', ''],
    ['   Do not edit formulas here unless you know what you are doing.', ''],
    ['', ''],
    ['3. Review the Expenses tab (orange) — auto-calculated from Inputs.', ''],
    ['', ''],
    ['4. Each Scenario tab (A / B / C) shows a full P&L, key metrics,', ''],
    ['   and a 5-year cash flow projection for that renovation scenario.', ''],
    ['   Both Conventional and DSCR financing are shown side by side.', ''],
    ['', ''],
    ['5. The Summary tab (navy) compares all three scenarios at a glance.', ''],
    ['   Green highlighting = best-performing scenario for each metric.', ''],
    ['', ''],
    ['SCENARIOS', ''],
    ['  Scenario A — Light / Cosmetic:  paint, furnishings, minor updates. Low CapEx.', ''],
    ['  Scenario B — Medium Renovation: kitchens, baths, mechanicals. Moderate CapEx.', ''],
    ['  Scenario C — Full Gut Rehab:    everything new, premium finishes. High CapEx.', ''],
    ['', ''],
    ['SUMMER SEASON:   May – September  (weekly rentals, ~20 weeks)', ''],
    ['OFF-SEASON:      October – April  (1 long-term tenant per unit, ~7 months)', ''],
    ['', ''],
    ['NOTE: Yellow cells in Inputs are editable. Grey/white cells are formulas — do not edit.', ''],
  ];

  lines.forEach(function(line, i) {
    const r = sh.getRange(i + 1, 1);
    r.setValue(line[0]);
    r.setFontSize(i === 0 ? 14 : 10);
    if (i === 0) r.setFontWeight('bold');
    if (i === 2 || i === 23) r.setFontWeight('bold');
  });

  sh.setColumnWidth(1, 620);
  sh.setFrozenRows(1);
}

// ============================================================
// INPUTS TAB
// ============================================================

function createInputsTab(ss) {
  const sh = ss.insertSheet('Inputs');
  sh.setTabColor('#1565C0');
  freezeAndResize(sh, 1, [260, 120, 120, 120, 200]);

  // ---- Title row ----
  const title = sh.getRange(1, 1, 1, 5);
  title.merge();
  title.setValue('INPUTS — Edit yellow cells only');
  title.setBackground('#1565C0');
  title.setFontColor('#FFFFFF');
  title.setFontWeight('bold');
  title.setFontSize(11);

  // ---- Col headers for scenario columns ----
  sh.getRange(1, 2).setValue('Scenario A').setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1565C0');
  sh.getRange(1, 3).setValue('Scenario B').setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1565C0');
  sh.getRange(1, 4).setValue('Scenario C').setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1565C0');
  sh.getRange(1, 5).setValue('Notes').setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1565C0');

  // ---- SECTION 1: Property Info ----
  sectionHeader(sh, 2, 'PROPERTY INFO', '#37474F');
  inputLabel(sh, 3, 1, 'Street Address');
  inputCell(sh, 3, 2, '123 Ocean Ave, Belmar NJ 07719');
  sh.getRange(3, 2, 1, 3).merge();

  inputLabel(sh, 4, 1, 'Number of Units');
  inputCell(sh, 4, 2, 2);
  noteCell(sh, 4, 5, '2–4 units');

  inputLabel(sh, 5, 1, 'Year Built');
  inputCell(sh, 5, 2, 1965);

  inputLabel(sh, 6, 1, 'Avg Sq Ft / Unit');
  inputCell(sh, 6, 2, 900);

  // ---- SECTION 2: Purchase & CapEx ----
  sectionHeader(sh, 8, 'PURCHASE & CAPEX', '#37474F');
  // Column headers
  ['', 'Scenario A', 'Scenario B', 'Scenario C', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 9, i + 1, h);
  });

  inputLabel(sh, 10, 1, 'Purchase Price');
  inputCell(sh, 10, 2, 750000);
  formulaCell(sh, 10, 3, '=Inputs!B10');
  formulaCell(sh, 10, 4, '=Inputs!B10');
  noteCell(sh, 10, 5, 'Same for all scenarios');
  fmtCurrency(sh, 10, 2, 1, 3);

  inputLabel(sh, 11, 1, 'Closing Costs %');
  inputCell(sh, 11, 2, 0.025);
  formulaCell(sh, 11, 3, '=Inputs!B11');
  formulaCell(sh, 11, 4, '=Inputs!B11');
  fmtPercent(sh, 11, 2, 1, 3);
  noteCell(sh, 11, 5, 'Title, transfer tax, attorney');

  inputLabel(sh, 12, 1, 'Renovation CapEx');
  inputCell(sh, 12, 2, 30000);
  inputCell(sh, 12, 3, 120000);
  inputCell(sh, 12, 4, 280000);
  fmtCurrency(sh, 12, 2, 1, 3);
  noteCell(sh, 12, 5, 'A=cosmetic, B=medium, C=gut');

  inputLabel(sh, 13, 1, 'Months to Renovate');
  inputCell(sh, 13, 2, 1);
  inputCell(sh, 13, 3, 4);
  inputCell(sh, 13, 4, 8);
  noteCell(sh, 13, 5, 'Lost income during reno');

  inputLabel(sh, 14, 1, 'After-Repair Value (ARV)');
  inputCell(sh, 14, 2, 820000);
  inputCell(sh, 14, 3, 980000);
  inputCell(sh, 14, 4, 1250000);
  fmtCurrency(sh, 14, 2, 1, 3);

  inputLabel(sh, 15, 1, 'All-In Cost');
  formulaCell(sh, 15, 2, '=B10*(1+B11)+B12');
  formulaCell(sh, 15, 3, '=C10*(1+C11)+C12');
  formulaCell(sh, 15, 4, '=D10*(1+D11)+D12');
  fmtCurrency(sh, 15, 2, 1, 3);
  boldRow(sh, 15, 5);

  // ---- SECTION 3: Financing ----
  sectionHeader(sh, 17, 'FINANCING', '#37474F');
  noteCell(sh, 17, 5, 'Both financing types shown');

  // Conventional
  sectionHeader(sh, 18, 'Conventional Mortgage', '#546E7A');
  inputLabel(sh, 19, 1, 'Down Payment %');
  inputCell(sh, 19, 2, 0.25);
  fmtPercent(sh, 19, 2);
  noteCell(sh, 19, 5, 'Applied to purchase price');

  inputLabel(sh, 20, 1, 'Loan Amount');
  formulaCell(sh, 20, 2, '=B10*(1-B19)');
  fmtCurrency(sh, 20, 2);

  inputLabel(sh, 21, 1, 'Interest Rate');
  inputCell(sh, 21, 2, 0.0725);
  fmtPercent(sh, 21, 2);

  inputLabel(sh, 22, 1, 'Loan Term (years)');
  inputCell(sh, 22, 2, 30);

  inputLabel(sh, 23, 1, 'Monthly P&I');
  formulaCell(sh, 23, 2, '=PMT(B21/12,B22*12,-B20)');
  fmtCurrency(sh, 23, 2);

  inputLabel(sh, 24, 1, 'Annual Debt Service (Conv)');
  formulaCell(sh, 24, 2, '=B23*12');
  fmtCurrency(sh, 24, 2);
  boldRow(sh, 24, 3);

  // DSCR
  sectionHeader(sh, 26, 'DSCR Loan', '#546E7A');
  inputLabel(sh, 27, 1, 'Down Payment %');
  inputCell(sh, 27, 2, 0.25);
  fmtPercent(sh, 27, 2);

  inputLabel(sh, 28, 1, 'Loan Amount');
  formulaCell(sh, 28, 2, '=B10*(1-B27)');
  fmtCurrency(sh, 28, 2);

  inputLabel(sh, 29, 1, 'Interest Rate');
  inputCell(sh, 29, 2, 0.08);
  fmtPercent(sh, 29, 2);

  inputLabel(sh, 30, 1, 'Loan Term (years)');
  inputCell(sh, 30, 2, 30);

  inputLabel(sh, 31, 1, 'Monthly P&I');
  formulaCell(sh, 31, 2, '=PMT(B29/12,B30*12,-B28)');
  fmtCurrency(sh, 31, 2);

  inputLabel(sh, 32, 1, 'Annual Debt Service (DSCR)');
  formulaCell(sh, 32, 2, '=B31*12');
  fmtCurrency(sh, 32, 2);
  boldRow(sh, 32, 3);

  // ---- SECTION 4: Summer Revenue ----
  sectionHeader(sh, 34, 'SUMMER REVENUE INPUTS (per unit per week)', '#37474F');
  ['Month', 'Avail Wks', 'Occ %', 'Rate — A', 'Rate — B', 'Rate — C', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 35, i + 1, h);
  });
  sh.setColumnWidth(7, 160);

  const summerData = [
    ['May',       4, 0.70, 2500, 3000, 3800, 'Shoulder season'],
    ['June',      4, 0.85, 3200, 3800, 4800, 'Strong demand'],
    ['July',      4, 0.95, 4500, 5500, 7000, 'Peak season'],
    ['August',    4, 0.95, 4500, 5500, 7000, 'Peak season'],
    ['September', 4, 0.75, 2800, 3400, 4200, 'Shoulder season'],
  ];
  summerData.forEach(function(row, i) {
    const r = 36 + i;
    inputCell(sh, r, 1, row[0]);
    sh.getRange(r, 1).setBackground('#FFFFFF'); // month names not editable
    inputCell(sh, r, 2, row[1]);
    inputCell(sh, r, 3, row[2]);
    inputCell(sh, r, 4, row[3]);
    inputCell(sh, r, 5, row[4]);
    inputCell(sh, r, 6, row[5]);
    noteCell(sh, r, 7, row[6]);
    fmtPercent(sh, r, 3);
    fmtCurrency(sh, r, 4, 1, 3);
  });

  // ---- SECTION 5: Off-Season Revenue ----
  sectionHeader(sh, 42, 'OFF-SEASON REVENUE INPUTS (per unit)', '#37474F');
  ['', 'Scenario A', 'Scenario B', 'Scenario C', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 43, i + 1, h);
  });

  inputLabel(sh, 44, 1, 'Monthly Rent');
  inputCell(sh, 44, 2, 1800);
  inputCell(sh, 44, 3, 2100);
  inputCell(sh, 44, 4, 2600);
  fmtCurrency(sh, 44, 2, 1, 3);
  noteCell(sh, 44, 5, 'Oct–Apr, per unit');

  inputLabel(sh, 45, 1, 'Occupied Months');
  inputCell(sh, 45, 2, 7);
  inputCell(sh, 45, 3, 7);
  inputCell(sh, 45, 4, 7);
  noteCell(sh, 45, 5, 'Out of 7 off-season months');

  // ---- SECTION 6: Expenses ----
  sectionHeader(sh, 47, 'ANNUAL EXPENSE ASSUMPTIONS', '#37474F');
  ['', 'Value', '', '', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 48, i + 1, h);
  });

  const expData = [
    [49, 'Property Tax (annual)',               14000,  false, '~2% of assessed value, Monmouth County'],
    [50, 'Insurance (annual)',                   5000,  false, 'Landlord policy + STR rider'],
    [51, 'Utilities – Summer (per unit/month)',   250,  false, 'Owner-paid electric/gas in summer'],
    [52, 'Utilities – Off-Season (per unit/mo)',  150,  false, 'Vacant periods only'],
    [53, 'Prop. Mgmt – Summer (% of summer rev)', 0.20, true,  'STR management company'],
    [54, 'Cleaning Cost per Turnover',            200,  false, 'Cleaning between guests'],
    [55, 'Maintenance & Repairs (% of gross)',    0.03, true,  'Annual repairs budget'],
    [56, 'Lawn / Snow (annual)',                 3600,  false, ''],
    [57, 'CapEx Reserve (% of gross income)',     0.05, true,  'Long-term capital reserve'],
    [58, 'Trash / Miscellaneous (annual)',        1200,  false, ''],
  ];
  expData.forEach(function(row) {
    inputLabel(sh, row[0], 1, row[1]);
    inputCell(sh, row[0], 2, row[2]);
    if (row[3]) {
      fmtPercent(sh, row[0], 2);
    } else {
      fmtCurrency(sh, row[0], 2);
    }
    noteCell(sh, row[0], 5, row[4]);
  });

  // ---- SECTION 7: Projection Assumptions ----
  sectionHeader(sh, 60, '5-YEAR PROJECTION ASSUMPTIONS', '#37474F');
  inputLabel(sh, 61, 1, 'Annual Rent Growth %');
  inputCell(sh, 61, 2, 0.03);
  fmtPercent(sh, 61, 2);

  inputLabel(sh, 62, 1, 'Annual Expense Growth %');
  inputCell(sh, 62, 2, 0.02);
  fmtPercent(sh, 62, 2);
}

// ============================================================
// REVENUE TAB
// ============================================================
// Layout (columns):
//   A = Label
//   B = Scenario A value
//   C = Scenario B value
//   D = Scenario C value
//
// Inputs references (named for clarity):
//   Num units   = Inputs!B4
//   Avail weeks = Inputs!B36:B40  (col B, rows 36-40)
//   Occ %       = Inputs!C36:C40
//   Rate A      = Inputs!D36:D40
//   Rate B      = Inputs!E36:E40
//   Rate C      = Inputs!F36:F40
//   Off-season rent A/B/C = Inputs!B44, C44, D44
//   Off-season occupied months A/B/C = Inputs!B45, C45, D45

function createRevenueTab(ss) {
  const sh = ss.insertSheet('Revenue');
  sh.setTabColor('#2E7D32');
  freezeAndResize(sh, 2, [240, 130, 130, 130, 180]);

  // Title
  const title = sh.getRange(1, 1, 1, 5);
  title.merge();
  title.setValue('REVENUE DETAIL — auto-calculated from Inputs');
  title.setBackground('#2E7D32');
  title.setFontColor('#FFFFFF');
  title.setFontWeight('bold');
  title.setFontSize(11);

  // Col headers
  ['', 'Scenario A', 'Scenario B', 'Scenario C', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 2, i + 1, h, '#C8E6C9');
  });

  // ---- Summer Revenue Section ----
  sectionHeader(sh, 3, 'SUMMER WEEKLY RENTALS (May – September)', '#388E3C');

  const months = ['May', 'June', 'July', 'August', 'September'];
  // Inputs rows for summer data: 36–40 (Avail Wks=col2, Occ%=col3, RateA=col4, RateB=col5, RateC=col6)
  const inputRows = [36, 37, 38, 39, 40];

  months.forEach(function(m, i) {
    const r = 4 + i;
    const ir = inputRows[i];
    sh.getRange(r, 1).setValue(m).setFontSize(9);
    // Formula: AvailWks * Occ% * Rate * NumUnits
    formulaCell(sh, r, 2, '=Inputs!B' + ir + '*Inputs!C' + ir + '*Inputs!D' + ir + '*Inputs!B4');
    formulaCell(sh, r, 3, '=Inputs!B' + ir + '*Inputs!C' + ir + '*Inputs!E' + ir + '*Inputs!B4');
    formulaCell(sh, r, 4, '=Inputs!B' + ir + '*Inputs!C' + ir + '*Inputs!F' + ir + '*Inputs!B4');
    fmtCurrency(sh, r, 2, 1, 3);
  });

  // Summer subtotal
  const sumRow = 9;
  sh.getRange(sumRow, 1).setValue('Total Summer Revenue').setFontWeight('bold').setFontSize(9);
  formulaCell(sh, sumRow, 2, '=SUM(B4:B8)');
  formulaCell(sh, sumRow, 3, '=SUM(C4:C8)');
  formulaCell(sh, sumRow, 4, '=SUM(D4:D8)');
  fmtCurrency(sh, sumRow, 2, 1, 3);
  boldRow(sh, sumRow, 5);

  // Weeks booked (for cleaning calc)
  const wbRow = 10;
  sh.getRange(wbRow, 1).setValue('Est. Weeks Booked (all units)').setFontSize(9);
  // sum of (AvailWks * Occ%) across months * numUnits
  formulaCell(sh, wbRow, 2,
    '=(Inputs!B36*Inputs!C36+Inputs!B37*Inputs!C37+Inputs!B38*Inputs!C38+Inputs!B39*Inputs!C39+Inputs!B40*Inputs!C40)*Inputs!B4');
  formulaCell(sh, wbRow, 3, '=B10');
  formulaCell(sh, wbRow, 4, '=B10');
  fmtNumber(sh, wbRow, 2, 1, 3);
  noteCell(sh, wbRow, 5, 'Used for cleaning cost calc');

  // ---- Off-Season Section ----
  sectionHeader(sh, 12, 'OFF-SEASON RENTAL INCOME (October – April)', '#388E3C');

  sh.getRange(13, 1).setValue('Monthly Rent per Unit').setFontSize(9);
  formulaCell(sh, 13, 2, '=Inputs!B44');
  formulaCell(sh, 13, 3, '=Inputs!C44');
  formulaCell(sh, 13, 4, '=Inputs!D44');
  fmtCurrency(sh, 13, 2, 1, 3);

  sh.getRange(14, 1).setValue('Occupied Months').setFontSize(9);
  formulaCell(sh, 14, 2, '=Inputs!B45');
  formulaCell(sh, 14, 3, '=Inputs!C45');
  formulaCell(sh, 14, 4, '=Inputs!D45');

  sh.getRange(15, 1).setValue('Number of Units').setFontSize(9);
  formulaCell(sh, 15, 2, '=Inputs!B4');
  formulaCell(sh, 15, 3, '=Inputs!B4');
  formulaCell(sh, 15, 4, '=Inputs!B4');

  const osRow = 16;
  sh.getRange(osRow, 1).setValue('Total Off-Season Revenue').setFontWeight('bold').setFontSize(9);
  formulaCell(sh, osRow, 2, '=B13*B14*B15');
  formulaCell(sh, osRow, 3, '=C13*C14*C15');
  formulaCell(sh, osRow, 4, '=D13*D14*D15');
  fmtCurrency(sh, osRow, 2, 1, 3);
  boldRow(sh, osRow, 5);

  // ---- Gross Revenue ----
  sectionHeader(sh, 18, 'GROSS ANNUAL REVENUE', '#1B5E20');
  const grRow = 19;
  sh.getRange(grRow, 1).setValue('GROSS ANNUAL REVENUE').setFontWeight('bold').setFontSize(10);
  formulaCell(sh, grRow, 2, '=B9+B16');
  formulaCell(sh, grRow, 3, '=C9+C16');
  formulaCell(sh, grRow, 4, '=D9+D16');
  fmtCurrency(sh, grRow, 2, 1, 3);
  sh.getRange(grRow, 2, 1, 3).setFontWeight('bold').setBackground('#C8E6C9');
}

// ============================================================
// EXPENSES TAB
// ============================================================
// Inputs row references:
//   B4  = num units
//   B49 = property tax
//   B50 = insurance
//   B51 = utilities summer per unit/mo
//   B52 = utilities off-season per unit/mo
//   B53 = prop mgmt % of summer rev
//   B54 = cleaning cost per turnover
//   B55 = maintenance % of gross
//   B56 = lawn/snow
//   B57 = capex reserve % of gross
//   B58 = misc

function createExpensesTab(ss) {
  const sh = ss.insertSheet('Expenses');
  sh.setTabColor('#E65100');
  freezeAndResize(sh, 2, [260, 130, 130, 130, 200]);

  const title = sh.getRange(1, 1, 1, 5);
  title.merge();
  title.setValue('EXPENSES DETAIL — auto-calculated from Inputs');
  title.setBackground('#E65100');
  title.setFontColor('#FFFFFF');
  title.setFontWeight('bold');
  title.setFontSize(11);

  ['', 'Scenario A', 'Scenario B', 'Scenario C', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 2, i + 1, h, '#FFE0B2');
  });

  sectionHeader(sh, 3, 'FIXED ANNUAL EXPENSES', '#BF360C');

  // Property tax
  sh.getRange(4, 1).setValue('Property Tax').setFontSize(9);
  formulaCell(sh, 4, 2, '=Inputs!B49');
  formulaCell(sh, 4, 3, '=Inputs!B49');
  formulaCell(sh, 4, 4, '=Inputs!B49');
  fmtCurrency(sh, 4, 2, 1, 3);
  noteCell(sh, 4, 5, 'From Inputs');

  // Insurance
  sh.getRange(5, 1).setValue('Insurance').setFontSize(9);
  formulaCell(sh, 5, 2, '=Inputs!B50');
  formulaCell(sh, 5, 3, '=Inputs!B50');
  formulaCell(sh, 5, 4, '=Inputs!B50');
  fmtCurrency(sh, 5, 2, 1, 3);

  // Lawn / snow
  sh.getRange(6, 1).setValue('Lawn / Snow').setFontSize(9);
  formulaCell(sh, 6, 2, '=Inputs!B56');
  formulaCell(sh, 6, 3, '=Inputs!B56');
  formulaCell(sh, 6, 4, '=Inputs!B56');
  fmtCurrency(sh, 6, 2, 1, 3);

  // Miscellaneous
  sh.getRange(7, 1).setValue('Trash / Miscellaneous').setFontSize(9);
  formulaCell(sh, 7, 2, '=Inputs!B58');
  formulaCell(sh, 7, 3, '=Inputs!B58');
  formulaCell(sh, 7, 4, '=Inputs!B58');
  fmtCurrency(sh, 7, 2, 1, 3);

  sectionHeader(sh, 9, 'VARIABLE EXPENSES (linked to revenue)', '#BF360C');

  // Utilities summer: per unit * num units * 5 months
  sh.getRange(10, 1).setValue('Utilities – Summer').setFontSize(9);
  formulaCell(sh, 10, 2, '=Inputs!B51*Inputs!B4*5');
  formulaCell(sh, 10, 3, '=Inputs!B51*Inputs!B4*5');
  formulaCell(sh, 10, 4, '=Inputs!B51*Inputs!B4*5');
  fmtCurrency(sh, 10, 2, 1, 3);
  noteCell(sh, 10, 5, 'Owner-paid, 5 summer months');

  // Utilities off-season: only vacancy gap (assume tenant pays during occupancy)
  // vacant months = 7 - occupied months; but conservative: owner pays when between tenants
  // We'll use: per unit * num units * max(0, 1) transitional month
  sh.getRange(11, 1).setValue('Utilities – Off-Season (vacancy)').setFontSize(9);
  formulaCell(sh, 11, 2, '=Inputs!B52*Inputs!B4*MAX(0,7-Inputs!B45)');
  formulaCell(sh, 11, 3, '=Inputs!B52*Inputs!B4*MAX(0,7-Inputs!C45)');
  formulaCell(sh, 11, 4, '=Inputs!B52*Inputs!B4*MAX(0,7-Inputs!D45)');
  fmtCurrency(sh, 11, 2, 1, 3);
  noteCell(sh, 11, 5, 'Vacant months × per unit cost');

  // Property management: % of summer gross (Revenue!B9/C9/D9)
  sh.getRange(12, 1).setValue('Property Mgmt (summer only)').setFontSize(9);
  formulaCell(sh, 12, 2, '=Inputs!B53*Revenue!B9');
  formulaCell(sh, 12, 3, '=Inputs!B53*Revenue!C9');
  formulaCell(sh, 12, 4, '=Inputs!B53*Revenue!D9');
  fmtCurrency(sh, 12, 2, 1, 3);
  noteCell(sh, 12, 5, 'STR manager fee');

  // Cleaning: weeks booked * cost per turnover (Revenue!B10/C10/D10)
  sh.getRange(13, 1).setValue('Cleaning Costs').setFontSize(9);
  formulaCell(sh, 13, 2, '=Revenue!B10*Inputs!B54');
  formulaCell(sh, 13, 3, '=Revenue!C10*Inputs!B54');
  formulaCell(sh, 13, 4, '=Revenue!D10*Inputs!B54');
  fmtCurrency(sh, 13, 2, 1, 3);
  noteCell(sh, 13, 5, 'Weeks booked × cleaning cost');

  // Maintenance: % of gross revenue
  sh.getRange(14, 1).setValue('Maintenance & Repairs').setFontSize(9);
  formulaCell(sh, 14, 2, '=Inputs!B55*Revenue!B19');
  formulaCell(sh, 14, 3, '=Inputs!B55*Revenue!C19');
  formulaCell(sh, 14, 4, '=Inputs!B55*Revenue!D19');
  fmtCurrency(sh, 14, 2, 1, 3);
  noteCell(sh, 14, 5, 'Annual repairs reserve');

  // CapEx reserve: % of gross revenue
  sh.getRange(15, 1).setValue('CapEx Reserve').setFontSize(9);
  formulaCell(sh, 15, 2, '=Inputs!B57*Revenue!B19');
  formulaCell(sh, 15, 3, '=Inputs!B57*Revenue!C19');
  formulaCell(sh, 15, 4, '=Inputs!B57*Revenue!D19');
  fmtCurrency(sh, 15, 2, 1, 3);
  noteCell(sh, 15, 5, 'Long-term capital reserve');

  // Total OpEx
  sectionHeader(sh, 17, 'TOTAL OPERATING EXPENSES', '#7B1FA2');
  const totRow = 18;
  sh.getRange(totRow, 1).setValue('TOTAL OPERATING EXPENSES').setFontWeight('bold').setFontSize(10);
  formulaCell(sh, totRow, 2, '=SUM(B4:B7)+SUM(B10:B15)');
  formulaCell(sh, totRow, 3, '=SUM(C4:C7)+SUM(C10:C15)');
  formulaCell(sh, totRow, 4, '=SUM(D4:D7)+SUM(D10:D15)');
  fmtCurrency(sh, totRow, 2, 1, 3);
  sh.getRange(totRow, 2, 1, 3).setFontWeight('bold').setBackground('#FFE0B2');

  // Expense breakdown % of revenue
  const pctRow = 19;
  sh.getRange(pctRow, 1).setValue('OpEx as % of Gross Revenue').setFontSize(9).setFontStyle('italic');
  formulaCell(sh, pctRow, 2, '=IF(Revenue!B19>0,B18/Revenue!B19,0)');
  formulaCell(sh, pctRow, 3, '=IF(Revenue!C19>0,C18/Revenue!C19,0)');
  formulaCell(sh, pctRow, 4, '=IF(Revenue!D19>0,D18/Revenue!D19,0)');
  fmtPercent(sh, pctRow, 2, 1, 3);
  sh.getRange(pctRow, 2, 1, 3).setFontStyle('italic').setBackground('#F5F5F5');
}

// ============================================================
// SCENARIO TABS  (A=index 0, B=index 1, C=index 2)
// ============================================================
// Scenario-specific Inputs column mapping:
//   index 0 → col B (col index 2)
//   index 1 → col C (col index 3)
//   index 2 → col D (col index 4)
// Inputs rows for CapEx/ARV/AllIn: 12, 14, 15
// Revenue rows: B19/C19/D19 = gross revenue
// Expenses rows: B18/C18/D18 = total opex

function createScenarioTab(ss, name, idx) {
  const sh = ss.insertSheet(name);
  const tabColors = ['#F9A825', '#EF6C00', '#B71C1C'];
  const bgColors  = ['#FFF9C4', '#FFE0B2', '#FFCDD2'];
  const hdrColors = ['#F57F17', '#E64A19', '#C62828'];
  sh.setTabColor(tabColors[idx]);
  freezeAndResize(sh, 2, [260, 150, 150, 200]);

  // Revenue + Expense column letter in those sheets (B, C, D)
  const revCol = ['B', 'C', 'D'][idx];
  // Inputs column letter for per-scenario data
  const inpCol = ['B', 'C', 'D'][idx];

  // ---- Title ----
  const title = sh.getRange(1, 1, 1, 4);
  title.merge();
  title.setValue(name + ' — ' + ['Light / Cosmetic', 'Medium Renovation', 'Full Gut Rehab'][idx]);
  title.setBackground(tabColors[idx]);
  title.setFontColor('#FFFFFF');
  title.setFontWeight('bold');
  title.setFontSize(12);

  ['Metric', 'Conventional', 'DSCR Loan', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 2, i + 1, h, bgColors[idx]);
  });

  // ---- SECTION: Scenario Overview ----
  sectionHeader(sh, 3, 'SCENARIO OVERVIEW', hdrColors[idx]);

  const overviewData = [
    ['Purchase Price',     '=Inputs!B10',                              ''],
    ['Renovation CapEx',   '=Inputs!' + inpCol + '12',                  ''],
    ['Closing Costs',      '=Inputs!B10*Inputs!B11',                   ''],
    ['All-In Cost',        '=Inputs!' + inpCol + '15',                  'Purchase + closing + CapEx'],
    ['After-Repair Value', '=Inputs!' + inpCol + '14',                  ''],
    ['Equity at ARV',      '=Inputs!' + inpCol + '14-Inputs!' + inpCol + '15', 'ARV minus all-in cost'],
    ['Months to Reno',     '=Inputs!' + inpCol + '13',                  ''],
  ];
  overviewData.forEach(function(row, i) {
    const r = 4 + i;
    sh.getRange(r, 1).setValue(row[0]).setFontSize(9);
    formulaCell(sh, r, 2, row[1]);
    sh.getRange(r, 3).setValue('').setBackground('#F5F5F5');
    noteCell(sh, r, 4, row[2]);
    fmtCurrency(sh, r, 2);
    if (r === 10) fmtNumber(sh, r, 2); // months — no currency
  });
  // months to reno — override format
  sh.getRange(10, 2).setNumberFormat('#,##0');

  // ---- SECTION: Annual Income Statement ----
  sectionHeader(sh, 12, 'ANNUAL INCOME STATEMENT', hdrColors[idx]);
  ['', 'Amount', '', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 13, i + 1, h, bgColors[idx]);
  });

  sh.getRange(14, 1).setValue('Gross Annual Revenue').setFontSize(9);
  formulaCell(sh, 14, 2, '=Revenue!' + revCol + '19');
  sh.getRange(14, 3).setBackground('#F5F5F5');
  fmtCurrency(sh, 14, 2);

  sh.getRange(15, 1).setValue('Vacancy Loss').setFontSize(9);
  sh.getRange(15, 2).setValue(0).setBackground('#F5F5F5').setFontSize(9);
  sh.getRange(15, 3).setBackground('#F5F5F5');
  fmtCurrency(sh, 15, 2);
  noteCell(sh, 15, 4, 'Factored into occupancy %');

  sh.getRange(16, 1).setValue('Net Revenue').setFontSize(9).setFontWeight('bold');
  formulaCell(sh, 16, 2, '=B14-B15');
  sh.getRange(16, 3).setBackground('#F5F5F5');
  fmtCurrency(sh, 16, 2);
  boldRow(sh, 16, 4);

  sh.getRange(17, 1).setValue('Total Operating Expenses').setFontSize(9);
  formulaCell(sh, 17, 2, '=Expenses!' + revCol + '18');
  sh.getRange(17, 3).setBackground('#F5F5F5');
  fmtCurrency(sh, 17, 2);

  sh.getRange(18, 1).setValue('NET OPERATING INCOME (NOI)').setFontSize(10).setFontWeight('bold');
  formulaCell(sh, 18, 2, '=B16-B17');
  sh.getRange(18, 3).setBackground('#F5F5F5');
  fmtCurrency(sh, 18, 2);
  sh.getRange(18, 2).setFontWeight('bold').setBackground(bgColors[idx]);
  boldRow(sh, 18, 4);

  // ---- SECTION: Financing & Cash Flow ----
  sectionHeader(sh, 20, 'FINANCING & ANNUAL CASH FLOW', hdrColors[idx]);
  ['Metric', 'Conventional', 'DSCR Loan', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 21, i + 1, h, bgColors[idx]);
  });

  sh.getRange(22, 1).setValue('Down Payment %').setFontSize(9);
  formulaCell(sh, 22, 2, '=Inputs!B19');
  formulaCell(sh, 22, 3, '=Inputs!B27');
  fmtPercent(sh, 22, 2, 1, 2);

  sh.getRange(23, 1).setValue('Down Payment ($)').setFontSize(9);
  formulaCell(sh, 23, 2, '=Inputs!B10*Inputs!B19');
  formulaCell(sh, 23, 3, '=Inputs!B10*Inputs!B27');
  fmtCurrency(sh, 23, 2, 1, 2);

  sh.getRange(24, 1).setValue('Loan Amount').setFontSize(9);
  formulaCell(sh, 24, 2, '=Inputs!B20');
  formulaCell(sh, 24, 3, '=Inputs!B28');
  fmtCurrency(sh, 24, 2, 1, 2);

  sh.getRange(25, 1).setValue('Interest Rate').setFontSize(9);
  formulaCell(sh, 25, 2, '=Inputs!B21');
  formulaCell(sh, 25, 3, '=Inputs!B29');
  fmtPercent(sh, 25, 2, 1, 2);

  sh.getRange(26, 1).setValue('Monthly P&I').setFontSize(9);
  formulaCell(sh, 26, 2, '=Inputs!B23');
  formulaCell(sh, 26, 3, '=Inputs!B31');
  fmtCurrency(sh, 26, 2, 1, 2);

  sh.getRange(27, 1).setValue('Annual Debt Service').setFontSize(9);
  formulaCell(sh, 27, 2, '=Inputs!B24');
  formulaCell(sh, 27, 3, '=Inputs!B32');
  fmtCurrency(sh, 27, 2, 1, 2);
  boldRow(sh, 27, 4);

  sh.getRange(28, 1).setValue('Annual Cash Flow').setFontSize(10).setFontWeight('bold');
  formulaCell(sh, 28, 2, '=B18-B27');
  formulaCell(sh, 28, 3, '=B18-C27');
  fmtCurrency(sh, 28, 2, 1, 2);
  sh.getRange(28, 2, 1, 2).setFontWeight('bold').setBackground(bgColors[idx]);
  boldRow(sh, 28, 4);

  sh.getRange(29, 1).setValue('Monthly Cash Flow').setFontSize(9);
  formulaCell(sh, 29, 2, '=B28/12');
  formulaCell(sh, 29, 3, '=C28/12');
  fmtCurrency(sh, 29, 2, 1, 2);

  // ---- SECTION: Key Metrics ----
  sectionHeader(sh, 31, 'KEY RETURN METRICS', hdrColors[idx]);
  ['Metric', 'Conventional', 'DSCR Loan', 'Notes'].forEach(function(h, i) {
    colHeader(sh, 32, i + 1, h, bgColors[idx]);
  });

  sh.getRange(33, 1).setValue('Cap Rate (on Purchase Price)').setFontSize(9);
  formulaCell(sh, 33, 2, '=IF(Inputs!B10>0,B18/Inputs!B10,0)');
  sh.getRange(33, 3).setFormula('=B33').setBackground('#F5F5F5');
  fmtPercent(sh, 33, 2, 1, 2);
  noteCell(sh, 33, 4, 'NOI / Purchase Price');

  sh.getRange(34, 1).setValue('Cap Rate (All-In Cost)').setFontSize(9);
  formulaCell(sh, 34, 2, '=IF(Inputs!' + inpCol + '15>0,B18/Inputs!' + inpCol + '15,0)');
  sh.getRange(34, 3).setFormula('=B34').setBackground('#F5F5F5');
  fmtPercent(sh, 34, 2, 1, 2);
  noteCell(sh, 34, 4, 'NOI / All-In Cost');

  sh.getRange(35, 1).setValue('Gross Rent Multiplier (GRM)').setFontSize(9);
  formulaCell(sh, 35, 2, '=IF(B14>0,Inputs!B10/B14,0)');
  sh.getRange(35, 3).setFormula('=B35').setBackground('#F5F5F5');
  sh.getRange(35, 2, 1, 2).setNumberFormat('#,##0.00');
  noteCell(sh, 35, 4, 'Purchase Price / Gross Revenue');

  sh.getRange(36, 1).setValue('Cash-on-Cash Return').setFontSize(9);
  formulaCell(sh, 36, 2, '=IF(B23>0,B28/B23,0)');
  formulaCell(sh, 36, 3, '=IF(C23>0,C28/C23,0)');
  fmtPercent(sh, 36, 2, 1, 2);
  noteCell(sh, 36, 4, 'Annual CF / Down Payment');

  sh.getRange(37, 1).setValue('DSCR Ratio').setFontSize(9);
  formulaCell(sh, 37, 2, '=IF(B27>0,B18/B27,0)');
  formulaCell(sh, 37, 3, '=IF(C27>0,B18/C27,0)');
  sh.getRange(37, 2, 1, 2).setNumberFormat('#,##0.00x');
  noteCell(sh, 37, 4, 'NOI / Debt Service (>1.25 = healthy)');

  sh.getRange(38, 1).setValue('Break-Even Occupancy').setFontSize(9);
  formulaCell(sh, 38, 2, '=IF(Revenue!' + revCol + '9>0,(B17+B27)/Revenue!' + revCol + '9*100,0)');
  formulaCell(sh, 38, 3, '=IF(Revenue!' + revCol + '9>0,(B17+C27)/Revenue!' + revCol + '9*100,0)');
  sh.getRange(38, 2, 1, 2).setNumberFormat('0.0"%"');
  noteCell(sh, 38, 4, '% of summer rev needed to break even');

  // ---- SECTION: 5-Year Cash Flow Projection ----
  sectionHeader(sh, 40, '5-YEAR CASH FLOW PROJECTION', hdrColors[idx]);
  ['Year', 'Gross Revenue', 'OpEx', 'NOI', 'Conv DS', 'Conv CF', 'DSCR DS', 'DSCR CF'].forEach(function(h, i) {
    colHeader(sh, 41, i + 1, h, bgColors[idx]);
  });
  sh.setColumnWidth(1, 60);
  sh.setColumnWidth(2, 120);
  sh.setColumnWidth(3, 110);
  sh.setColumnWidth(4, 110);
  sh.setColumnWidth(5, 110);
  sh.setColumnWidth(6, 110);
  sh.setColumnWidth(7, 110);
  sh.setColumnWidth(8, 110);

  for (var yr = 1; yr <= 5; yr++) {
    const r = 41 + yr;
    sh.getRange(r, 1).setValue('Year ' + yr).setFontSize(9);
    if (yr === 1) {
      formulaCell(sh, r, 2, '=Revenue!' + revCol + '19');
      formulaCell(sh, r, 3, '=Expenses!' + revCol + '18');
    } else {
      // Reference prior year row explicitly to avoid INDIRECT issues
      formulaCell(sh, r, 2, '=B' + (r - 1) + '*(1+Inputs!B61)');
      formulaCell(sh, r, 3, '=C' + (r - 1) + '*(1+Inputs!B62)');
    }
    formulaCell(sh, r, 4, '=B' + r + '-C' + r);         // NOI
    formulaCell(sh, r, 5, '=Inputs!B24');                // Conv DS (fixed)
    formulaCell(sh, r, 6, '=D' + r + '-E' + r);          // Conv CF
    formulaCell(sh, r, 7, '=Inputs!B32');                // DSCR DS (fixed)
    formulaCell(sh, r, 8, '=D' + r + '-G' + r);          // DSCR CF
    fmtCurrency(sh, r, 2, 1, 7);
  }

  // Totals row
  const totR = 47;
  sh.getRange(totR, 1).setValue('5-Yr Total').setFontWeight('bold').setFontSize(9);
  for (var c = 2; c <= 8; c++) {
    formulaCell(sh, totR, c, '=SUM(' + columnLetter(c) + '42:' + columnLetter(c) + '46)');
    fmtCurrency(sh, totR, c);
  }
  boldRow(sh, totR, 8);
  sh.getRange(totR, 2, 1, 7).setBackground(bgColors[idx]);
}

function columnLetter(col) {
  // 1=A, 2=B, ... 8=H
  return String.fromCharCode(64 + col);
}

// ============================================================
// SUMMARY TAB
// ============================================================

function createSummaryTab(ss) {
  const sh = ss.insertSheet('Summary');
  sh.setTabColor('#0D47A1');
  freezeAndResize(sh, 2, [260, 140, 140, 140, 180]);

  // Title
  const title = sh.getRange(1, 1, 1, 5);
  title.merge();
  title.setValue('SCENARIO COMPARISON SUMMARY — Belmar STR Underwriter');
  title.setBackground('#0D47A1');
  title.setFontColor('#FFFFFF');
  title.setFontWeight('bold');
  title.setFontSize(13);

  // Column headers
  ['Metric', 'Scenario A\nLight / Cosmetic', 'Scenario B\nMedium Reno', 'Scenario C\nFull Gut', 'Notes'].forEach(function(h, i) {
    const c = sh.getRange(2, i + 1);
    c.setValue(h);
    c.setBackground(['#37474F', '#F9A825', '#EF6C00', '#B71C1C', '#37474F'][i]);
    c.setFontColor('#FFFFFF');
    c.setFontWeight('bold');
    c.setFontSize(9);
    c.setWrap(true);
  });
  sh.setRowHeight(2, 36);

  // ---- Property & CapEx ----
  sectionHeader(sh, 3, 'PROPERTY & INVESTMENT', '#263238');

  const propRows = [
    [4,  'Purchase Price',       '=Inputs!B10',           '=Inputs!B10',           '=Inputs!B10',           '',               true,  false],
    [5,  'Renovation CapEx',     '=Inputs!B12',           '=Inputs!C12',           '=Inputs!D12',           '',               true,  false],
    [6,  'All-In Cost',          '=Inputs!B15',           '=Inputs!C15',           '=Inputs!D15',           '',               true,  false],
    [7,  'After-Repair Value',   '=Inputs!B14',           '=Inputs!C14',           '=Inputs!D14',           '',               true,  false],
    [8,  'Equity at ARV',        "='Scenario A'!B9",      "='Scenario B'!B9",      "='Scenario C'!B9",      'ARV - all-in',   true,  false],
  ];

  propRows.forEach(function(row) {
    buildSummaryRow(sh, row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]);
  });
  applyBestHighlight(sh, 8, 2, 4, true); // highest equity = best

  // ---- Revenue & NOI ----
  sectionHeader(sh, 10, 'REVENUE & NOI', '#263238');

  const revRows = [
    [11, 'Gross Annual Revenue',   "='Scenario A'!B14",  "='Scenario B'!B14",  "='Scenario C'!B14",  '',             true,  false],
    [12, 'Total Operating Expenses',"='Scenario A'!B17", "='Scenario B'!B17",  "='Scenario C'!B17",  '',             true,  false],
    [13, 'NOI',                    "='Scenario A'!B18",  "='Scenario B'!B18",  "='Scenario C'!B18",  '',             true,  false],
    [14, 'OpEx Ratio',             '=Expenses!B19',      '=Expenses!C19',      '=Expenses!D19',      '% of gross rev',false, true],
  ];
  revRows.forEach(function(row) {
    buildSummaryRow(sh, row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]);
  });
  applyBestHighlight(sh, 11, 2, 4, true);   // highest revenue
  applyBestHighlight(sh, 12, 2, 4, false);  // lowest opex
  applyBestHighlight(sh, 13, 2, 4, true);   // highest NOI
  applyBestHighlight(sh, 14, 2, 4, false);  // lowest opex ratio

  // ---- Valuation Metrics ----
  sectionHeader(sh, 16, 'VALUATION METRICS', '#263238');

  const valRows = [
    [17, 'Cap Rate (on Purchase)', "='Scenario A'!B33",  "='Scenario B'!B33",  "='Scenario C'!B33",  'NOI/Purchase',   false, true],
    [18, 'Cap Rate (All-In Cost)', "='Scenario A'!B34",  "='Scenario B'!B34",  "='Scenario C'!B34",  'NOI/All-In',     false, true],
    [19, 'GRM',                   "='Scenario A'!B35",  "='Scenario B'!B35",  "='Scenario C'!B35",  'Lower = better', false, false],
  ];
  valRows.forEach(function(row) {
    buildSummaryRow(sh, row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]);
  });
  applyBestHighlight(sh, 17, 2, 4, true);
  applyBestHighlight(sh, 18, 2, 4, true);
  applyBestHighlight(sh, 19, 2, 4, false); // lower GRM = better

  // ---- Conventional Financing ----
  sectionHeader(sh, 21, 'CONVENTIONAL FINANCING RETURNS', '#1A237E');

  const convRows = [
    [22, 'Down Payment',          "='Scenario A'!B23",  "='Scenario B'!B23",  "='Scenario C'!B23",  '',               true,  false],
    [23, 'Annual Debt Service',   "='Scenario A'!B27",  "='Scenario B'!B27",  "='Scenario C'!B27",  '',               true,  false],
    [24, 'Annual Cash Flow',      "='Scenario A'!B28",  "='Scenario B'!B28",  "='Scenario C'!B28",  '',               true,  false],
    [25, 'Monthly Cash Flow',     "='Scenario A'!B29",  "='Scenario B'!B29",  "='Scenario C'!B29",  '',               true,  false],
    [26, 'Cash-on-Cash Return',   "='Scenario A'!B36",  "='Scenario B'!B36",  "='Scenario C'!B36",  '',               false, true],
    [27, 'DSCR Ratio',            "='Scenario A'!B37",  "='Scenario B'!B37",  "='Scenario C'!B37",  '>1.25 = healthy',false, false],
  ];
  convRows.forEach(function(row) {
    buildSummaryRow(sh, row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]);
  });
  applyBestHighlight(sh, 24, 2, 4, true);
  applyBestHighlight(sh, 25, 2, 4, true);
  applyBestHighlight(sh, 26, 2, 4, true);
  applyBestHighlight(sh, 27, 2, 4, true);
  // DSCR ratio: format as number
  sh.getRange(27, 2, 1, 3).setNumberFormat('#,##0.00x');

  // ---- DSCR Loan Financing ----
  sectionHeader(sh, 29, 'DSCR LOAN FINANCING RETURNS', '#1A237E');

  const dscrRows = [
    [30, 'Down Payment',          "='Scenario A'!C23",  "='Scenario B'!C23",  "='Scenario C'!C23",  '',               true,  false],
    [31, 'Annual Debt Service',   "='Scenario A'!C27",  "='Scenario B'!C27",  "='Scenario C'!C27",  '',               true,  false],
    [32, 'Annual Cash Flow',      "='Scenario A'!C28",  "='Scenario B'!C28",  "='Scenario C'!C28",  '',               true,  false],
    [33, 'Monthly Cash Flow',     "='Scenario A'!C29",  "='Scenario B'!C29",  "='Scenario C'!C29",  '',               true,  false],
    [34, 'Cash-on-Cash Return',   "='Scenario A'!C36",  "='Scenario B'!C36",  "='Scenario C'!C36",  '',               false, true],
    [35, 'DSCR Ratio',            "='Scenario A'!C37",  "='Scenario B'!C37",  "='Scenario C'!C37",  '>1.25 = healthy',false, false],
  ];
  dscrRows.forEach(function(row) {
    buildSummaryRow(sh, row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7]);
  });
  applyBestHighlight(sh, 32, 2, 4, true);
  applyBestHighlight(sh, 33, 2, 4, true);
  applyBestHighlight(sh, 34, 2, 4, true);
  applyBestHighlight(sh, 35, 2, 4, true);
  sh.getRange(35, 2, 1, 3).setNumberFormat('#,##0.00x');

  // ---- 5-Year CF Totals ----
  sectionHeader(sh, 37, '5-YEAR PROJECTION TOTALS', '#263238');
  ['', 'Scenario A', 'Scenario B', 'Scenario C', ''].forEach(function(h, i) {
    colHeader(sh, 38, i + 1, h);
  });

  const proj2 = [
    [39, '5-Yr Gross Revenue',   "='Scenario A'!B47", "='Scenario B'!B47", "='Scenario C'!B47"],
    [40, '5-Yr NOI',             "='Scenario A'!D47", "='Scenario B'!D47", "='Scenario C'!D47"],
    [41, '5-Yr Conv Cash Flow',  "='Scenario A'!F47", "='Scenario B'!F47", "='Scenario C'!F47"],
    [42, '5-Yr DSCR Cash Flow',  "='Scenario A'!H47", "='Scenario B'!H47", "='Scenario C'!H47"],
  ];
  proj2.forEach(function(row) {
    sh.getRange(row[0], 1).setValue(row[1]).setFontSize(9);
    formulaCell(sh, row[0], 2, row[2]);
    formulaCell(sh, row[0], 3, row[3]);
    formulaCell(sh, row[0], 4, row[4]);
    fmtCurrency(sh, row[0], 2, 1, 3);
  });
  applyBestHighlight(sh, 39, 2, 4, true);
  applyBestHighlight(sh, 40, 2, 4, true);
  applyBestHighlight(sh, 41, 2, 4, true);
  applyBestHighlight(sh, 42, 2, 4, true);

  // Disclaimer
  sh.getRange(44, 1, 1, 5).merge()
    .setValue('This model uses assumptions and estimates. Verify all inputs with local market data, your lender, and a licensed professional before making investment decisions.')
    .setFontSize(8).setFontStyle('italic').setFontColor('#9E9E9E').setWrap(true);
  sh.setRowHeight(44, 32);
}

// ---- Summary helpers ----

function buildSummaryRow(sh, row, label, fA, fB, fC, note, isCurrency, isPercent) {
  sh.getRange(row, 1).setValue(label).setFontSize(9);
  formulaCell(sh, row, 2, fA);
  formulaCell(sh, row, 3, fB);
  formulaCell(sh, row, 4, fC);
  noteCell(sh, row, 5, note);
  if (isCurrency) fmtCurrency(sh, row, 2, 1, 3);
  if (isPercent)  fmtPercent(sh, row, 2, 1, 3);
}

function applyBestHighlight(sh, row, startCol, endCol, highestIsBest) {
  // Use conditional formatting to green-highlight the best value in each row
  const range = sh.getRange(row, startCol, 1, endCol - startCol + 1);
  const rules = sh.getConditionalFormatRules();

  // Build a formula that is TRUE for cells equal to MAX (or MIN) of the range
  const rangeA1 = range.getA1Notation();
  var formula;
  if (highestIsBest) {
    formula = '=' + columnLetter(startCol) + row + '=MAX($' +
              columnLetter(startCol) + '$' + row + ':$' +
              columnLetter(endCol) + '$' + row + ')';
  } else {
    formula = '=' + columnLetter(startCol) + row + '=MIN($' +
              columnLetter(startCol) + '$' + row + ':$' +
              columnLetter(endCol) + '$' + row + ')';
  }

  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(formula)
    .setBackground('#C8E6C9')
    .setFontColor('#1B5E20')
    .setRanges([range])
    .build();
  rules.push(rule);
  sh.setConditionalFormatRules(rules);
}
