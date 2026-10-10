/**
 * Year Overview. Values come straight from Transactions with SUMIFS, so a
 * month counts even if its tab was never made.
 *
 * Each table sits beside the chart that explains it:
 *   band 1  Year Summary            | Income, Expenses and Amount Saved
 *   band 2  Monthly Spending | Estimated Tax | Where The Money Went
 *   band 3  Spending By Category (full width), directly above
 *   band 4  Category Breakdown
 *
 * The tab holds no data of its own except the year picker, so it is rebuilt
 * from scratch whenever categories or the theme change.
 */

const YEAR = {
  TITLE_ROW: 1, NOTE_ROW: 2,
  PICK_COL: 15, PICK_CELL: '$O$1',     // year dropdown, inside the title bar
  COL_A: 190, COL: 96, ROW_PX: 21,
  WIDTH: 16,
  TABLE_ROWS: 16,                      // title, header, 12 months, total, last line
  BAND_1: 4,
  BAND_2: 21,
  BAND_3: 38, BAND_3_ROWS: 15,
  CAT_TITLE_ROW: 54, CAT_HEADER_ROW: 55, CAT_FIRST_ROW: 56,
  SUMMARY_COL: 1, SUMMARY_WIDTH: 7,    // A:G, band 1
  SUMMARY_CHART_COL: 9,                // I:P
  SPEND_COL: 1, SPEND_WIDTH: 4,        // A:D, band 2
  TAX_COL: 6, TAX_WIDTH: 3,            // F:H, band 2
  DONUT_COL: 10                        // J:P, band 2
};
const YEAR_SECTION_TYPES = ['Expenses', 'Investments', 'Savings', 'Income', 'Taxes'];

function buildYearTab_(ss, theme) {
  let sh = ss.getSheetByName(TABS.YEAR);
  if (!sh) sh = ss.insertSheet(TABS.YEAR, 0);

  const cats = readCategories_().filter(function (c) { return c.type !== 'Transfer'; });
  ensureSize_(sh, YEAR.CAT_FIRST_ROW + cats.length + 30, YEAR.WIDTH + 1);

  // Start clean, keeping only the chosen year.
  const thisYear = new Date().getFullYear();
  let year = Number(sh.getRange(YEAR.TITLE_ROW, YEAR.PICK_COL).getValue());
  if (!(year > 1999 && year < 2101)) year = thisYear;
  const everything = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  everything.breakApart();
  sh.clear();
  everything.clearDataValidations();
  sh.clearConditionalFormatRules();
  everything.setFontFamily(theme.font).setFontSize(10).setVerticalAlignment('middle');
  sh.setHiddenGridlines(true);

  const col = function (c) { return String.fromCharCode(64 + c); };
  const pick = YEAR.PICK_CELL;
  const monthDate = function (m) { return 'DATE(' + pick + ',' + (m + 1) + ',1)'; };
  const monthName = function (m) { return '=TEXT(' + monthDate(m) + ',"mmmm")'; };
  const t = "'" + TABS.TX + "'!";
  const visible = t + '$G:$G,"' + STATUS.VISIBLE + '"';
  const byType = function (m, type, extra) {
    return '=SUMIFS(' + t + '$C:$C,' + t + '$F:$F,' + monthDate(m) + ',' + visible + ',' +
      t + '$E:$E,"' + type + '"' + (extra || '') + ')';
  };

  // --- Title bar with the year picker
  sh.getRange(YEAR.TITLE_ROW, 1).setValue('YEAR OVERVIEW');
  sh.getRange(YEAR.TITLE_ROW, YEAR.PICK_COL - 1).setValue('YEAR');
  const years = [];
  for (let y = thisYear - 4; y <= thisYear + 1; y++) years.push(String(y));
  sh.getRange(YEAR.TITLE_ROW, YEAR.PICK_COL).setValue(year).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(years, true).setAllowInvalid(true).build());
  sh.getRange(YEAR.NOTE_ROW, 1).setFormula(
    '=LET(t,TODAY(),y,YEAR(t),d,{DATE(y,1,15);DATE(y,4,15);DATE(y,6,15);DATE(y,9,15);DATE(y+1,1,15)},' +
    '"Next estimated tax payment is due "&TEXT(MIN(FILTER(d,d>=t)),"mmmm d, yyyy")&". Simple estimates, not tax advice.")');

  /**
   * One month table: title, header, 12 months, TOTAL and a last line.
   * lastLine(firstRow, lastRow, totalRow) returns the final row's values.
   */
  const monthTable = function (band, startCol, title, headers, line, lastLine, skipTotals) {
    const first = band + 2;
    const last = first + 11;
    const totalRow = last + 1;
    const rows = [headers];
    for (let m = 0; m < 12; m++) rows.push([monthName(m)].concat(line(m, first + m)));
    const total = ['TOTAL'];
    for (let i = 1; i < headers.length; i++) {
      const span = col(startCol + i) + first + ':' + col(startCol + i) + last;
      total.push(skipTotals && skipTotals.indexOf(i) >= 0 ? '' : '=SUM(' + span + ')');
    }
    rows.push(total, lastLine(first, last, totalRow));
    sh.getRange(band, startCol).setValue(title.toUpperCase());
    sh.getRange(band + 1, startCol, rows.length, headers.length).setValues(rows);
    return { band: band, col: startCol, width: headers.length, header: band + 1, first: first, last: last, total: totalRow, end: totalRow + 1 };
  };
  const averages = function (startCol, width, skip) {
    return function (first, last) {
      const out = ['AVERAGE'];
      for (let i = 1; i < width; i++) {
        const span = col(startCol + i) + first + ':' + col(startCol + i) + last;
        out.push(skip && skip.indexOf(i) >= 0 ? '' : '=IFERROR(AVERAGEIF(' + span + ',"<>0"),0)');
      }
      return out;
    };
  };

  // --- Band 1: Year Summary, the wide view with one column per type
  const S = YEAR.SUMMARY_COL;
  const summary = monthTable(YEAR.BAND_1, S, 'Year Summary',
    ['Month', 'Income', 'Taxes', 'Investments', 'Savings', 'Expenses', 'Amount Saved'],
    function (m, r) {
      return [byType(m, 'Income'), byType(m, 'Taxes'), byType(m, 'Investments'), byType(m, 'Savings'), byType(m, 'Expenses'),
        '=' + col(S + 1) + r + '-' + col(S + 2) + r + '-' + col(S + 5) + r];
    },
    averages(S, YEAR.SUMMARY_WIDTH));

  // --- Band 2: Monthly Spending, expenses only, with the change from the month before
  const P = YEAR.SPEND_COL;
  const spentCol = col(P + 1);
  const spend = monthTable(YEAR.BAND_2, P, 'Monthly Spending',
    ['Month', 'Spent', 'Spending Change', '% Change'],
    function (m, r) {
      const none = 'OR(' + spentCol + r + '=0,' + spentCol + (r - 1) + '=0)';
      const diff = spentCol + r + '-' + spentCol + (r - 1);
      return [byType(m, 'Expenses'),
        m === 0 ? '' : '=IF(' + none + ',"",' + diff + ')',
        m === 0 ? '' : '=IF(' + none + ',"",(' + diff + ')/' + spentCol + (r - 1) + ')'];
    },
    averages(P, YEAR.SPEND_WIDTH, [2, 3]), [2, 3]);

  // --- Band 2: Estimated Tax, what to set aside from Before Tax income and what was paid
  const X = YEAR.TAX_COL;
  const cat = ss.getRangeByName(NAMED.CATEGORIES);
  const catCol = function (offset) {
    return "'" + TABS.SETTINGS + "'!" +
      cat.offset(0, offset, cat.getNumRows(), 1).getA1Notation().replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  };
  const tax = monthTable(YEAR.BAND_2, X, 'Estimated Tax',
    ['Month', 'Estimated Tax', 'Tax Paid'],
    function (m) {
      return [
        estimatedTaxFormula_(ss, monthDate(m)),
        // Payments made directly. Pay stub withholding is not a payment toward estimated tax.
        byType(m, 'Taxes', ',' + t + '$J:$J,"<>Pay Stub"')];
    },
    function (first, last, totalRow) {
      return ['STILL TO SET ASIDE', '', '=' + col(X + 1) + totalRow + '-' + col(X + 2) + totalRow];
    });

  // --- Band 4: every category by month
  // Averages divide by the months that have any money in them.
  const span = function (c) { return '$' + col(c) + '$' + summary.first + ':$' + col(c) + '$' + summary.last; };
  const monthsWithData = 'MAX(1,SUMPRODUCT(--((' + span(S + 1) + '+' + span(S + 5) + ')<>0)))';
  const bud = "'" + TABS.BUDGETS + "'!";
  const headerRow = ['Category'];
  for (let m = 0; m < 12; m++) headerRow.push('=TEXT(' + monthDate(m) + ',"mmm")');
  headerRow.push('Total', 'Average', 'Budgeted');

  const rows = [headerRow];
  const kinds = ['header'];   // header | cat | total | label | gap
  let expenseRows = 0;
  const rowAt = function () { return YEAR.CAT_HEADER_ROW + rows.length; };
  const blank = function (label) {
    const r = [label || ''];
    for (let i = 1; i < YEAR.WIDTH; i++) r.push('');
    return r;
  };
  YEAR_SECTION_TYPES.forEach(function (type) {
    const list = cats.filter(function (c) { return c.type === type; });
    if (!list.length) return;
    if (type !== 'Expenses') {
      rows.push(blank()); kinds.push('gap');
      rows.push(blank(type.toUpperCase())); kinds.push('label');
    }
    const start = rowAt();
    list.forEach(function (c) {
      const r = rowAt();
      const line = [c.name];
      for (let m = 0; m < 12; m++) {
        line.push('=SUMIFS(' + t + '$C:$C,' + t + '$F:$F,' + monthDate(m) + ',' + visible + ',' + t + '$D:$D,$A' + r + ')');
      }
      line.push('=SUM(B' + r + ':M' + r + ')');
      line.push('=N' + r + '/' + monthsWithData);
      // Budgets typed on that year's month tabs, added up
      line.push('=SUMIFS(' + bud + '$C:$C,' + bud + '$B:$B,$A' + r + ',' + bud + '$A:$A,">="&DATE(' + pick +
        ',1,1),' + bud + '$A:$A,"<="&DATE(' + pick + ',12,1))');
      rows.push(line); kinds.push('cat');
    });
    const end = rowAt() - 1;
    if (type === 'Expenses') expenseRows = list.length;
    const total = ['Total ' + type];
    for (let c = 2; c <= YEAR.WIDTH; c++) total.push('=SUM(' + col(c) + start + ':' + col(c) + end + ')');
    rows.push(total); kinds.push('total');
  });
  sh.getRange(YEAR.CAT_TITLE_ROW, 1).setValue('CATEGORY BREAKDOWN');
  sh.getRange(YEAR.CAT_HEADER_ROW, 1, rows.length, YEAR.WIDTH).setValues(rows);

  // --- Number formats
  const money = '$#,##0.00';
  sh.getRange(summary.first, S + 1, 14, YEAR.SUMMARY_WIDTH - 1).setNumberFormat(money);
  sh.getRange(spend.first, P + 1, 14, 2).setNumberFormat(money);
  sh.getRange(spend.first, P + 3, 12, 1).setNumberFormat('0.0%');
  sh.getRange(tax.first, X + 1, 14, 2).setNumberFormat(money);
  sh.getRange(YEAR.CAT_FIRST_ROW, 2, rows.length - 1, YEAR.WIDTH - 1).setNumberFormat(money);

  styleYear_(sh, theme, { summary: summary, spend: spend, tax: tax }, kinds, expenseRows);
  buildYearCharts_(sh, theme, summary, expenseRows);
  return sh;
}

function styleYear_(sh, theme, tables, kinds, expenseRows) {
  const c = theme.colors;

  // Title bar. The year picker is part of it and shares its color.
  sh.getRange(YEAR.TITLE_ROW, 1, 1, YEAR.WIDTH)
    .setBackground(c['Primary']).setFontColor(c['Primary Text']).setFontFamily(theme.titleFont).setFontWeight('bold');
  sh.getRange(YEAR.TITLE_ROW, 1, 1, 8).merge().setFontSize(24);
  sh.setRowHeight(YEAR.TITLE_ROW, 56);
  sh.getRange(YEAR.TITLE_ROW, YEAR.PICK_COL - 1).setFontSize(10).setHorizontalAlignment('right');
  sh.getRange(YEAR.TITLE_ROW, YEAR.PICK_COL, 1, 2).merge().setFontSize(20).setHorizontalAlignment('center');
  sh.getRange(YEAR.NOTE_ROW, 1).setFontColor('#666666').setFontStyle('italic').setFontSize(9);
  sh.setRowHeight(YEAR.NOTE_ROW, 24);

  // The three month tables share one shape and end on the same row within their band.
  [tables.summary, tables.spend, tables.tax].forEach(function (tb) {
    styleTitleBar_(sh.getRange(tb.band, tb.col, 1, tb.width), theme);
    styleHeaderCells_(sh.getRange(tb.header, tb.col, 1, tb.width), theme);
    sh.getRange(tb.header, tb.col + 1, 1, tb.width - 1).setHorizontalAlignment('right');
    sh.getRange(tb.first, tb.col, 12, tb.width).setBackgrounds(bandRows_(12, tb.width, theme));
    sh.getRange(tb.first, tb.col, 14, 1).setFontWeight('bold');
    sh.getRange(tb.total, tb.col, 2, tb.width).setBackground(c['Table Header']).setFontWeight('bold');
    outline_(sh.getRange(tb.header, tb.col, 15, tb.width), theme);
  });
  sh.getRange(tables.tax.end, tables.tax.col, 1, 2).merge();

  // Category breakdown
  const n = kinds.length;
  styleTitleBar_(sh.getRange(YEAR.CAT_TITLE_ROW, 1, 1, YEAR.WIDTH), theme);
  const bgs = [];
  const weights = [];
  let band = 0;
  kinds.forEach(function (kind) {
    let bg = '#FFFFFF';
    let weight = 'normal';
    if (kind === 'header' || kind === 'total') { bg = c['Table Header']; weight = 'bold'; band = 0; }
    else if (kind === 'label') { bg = c['Accent']; weight = 'bold'; band = 0; }
    else if (kind === 'cat') { bg = band % 2 ? c['Band'] : '#FFFFFF'; band++; }
    const bgRow = [];
    const wRow = [];
    for (let i = 0; i < YEAR.WIDTH; i++) { bgRow.push(bg); wRow.push(weight); }
    bgs.push(bgRow);
    weights.push(wRow);
  });
  const table = sh.getRange(YEAR.CAT_HEADER_ROW, 1, n, YEAR.WIDTH);
  table.setBackgrounds(bgs).setFontWeights(weights);
  sh.getRange(YEAR.CAT_HEADER_ROW, 2, 1, YEAR.WIDTH - 1).setHorizontalAlignment('right');
  kinds.forEach(function (kind, i) {
    if (kind === 'label') {
      sh.getRange(YEAR.CAT_HEADER_ROW + i, 1).setFontColor(c['Accent Text']).setFontFamily(theme.titleFont);
    }
  });
  // Total, Average and Budgeted stand apart from the months.
  sh.getRange(YEAR.CAT_HEADER_ROW, 14, n, 1)
    .setBorder(null, true, null, null, null, null, c['Border'], SpreadsheetApp.BorderStyle.SOLID);
  outline_(table, theme);

  // Good and Bad
  const rule = function () { return SpreadsheetApp.newConditionalFormatRule(); };
  const saved = sh.getRange(tables.summary.first, tables.summary.col + 6, 14, 1);
  const change = sh.getRange(tables.spend.first, tables.spend.col + 2, 12, 2);
  const owed = sh.getRange(tables.tax.end, tables.tax.col + 2);
  const rules = [
    rule().whenNumberLessThan(0).setRanges([saved]).setBackground(c['Bad']).build(),
    rule().whenNumberGreaterThan(0).setRanges([saved]).setBackground(c['Good']).build(),
    // Spending going up is the bad direction.
    rule().whenNumberGreaterThan(0).setRanges([change]).setBackground(c['Bad']).build(),
    rule().whenNumberLessThan(0).setRanges([change]).setBackground(c['Good']).build(),
    rule().whenNumberGreaterThan(0).setRanges([owed]).setBackground(c['Bad']).build(),
    rule().whenNumberLessThanOrEqualTo(0).setRanges([owed]).setBackground(c['Good']).build()
  ];
  if (expenseRows) {
    // Year total against what was budgeted for the year.
    const r = YEAR.CAT_FIRST_ROW;
    const total = sh.getRange(r, 14, expenseRows, 1);
    rules.push(rule().whenFormulaSatisfied('=AND($P' + r + '>0,$N' + r + '>$P' + r + ')')
      .setRanges([total]).setBackground(c['Bad']).build());
    rules.push(rule().whenFormulaSatisfied('=AND($P' + r + '>0,$N' + r + '>0,$N' + r + '<=$P' + r + ')')
      .setRanges([total]).setBackground(c['Good']).build());
  }
  sh.setConditionalFormatRules(rules);

  // Every column is the same width so the months line up under one another.
  sh.setColumnWidth(1, YEAR.COL_A);
  for (let i = 2; i <= YEAR.WIDTH; i++) sh.setColumnWidth(i, YEAR.COL);
  sh.setColumnWidth(YEAR.WIDTH + 1, 24);
}

/** Each chart fills the space beside (or directly above) the table it explains. */
function buildYearCharts_(sh, theme, summary, expenseRows) {
  const width = function (firstCol, lastCol) {
    let w = 0;
    for (let i = firstCol; i <= lastCol; i++) w += (i === 1 ? YEAR.COL_A : YEAR.COL);
    return w;
  };
  const add = function (builder, title, row, column, lastCol, rows) {
    sh.insertChart(builder
      .setOption('title', title.toUpperCase())
      .setOption('titleTextStyle', { fontName: theme.titleFont, color: theme.colors['Primary'], bold: true, fontSize: 12 })
      .setOption('fontName', theme.font)
      .setOption('backgroundColor', '#FFFFFF')
      .setOption('width', width(column, lastCol))
      .setOption('height', rows * YEAR.ROW_PX - 2)
      .setPosition(row, column, 0, 0)
      .build());
  };
  const months = 13; // header + 12 rows
  const S = summary.col;

  add(sh.newChart().asComboChart()
    .addRange(sh.getRange(summary.header, S, months, 1))
    .addRange(sh.getRange(summary.header, S + 1, months, 1))
    .addRange(sh.getRange(summary.header, S + 5, months, 1))
    .addRange(sh.getRange(summary.header, S + 6, months, 1))
    .setNumHeaders(1)
    .setOption('useFirstColumnAsDomain', true)
    .setOption('legend', { position: 'bottom' })
    .setOption('seriesType', 'bars')
    .setOption('series', {
      0: { color: theme.chart[3] },
      1: { color: theme.chart[1] },
      2: { type: 'line', color: theme.colors['Primary'], lineWidth: 3, pointSize: 5 }
    }),
  'Income, Expenses and Amount Saved', YEAR.BAND_1, YEAR.SUMMARY_CHART_COL, YEAR.WIDTH, YEAR.TABLE_ROWS);

  if (!expenseRows) return;
  const colors = seriesColors_(theme, expenseRows);

  add(sh.newChart().asPieChart()
    .addRange(sh.getRange(YEAR.CAT_HEADER_ROW, 1, expenseRows + 1, 1))
    .addRange(sh.getRange(YEAR.CAT_HEADER_ROW, 14, expenseRows + 1, 1))
    .setNumHeaders(1)
    .setOption('pieHole', 0.5)
    .setOption('colors', colors)
    .setOption('legend', { position: 'labeled', textStyle: { fontSize: 10 } })
    .setOption('pieSliceText', 'none'),
  'Where The Money Went', YEAR.BAND_2, YEAR.DONUT_COL, YEAR.WIDTH, YEAR.TABLE_ROWS);

  add(sh.newChart().asColumnChart()
    .addRange(sh.getRange(YEAR.CAT_HEADER_ROW, 1, expenseRows + 1, 13))
    .setNumHeaders(1)
    .setTransposeRowsAndColumns(true)
    .setStacked()
    .setOption('colors', colors)
    .setOption('legend', { position: 'right', textStyle: { fontSize: 10 } }),
  'Spending By Category', YEAR.BAND_3, 1, YEAR.WIDTH, YEAR.BAND_3_ROWS);
}
