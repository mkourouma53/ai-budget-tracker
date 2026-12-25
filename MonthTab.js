/**
 * Month tabs: New Month, rebuilding, the dashboard formulas and
 * charts, and writing the transaction list.
 *
 * Summary tables, the banner and charts are formulas that read Transactions.
 * The transaction list is written by the script. Budgets typed on a month tab
 * are mirrored to the hidden _Budgets tab so a rebuild never loses them.
 */

function newMonth() {
  runAction_('New Month', function () {
    const ss = SpreadsheetApp.getActive();
    const ui = SpreadsheetApp.getUi();
    const existing = monthTabs_(ss);
    const suggestion = nextMonth_(existing);
    const label = monthLabel_(suggestion);
    const res = ui.prompt('New Month',
      'Which month? Type it like "' + label + '" or "' + (suggestion.getMonth() + 1) + '/' + suggestion.getFullYear() +
      '".\n\nLeave blank for ' + label + '.', ui.ButtonSet.OK_CANCEL);
    if (res.getSelectedButton() !== ui.Button.OK) return;
    const text = res.getResponseText().trim();
    const date = text ? parseMonth_(text) : suggestion;
    if (!date) throw new Error('Could not read "' + text + '" as a month. Try something like Nov 2026 or 11/2026.');

    const key = monthKey_(date);
    const already = existing.filter(function (m) { return m.meta.month === key; })[0];
    if (already) {
      ss.setActiveSheet(already.sh);
      ui.alert(monthLabel_(date) + ' already has a tab.');
      return;
    }
    const sh = addMonth_(ss, date);
    ss.setActiveSheet(sh);
    ss.toast(monthLabel_(date) + ' is ready. Budgets are prefilled from Settings; change them in the yellow cells.', 'Finance', 8);
  });
}

/** The month after the newest tab, or this month when there is none. */
function nextMonth_(existing) {
  if (!existing.length) return firstOfMonth_(new Date());
  const newest = existing[0].date;
  return new Date(newest.getFullYear(), newest.getMonth() + 1, 1);
}

/** Creates a month's tab and puts it in its place. */
function addMonth_(ss, date) {
  const sh = buildMonthTab_(ss, date, null, null);
  orderTabs_(ss);
  return sh;
}

/** Rebuilds a month tab in place, keeping every budget typed on it. */
function rebuildMonthTab_(ss, sh, meta) {
  const budgets = readTabBudgets_(sh, meta);
  saveBudgets_(ss, meta.month, budgets);
  buildMonthTab_(ss, monthKeyToDate_(meta.month), sh, budgets);
}

/**
 * Builds the whole dashboard for one month.
 * @param {Sheet} sh existing tab to rebuild, or null to create one
 * @param {Object} keepBudgets category -> amount typed on the tab, or null
 */
function buildMonthTab_(ss, monthDate, sh, keepBudgets) {
  const L = LAYOUT;
  const theme = readTheme_();
  const c = theme.colors;
  const key = monthKey_(monthDate);
  if (!sh) sh = ss.insertSheet(monthLabel_(monthDate));

  const tx = readTx_();
  const allCats = readCategories_();
  const typeOf = {};
  allCats.forEach(function (k) { typeOf[k.name] = k.type; });

  // A category shows if it is active, or if this month already has money in it.
  const used = {};
  tx.rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (d instanceof Date && monthKey_(d) === key && r[TX.STATUS - 1] !== STATUS.HIDDEN) used[r[TX.CATEGORY - 1]] = true;
  });
  // An open month (this month or later, or the newest tab) follows the active
  // categories on Settings. A closed month keeps the categories it was planned
  // with, so adding a category later never rewrites an old month's budget. Any
  // month also shows a category once money is actually assigned to it there.
  const saved = readBudgets_(ss, key);
  const existing = monthTabs_(ss);
  const newestKey = existing.length ? existing[0].meta.month : key;
  const open = key >= monthKey_(new Date()) || key >= newestKey || !Object.keys(saved).length;
  const catsOf = function (type) {
    return allCats.filter(function (k) {
      if (k.type !== type) return false;
      if (k.name === REPAYMENT_CATEGORY) return !!used[k.name];   // a holding place, shown only while in use
      return used[k.name] || (open ? k.active : saved[k.name] !== undefined);
    });
  };
  const budgetOf = function (k) {
    if (keepBudgets && keepBudgets[k.name] !== undefined) return keepBudgets[k.name];
    if (saved[k.name] !== undefined) return saved[k.name];
    return open ? k.budget : 0;
  };

  // ---- Clean slate
  sh.getCharts().forEach(function (ch) { sh.removeChart(ch); });
  ensureSize_(sh, 250, L.LAST_COL);
  const all = sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns());
  all.breakApart();
  sh.clear();
  all.clearDataValidations();
  sh.clearConditionalFormatRules();
  all.setFontFamily(theme.font).setFontSize(10).setVerticalAlignment('middle');
  sh.setHiddenGridlines(true);
  L.COL_WIDTHS.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.hideColumns(L.ID_COL);
  sh.showColumns(L.HELPER_COL, 2);

  // ---- Where every table goes
  const lists = {
    Income: catsOf('Income'), Taxes: catsOf('Taxes'), Investments: catsOf('Investments'),
    Savings: catsOf('Savings'), Expenses: catsOf('Expenses')
  };
  const plan = {};
  const place = function (name, row, count) {
    plan[name] = { title: row, header: row + 1, first: row + 2, count: count, total: row + 2 + count };
    return plan[name].total + 2;
  };
  // Top group. Two columns that always end on the same row: each holds one
  // chart, and the chart in the shorter column grows to take up the slack.
  //   left   Income Allocation chart, Income, Taxes
  //   right  Income Allocation table, Budget vs Actual chart, Investments, Savings
  const size = function (count) { return count + 3; };       // title, header, rows, total
  const nIncome = Math.max(1, lists.Income.length);
  const nTaxes = lists.Taxes.length + 1;                      // plus the Estimated Tax row
  const nInv = Math.max(1, lists.Investments.length);
  const nSav = Math.max(1, lists.Savings.length);
  const leftFixed = 1 + size(nIncome) + 1 + size(nTaxes);
  const rightFixed = size(4) + 1 + 1 + size(nInv) + 1 + size(nSav);
  const topRows = Math.max(leftFixed, rightFixed) + L.TOP_CHART_MIN_ROWS;
  const chartL = topRows - leftFixed;
  const chartR = topRows - rightFixed;
  const bandA = L.BODY_ROW;
  let row = place('Income', bandA + chartL + 1, nIncome);
  place('Taxes', row, nTaxes);
  const bvaRow = place('Alloc', bandA, 4);
  row = place('Investments', bvaRow + chartR + 1, nInv);
  place('Savings', row, nSav);
  // Bottom group
  const bandB = bandA + topRows + 1;
  const expCount = Math.max(1, lists.Expenses.length);
  place('Expenses', bandB, expCount);
  const bandBRows = Math.max(expCount + 3, L.BAND_B_MIN_ROWS);
  const bandC = bandB + bandBRows + 1;
  const listTitle = bandC;
  const dailyEnd = place('Daily', bandC + L.DAILY_CHART_ROWS + 1, 31);
  ensureSize_(sh, Math.max(listTitle, dailyEnd) + 200, L.LAST_COL);
  const bands = { a: bandA, aRows: chartL, bva: bvaRow, bvaRows: chartR, b: bandB, bRows: bandBRows, c: bandC };

  // ---- Formula pieces
  const M = L.MONTH_CELL;
  const t = "'" + TABS.TX + "'!";
  const vis = t + '$G:$G,"' + STATUS.VISIBLE + '"';
  const letter = function (col) { return String.fromCharCode(64 + col); };
  const sumCat = function (cell) {
    return '=SUMIFS(' + t + '$C:$C,' + t + '$F:$F,' + M + ',' + vis + ',' + t + '$D:$D,' + cell + ')';
  };
  const sumOf = function (col, p) { return '=SUM(' + letter(col) + p.first + ':' + letter(col) + (p.first + p.count - 1) + ')'; };
  const pad = function (rows, width) {
    if (rows.length) return rows;
    const blank = [];
    for (let i = 0; i < width; i++) blank.push('');
    return [blank];
  };
  const money = '$#,##0.00';
  const B = L.LEFT_COL;       // B
  const H = L.RIGHT_COL;      // H
  const tables = [];          // remembered in the tab's layout note for budget saving

  // ---- Left block: Income
  let p = plan.Income;
  putTable_(sh, theme, {
    row: p.title, col: B, spans: L.SPANS_LEFT, title: 'Income',
    headers: ['Source', 'Date', 'Expected', 'Actual'],
    rows: pad(lists.Income.map(function (k, i) {
      const r = p.first + i;
      return [k.name,
        '=IFERROR(1/(1/MAXIFS(' + t + '$A:$A,' + t + '$F:$F,' + M + ',' + vis + ',' + t + '$D:$D,$B' + r + ')),"")',
        budgetOf(k), sumCat('$B' + r)];
    }), 4),
    total: ['TOTAL', '', sumOf(B + 3, p), sumOf(B + 4, p)],
    formats: { 1: 'm/d', 2: money, 3: money },
    input: lists.Income.length ? [2] : []
  });
  tables.push({ type: 'Income', first: p.first, count: lists.Income.length, nameCol: B, inputCol: B + 3 });
  const incomeActual = '$' + letter(B + 4) + '$' + p.total;

  // ---- Taxes
  p = plan.Taxes;
  const cat = ss.getRangeByName(NAMED.CATEGORIES);
  const catCol = function (offset) {
    return "'" + TABS.SETTINGS + "'!" +
      cat.offset(0, offset, cat.getNumRows(), 1).getA1Notation().replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  };
  const taxRows = lists.Taxes.map(function (k, i) {
    return [k.name, budgetOf(k), sumCat('$B' + (p.first + i))];
  });
  // Money to set aside from Before Tax income. An estimate, not spending.
  taxRows.push(['Estimated Tax (set aside)',
    estimatedTaxFormula_(ss, M), '']);
  putTable_(sh, theme, {
    row: p.title, col: B, spans: L.SPANS_TAXES, title: 'Taxes',
    headers: ['Source', 'Expected', 'Actual'],
    rows: taxRows,
    total: ['TOTAL', sumOf(B + 3, p), sumOf(B + 4, p)],
    formats: { 1: money, 2: money },
    input: lists.Taxes.length ? [1] : [], inputRows: lists.Taxes.length
  });
  tables.push({ type: 'Taxes', first: p.first, count: lists.Taxes.length, nameCol: B, inputCol: B + 3 });

  // ---- Investments, Savings, Expenses share one shape
  let usedPct = null;
  const budgetTable = function (type, col, spans, spentLabel, withBar) {
    const q = plan[type];
    const list = lists[type];
    const bud = col + spans[0];
    const spent = bud + 1;
    const left = spent + 1;
    const bar = function (r) {
      return '=IF(' + letter(bud) + r + '>0,SPARKLINE(MAX(0,MIN(1,' + letter(spent) + r + '/' + letter(bud) + r +
        ')),{"charttype","bar";"max",1;"color1",IF(' + letter(spent) + r + '>' + letter(bud) + r + ',"' +
        c['Negative Text'] + '","' + c['Primary'] + '")}),"")';
    };
    // A cell cannot hold a bar and a number at once, so the percent sits right beside its bar.
    const pct = function (r) {
      return '=IF(' + letter(bud) + r + '>0,' + letter(spent) + r + '/' + letter(bud) + r + ',"")';
    };
    const headers = ['Category', 'Budget', spentLabel, 'Remaining'];
    const total = ['TOTAL', sumOf(bud, q), sumOf(spent, q), sumOf(left, q)];
    const formats = { 1: money, 2: money, 3: money };
    if (withBar) { headers.push('Used', ''); total.push(bar(q.total), pct(q.total)); formats[5] = '0%'; }
    putTable_(sh, theme, {
      row: q.title, col: col, spans: spans, title: type,
      headers: headers,
      rows: pad(list.map(function (k, i) {
        const r = q.first + i;
        const line = [k.name, budgetOf(k), sumCat('$' + letter(col) + r), '=' + letter(bud) + r + '-' + letter(spent) + r];
        if (withBar) line.push(bar(r), pct(r));
        return line;
      }), headers.length),
      total: total,
      formats: formats,
      input: list.length ? [1] : []
    });
    if (withBar) {
      sh.getRange(q.header, left + 1, 1, 2).merge().setHorizontalAlignment('center');
      sh.getRange(q.first, left + 2, q.count + 1, 1).setHorizontalAlignment('center').setFontWeight('bold');
      usedPct = sh.getRange(q.first, left + 2, q.count + 1, 1);
    }
    tables.push({ type: type, first: q.first, count: list.length, nameCol: col, inputCol: bud });
    return { budget: '$' + letter(bud) + '$' + q.total, actual: '$' + letter(spent) + '$' + q.total, left: left };
  };
  const inv = budgetTable('Investments', H, L.SPANS_SMALL_RIGHT, 'Spent', false);
  const sav = budgetTable('Savings', H, L.SPANS_SMALL_RIGHT, 'Saved', false);
  const exp = budgetTable('Expenses', H, L.SPANS_EXPENSES, 'Spent', true);
  const tax = {
    budget: '$' + letter(B + 3) + '$' + plan.Taxes.total,
    actual: '$' + letter(B + 4) + '$' + plan.Taxes.total
  };

  // ---- Income Allocation
  p = plan.Alloc;
  const aBud = H + 2;   // J
  const aAct = H + 4;   // L
  const allocRow = function (name, src, i) {
    const r = p.first + i;
    return [name, '=' + src.budget,
      '=IFERROR(' + letter(aBud) + r + '/$' + letter(aBud) + '$' + p.total + ',0)',
      '=' + src.actual,
      '=IFERROR(' + letter(aAct) + r + '/' + incomeActual + ',0)'];
  };
  putTable_(sh, theme, {
    row: p.title, col: H, spans: L.SPANS_RIGHT, title: 'Income Allocation',
    headers: ['Category', 'Budget', '% Budget', 'Actual', '% of Income'],
    rows: [allocRow('Investments', inv, 0), allocRow('Expenses', exp, 1), allocRow('Savings', sav, 2), allocRow('Taxes', tax, 3)],
    total: ['TOTAL', sumOf(aBud, p), sumOf(aBud + 1, p), sumOf(aAct, p), sumOf(aAct + 1, p)],
    formats: { 1: money, 2: '0.0%', 3: money, 4: '0.0%' },
    input: []
  });

  // ---- Daily Funds
  p = plan.Daily;
  const dayRows = [];
  const helper = [['In', 'Out']];
  for (let i = 0; i < 31; i++) {
    const r = p.first + i;
    const day = '$' + letter(H) + r;
    const byType = function (type) {
      return '=IF(' + day + '="","",SUMIFS(' + t + '$C:$C,' + t + '$A:$A,' + day + ',' + vis + ',' + t + '$E:$E,"' + type + '"))';
    };
    dayRows.push([
      i < 28 ? '=' + M + '+' + i : '=IF(MONTH(' + M + '+' + i + ')=MONTH(' + M + '),' + M + '+' + i + ',"")',
      byType('Income'), byType('Taxes'), byType('Investments'), byType('Savings'), byType('Expenses'),
      '=IF(' + day + '="","",' + letter(H + 1) + r + '-' + letter(H + 2) + r + '-' + letter(H + 3) + r + '-' +
        letter(H + 4) + r + '-' + letter(H + 5) + r + ')'
    ]);
    const change = letter(H + 6) + r;
    helper.push(['=IF(' + day + '="","",MAX(0,' + change + '))', '=IF(' + day + '="","",MIN(0,' + change + '))']);
  }
  const dayTotal = ['TOTAL'];
  for (let j = 1; j < 7; j++) dayTotal.push(sumOf(H + j, p));
  putTable_(sh, theme, {
    row: p.title, col: H, spans: L.SPANS_DAILY, title: 'Daily Funds',
    headers: ['Date', 'Income', 'Taxes', 'Invest', 'Savings', 'Expenses', 'Change'],
    rows: dayRows, total: dayTotal,
    formats: { 0: 'ddd m/d', 1: money, 2: money, 3: money, 4: money, 5: money, 6: money },
    input: []
  });
  sh.getRange(p.first, H, 31, 1).setHorizontalAlignment('left');
  sh.getRange(p.header, L.HELPER_COL, 32, 2).setValues(helper);

  // ---- Banner
  const top = L.BANNER_ROW;
  sh.setRowHeight(1, 8);
  sh.setRowHeight(top, 24);
  sh.setRowHeight(top + 1, 34);
  sh.setRowHeight(top + 2, 10);
  sh.getRange(top, B, 2, 13).setBackground(c['Primary']).setFontColor(c['Primary Text']);
  sh.getRange(top, B, 2, 3).merge().setValue(monthDate).setNumberFormat('mmmm')
    .setFontFamily(theme.titleFont).setFontSize(28).setFontWeight('bold').setHorizontalAlignment('left');
  // Waiting count, right beside the Review button at the right end of the banner.
  // It is a cell because a button cannot change its own text.
  const waiting = 'COUNTIFS(' + t + '$F:$F,' + M + ',' + vis + ',' + t + '$E:$E,"<>Transfer"';
  sh.getRange(top, H, 2, 3).merge()
    .setFormula('=LET(n,' + waiting + ')-' + waiting + ',' + t + '$H:$H,TRUE),IF(n>0,n&" to review","All reviewed"))')
    .setFontSize(11).setFontWeight('bold').setHorizontalAlignment('right');

  // ---- KPI cards
  const kpi = {
    income: '=' + incomeActual,
    // Expenses only, so Budget, Amount Spent and Left To Spend are on the same basis.
    budget: '=' + exp.budget,
    spent: '=' + exp.actual,
    // Expenses budget minus what has been spent: positive while under budget.
    left: '=' + exp.budget + '-' + exp.actual,
    // Income minus taxes paid minus spending. Investments and savings count as saved.
    saved: '=' + incomeActual + '-' + tax.actual + '-' + exp.actual
  };
  sh.setRowHeight(L.KPI_LABEL_ROW, 22);
  sh.setRowHeight(L.KPI_VALUE_ROW, 40);
  sh.setRowHeight(L.KPI_VALUE_ROW + 1, 12);
  L.KPI.forEach(function (card) {
    const bg = card.signed ? c['Good'] : c['Table Header'];
    const fg = '#000000';
    sh.getRange(L.KPI_LABEL_ROW, card.col, 1, card.span).merge().setValue(card.label)
      .setFontFamily(theme.titleFont).setFontSize(8).setFontWeight('bold').setFontColor('#666666')
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('bottom');
    sh.getRange(L.KPI_VALUE_ROW, card.col, 1, card.span).merge().setFormula(kpi[card.key])
      .setNumberFormat(money).setFontFamily(theme.titleFont).setFontSize(18).setFontWeight('bold').setFontColor(fg)
      .setBackground(bg).setHorizontalAlignment('center');
    const box = sh.getRange(L.KPI_LABEL_ROW, card.col, 2, card.span);
    // White side borders read as gaps between cards; a Primary underline ties them to the banner.
    box.setBorder(null, true, null, true, null, null, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
    box.setBorder(null, null, true, null, null, null, c['Primary'], SpreadsheetApp.BorderStyle.SOLID_THICK);
  });

  // ---- Good and Bad
  const rule = function () { return SpreadsheetApp.newConditionalFormatRule(); };
  const remaining = [
    sh.getRange(plan.Investments.first, inv.left, plan.Investments.count + 1, 1),
    sh.getRange(plan.Savings.first, sav.left, plan.Savings.count + 1, 1),
    sh.getRange(plan.Expenses.first, exp.left, plan.Expenses.count + 1, 1)
  ];
  const change = [sh.getRange(plan.Daily.first, H + 6, 32, 1)];
  sh.setConditionalFormatRules([
    rule().whenNumberLessThan(0).setRanges(remaining).setBackground(c['Bad']).build(),
    rule().whenNumberGreaterThanOrEqualTo(0).setRanges(remaining).setBackground(c['Good']).build(),
    rule().whenNumberLessThan(0).setRanges(change).setBackground(c['Bad']).build(),
    rule().whenNumberGreaterThan(0).setRanges(change).setBackground(c['Good']).build(),
    rule().whenNumberGreaterThan(1).setRanges([usedPct]).setFontColor(c['Negative Text']).build()
  ].concat(savedCardRules_(sh, theme)));

  // ---- Ring helper, then charts
  sh.getRange(L.RING_ROW, L.HELPER_COL, 3, 2).setValues([
    ['Left To Spend', 'Amount'],
    ['Spent', '=MAX(0,' + exp.actual + ')'],
    ['Left', '=MAX(0,' + exp.budget + '-' + exp.actual + ')']
  ]);
  sh.getRange(1, L.HELPER_COL, sh.getMaxRows(), 2).setFontColor('#FFFFFF').setFontSize(1);
  // Charts are sized in rows, so every row below the cards is forced to one height.
  sh.setRowHeightsForced(L.BODY_ROW, Math.max(listTitle, dailyEnd) - L.BODY_ROW + 2, L.ROW_PX);
  buildMonthCharts_(sh, theme, plan, lists.Expenses.length, bands);

  // ---- Transaction list
  sh.getRange(listTitle, B).setValue('TRANSACTIONS');
  styleTitleBar_(sh.getRange(listTitle, B, 1, L.LIST.WIDTH), theme);
  sh.getRange(listTitle + 1, B, 1, L.LIST.WIDTH).setValues([['Date', 'Description', 'Category', 'Amount', 'Hide']]);
  styleHeaderCells_(sh.getRange(listTitle + 1, B, 1, L.LIST.WIDTH), theme);
  sh.getRange(listTitle + 1, L.LIST.AMOUNT, 1, 2).setHorizontalAlignment('center');

  const meta = {
    month: key,
    cats: allCats.filter(function (k) {
      return lists[k.type] && lists[k.type].indexOf(k) >= 0;
    }).map(function (k) { return k.name; }),
    tables: tables,
    list: { first: listTitle + 2, count: 0 },
    add: { first: listTitle + 3 }
  };
  refreshMonthList_(sh, meta, tx, typeOf, theme);
  try {
    addMonthButtons_(sh, theme);
  } catch (err) {
    log_('Error', 'Buttons on ' + sh.getName() + ': ' + (err && err.message ? err.message : err));
  }
  return sh;
}

/** Signed cards read at a glance: Good color at zero or more, Bad color with red figures below zero. */
function savedCardRules_(sh, theme) {
  const c = theme.colors;
  const rules = [];
  LAYOUT.KPI.filter(function (k) { return k.signed; }).forEach(function (card) {
    const value = '$' + String.fromCharCode(64 + card.col) + '$' + LAYOUT.KPI_VALUE_ROW;
    const range = sh.getRange(LAYOUT.KPI_LABEL_ROW, card.col, 2, card.span);
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + value + '<0').setRanges([range])
      .setBackground(c['Bad']).setFontColor(c['Negative Text']).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + value + '>=0').setRanges([range])
      .setBackground(c['Good']).build());
  });
  return rules;
}

/**
 * Review and Ask AI buttons at the right end of the banner. A button only
 * appears once the feature behind it exists.
 *
 * A button already on the tab is never removed and re-added: Sheets loses an
 * image inserted in the same run that removed one. It is kept in place and,
 * when its art is out of date (a renamed button, a light or dark theme), its
 * picture is swapped.
 */
function addMonthButtons_(sh, theme) {
  const art = contrast_(theme.colors['Primary']) === '#FFFFFF' ? 'light' : 'dark';
  const offsetY = Math.round((24 + 34 - BUTTON_SIZE.height) / 2);
  const blobOf = function (b) {
    return Utilities.newBlob(Utilities.base64Decode(BUTTON_ART[b.key][art]), 'image/png', b.key + '.png');
  };
  const wanted = LAYOUT.BUTTONS.filter(function (b) { return typeof globalThis[b.fn] === 'function'; });
  const have = {};
  sh.getImages().forEach(function (img) {
    // A button is recognized by the column it sits in, so an older version of it is still found.
    const col = img.getAnchorCell().getColumn();
    const spec = wanted.filter(function (b) { return b.col === col && !have[b.key]; })[0];
    if (!spec) return;
    have[spec.key] = true;
    const tag = spec.key + ':' + art;
    if (img.getAltTextTitle() !== tag) img = img.replace(blobOf(spec)).setAltTextTitle(tag);
    img.setAnchorCell(sh.getRange(LAYOUT.BANNER_ROW, spec.col)).setAnchorCellXOffset(4).setAnchorCellYOffset(offsetY)
      .setWidth(BUTTON_SIZE.width).setHeight(BUTTON_SIZE.height).assignScript(spec.fn);
  });
  wanted.forEach(function (b) {
    if (have[b.key]) return;
    sh.insertImage(blobOf(b), b.col, LAYOUT.BANNER_ROW, 4, offsetY)
      .setWidth(BUTTON_SIZE.width).setHeight(BUTTON_SIZE.height)
      .setAltTextTitle(b.key + ':' + art)
      .assignScript(b.fn);
  });
  SpreadsheetApp.flush();
  logButtons_(sh, wanted);
}

/** Records what buttons a tab ends up with, so a missing one can be traced. No data, only positions. */
function logButtons_(sh, wanted) {
  try {
    const found = sh.getImages().map(function (img) {
      const cell = img.getAnchorCell();
      return (img.getAltTextTitle() || 'untagged') + ' at ' + cell.getA1Notation() + ' ' + img.getWidth() + 'x' + img.getHeight() +
        ' script=' + (img.getScript() || 'none');
    });
    log_('Buttons', sh.getName() + ': wanted ' + wanted.map(function (b) { return b.key; }).join('+') +
      '; found ' + (found.length ? found.join(' | ') : 'none'));
  } catch (err) {
    try { log_('Error', 'Buttons check: ' + (err && err.message ? err.message : err)); } catch (ignore) { /* nothing more to do */ }
  }
}

/**
 * Writes one styled table. Logical columns can span several sheet columns.
 * o: { row, col, spans, title, headers, rows, total, formats:{logical:format}, input:[logical], inputRows }
 */
function putTable_(sh, theme, o) {
  const c = theme.colors;
  const offs = [];
  let width = 0;
  o.spans.forEach(function (s) { offs.push(width); width += s; });
  const expand = function (logical) {
    const out = [];
    for (let i = 0; i < width; i++) out.push('');
    logical.forEach(function (v, j) { out[offs[j]] = v; });
    return out;
  };
  const n = o.rows.length;
  sh.getRange(o.row, o.col).setValue(String(o.title).toUpperCase());
  styleTitleBar_(sh.getRange(o.row, o.col, 1, width), theme);
  sh.getRange(o.row + 1, o.col, n + 2, width)
    .setValues([expand(o.headers)].concat(o.rows.map(expand), [expand(o.total)]));
  o.spans.forEach(function (s, j) {
    if (s > 1) sh.getRange(o.row + 1, o.col + offs[j], n + 2, s).mergeAcross();
  });

  styleHeaderCells_(sh.getRange(o.row + 1, o.col, 1, width), theme);
  sh.getRange(o.row + 1, o.col, 1, width).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
  if (width > o.spans[0]) {
    sh.getRange(o.row + 1, o.col + o.spans[0], n + 2, width - o.spans[0]).setHorizontalAlignment('right');
  }
  sh.getRange(o.row + 2, o.col, n, width).setBackgrounds(bandRows_(n, width, theme));
  sh.getRange(o.row + 2 + n, o.col, 1, width).setBackground(c['Table Header']).setFontWeight('bold');
  Object.keys(o.formats || {}).forEach(function (j) {
    sh.getRange(o.row + 2, o.col + offs[j], n + 1, o.spans[j]).setNumberFormat(o.formats[j]);
  });
  (o.input || []).forEach(function (j) {
    const rows = o.inputRows === undefined ? n : o.inputRows;
    if (rows > 0) sh.getRange(o.row + 2, o.col + offs[j], rows, o.spans[j]).setBackground(c['Input']);
  });
  outline_(sh.getRange(o.row + 1, o.col, n + 2, width), theme);
}

/**
 * Six charts, each beside the table it explains:
 *   top     Income Allocation donut beside the Income Allocation table, Budget vs Actual under that table
 *   band B  Left To Spend and Expenses Percentage above Expenses Spend, left of the Expenses table
 *   band C  Daily Cash Flow, directly above Daily Funds
 */
function buildMonthCharts_(sh, theme, plan, expenseCount, bands) {
  const L = LAYOUT;
  const c = theme.colors;
  const H = L.RIGHT_COL;
  const blockWidth = function (firstCol, lastCol) {
    let w = 0;
    for (let i = firstCol; i <= lastCol; i++) w += L.COL_WIDTHS[i - 1];
    return w;
  };
  const leftW = blockWidth(L.LEFT_COL, L.LEFT_COL + 4);
  const rightW = blockWidth(H, H + 6);
  const half = Math.floor((leftW - L.CHART_GAP) / 2);
  const px = function (rows) { return rows * L.ROW_PX - 3; };
  // slot: { col: block's first column, x: pixels in from it, row, width, rows }
  const add = function (builder, title, slot) {
    let x = slot.x;
    let col = slot.col;
    while (x >= L.COL_WIDTHS[col - 1]) { x -= L.COL_WIDTHS[col - 1]; col++; }
    sh.insertChart(builder
      .setOption('title', title.toUpperCase())
      .setOption('titleTextStyle', { fontName: theme.titleFont, color: c['Primary'], bold: true, fontSize: 11 })
      .setOption('fontName', theme.font)
      .setOption('backgroundColor', '#FFFFFF')
      .setOption('width', slot.width)
      .setOption('height', px(slot.rows))
      .setPosition(slot.row, col, x, 1)
      .build());
  };
  const col = function (p, column, extra) { return sh.getRange(p.header, column, p.count + 1 + (extra || 0), 1); };
  const small = { fontSize: 9 };
  const n = Math.max(1, expenseCount);
  const B = L.LEFT_COL;
  const second = half + L.CHART_GAP;

  // Band A
  add(sh.newChart().asPieChart()
    .addRange(col(plan.Alloc, H))
    .addRange(col(plan.Alloc, H + 4))
    .setNumHeaders(1)
    .setOption('pieHole', 0.5)
    .setOption('colors', theme.chart.slice(0, 4))
    .setOption('pieSliceText', 'percentage')
    .setOption('legend', { position: 'right', textStyle: small }),
  'Income Allocation', { col: B, x: 0, row: bands.a, width: leftW, rows: bands.aRows });

  add(sh.newChart().asColumnChart()
    .addRange(col(plan.Alloc, H))
    .addRange(col(plan.Alloc, H + 2))
    .addRange(col(plan.Alloc, H + 4))
    .setNumHeaders(1)
    .setOption('colors', [theme.chart[0], theme.chart[1]])
    .setOption('legend', { position: 'bottom', textStyle: small })
    .setOption('hAxis', { textStyle: { fontSize: 8 } }),
  'Budget vs Actual', { col: H, x: 0, row: bands.bva, width: rightW, rows: bands.bvaRows });

  // Band B
  add(sh.newChart().asPieChart()
    .addRange(sh.getRange(L.RING_ROW, L.HELPER_COL, 3, 2))
    .setNumHeaders(1)
    .setOption('pieHole', 0.62)
    .setOption('colors', [c['Primary'], c['Accent']])
    .setOption('pieSliceText', 'value')
    .setOption('pieSliceTextStyle', { fontSize: 9 })
    .setOption('legend', { position: 'bottom', textStyle: small }),
  'Left To Spend', { col: B, x: 0, row: bands.b, width: half, rows: L.PAIR_ROWS });

  add(sh.newChart().asPieChart()
    .addRange(sh.getRange(plan.Expenses.header, H, n + 1, 1))
    .addRange(sh.getRange(plan.Expenses.header, H + 3, n + 1, 1))
    .setNumHeaders(1)
    .setOption('pieHole', 0.5)
    .setOption('colors', seriesColors_(theme, n))
    .setOption('pieSliceText', 'none')
    .setOption('legend', { position: 'right', textStyle: { fontSize: 8 } }),
  'Expenses Percentage', { col: B, x: second, row: bands.b, width: half, rows: L.PAIR_ROWS });

  add(sh.newChart().asColumnChart()
    .addRange(sh.getRange(plan.Expenses.header, H, n + 1, 1))
    .addRange(sh.getRange(plan.Expenses.header, H + 2, n + 1, 1))
    .addRange(sh.getRange(plan.Expenses.header, H + 3, n + 1, 1))
    .setNumHeaders(1)
    .setOption('colors', [theme.chart[0], theme.chart[1]])
    .setOption('legend', { position: 'top', textStyle: small })
    .setOption('hAxis', { slantedText: true, slantedTextAngle: 45, textStyle: { fontSize: 8 } }),
  'Expenses Spend', { col: B, x: 0, row: bands.b + L.PAIR_ROWS, width: leftW, rows: bands.bRows - L.PAIR_ROWS });

  // Band C
  add(sh.newChart().asColumnChart()
    .addRange(col(plan.Daily, H, -1))
    .addRange(col(plan.Daily, L.HELPER_COL, -1))
    .addRange(col(plan.Daily, L.HELPER_COL + 1, -1))
    .setNumHeaders(1)
    .setStacked()
    .setOption('colors', [c['Good'], c['Bad']])
    .setOption('useFirstColumnAsDomain', true)
    .setOption('legend', { position: 'none' })
    .setOption('hAxis', { format: 'd', textStyle: { fontSize: 8 } }),
  'Daily Cash Flow', { col: H, x: 0, row: bands.c, width: rightW, rows: L.DAILY_CHART_ROWS });
}

/**
 * What a month's list shows, in order: Visible rows except Transfers, oldest
 * first, with linked repayments under their expense and members under their group.
 * @return {Array<{row:Array, depth:number, date:Date, amount:number}>}
 */
function monthListRows_(tx, month, typeOf) {
  // This month's rows. Group header rows are added below, once for each group with something this month.
  const mine = tx.rows.filter(function (r) {
    const d = r[TX.DATE - 1];
    return d instanceof Date && monthKey_(d) === month && !isGroupRow_(r) &&
      r[TX.STATUS - 1] !== STATUS.HIDDEN && typeOf[r[TX.CATEGORY - 1]] !== 'Transfer';
  });
  const byId = txById_(tx);
  const here = {};
  mine.forEach(function (r) { here[String(r[TX.ID - 1])] = true; });
  // The group above a row: its own group, or the group of the member it repays.
  const groupAbove = function (r) {
    const parent = byId[String(r[TX.LINKED - 1])];
    if (isGroupRow_(parent)) return parent;
    return parent ? groupOf_(byId, parent) : null;
  };
  const groups = {};
  mine.forEach(function (r) {
    const g = groupAbove(r);
    if (g && g[TX.STATUS - 1] !== STATUS.HIDDEN) groups[String(g[TX.ID - 1])] = g;
  });
  const children = {};
  const parents = [];
  const firstDate = {};      // group id -> its first date this month, where its header is placed
  mine.forEach(function (r) {
    const link = String(r[TX.LINKED - 1]);
    const id = String(r[TX.ID - 1]);
    let parentId = '';
    if (link && link !== id && (here[link] || groups[link])) parentId = link;
    else if (link && groupAbove(r) && groups[String(groupAbove(r)[TX.ID - 1])]) parentId = String(groupAbove(r)[TX.ID - 1]);
    if (parentId) (children[parentId] = children[parentId] || []).push(r);
    else parents.push(r);
    const g = groupAbove(r);
    if (g) {
      const gid = String(g[TX.ID - 1]);
      const d = r[TX.DATE - 1];
      if (!firstDate[gid] || d < firstDate[gid]) firstDate[gid] = d;
    }
  });
  Object.keys(groups).forEach(function (gid) { parents.push(groups[gid]); });
  const dateOf = function (r) { return isGroupRow_(r) ? firstDate[String(r[TX.ID - 1])] : r[TX.DATE - 1]; };
  const byDate = function (a, b) { return dateOf(a) - dateOf(b); };
  parents.sort(byDate);

  const out = [];
  const walk = function (r, depth) {
    // A group's header shows this month's part of it: members less what was repaid.
    out.push({ row: r, depth: depth, date: dateOf(r), amount: isGroupRow_(r) ? groupNet_(tx, String(r[TX.ID - 1]), month) : r[TX.AMOUNT - 1] });
    (children[String(r[TX.ID - 1])] || []).sort(byDate).forEach(function (k) { walk(k, Math.min(depth + 1, 2)); });
  };
  parents.forEach(function (r) { walk(r, 0); });
  return out;
}

/**
 * Rewrites the transaction list from Transactions: this month's Visible rows
 * except Transfers, oldest first, with linked repayments under their expense.
 * Rows half typed in the add area are kept.
 */
function refreshMonthList_(sh, meta, tx, typeOf, theme) {
  const L = LAYOUT;
  const ss = SpreadsheetApp.getActive();
  tx = tx || readTx_();
  theme = theme || readTheme_();
  if (!typeOf) {
    typeOf = {};
    readCategories_().forEach(function (k) { typeOf[k.name] = k.type; });
  }
  const c = theme.colors;
  const first = meta.list.first;
  const W = L.LIST.WIDTH;

  // What is half typed in the add area right now
  const oldAdd = sh.getRange(meta.add.first, L.LEFT_COL, L.ADD_ROWS, W).getValues()
    .filter(function (r) { return r[0] !== '' || r[1] !== '' || r[2] !== '' || r[3] !== ''; });

  const lines = monthListRows_(tx, meta.month, typeOf);

  const ids = [];
  const values = [];
  const bgs = [];
  const descFormats = [];
  const amountColors = [];
  const weights = [];
  lines.forEach(function (line) {
    const r = line.row;
    const group = isGroupRow_(r);
    const unreviewed = !group && r[TX.REVIEWED - 1] !== true;
    const bg = unreviewed ? c['Unreviewed'] : (group ? c['Table Header'] : (values.length % 2 ? c['Band'] : '#FFFFFF'));
    ids.push([String(r[TX.ID - 1])]);
    values.push([line.date, r[TX.DESC - 1], r[TX.CATEGORY - 1], line.amount, false]);
    bgs.push([bg, bg, bg, bg, bg]);
    descFormats.push([line.depth === 0 ? '@' : (line.depth === 1 ? '"      ↳ "@' : '"             ↳ "@')]);
    amountColors.push([Number(line.amount) < 0 ? c['Negative Text'] : '#000000']);
    weights.push([group ? 'bold' : 'normal']);
  });

  // Clear the old list and add area, then write the new one.
  const n = values.length;
  const oldEnd = meta.add.first + L.ADD_ROWS - 1;
  const newEnd = first + n + L.ADD_ROWS;
  ensureSize_(sh, newEnd + 30, L.LAST_COL);
  const wipe = sh.getRange(first, L.ID_COL, Math.max(oldEnd, newEnd) - first + 1, W + 1);
  wipe.breakApart();
  wipe.clear();
  wipe.clearDataValidations();
  wipe.setFontFamily(theme.font).setFontSize(10).setVerticalAlignment('middle');

  const catRule = categoryValidation_(ss);
  const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  const dress = function (row, count) {
    sh.getRange(row, L.LIST.DATE, count, 1).setNumberFormat('m/d/yy').setHorizontalAlignment('left');
    sh.getRange(row, L.LIST.CATEGORY, count, 1).setDataValidation(catRule);
    sh.getRange(row, L.LIST.AMOUNT, count, 1).setNumberFormat('$#,##0.00');
    sh.getRange(row, L.LIST.HIDE, count, 1).setDataValidation(checkbox).setHorizontalAlignment('center');
  };
  if (n) {
    sh.getRange(first, L.ID_COL, n, 1).setNumberFormat('@').setValues(ids);
    sh.getRange(first, L.LEFT_COL, n, W).setValues(values).setBackgrounds(bgs);
    dress(first, n);
    sh.getRange(first, L.LIST.DESC, n, 1).setNumberFormats(descFormats);
    sh.getRange(first, L.LIST.AMOUNT, n, 1).setFontColors(amountColors);
    sh.getRange(first, L.LIST.DESC, n, 1).setFontWeights(weights);
  }

  const labelRow = first + n;
  sh.getRange(labelRow, L.LEFT_COL, 1, W).merge()
    .setValue('Add a transaction: fill in Date, Description and Amount on a yellow line')
    .setBackground(c['Table Header']).setFontStyle('italic').setFontColor('#666666');
  const addFirst = labelRow + 1;
  sh.getRange(addFirst, L.LEFT_COL, L.ADD_ROWS, W).setBackground(c['Input']);
  dress(addFirst, L.ADD_ROWS);
  sh.getRange(addFirst, L.LIST.DESC, L.ADD_ROWS, 1).setNumberFormat('@');
  if (oldAdd.length) sh.getRange(addFirst, L.LEFT_COL, oldAdd.length, W).setValues(oldAdd);
  outline_(sh.getRange(first - 1, L.LEFT_COL, n + L.ADD_ROWS + 2, W), theme);

  sh.setRowHeightsForced(first, n + L.ADD_ROWS + 1, L.ROW_PX);

  meta.list.count = n;
  meta.add.first = addFirst;
  sh.getRange(LAYOUT.META_CELL).setValue(JSON.stringify(meta));
}

/** Refreshes the list on every month tab whose month is in `keys`, or on all of them when keys is null. */
function refreshMonthLists_(keys, tx) {
  const ss = SpreadsheetApp.getActive();
  // Months whose rows moved only because a linked expense changed category.
  if (keys && tx && tx.touched) {
    keys = Object.assign({}, keys);
    Object.keys(tx.touched).forEach(function (k) { keys[k] = true; });
  }
  const tabs = monthTabs_(ss).filter(function (m) { return !keys || keys[m.meta.month]; });
  if (!tabs.length) return 0;
  tx = tx || readTx_();
  const theme = readTheme_();
  const typeOf = {};
  readCategories_().forEach(function (k) { typeOf[k.name] = k.type; });
  tabs.forEach(function (m) {
    const known = {};
    (m.meta.cats || []).forEach(function (name) { known[name] = true; });
    const missing = m.meta.cats && tx.rows.some(function (r) {
      const d = r[TX.DATE - 1];
      const name = r[TX.CATEGORY - 1];
      return d instanceof Date && monthKey_(d) === m.meta.month && r[TX.STATUS - 1] !== STATUS.HIDDEN &&
        typeOf[name] && typeOf[name] !== 'Transfer' && !known[name];
    });
    if (missing) rebuildMonthTab_(ss, m.sh, m.meta);
    else refreshMonthList_(m.sh, m.meta, tx, typeOf, theme);
  });
  return tabs.length;
}

/** The layout note a month tab keeps in A1, or null when the sheet is not a month tab. */
function monthMeta_(sh) {
  const raw = sh.getRange(LAYOUT.META_CELL).getValue();
  if (typeof raw !== 'string' || raw.charAt(0) !== '{') return null;
  try {
    const meta = JSON.parse(raw);
    return meta && meta.month && meta.list ? meta : null;
  } catch (err) {
    return null;
  }
}

/** Every month tab, newest first. */
function monthTabs_(ss) {
  const out = [];
  ss.getSheets().forEach(function (sh) {
    const name = sh.getName();
    if (name === TABS.YEAR || name === TABS.TX || name === TABS.RULES || name === TABS.SETTINGS || name.charAt(0) === '_') return;
    const meta = monthMeta_(sh);
    if (meta) out.push({ sh: sh, meta: meta, date: monthKeyToDate_(meta.month) });
  });
  return out.sort(function (a, b) { return b.date - a.date; });
}

/** Budgets and expected amounts currently typed on the tab, by category. */
function readTabBudgets_(sh, meta) {
  const out = {};
  (meta.tables || []).forEach(function (tbl) {
    if (!tbl.count) return;
    const names = sh.getRange(tbl.first, tbl.nameCol, tbl.count, 1).getValues();
    const amounts = sh.getRange(tbl.first, tbl.inputCol, tbl.count, 1).getValues();
    names.forEach(function (r, i) {
      const name = String(r[0]).trim();
      if (name) out[name] = Number(amounts[i][0]) || 0;
    });
  });
  return out;
}

/** Budgets saved for one month: category -> amount. */
function readBudgets_(ss, key) {
  const out = {};
  const sh = ss.getSheetByName(TABS.BUDGETS);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    if (r[0] instanceof Date && monthKey_(r[0]) === key) out[String(r[1])] = Number(r[2]) || 0;
  });
  return out;
}

/** Replaces the saved budgets of one month. */
function saveBudgets_(ss, key, budgets) {
  const sh = ss.getSheetByName(TABS.BUDGETS);
  if (!sh) return;
  const last = sh.getLastRow();
  const keep = last < 2 ? [] : sh.getRange(2, 1, last - 1, 3).getValues().filter(function (r) {
    return r[0] instanceof Date && monthKey_(r[0]) !== key;
  });
  const month = monthKeyToDate_(key);
  Object.keys(budgets).forEach(function (name) { keep.push([month, name, budgets[name]]); });
  if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
  if (keep.length) {
    ensureSize_(sh, keep.length + 1, 3);
    sh.getRange(2, 1, keep.length, 3).setValues(keep);
  }
}

function firstOfMonth_(date) {
  return new Date(date.getFullYear(), date.getMonth(), 1);
}

const MONTH_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/** "Jul 2026" */
function monthLabel_(date) {
  return MONTH_NAMES[date.getMonth()] + ' ' + date.getFullYear();
}

/** Reads "Nov 2026", "November 2026", "11/2026" or "2026-11". */
function parseMonth_(text) {
  let m = /^([A-Za-z]{3,})\.?\s+(\d{4})$/.exec(text);
  if (m) {
    const want = m[1].slice(0, 3).toLowerCase();
    for (let i = 0; i < 12; i++) {
      if (MONTH_NAMES[i].toLowerCase() === want) return new Date(Number(m[2]), i, 1);
    }
    return null;
  }
  m = /^(\d{1,2})[\/\-](\d{4})$/.exec(text);
  if (m && m[1] >= 1 && m[1] <= 12) return new Date(Number(m[2]), Number(m[1]) - 1, 1);
  m = /^(\d{4})-(\d{1,2})$/.exec(text);
  if (m && m[2] >= 1 && m[2] <= 12) return new Date(Number(m[1]), Number(m[2]) - 1, 1);
  return null;
}
