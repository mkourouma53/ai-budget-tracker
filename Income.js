/**
 * Income and taxes.
 *
 * The bank only sees what lands in the account. A paycheck deposit is already
 * after tax; a pay stub explains what was taken out before it arrived. Pay
 * stub rows are linked to their deposit and add up to zero cash, so nothing
 * is double counted: Income becomes gross, Taxes fills with real
 * withholding, and 401K shows under Investments.
 *
 * Before Tax income (freelance and the like) needs no rows here: the
 * Estimated Tax lines on the month tabs and Year Overview are formulas over
 * each category's Set Aside %.
 */

const QUARTERLY_DUE = [[0, 15], [3, 15], [5, 15], [8, 15]];   // Jan 15, Apr 15, Jun 15, Sep 15
const PAY_STUB_LINES = [
  { label: 'Federal tax', category: 'Federal Tax', type: 'Taxes' },
  { label: 'State tax', category: 'State Tax', type: 'Taxes' },
  { label: 'Local tax', category: 'State Tax', type: 'Taxes' },
  { label: 'Social Security', category: 'Social Security', type: 'Taxes' },
  { label: 'Medicare', category: 'Medicare', type: 'Taxes' },
  { label: '401K', category: '401K', type: 'Investments' },
  { label: 'Health insurance', category: 'Health', type: 'Expenses' },
  { label: 'Other deduction', category: DEFAULT_CATEGORY, type: 'Expenses' }
];

function uploadPayStub() {
  runAction_('Upload Pay Stub', function () {
    const theme = readTheme_();
    const template = HtmlService.createTemplateFromFile('PayStubDialog');
    template.boot = JSON.stringify({ colors: theme.colors, font: theme.font });
    SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(600).setHeight(680), 'Pay Stub');
  });
}

/** The lines of the form, each with the categories it may go to. */
function payStubInfo() {
  requireEditor_();
  return payStubInfo_();
}

function payStubInfo_() {
  const cats = readCategories_().filter(function (k) { return k.active; });
  const byType = function (type) {
    return cats.filter(function (k) { return k.type === type; }).map(function (k) { return k.name; });
  };
  // Any line can go to any category that money can be withheld into.
  const groups = ['Taxes', 'Investments', 'Savings', 'Expenses'].map(function (type) {
    return { type: type, names: byType(type) };
  });
  const lines = PAY_STUB_LINES.map(function (line) {
    const choices = byType(line.type);
    return {
      label: line.label,
      category: choices.indexOf(line.category) >= 0 ? line.category : (choices[0] || '')
    };
  });
  return { lines: lines, groups: groups, income: byType('Income'), aiEnabled: aiAvailable_() };
}

/**
 * Deposits that could be this paycheck: the net amount, within 3 days of the
 * pay date. Falls back to 10 days when nothing is that close.
 * @param {{payDate:string, net:number}} q payDate is yyyy-mm-dd
 */
function payStubFind(q) {
  requireEditor_();
  return payStubFind_(q);
}

function payStubFind_(q) {
  const date = isoToDate_(q.payDate);
  const net = Math.round(Number(q.net) * 100) / 100;
  if (!date || !(net > 0)) throw new Error('Enter the pay date and the net pay first.');
  const tx = readTx_();
  const typeOf = categoryTypes_();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const DAY = 24 * 60 * 60 * 1000;
  const found = [];
  tx.rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || r[TX.STATUS - 1] === STATUS.HIDDEN || r[TX.SOURCE - 1] === 'Pay Stub') return;
    const amount = Number(r[TX.AMOUNT - 1]) || 0;
    // A deposit is income stored positive, or money in that has not been called income yet.
    const isIncome = typeOf[r[TX.CATEGORY - 1]] === 'Income';
    if (!(isIncome ? amount > 0 : amount < 0)) return;
    if (Math.abs(Math.abs(amount) - net) > 0.005) return;
    const days = Math.round(Math.abs(d.getTime() - date.getTime()) / DAY);
    if (days > 10) return;
    found.push({
      id: String(r[TX.ID - 1]),
      date: Utilities.formatDate(d, tz, 'EEE, MMM d'),
      desc: String(r[TX.DESC - 1]),
      account: String(r[TX.ACCOUNT - 1]),
      category: String(r[TX.CATEGORY - 1]),
      days: days
    });
  });
  found.sort(function (a, b) { return a.days - b.days; });
  const close = found.filter(function (f) { return f.days <= 3; });
  return close.length ? close : found;
}

/**
 * Writes the pay stub rows, linked to the deposit. Saving again for the same
 * deposit replaces what was there.
 * @param {{depositId:string, payDate:string, gross:number, incomeCategory:string,
 *          items:Array<{label:string, category:string, amount:number}>}} a
 */
function payStubSave(a) {
  requireEditor_();
  return payStubSave_(a);
}

function payStubSave_(a) {
  return withLock_(function () {
    const tx = readTx_();
    const deposit = txById_(tx)[String(a.depositId)];
    if (!deposit) throw new Error('That deposit is no longer on the Transactions tab.');
    const typeOf = categoryTypes_();
    const date = isoToDate_(a.payDate) || deposit[TX.DATE - 1];
    const depositId = String(deposit[TX.ID - 1]);
    const months = {};
    const mark = function (d) { if (d instanceof Date) months[monthKey_(d)] = true; };

    // The deposit itself becomes income if it was not already.
    if (typeOf[deposit[TX.CATEGORY - 1]] !== 'Income') {
      const income = String(a.incomeCategory || '');
      if (typeOf[income] !== 'Income') throw new Error('Pick which income category this paycheck belongs to.');
      setCategory_(deposit, income, typeOf);
      if (Number(deposit[TX.AMOUNT - 1]) < 0) deposit[TX.AMOUNT - 1] = -Number(deposit[TX.AMOUNT - 1]);
      deposit[TX.CAT_SOURCE - 1] = 'Edited';
    }
    deposit[TX.REVIEWED - 1] = true;
    mark(deposit[TX.DATE - 1]);

    // Out with any earlier pay stub for this deposit.
    tx.rows = tx.rows.filter(function (r) {
      const old = r[TX.SOURCE - 1] === 'Pay Stub' && String(r[TX.LINKED - 1]) === depositId;
      if (old) mark(r[TX.DATE - 1]);
      return !old;
    });

    const items = (a.items || []).map(function (it) {
      return { label: String(it.label), category: String(it.category), amount: Math.round(Number(it.amount) * 100) / 100 };
    }).filter(function (it) { return it.amount > 0; });
    if (!items.length) throw new Error('Enter at least one amount that was withheld.');
    items.forEach(function (it) {
      if (!typeOf[it.category]) throw new Error('"' + it.label + '" needs a category.');
    });
    const withheld = Math.round(items.reduce(function (t, it) { return t + it.amount; }, 0) * 100) / 100;
    const base = {
      DATE: date, ACCOUNT: deposit[TX.ACCOUNT - 1], SOURCE: 'Pay Stub', LINKED: depositId,
      REVIEWED: true, CAT_SOURCE: 'Edited', PENDING: 'No', STATUS: STATUS.VISIBLE
    };
    const add = function (desc, amount, category) {
      const fields = { DESC: desc, AMOUNT: amount, CATEGORY: category, MKEY: 'pay stub' };
      Object.keys(base).forEach(function (k) { fields[k] = base[k]; });
      tx.rows.push(newTxRow_(fields));
    };
    // Income rises by exactly what was withheld, so the rows below cancel it and cash is unchanged.
    add('Pay stub: withheld before deposit', withheld, String(deposit[TX.CATEGORY - 1]));
    items.forEach(function (it) { add('Pay stub: ' + it.label, it.amount, it.category); });
    mark(date);

    writeTx_(tx);
    refreshMonthLists_(months, tx);
    const net = Number(deposit[TX.AMOUNT - 1]) || 0;
    const gross = Math.round((net + withheld) * 100) / 100;
    log_('Pay Stub', items.length + ' lines linked to a deposit');
    let note = 'Saved. Gross pay ' + money_(gross) + ' = net ' + money_(net) + ' + ' + money_(withheld) + ' withheld.';
    if (Number(a.gross) > 0 && Math.abs(Number(a.gross) - gross) > 0.01) {
      note += ' The stub says gross ' + money_(Number(a.gross)) + ', so ' + money_(Math.abs(Number(a.gross) - gross)) +
        ' is unaccounted for. Check the amounts.';
    }
    return { note: note };
  });
}

/**
 * Formula for the tax to set aside in one month: every Visible transaction
 * of that month, times the Set Aside % of its category when that category is
 * Before Tax income. Goes row by row over Transactions, because SUMIFS given
 * a list of categories only ever looks at the first one.
 * @param {string} monthExpr a cell reference or DATE(...) expression for the first of the month
 */
function estimatedTaxFormula_(ss, monthExpr) {
  const t = "'" + TABS.TX + "'!";
  const cat = ss.getRangeByName(NAMED.CATEGORIES);
  const col = function (offset) {
    return "'" + TABS.SETTINGS + "'!" +
      cat.offset(0, offset, cat.getNumRows(), 1).getA1Notation().replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  };
  const rates = '{' + col(0) + ',(' + col(3) + '="Before Tax")*' + col(4) + '/100}';
  return '=IFERROR(SUMPRODUCT((' + t + '$F$2:$F=' + monthExpr + ')*(' + t + '$G$2:$G="' + STATUS.VISIBLE + '")*' +
    'IFERROR(' + t + '$C$2:$C*VLOOKUP(' + t + '$D$2:$D,' + rates + ',2,FALSE),0)),0)';
}

function isoToDate_(text) {
  const p = String(text || '').split('-');
  if (p.length !== 3) return null;
  const d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  return isNaN(d.getTime()) ? null : d;
}

/** On open: a reminder in the two weeks before each quarterly estimated tax date, when there is Before Tax income. */
function taxReminder_() {
  try {
    const hasBeforeTax = readCategories_().some(function (k) { return k.active && k.type === 'Income' && k.taxStatus === 'Before Tax'; });
    if (!hasBeforeTax) return;
    const now = new Date();
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
    const DAY = 24 * 60 * 60 * 1000;
    const dates = [];
    [now.getFullYear(), now.getFullYear() + 1].forEach(function (y) {
      QUARTERLY_DUE.forEach(function (md) { dates.push(new Date(y, md[0], md[1])); });
    });
    const next = dates.filter(function (d) { return d.getTime() >= today; })[0];
    const days = Math.round((next.getTime() - today) / DAY);
    if (days > 14) return;
    SpreadsheetApp.getActive().toast(
      'Estimated tax payment is due ' + MONTH_NAMES[next.getMonth()] + ' ' + next.getDate() +
      (days === 0 ? ' (today)' : ' (in ' + days + (days === 1 ? ' day)' : ' days)')) +
      '. Year Overview shows what to set aside.', 'Tax reminder', 12);
  } catch (err) { /* settings not built yet */ }
}
