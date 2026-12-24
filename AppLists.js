/**
 * App API, second part: the Transactions, Budgets, Categories, Rules, Banks
 * and Log screens. Budgets, categories and rules carry the values the phone
 * showed when they were changed (`was`, or a rule's `print`), and are not
 * saved over something newer on the sheet.
 */

const APP_LOG_ROWS = 200;
// Categories the script looks up by name. The phone does not rename them.
function appFixedName_(name) { return [DEFAULT_CATEGORY, REPAYMENT_CATEGORY, TRANSFER_CATEGORY, WAGES_CATEGORY].indexOf(name) >= 0; }

/** Thrown when the sheet has moved on since the phone read it: the sheet's version is kept. */
function appConflict_(what) {
  const err = new Error(what + ' changed in the sheet, so the sheet\'s version was kept.');
  err.appConflict = true;
  return err;
}

// ------------------------------------------------------------- Transactions

/** Every transaction, newest first, as short lines: the phone filters them. One is read in full with appItem_. */
function appTransactions_() {
  const rows = readTx_().rows.filter(function (r) { return r[TX.DATE - 1] instanceof Date; }).map(function (r) {
    return [String(r[TX.ID - 1]), ymd_(r[TX.DATE - 1]), String(r[TX.DESC - 1]), Number(r[TX.AMOUNT - 1]) || 0, String(r[TX.CATEGORY - 1]),
      String(r[TX.ACCOUNT - 1]), String(r[TX.SOURCE - 1]), r[TX.STATUS - 1] === STATUS.HIDDEN ? 1 : 0, r[TX.REVIEWED - 1] === true ? 1 : 0];
  });
  return { rows: rows, pick: appPick_(readCategories_()), theme: appTheme_() };
}

/** One transaction with everything the editor needs. memberId is a row inside it when it is a group. */
function appItem_(id) {
  const tx = readTx_();
  const row = txById_(tx)[String(id)];
  if (!row) throw appError_('GONE', 'That transaction is no longer in the sheet.');
  const item = reviewItemMaker_(tx, categoryTypes_())(row);
  item.depth = 0;
  item.isGroup = isGroupRow_(row);
  item.manual = row[TX.SOURCE - 1] === 'Manual';
  item.hidden = row[TX.STATUS - 1] === STATUS.HIDDEN;
  item.print = appPrint_(row);
  let memberId = '';
  if (item.isGroup) {
    item.amount = groupNet_(tx, item.id);
    const member = tx.rows.filter(function (r) { return String(r[TX.LINKED - 1]) === item.id && Number(r[TX.AMOUNT - 1]) >= 0; })[0];
    memberId = member ? String(member[TX.ID - 1]) : '';
  }
  return { item: item, memberId: memberId };
}

/** Status back to Visible, as on the Transactions tab. */
function appShow_(c) {
  const tx = readTx_();
  const row = txById_(tx)[String(c.id)];
  if (!row) throw new Error('That transaction is no longer on the Transactions tab.');
  row[TX.STATUS - 1] = STATUS.VISIBLE;
  writeTx_(tx);
  const months = {};
  if (row[TX.DATE - 1] instanceof Date) months[monthKey_(row[TX.DATE - 1])] = true;
  if (isGroupRow_(row)) groupRows_(tx, String(c.id)).forEach(function (r) {
    if (r[TX.DATE - 1] instanceof Date) months[monthKey_(r[TX.DATE - 1])] = true;
  });
  return { note: '', months: Object.keys(months) };
}

// ------------------------------------------------------------------ Budgets

/** Every category's budget for one month, as typed on its tab, beside the default on Settings. */
function appBudgets_(wanted) {
  const tabs = monthTabs_(SpreadsheetApp.getActive());
  const now = monthKey_(new Date());
  const find = function (key) { return tabs.filter(function (m) { return m.meta.month === key; })[0]; };
  const tab = find(String(wanted || '')) || find(now) || tabs[0];
  const typed = tab ? readTabBudgets_(tab.sh, tab.meta) : {};
  return {
    month: tab ? tab.meta.month : '',
    label: tab ? monthLabel_(tab.date) : '',
    months: tabs.map(function (t) { return { key: t.meta.month, label: monthLabel_(t.date) }; }).reverse(),
    rows: readCategories_().filter(function (k) { return k.type !== 'Transfer' && (k.active || typed[k.name] !== undefined); }).map(function (k) {
      return { name: k.name, type: k.type, budget: typed[k.name] === undefined ? null : typed[k.name], fallback: k.budget };
    }),
    theme: appTheme_()
  };
}

function appAmount_(v) {
  if (typeof v !== 'number' || !isFinite(v)) throw new Error('That is not an amount.');
  return Math.round(v * 100) / 100;
}

/** Types a budget into its cell on the month tab, and saves it as an edit there does. */
function appBudget_(c) {
  const ss = SpreadsheetApp.getActive();
  const amount = appAmount_(c.amount);
  const tab = monthTabs_(ss).filter(function (m) { return m.meta.month === c.month; })[0];
  if (!tab) throw new Error('There is no tab for that month.');
  let cell = null;
  (tab.meta.tables || []).forEach(function (t) {
    if (!t.count) return;
    tab.sh.getRange(t.first, t.nameCol, t.count, 1).getValues().forEach(function (r, i) {
      if (String(r[0]).trim() === c.category) cell = tab.sh.getRange(t.first + i, t.inputCol);
    });
  });
  if (!cell) throw new Error('"' + c.category + '" is not on that month.');
  if ((Number(cell.getValue()) || 0) !== c.was) throw appConflict_('The budget for ' + c.category);
  cell.setValue(amount);
  saveBudgets_(ss, tab.meta.month, readTabBudgets_(tab.sh, tab.meta));
  return {};
}

/** The default budget on Settings, which fills in new months. */
function appDefault_(c) {
  const amount = appAmount_(c.amount);
  const at = appCategoryRow_(c.category);
  if ((Number(at.values[2]) || 0) !== c.was) throw appConflict_('The default for ' + c.category);
  at.range.getCell(at.index + 1, 3).setValue(amount);
  return {};
}

// --------------------------------------------------------------- Categories

function appCategories_() {
  return {
    types: TYPES,
    rows: readCategories_().map(function (k) {
      return {
        name: k.name, type: k.type, taxStatus: k.taxStatus, setAside: k.setAside, shareable: k.shareable, active: k.active,
        fixed: appFixedName_(k.name)
      };
    }),
    theme: appTheme_()
  };
}

function appCategoryRow_(name) {
  const range = SpreadsheetApp.getActive().getRangeByName(NAMED.CATEGORIES);
  const values = range.getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === name) return { range: range, index: i, values: values[i], all: values };
  }
  throw appConflict_('"' + name + '"');
}

/** Checks a category as typed on the phone and gives it back as its cells, without the budget. */
function appCategoryFields_(v, taken) {
  const name = String(v && v.name || '').trim();
  if (!name) throw new Error('Give the category a name.');
  if (/^[=+@]/.test(name)) throw new Error('A name cannot start with ' + name.charAt(0) + '.');
  if (taken.some(function (t) { return t.toLowerCase() === name.toLowerCase(); })) throw new Error('"' + name + '" already exists.');
  if (TYPES.indexOf(v.type) < 0) throw new Error('Pick a type.');
  if (['', 'After Tax', 'Before Tax'].indexOf(v.taxStatus) < 0) throw new Error('Pick a tax status.');
  if (typeof v.setAside !== 'number' || !(v.setAside >= 0 && v.setAside <= 100)) throw new Error('Set aside is a percent from 0 to 100.');
  return { name: name, type: v.type, taxStatus: v.taxStatus, setAside: v.setAside || '', shareable: v.shareable === true, active: v.active === true };
}

function appCategory_(c) {
  const ss = SpreadsheetApp.getActive();
  const was = c.was || {};
  const at = appCategoryRow_(String(was.name || ''));
  const names = at.all.map(function (r) { return String(r[0]).trim(); }).filter(function (n, i) { return n && i !== at.index; });
  const now = at.values;
  if (String(now[1]).trim() !== was.type || String(now[3]).trim() !== was.taxStatus || (Number(now[4]) || 0) !== was.setAside ||
      (now[5] === true) !== was.shareable || (now[6] === true) !== was.active) throw appConflict_('"' + was.name + '"');
  const to = appCategoryFields_(c.to, names);
  const renamed = to.name !== was.name;
  if (renamed && appFixedName_(was.name)) throw new Error('"' + was.name + '" is used by the workbook itself and keeps its name.');
  const row = at.range.getRow() + at.index;
  const col = at.range.getColumn();
  const sh = at.range.getSheet();
  sh.getRange(row, col, 1, 2).setValues([[to.name, to.type]]);
  sh.getRange(row, col + 3, 1, 4).setValues([[to.taxStatus, to.setAside, to.shareable, to.active]]);
  SpreadsheetApp.flush();
  if (renamed) renameEverywhere_(ss, was.name, to.name);
  if (to.type !== was.type || to.active !== was.active) categoriesChanged_(ss, sh);
  return { note: renamed ? '"' + was.name + '" is now "' + to.name + '" everywhere.' : '' };
}

function appCategoryAdd_(c) {
  const ss = SpreadsheetApp.getActive();
  const range = ss.getRangeByName(NAMED.CATEGORIES);
  const values = range.getValues();
  const names = values.map(function (r) { return String(r[0]).trim(); });
  const to = appCategoryFields_(Object.assign({}, c.to, { active: true }), names.filter(Boolean));
  const free = names.indexOf('');
  if (free < 0) throw new Error('The category list on Settings is full.');
  range.getSheet().getRange(range.getRow() + free, range.getColumn(), 1, SET.CAT_WIDTH)
    .setValues([[to.name, to.type, 0, to.taxStatus, to.setAside, to.shareable, true]]);
  SpreadsheetApp.flush();
  categoriesChanged_(ss, range.getSheet());
  return { note: 'Added ' + to.name + '.' };
}

/** Puts the categories in a new order. The list must hold the same names the sheet has. */
function appCategoryOrder_(c) {
  const ss = SpreadsheetApp.getActive();
  const range = ss.getRangeByName(NAMED.CATEGORIES);
  const byName = {};
  const names = [];
  range.getValues().forEach(function (r) {
    const name = String(r[0]).trim();
    if (name) { names.push(name); byName[name] = r; }
  });
  const order = (Array.isArray(c.names) ? c.names : []).map(String);
  if (order.slice().sort().join('\n') !== names.slice().sort().join('\n')) throw appConflict_('The category list');
  const width = range.getNumColumns();
  const blank = range.getNumRows() - order.length;
  const sh = range.getSheet();
  sh.getRange(range.getRow(), range.getColumn(), order.length, width).setValues(order.map(function (n) { return byName[n]; }));
  // Lines left empty between categories have moved to the end.
  if (blank > 0) sh.getRange(range.getRow() + order.length, range.getColumn(), blank, width).clearContent();
  SpreadsheetApp.flush();
  categoriesChanged_(ss, sh);
  return { note: 'Order saved.' };
}

// -------------------------------------------------------------------- Rules

/** Every rule on the tab, switched off ones included. */
function appRuleRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.RULES);
  if (!sh) throw new Error('The Rules tab is missing. Run Finance > Setup > Repair Workbook.');
  ruleColumns_(sh);
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, RULE_HEADERS.length).getValues();
  return { sh: sh, rows: rows };
}

function appRulePrint_(r) {
  return appHash_([RULE.MATCH, RULE.MATCH_TYPE, RULE.ACCOUNT, RULE.CATEGORY, RULE.ALSO_HIDE, RULE.ACTIVE]
    .map(function (c) { return String(r[c - 1]); }).join('\n')).slice(0, 12);
}

function appRules_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const rows = [];
  appRuleRows_().rows.forEach(function (r, i) {
    if (String(r[RULE.MATCH - 1]).trim() === '') return;
    const last = r[RULE.LAST_USED - 1];
    rows.push({
      row: i + 2, print: appRulePrint_(r), match: String(r[RULE.MATCH - 1]), matchType: String(r[RULE.MATCH_TYPE - 1]).trim(),
      account: String(r[RULE.ACCOUNT - 1]).trim(), category: String(r[RULE.CATEGORY - 1]).trim(),
      hide: r[RULE.ALSO_HIDE - 1] === true, active: r[RULE.ACTIVE - 1] === true, by: String(r[RULE.CREATED_BY - 1]),
      used: Number(r[RULE.TIMES_USED - 1]) || 0, last: last instanceof Date ? Utilities.formatDate(last, tz, 'MMM d, yyyy') : ''
    });
  });
  return { rows: rows, accounts: ruleAccountChoices_(), categories: appPick_(readCategories_()).categories, theme: appTheme_() };
}

/** The sheet row of a rule the phone showed. Rules move when others are added or removed, so it is known by its content. */
function appFindRule_(rows, row, print) {
  const same = [];
  rows.forEach(function (r, i) {
    if (String(r[RULE.MATCH - 1]).trim() !== '' && appRulePrint_(r) === print) same.push(i + 2);
  });
  if (same.indexOf(row) >= 0) return row;
  if (same.length === 1) return same[0];
  throw appConflict_('That rule');
}

/** Adds a rule (no print) or changes one, then applies the rules as an edit on the Rules tab does. */
function appRule_(c) {
  const v = c.to || {};
  const match = String(v.match || '').trim();
  if (!normalize_(match)) throw new Error('A rule needs words to match.');
  if (/^[=+@]/.test(match)) throw new Error('The words cannot start with ' + match.charAt(0) + '.');
  if (['Merchant', 'Contains'].indexOf(v.matchType) < 0) throw new Error('Pick Merchant or Contains.');
  if (!categoryTypes_()[v.category]) throw new Error('That category is not on Settings.');
  const account = String(v.account || '').trim();
  const at = appRuleRows_();
  const width = RULE_HEADERS.length;
  let row;
  let cells;
  if (c.print) {
    row = appFindRule_(at.rows, c.row, c.print);
    cells = at.rows[row - 2].slice();
  } else {
    let used = at.rows.length;
    while (used && String(at.rows[used - 1][RULE.MATCH - 1]).trim() === '') used--;
    row = used + 2;
    cells = ruleRow_({ match: match, type: v.matchType, category: v.category, by: 'Phone' });
    ensureSize_(at.sh, row, width);
  }
  if (account && account !== String(cells[RULE.ACCOUNT - 1]).trim() && ruleAccountChoices_().indexOf(account) < 0) throw new Error('That account is not on Transactions.');
  cells[RULE.MATCH - 1] = match;
  cells[RULE.MATCH_TYPE - 1] = v.matchType;
  cells[RULE.ACCOUNT - 1] = account;
  cells[RULE.CATEGORY - 1] = v.category;
  cells[RULE.ALSO_HIDE - 1] = v.hide === true;
  cells[RULE.ACTIVE - 1] = v.active !== false;
  at.sh.getRange(row, 1, 1, width).setValues([cells]);
  dressRuleRows_(SpreadsheetApp.getActive(), at.sh);
  SpreadsheetApp.flush();
  const res = applyRulesNow_();
  return { note: 'Rule saved.' + (res.changed || res.hidden
    ? ' ' + res.changed + (res.changed === 1 ? ' transaction' : ' transactions') + ' recategorized' + (res.hidden ? ', ' + res.hidden + ' hidden' : '') + '.' : '') };
}

/** Removes a rule's line. Transactions keep the category it gave them, as they do on the sheet. */
function appRuleDelete_(c) {
  const at = appRuleRows_();
  at.sh.deleteRow(appFindRule_(at.rows, c.row, c.print));
  return { note: 'Rule deleted. Transactions keep their category.' };
}

// ------------------------------------------------------------ Banks and log

/** What Connection Status shows. Nothing else about a bank leaves the script, least of all its token. */
function appBanks_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return {
    rows: listItems_().map(function (it) {
      return {
        name: String(it.name), ok: !it.error, state: it.error ? String(it.error) : (it.historyDone ? 'OK' : 'Importing history'),
        last: it.lastSync ? Utilities.formatDate(new Date(it.lastSync), tz, 'MMM d, h:mm a') : 'never',
        accounts: (it.accounts || []).map(String)
      };
    }),
    theme: appTheme_()
  };
}

function appLog_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TABS.LOG);
  const last = sh ? Math.min(sh.getLastRow(), APP_LOG_ROWS + 1) : 0;
  const tz = ss.getSpreadsheetTimeZone();
  return {
    rows: last < 2 ? [] : sh.getRange(2, 1, last - 1, 3).getValues().map(function (r) {
      return { time: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'MMM d, h:mm a') : String(r[0]), event: String(r[1]), detail: String(r[2]) };
    }),
    theme: appTheme_()
  };
}
