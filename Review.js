/**
 * Review sidebar: walks through every unreviewed Visible transaction.
 * Functions without a trailing underscore are called from Review.html.
 */

function openReview() {
  runAction_('Review', function () {
    const ss = SpreadsheetApp.getActive();
    const meta = monthMeta_(ss.getActiveSheet());
    const theme = readTheme_();
    const template = HtmlService.createTemplateFromFile('ReviewSidebar');
    template.boot = JSON.stringify({
      month: meta ? meta.month : null,
      monthLabel: meta ? monthLabel_(monthKeyToDate_(meta.month)) : '',
      colors: theme.colors,
      font: theme.font
    });
    SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('Review'));
  });
}

/**
 * The review queue, oldest first.
 * @param {string|null} month "2026-07", or null for every month
 * @param {string=} show '' for the normal queue: waiting, without transfers and card payments.
 *   'transactions' for everything waiting, those included. 'reviewed' for everything already reviewed.
 */
function reviewGetQueue(month, show) {
  requireEditor_();
  return reviewGetQueue_(month, show);
}

function reviewGetQueue_(month, show) {
  const tx = readTx_();
  const typeOf = {};
  const categories = [];
  const income = [];
  readCategories_().forEach(function (k) {
    typeOf[k.name] = k.type;
    if (k.active) categories.push(k.name);
    if (k.active && k.type === 'Income') income.push(k.name);
  });
  const itemOf = reviewItemMaker_(tx, typeOf);
  const items = [];
  tx.rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || isGroupRow_(r)) return;
    if (r[TX.STATUS - 1] === STATUS.HIDDEN) return;
    const reviewed = r[TX.REVIEWED - 1] === true;
    if (reviewed !== (show === 'reviewed')) return;
    const isTransfer = typeOf[r[TX.CATEGORY - 1]] === 'Transfer';
    if (isTransfer && !show) return;
    const key = monthKey_(d);
    if (month && key !== month) return;
    items.push(itemOf(r));
  });
  // Waiting rows first, oldest first; already reviewed ones after them, newest first.
  items.sort(function (a, b) {
    if (a.reviewed !== b.reviewed) return a.reviewed ? 1 : -1;
    return a.reviewed ? b.time - a.time : a.time - b.time;
  });
  return { items: items, categories: categories, income: income, transfer: TRANSFER_CATEGORY };
}

/** Returns a function that describes one transaction the way a review card needs it. */
function reviewItemMaker_(tx, typeOf) {
  const sameMerchant = {};
  tx.rows.forEach(function (r) {
    const key = String(r[TX.MKEY - 1]);
    if (key) sameMerchant[key] = (sameMerchant[key] || 0) + 1;
  });
  const repaid = {};       // expense id -> { total, count } of repayments linked to it
  tx.rows.forEach(function (r) {
    const link = String(r[TX.LINKED - 1]);
    if (!link || r[TX.STATUS - 1] === STATUS.HIDDEN || r[TX.SOURCE - 1] === 'Pay Stub') return;
    repaid[link] = repaid[link] || { total: 0, count: 0 };
    repaid[link].total += -(Number(r[TX.AMOUNT - 1]) || 0);
    repaid[link].count++;
  });
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const locks = dateLocks_();
  const byId = txById_(tx);
  return function (r) {
    const d = r[TX.DATE - 1];
    const mkey = String(r[TX.MKEY - 1]);
    const amount = Number(r[TX.AMOUNT - 1]) || 0;
    const type = typeOf[r[TX.CATEGORY - 1]];
    const id = String(r[TX.ID - 1]);
    const group = groupOf_(byId, r);
    return {
      reviewed: r[TX.REVIEWED - 1] === true,
      transfer: type === 'Transfer',
      // 'in': money that came in and is not income, so it may be a friend paying the owner back.
      // 'out': an expense friends may have repaid.
      kind: (r[TX.CATEGORY - 1] === REPAYMENT_CATEGORY || (type !== 'Income' && amount < 0)) ? 'in'
        : (type === 'Expenses' && amount > 0 ? 'out' : ''),
      linked: String(r[TX.LINKED - 1]) !== '' && !group,
      group: group ? String(group[TX.DESC - 1]) : '',
      repaid: repaid[id] || null,
      id: String(r[TX.ID - 1]),
      time: d.getTime(),
      month: monthKey_(d),
      date: Utilities.formatDate(d, tz, 'EEE, MMM d, yyyy'),
      iso: ymd_(d),
      // The date can be changed on bank and statement rows, and then sticks through syncs.
      dateEditable: datesCanLock_(r) || r[TX.SOURCE - 1] === 'Manual',
      bankDate: locks[id] ? (locks[id].bank ? Utilities.formatDate(isoToDate_(locks[id].bank), tz, 'MMM d') : 'unknown') : '',
      desc: String(r[TX.DESC - 1]),
      amount: Number(r[TX.AMOUNT - 1]) || 0,
      account: String(r[TX.ACCOUNT - 1]),
      accountLabel: String(r[TX.ACCOUNT - 1]) ? accountLabel_(r[TX.ACCOUNT - 1]) : '',
      category: String(r[TX.CATEGORY - 1]),
      source: String(r[TX.CAT_SOURCE - 1]),
      others: mkey ? sameMerchant[mkey] - 1 : 0
    };
  };
}

/**
 * One review action.
 * @param {{id:string, type:string, category:string, always:boolean, account:boolean}} a
 *   account: the rule saved is for this transaction's account only
 *   type is approve, category or hide
 * @return {{note:string, months:string[]}}
 */
function reviewAct(a) {
  requireEditor_();
  return reviewAct_(a);
}

function reviewAct_(a) {
  return withLock_(function () {
    const tx = readTx_();
    const row = txById_(tx)[String(a.id)];
    if (!row) return { note: 'That transaction is no longer on the Transactions tab.', months: [] };
    const months = {};
    const d = row[TX.DATE - 1];
    if (d instanceof Date) months[monthKey_(d)] = true;
    let note = '';

    if (a.type === 'approve') {
      row[TX.REVIEWED - 1] = true;
    } else if (a.type === 'hide') {
      row[TX.STATUS - 1] = STATUS.HIDDEN;
      row[TX.REVIEWED - 1] = true;
    } else if (a.type === 'category') {
      const category = String(a.category || '').trim();
      if (!category) throw new Error('Pick a category first.');
      setCategory_(row, category, categoryTypes_());
      row[TX.CAT_SOURCE - 1] = 'Edited';
      row[TX.REVIEWED - 1] = true;
      if (a.always) {
        const lesson = learnFromEdits_(tx, [row], 'Review', a.account === true);
        note = lesson.note;
        Object.keys(lesson.months).forEach(function (k) { months[k] = true; });
      }
    } else {
      throw new Error('Unknown review action.');
    }
    writeTx_(tx);
    // Rows that followed a linked expense may sit in other months.
    Object.keys(tx.touched || {}).forEach(function (k) { months[k] = true; });
    return { note: note, months: Object.keys(months) };
  });
}

/**
 * Sets a transaction's date. On a bank or statement row the date is kept
 * through later syncs until "Use bank date" puts the bank's date back.
 * @param {string} id
 * @param {string} iso YYYY-MM-DD, or '' to go back to the bank's date
 */
function reviewSetDate(id, iso) {
  requireEditor_();
  return reviewSetDate_(id, iso);
}

function reviewSetDate_(id, iso) {
  return withLock_(function () {
    const tx = readTx_();
    const row = txById_(tx)[String(id)];
    if (!row) throw new Error('That transaction is no longer on the Transactions tab.');
    const old = row[TX.DATE - 1];
    const months = {};
    if (old instanceof Date) months[monthKey_(old)] = true;
    let date;
    let note;
    if (iso) {
      date = isoToDate_(iso);
      if (!date) throw new Error('That is not a valid date.');
      if (datesCanLock_(row)) lockDate_(String(id), date, old);
      note = 'Date changed. Syncs will keep it.';
    } else {
      const lock = dateLock_(String(id));
      saveDateLock_(String(id), null);
      date = lock && lock.bank ? isoToDate_(lock.bank) : old;
      note = lock && lock.bank ? 'Back to the bank\'s date.' : 'The date will follow the bank again from its next update.';
    }
    row[TX.DATE - 1] = date;
    months[monthKey_(date)] = true;
    writeTx_(tx);
    const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const lock = dateLock_(String(id));
    return {
      note: note,
      months: Object.keys(months),
      date: Utilities.formatDate(date, tz, 'EEE, MMM d, yyyy'),
      iso: ymd_(date),
      month: monthKey_(date),
      bankDate: lock ? (lock.bank ? Utilities.formatDate(isoToDate_(lock.bank), tz, 'MMM d') : 'unknown') : ''
    };
  });
}

/** Approve All Remaining: ticks Reviewed on every id, keeping each category. */
function reviewApproveAll(ids) {
  requireEditor_();
  return reviewApproveAll_(ids);
}

function reviewApproveAll_(ids) {
  return withLock_(function () {
    const want = {};
    (ids || []).forEach(function (id) { want[String(id)] = true; });
    const tx = readTx_();
    const months = {};
    let count = 0;
    tx.rows.forEach(function (r) {
      if (!want[String(r[TX.ID - 1])] || r[TX.REVIEWED - 1] === true) return;
      r[TX.REVIEWED - 1] = true;
      count++;
      const d = r[TX.DATE - 1];
      if (d instanceof Date) months[monthKey_(d)] = true;
    });
    if (count) writeTx_(tx);
    return { note: count + ' approved.', months: Object.keys(months) };
  });
}

/** Rewrites the month lists that review actions touched. */
function reviewRefresh(monthKeys) {
  requireEditor_();
  return reviewRefresh_(monthKeys);
}

function reviewRefresh_(monthKeys) {
  const keys = {};
  (monthKeys || []).forEach(function (k) { keys[k] = true; });
  if (!Object.keys(keys).length) return 0;
  return withLock_(function () { return refreshMonthLists_(keys, null); });
}

/**
 * Sidebar functions read and change the owner's data, and the web app is open to
 * Anyone so Plaid can reach it. This makes sure they only ever run from
 * inside the spreadsheet, never through the web app.
 */
function requireEditor_() {
  try {
    SpreadsheetApp.getUi();
  } catch (err) {
    throw new Error('Not available here.');
  }
}

/**
 * The theme as last applied. Open sidebars ask for this every few seconds so
 * they follow a theme change without being closed and reopened.
 */
function sidebarTheme() {
  requireEditor_();
  const raw = PropertiesService.getDocumentProperties().getProperty('THEME');
  let theme = null;
  try { theme = raw ? JSON.parse(raw) : null; } catch (err) { theme = null; }
  if (!theme) theme = readTheme_();
  return { colors: theme.colors, font: theme.font };
}

/** Adds a category from a dialog, at the end of the Settings list. */
function addCategoryFromDialog(name, type) {
  requireEditor_();
  return addCategoryNamed_(name, type);
}

function addCategoryNamed_(name, type) {
  name = String(name || '').trim();
  type = String(type || '').trim();
  if (!name) throw new Error('Give the category a name.');
  if (TYPES.indexOf(type) < 0 || type === 'Transfer' || type === 'Income') throw new Error('Pick a type: Taxes, Investments, Savings or Expenses.');
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive();
    const range = ss.getRangeByName(NAMED.CATEGORIES);
    const values = range.getValues();
    let free = -1;
    for (let i = 0; i < values.length; i++) {
      const existing = String(values[i][0]).trim();
      if (existing.toLowerCase() === name.toLowerCase()) throw new Error('"' + existing + '" already exists.');
      if (!existing && free < 0) free = i;
    }
    if (free < 0) throw new Error('The category list on Settings is full.');
    range.getSheet().getRange(range.getRow() + free, range.getColumn(), 1, SET.CAT_WIDTH)
      .setValues([[name, type, 0, '', '', false, true]]);
    styleSettings_(range.getSheet(), readTheme_());
    SpreadsheetApp.flush();
    buildYearTab_(ss, readTheme_());
    return { name: name, type: type };
  });
}
