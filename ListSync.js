/**
 * Edit handlers. Every edit on a month tab is written straight back to
 * Transactions, and edits on Transactions or Settings flow out to the tabs
 * that depend on them.
 *
 * handleEdit is an installable trigger (Setup installs it) because it needs
 * to write to other tabs.
 */

function handleEdit(e) {
  if (!e || !e.range) return;
  const ss = SpreadsheetApp.getActive();
  try {
    const sh = e.range.getSheet();
    const name = sh.getName();
    if (name === TABS.SETTINGS) return settingsEdited_(ss, sh, e);
    if (name === TABS.TX) return transactionsEdited_(ss, sh, e);
    if (name === TABS.RULES) return rulesEdited_(ss, sh, e);
    if (name === TABS.YEAR || name.charAt(0) === '_') return;
    const meta = monthMeta_(sh);
    if (meta) monthEdited_(ss, sh, meta, e);
  } catch (err) {
    const msg = err && err.message ? err.message : String(err);
    try { log_('Error', 'Edit: ' + msg); } catch (ignore) { /* nothing more to do */ }
    ss.toast('That edit could not be saved: ' + msg, 'Finance', 8);
  }
}

let LOCKED = false;

/**
 * Runs fn while nothing else can write: not another edit, not a sync, not the
 * phone app. It is the script lock because a document lock does not exist in
 * the web app, and because syncs hold the script lock too. A call inside
 * another one joins it, so the lock is only given up when the outer one ends.
 */
function withLock_(fn) {
  if (LOCKED) return fn();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('The workbook is busy. Try again in a moment.');
  LOCKED = true;
  try { return fn(); } finally {
    LOCKED = false;
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }   // the next one must read what this one wrote
  }
}

// ---------------------------------------------------------------- Month tab

function monthEdited_(ss, sh, meta, e) {
  const L = LAYOUT;
  const r1 = e.range.getRow();
  const r2 = e.range.getLastRow();
  const c1 = e.range.getColumn();
  const c2 = e.range.getLastColumn();
  const hits = function (rowA, rowB, colA, colB) {
    return r1 <= rowB && r2 >= rowA && c1 <= colB && c2 >= colA;
  };

  // The month itself
  if (hits(L.MONTH_ROW, L.MONTH_ROW, L.MONTH_COL, L.MONTH_COL)) {
    const v = sh.getRange(L.MONTH_ROW, L.MONTH_COL).getValue();
    if (!(v instanceof Date)) {
      sh.getRange(L.MONTH_ROW, L.MONTH_COL).setValue(monthKeyToDate_(meta.month));
      ss.toast('The month must be a date. Use Finance > New Month to start another month.', 'Finance', 6);
      return;
    }
    const month = firstOfMonth_(v);
    if (monthKey_(month) !== meta.month) {
      buildMonthTab_(ss, month, sh, null);
      ss.toast('This tab now shows ' + monthLabel_(month) + '.', 'Finance', 6);
    }
    return;
  }

  // Budgets and expected amounts
  const budgetHit = (meta.tables || []).some(function (tbl) {
    return tbl.count && hits(tbl.first, tbl.first + tbl.count - 1, tbl.inputCol, tbl.inputCol);
  });
  if (budgetHit) saveBudgets_(ss, meta.month, readTabBudgets_(sh, meta));

  // The list
  const lf = meta.list.first;
  const ll = lf + meta.list.count - 1;
  if (meta.list.count && hits(lf, ll, L.LEFT_COL, L.LIST.HIDE)) {
    listEdited_(ss, sh, meta, Math.max(r1, lf), Math.min(r2, ll));
    return;
  }

  // The add area. Also catches rows inserted or pasted just below it.
  const af = meta.add.first;
  if (hits(af - 1, af + L.ADD_ROWS - 1, L.LEFT_COL, L.LIST.HIDE)) addRowsEdited_(ss, sh, meta);
}

/** Rows rowA..rowB of the list were edited: write the differences back to Transactions. */
function listEdited_(ss, sh, meta, rowA, rowB) {
  const L = LAYOUT;
  withLock_(function () {
    const edited = sh.getRange(rowA, L.ID_COL, rowB - rowA + 1, L.LIST.WIDTH + 1).getValues();
    const tx = readTx_();
    const byId = txById_(tx);
    const typeOf = categoryTypes_();
    const months = {};
    months[meta.month] = true;
    const done = { changed: 0, reverted: 0, hidden: 0, groupKept: 0, recategorized: [] };

    edited.forEach(function (v) {
      const row = byId[String(v[0])];
      if (!row) return;                       // not a known row: the rewrite below removes it
      applyRowEdit_({ tx: tx, byId: byId, typeOf: typeOf, months: months, done: done }, row,
        { date: v[1], desc: String(v[2]).trim(), category: String(v[3]).trim(), amount: v[4], hide: v[5] === true });
    });

    let learned = '';
    if (done.recategorized.length) {
      const lesson = learnFromEdits_(tx, done.recategorized, 'Edit');
      learned = lesson.note;
      Object.keys(lesson.months).forEach(function (k) { months[k] = true; });
    }
    if (done.changed) writeTx_(tx);
    refreshMonthLists_(months, tx);

    const notes = [];
    if (done.reverted) notes.push('Amounts come from the bank and were put back. Only rows you added by hand can change them. Dates can be changed and stay put through syncs.');
    if (done.hidden) notes.push(done.hidden + ' hidden. Set Status back to Visible on Transactions to restore.');
    if (done.groupKept) notes.push('Transactions in a group take the group\'s category. Change it on the group\'s row, or take the transaction out of the group in Review.');
    if (learned) notes.push(learned);
    if (notes.length) ss.toast(notes.join(' '), 'Finance', 8);
  });
}

/**
 * Applies what one line of a month list now says to its transaction, in
 * memory. Counts what happened in ctx.done; the caller learns and writes.
 * @param {{date:Date, desc:string, category:string, amount:number, hide:boolean}} v
 */
function applyRowEdit_(ctx, row, v) {
  const done = ctx.done;
  // A group's header row: its name, category and Hide can change. Its date and amount are worked out.
  if (isGroupRow_(row)) {
    if (v.desc && v.desc !== String(row[TX.DESC - 1])) { row[TX.DESC - 1] = v.desc; done.changed++; }
    if (v.category && v.category !== String(row[TX.CATEGORY - 1])) {
      setCategory_(row, v.category, ctx.typeOf);         // its members follow when it is written
      done.changed++;
    }
    if (v.hide) {
      const gid = String(row[TX.ID - 1]);
      row[TX.STATUS - 1] = STATUS.HIDDEN;
      ctx.tx.rows.forEach(function (r) {
        if (String(r[TX.LINKED - 1]) !== gid) return;
        r[TX.STATUS - 1] = STATUS.HIDDEN;
        const d = r[TX.DATE - 1];
        if (d instanceof Date) ctx.months[monthKey_(d)] = true;
      });
      done.hidden++;
      done.changed++;
    }
    return;
  }
  const manual = row[TX.SOURCE - 1] === 'Manual';
  const inGroup = groupOf_(ctx.byId, row);
  const oldDate = row[TX.DATE - 1];
  if (!(v.date instanceof Date) || !(oldDate instanceof Date) || v.date.getTime() !== oldDate.getTime()) {
    if ((manual || datesCanLock_(row)) && v.date instanceof Date) {
      // A bank or statement row keeps this date through later syncs.
      if (!manual) lockDate_(String(row[TX.ID - 1]), v.date, oldDate);
      row[TX.DATE - 1] = v.date;
      ctx.months[monthKey_(v.date)] = true;
      done.changed++;
    } else done.reverted++;
  }
  if (v.amount !== row[TX.AMOUNT - 1]) {
    if (manual && typeof v.amount === 'number') { row[TX.AMOUNT - 1] = v.amount; done.changed++; }
    else done.reverted++;
  }
  if (v.desc && v.desc !== String(row[TX.DESC - 1])) { row[TX.DESC - 1] = v.desc; done.changed++; }
  if (v.category && v.category !== String(row[TX.CATEGORY - 1])) {
    if (inGroup) done.groupKept++;
    else {
      setCategory_(row, v.category, ctx.typeOf);
      row[TX.CAT_SOURCE - 1] = 'Edited';
      row[TX.REVIEWED - 1] = true;
      done.recategorized.push(row);
      done.changed++;
    }
  }
  if (v.hide) { row[TX.STATUS - 1] = STATUS.HIDDEN; done.hidden++; done.changed++; }
}

/** A line in the add area is complete once Date, Description and Amount are filled in. */
function addRowsEdited_(ss, sh, meta) {
  const L = LAYOUT;
  withLock_(function () {
    const range = sh.getRange(meta.add.first, L.LEFT_COL, L.ADD_ROWS, L.LIST.WIDTH);
    const values = range.getValues();
    const ready = [];
    values.forEach(function (v, i) {
      if (v[0] instanceof Date && String(v[1]).trim() !== '' && typeof v[3] === 'number') ready.push(i);
    });
    if (!ready.length) return;                // still typing: leave everything alone

    const rules = readRules_();
    const tx = readTx_();
    const months = {};
    months[meta.month] = true;
    let elsewhere = 0;
    ready.forEach(function (i) {
      const v = values[i];
      tx.rows.push(manualRow_(rules, { date: v[0], desc: String(v[1]).trim(), category: String(v[2]).trim(), amount: v[3], hide: v[4] === true }));
      const key = monthKey_(v[0]);
      if (key !== meta.month) elsewhere++;
      months[key] = true;
      values[i] = ['', '', '', '', false];
    });
    writeTx_(tx);
    range.setValues(values);                  // consumed lines are cleared, half typed ones stay
    refreshMonthLists_(months, tx);
    let msg = ready.length + (ready.length === 1 ? ' transaction added.' : ' transactions added.');
    if (elsewhere) msg += ' ' + elsewhere + ' dated in another month went to that month.';
    ss.toast(msg, 'Finance', 5);
  });
}

/** A transaction typed by hand. Without a category the rules pick one. */
function manualRow_(rules, v) {
  let category = v.category;
  let source = 'Edited';
  let status = v.hide ? STATUS.HIDDEN : STATUS.VISIBLE;
  if (!category) {
    const hit = matchRules_(rules, v.desc, '', 'Cash');
    category = hit ? hit.category : DEFAULT_CATEGORY;
    source = hit ? 'Rule' : 'Default';
    if (hit && hit.hide) status = STATUS.HIDDEN;
  }
  // A repayment typed by hand offsets spending, and waits in Review so it can be linked to its expense.
  const repayment = category === REPAYMENT_CATEGORY;
  return newTxRow_({
    ID: v.id || '', DATE: v.date, DESC: v.desc, AMOUNT: repayment ? -Math.abs(v.amount) : v.amount, CATEGORY: category, STATUS: status,
    REVIEWED: !repayment, ACCOUNT: 'Cash', SOURCE: 'Manual', CAT_SOURCE: source, PENDING: 'No'
  });
}

// ------------------------------------------------------------- Transactions

function transactionsEdited_(ss, sh, e) {
  const r1 = Math.max(2, e.range.getRow());
  const r2 = e.range.getLastRow();
  if (r2 < r1) return;
  const c1 = e.range.getColumn();
  const c2 = e.range.getLastColumn();
  const touches = function (col) { return c1 <= col && c2 >= col; };
  const watched = [TX.DATE, TX.DESC, TX.AMOUNT, TX.CATEGORY, TX.STATUS, TX.REVIEWED];
  if (!watched.some(touches)) return;

  withLock_(function () {
    const n = r2 - r1 + 1;
    const tailStart = TX.STATUS;
    const tailRange = sh.getRange(r1, tailStart, n, TX_WIDTH - tailStart + 1);
    const head = sh.getRange(r1, 1, n, TX.CATEGORY).getValues();
    const tail = tailRange.getValues();
    const at = function (col) { return col - tailStart; };
    let dirty = false;
    const months = {};

    head.forEach(function (h, i) {
      const tl = tail[i];
      const date = h[TX.DATE - 1];
      if (date instanceof Date) months[monthKey_(date)] = true;
      // A row typed straight onto this tab becomes a Manual transaction.
      if (date instanceof Date && String(h[TX.DESC - 1]).trim() !== '' && typeof h[TX.AMOUNT - 1] === 'number' && tl[at(TX.ID)] === '') {
        tl[at(TX.ID)] = newTxId_('Manual');
        if (tl[at(TX.STATUS)] === '') tl[at(TX.STATUS)] = STATUS.VISIBLE;
        if (tl[at(TX.SOURCE)] === '') tl[at(TX.SOURCE)] = 'Manual';
        tl[at(TX.MKEY)] = merchantKey_(h[TX.DESC - 1]);
        tl[at(TX.PENDING)] = 'No';
        dirty = true;
      }
      // Choosing a category here counts as the owner's decision.
      if (touches(TX.CATEGORY) && String(h[TX.CATEGORY - 1]).trim() !== '' &&
          (tl[at(TX.CAT_SOURCE)] !== 'Edited' || tl[at(TX.REVIEWED)] !== true)) {
        tl[at(TX.CAT_SOURCE)] = 'Edited';
        tl[at(TX.REVIEWED)] = true;
        dirty = true;
      }
      tl[at(TX.REVIEWED)] = tl[at(TX.REVIEWED)] === true;
    });
    // A date typed over a bank or statement row's date sticks through later syncs.
    if (touches(TX.DATE)) {
      const single = n === 1 && c1 === c2;
      head.forEach(function (h, i) {
        const tl = tail[i];
        const date = h[TX.DATE - 1];
        const source = tl[at(TX.SOURCE)];
        if (!(date instanceof Date) || tl[at(TX.ID)] === '' || (source !== 'Plaid' && source !== 'Statement')) return;
        lockDate_(String(tl[at(TX.ID)]), date, single ? serialToDate_(e.oldValue) : null);
      });
    }
    if (dirty) {
      tailRange.setValues(tail);
      formatTransactionRows_(ss, sh);           // a row typed at the bottom gets its dropdowns, and new blank lines follow
    }

    // A bank row changes sign when it moves into or out of an Income category.
    if (n === 1 && c1 === c2 && c1 === TX.CATEGORY && e.oldValue !== undefined && e.value !== undefined) {
      const typeOf = categoryTypes_();
      const source = tail[0][at(TX.SOURCE)];
      const amount = head[0][TX.AMOUNT - 1];
      if ((typeOf[e.oldValue] === 'Income') !== (typeOf[e.value] === 'Income') &&
          (source === 'Plaid' || source === 'Statement') && typeof amount === 'number') {
        sh.getRange(r1, TX.AMOUNT).setValue(-amount);
      }
    }

    // A category chosen here teaches a rule, exactly like one chosen on a month tab.
    let tx = null;
    if (touches(TX.CATEGORY)) {
      const ids = {};
      tail.forEach(function (tl) { if (tl[at(TX.ID)] !== '') ids[String(tl[at(TX.ID)])] = true; });
      tx = readTx_();
      const chosen = tx.rows.filter(function (r) {
        return ids[String(r[TX.ID - 1])] && String(r[TX.CATEGORY - 1]).trim() !== '';
      });
      if (chosen.length) {
        const lesson = learnFromEdits_(tx, chosen, 'Edit');
        Object.keys(lesson.months).forEach(function (k) { months[k] = true; });
        writeTx_(tx);
        if (lesson.note) ss.toast(lesson.note, 'Finance', 6);
      }
    }

    // A changed date may have moved a row out of a month, so every list is checked.
    refreshMonthLists_(touches(TX.DATE) ? null : months, tx);
  });
}

// -------------------------------------------------------------------- Rules

/** A finished rule line is applied straight away to every row the owner has not decided. */
function rulesEdited_(ss, sh, e) {
  ruleColumns_(sh);
  const r1 = Math.max(2, e.range.getRow());
  const r2 = e.range.getLastRow();
  if (r2 < r1) return;
  const rows = sh.getRange(r1, 1, r2 - r1 + 1, RULE_HEADERS.length).getValues();
  const complete = rows.some(function (r) {
    return String(r[RULE.MATCH - 1]).trim() !== '' && String(r[RULE.MATCH_TYPE - 1]).trim() !== '' &&
      String(r[RULE.CATEGORY - 1]).trim() !== '';
  });
  if (!complete) return;                      // still typing the rule
  dressRuleRows_(ss, sh);
  const res = applyRulesNow_();
  if (res.changed || res.hidden) {
    ss.toast(res.changed + ' transactions recategorized' + (res.hidden ? ', ' + res.hidden + ' hidden' : '') +
      '. Rows whose category you chose yourself were left alone.', 'Finance', 7);
  }
}

// ----------------------------------------------------------------- Settings

function fillPreset_(sh, preset) {
  THEME_PRESET_KEYS.forEach(function (name, i) {
    sh.getRange(themeRow_(name), SET.THEME_COL + 1).setValue(preset[i]);
  });
}

function themeApplied_(theme) {
  return theme.invalid.length
    ? 'Theme applied. These are not valid hex colors (like #1F5C46) and were skipped: ' + theme.invalid.join(', ')
    : 'Theme applied.';
}

function settingsEdited_(ss, sh, e) {
  const r1 = e.range.getRow();
  const r2 = e.range.getLastRow();
  const c1 = e.range.getColumn();
  const c2 = e.range.getLastColumn();
  const hits = function (rowA, rowB, colA, colB) {
    return r1 <= rowB && r2 >= rowA && c1 <= colB && c2 >= colA;
  };
  const single = r1 === r2 && c1 === c2;
  const valueCol = SET.THEME_COL + 1;

  // Theme: any change restyles the whole workbook. There is no separate Apply step.
  if (hits(SET.FIRST_ROW, SET.FIRST_ROW + SET.THEME_ROWS - 1, valueCol, valueCol)) {
    const presetRow = themeRow_('Preset');
    if (single && r1 === presetRow) {
      const preset = THEME_PRESETS[String(e.range.getValue())];
      if (!preset) return;
      fillPreset_(sh, preset);
    } else if (hits(themeRow_(THEME_PRESET_KEYS[0]), themeRow_(THEME_PRESET_KEYS[THEME_PRESET_KEYS.length - 1]), valueCol, valueCol)) {
      // A hand picked color means the preset no longer describes the theme.
      sh.getRange(presetRow, valueCol).setValue(THEME_CUSTOM);
    }
    ss.toast('Restyling every tab...', 'Finance', 5);
    const theme = readTheme_();
    styleWorkbook_(ss, theme);
    ss.toast(themeApplied_(theme), 'Finance', 6);
    return;
  }

  // Categories
  const lastCat = SET.FIRST_ROW + SET.CAT_ROWS - 1;
  if (!hits(SET.FIRST_ROW, lastCat, SET.CAT_COL, SET.CAT_COL + SET.CAT_WIDTH - 1)) return;
  const nameCol = SET.CAT_COL;
  const typeCol = SET.CAT_COL + 1;
  const budgetCol = SET.CAT_COL + 2;
  const activeCol = SET.CAT_COL + 6;
  const structural = hits(SET.FIRST_ROW, lastCat, nameCol, typeCol) || hits(SET.FIRST_ROW, lastCat, activeCol, activeCol);
  if (!structural) {
    const setAsideCol = SET.CAT_COL + 4;
    if (hits(SET.FIRST_ROW, lastCat, setAsideCol, setAsideCol)) {
      // Typing "30%" gives the cell 0.3, which would show as 0%. The column holds whole percents, so it becomes 30.
      const top = Math.max(r1, SET.FIRST_ROW);
      const range = sh.getRange(top, setAsideCol, Math.min(r2, lastCat) - top + 1, 1);
      const values = range.getValues();
      let fixed = false;
      values.forEach(function (r) {
        if (typeof r[0] === 'number' && r[0] > 0 && r[0] < 1) { r[0] = Math.round(r[0] * 10000) / 100; fixed = true; }
      });
      if (fixed) range.setValues(values);
    }
    if (hits(SET.FIRST_ROW, lastCat, budgetCol, budgetCol)) {
      ss.toast('Default budgets fill in new months. Months you already have keep the budgets you set on them.', 'Finance', 7);
    }
    return;   // Tax Status, Set Aside % and Shareable are read live by formulas
  }

  // Renaming a category carries its history along with it.
  if (single && c1 === nameCol && e.oldValue !== undefined && e.value !== undefined) {
    const from = String(e.oldValue).trim();
    const to = String(e.value).trim();
    if (from && to && from !== to) {
      const count = renameEverywhere_(ss, from, to);
      ss.toast('"' + from + '" is now "' + to + '" everywhere, including ' + count + ' transactions.', 'Finance', 7);
      return;
    }
  }

  // A line still being typed (no name or no type yet) changes nothing.
  const lines = sh.getRange(r1, nameCol, r2 - r1 + 1, 2).getValues();
  const ready = lines.some(function (r) { return String(r[0]).trim() !== '' && String(r[1]).trim() !== ''; });
  const removed = single && c1 === nameCol && e.oldValue !== undefined && e.value === undefined;
  if (!ready && !removed) return;

  // New, stopped or retyped categories reach the newest month tab and any month from today on.
  // Earlier months keep the categories they were built with.
  ss.toast('Updating categories...', 'Finance', 5);
  const names = categoriesChanged_(ss, sh);
  ss.toast('Categories updated on Year Overview' + (names.length ? ' and ' + names.join(', ') : '') + '.', 'Finance', 7);
}

/** Carries a renamed category through its history. Returns how many transactions changed. */
function renameEverywhere_(ss, from, to) {
  const count = withLock_(function () {
    const n = renameCategory_(ss, from, to);
    renameOnMonthTabs_(ss, from, to);
    return n;
  });
  buildYearTab_(ss, readTheme_());
  return count;
}

/** Rebuilds what depends on the category list: the open month tabs and Year Overview. Returns the month tabs' names. */
function categoriesChanged_(ss, settingsTab) {
  const nowKey = monthKey_(new Date());
  const tabs = monthTabs_(ss).filter(function (m, i) { return i === 0 || m.meta.month >= nowKey; });
  withLock_(function () {
    tabs.forEach(function (m) { rebuildMonthTab_(ss, m.sh, m.meta); });
  });
  buildYearTab_(ss, readTheme_());
  styleSettings_(settingsTab, readTheme_());     // the box and dropdowns follow the list as it grows
  return tabs.map(function (m) { return m.sh.getName(); });
}

/** Swaps a category name in the tables of every month tab, without rebuilding them. */
function renameOnMonthTabs_(ss, from, to) {
  monthTabs_(ss).forEach(function (m) {
    (m.meta.tables || []).forEach(function (tbl) {
      if (!tbl.count) return;
      const range = m.sh.getRange(tbl.first, tbl.nameCol, tbl.count, 1);
      const values = range.getValues();
      let hit = false;
      values.forEach(function (r) { if (String(r[0]).trim() === from) { r[0] = to; hit = true; } });
      if (hit) range.setValues(values);
    });
    refreshMonthList_(m.sh, m.meta, null, null, null);
  });
}

/** Renames a category everywhere it is stored. Returns how many transactions changed. */
function renameCategory_(ss, from, to) {
  let count = 0;
  const rulesTab = ss.getSheetByName(TABS.RULES);
  if (rulesTab) ruleColumns_(rulesTab);
  const swap = function (sheetName, col) {
    const s = ss.getSheetByName(sheetName);
    if (!s || s.getLastRow() < 2) return 0;
    const range = s.getRange(2, col, s.getLastRow() - 1, 1);
    const values = range.getValues();
    let hit = 0;
    values.forEach(function (r) { if (String(r[0]).trim() === from) { r[0] = to; hit++; } });
    if (hit) range.setValues(values);
    return hit;
  };
  count = swap(TABS.TX, TX.CATEGORY);
  swap(TABS.RULES, RULE.CATEGORY);
  swap(TABS.BUDGETS, 2);
  return count;
}

// ------------------------------------------------------------ Guard rails

/**
 * Installable onChange trigger. Rows deleted from or inserted into a month
 * tab would break its layout, so the tab is rebuilt from Transactions.
 * Nothing is lost: deleting a line on a month tab never deletes the transaction.
 */
function handleChange(e) {
  if (!e || (e.changeType !== 'REMOVE_ROW' && e.changeType !== 'INSERT_ROW')) return;
  const ss = SpreadsheetApp.getActive();
  try {
    const sh = ss.getActiveSheet();
    const name = sh.getName();
    if (name === TABS.YEAR || name === TABS.TX || name === TABS.RULES || name === TABS.SETTINGS || name.charAt(0) === '_') return;
    const meta = monthMeta_(sh);
    if (!meta) return;
    const L = LAYOUT;
    const title = String(sh.getRange(meta.list.first - 2, L.LEFT_COL).getValue());
    const label = String(sh.getRange(meta.list.first + meta.list.count, L.LEFT_COL).getValue());
    const tablesIntact = title === 'Transactions';
    if (tablesIntact && label.indexOf('Add a transaction') === 0) return;   // the change was below the list

    withLock_(function () {
      // Budgets are read from the tab only when the tables above the list did not move.
      if (tablesIntact) rebuildMonthTab_(ss, sh, meta);
      else buildMonthTab_(ss, monthKeyToDate_(meta.month), sh, null);
    });
    ss.toast('Rows on a month tab cannot be deleted or inserted by hand, so the tab was rebuilt. Nothing was lost. ' +
      'To remove a transaction, tick its Hide box.', 'Finance', 10);
  } catch (err) {
    try { log_('Error', 'Change: ' + (err && err.message ? err.message : err)); } catch (ignore) { /* nothing more to do */ }
  }
}
