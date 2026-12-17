/**
 * Transactions tab: the master record. One row per transaction from every source.
 *
 * In code a transaction is a plain array of TX_WIDTH values in sheet order,
 * so `row[TX.DATE - 1]` is its date. Type and Month are formulas on the sheet
 * and are never written.
 */

function buildTransactionsTab_(ss) {
  let sh = ss.getSheetByName(TABS.TX);
  if (!sh) sh = ss.insertSheet(TABS.TX);
  ensureSize_(sh, 1000, TX_WIDTH);

  // Type and Month are single ARRAYFORMULAs living in their header cells.
  sh.getRange(1, 1, 1, TX_WIDTH).setValues([TX_HEADERS]);
  formatTransactionRows_(ss, sh);

  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  if (!sh.getFilter()) sh.getRange(1, 1, sh.getMaxRows(), TX_WIDTH).createFilter();

  // Columns M to Q sit in a collapsed group.
  sh.setColumnGroupControlPosition(SpreadsheetApp.GroupControlTogglePosition.BEFORE);
  if (sh.getColumnGroupDepth(TX.ID) === 0) {
    sh.getRange(1, TX.ID, 1, TX_WIDTH - TX.ID + 1).shiftColumnGroupDepth(1);
  }
  sh.getColumnGroup(TX.ID, 1).collapse();
  return sh;
}

/**
 * Formats the data rows. Dropdowns and the Reviewed checkbox are only put on
 * rows that hold a transaction, plus a few blank lines ready to type into.
 * @param {number=} used rows holding a transaction; worked out when omitted
 */
function formatTransactionRows_(ss, sh, used) {
  const rows = sh.getMaxRows() - 1;
  if (used === undefined) {
    const ids = sh.getRange(2, TX.DATE, rows, 1).getValues();
    used = 0;
    for (let i = ids.length - 1; i >= 0; i--) { if (ids[i][0] !== '') { used = i + 1; break; } }
  }
  const col = function (c) { return sh.getRange(2, c, rows, 1); };
  col(TX.DATE).setNumberFormat('m/d/yyyy');
  col(TX.AMOUNT).setNumberFormat('$#,##0.00');
  col(TX.MONTH).setNumberFormat('mmm yyyy');
  col(TX.ID).setNumberFormat('@');
  col(TX.LINKED).setNumberFormat('@');

  const live = Math.min(rows, used + SPARE_ROWS);
  const rules = [
    [TX.CATEGORY, categoryValidation_(ss)],
    [TX.STATUS, SpreadsheetApp.newDataValidation().requireValueInList([STATUS.VISIBLE, STATUS.HIDDEN], true).setAllowInvalid(false).build()],
    [TX.REVIEWED, SpreadsheetApp.newDataValidation().requireCheckbox().build()]
  ];
  rules.forEach(function (r) {
    sh.getRange(2, r[0], live, 1).setDataValidation(r[1]);
    if (rows > live) sh.getRange(2 + live, r[0], rows - live, 1).clearDataValidations();
  });
  // An unticked checkbox holds the value FALSE; without its checkbox that would show as text on the unused rows.
  if (rows > live) sh.getRange(2 + live, TX.REVIEWED, rows - live, 1).clearContent();
}

/** Dropdown of active categories. Old categories stay valid with a warning only. */
function categoryValidation_(ss) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getRangeByName(NAMED.ACTIVE), true)
    .setAllowInvalid(true)
    .build();
}

/**
 * Reads every transaction in one call.
 * @return {{sh: Sheet, rows: Array<Array>, used: number}} `used` is how many sheet rows hold data
 */
function readTx_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.TX);
  if (!sh) throw new Error('The Transactions tab is missing. Run Finance > Repair Workbook.');
  const max = sh.getMaxRows() - 1;
  const values = max > 0 ? sh.getRange(2, 1, max, TX_WIDTH).getValues() : [];
  let used = 0;
  for (let i = values.length - 1; i >= 0; i--) {
    const r = values[i];
    if (r[TX.DATE - 1] !== '' || r[TX.DESC - 1] !== '' || r[TX.ID - 1] !== '') { used = i + 1; break; }
  }
  const rows = [];
  for (let i = 0; i < used; i++) {
    const r = values[i];
    if (r[TX.DATE - 1] === '' && r[TX.DESC - 1] === '' && r[TX.ID - 1] === '') continue;
    rows.push(r);
  }
  return { sh: sh, rows: rows, used: used };
}

/** Writes every transaction back in one pass, newest first. */
function writeTx_(tx) {
  const sh = tx.sh;
  tidyGroups_(tx);
  // Linked repayments and refunds follow their expense, and group members their group, whatever changed it.
  tx.touched = syncLinkedCategories_(tx);
  const rows = tx.rows.slice();
  const time = function (r) {
    const d = r[TX.DATE - 1];
    return d instanceof Date ? d.getTime() : 0;
  };
  // Stable: rows on the same day keep their order.
  rows.map(function (r, i) { return [r, i]; })
    .sort(function (a, b) { return (time(b[0]) - time(a[0])) || (a[1] - b[1]); })
    .forEach(function (pair, i) { rows[i] = pair[0]; });

  const n = rows.length;
  const grown = sh.getMaxRows() < n + 50;
  if (grown) sh.insertRowsAfter(sh.getMaxRows(), n + 200 - sh.getMaxRows());
  // Keep the dropdowns and checkboxes in step with how many rows hold data.
  if (grown || n !== tx.used) formatTransactionRows_(SpreadsheetApp.getActive(), sh, n);
  const leftW = TX.CATEGORY;                 // A:D
  const rightStart = TX.STATUS;              // G:Q
  const rightW = TX_WIDTH - rightStart + 1;
  if (n) {
    const left = [];
    const right = [];
    rows.forEach(function (r) {
      left.push(r.slice(0, leftW));
      const tail = r.slice(rightStart - 1, TX_WIDTH);
      tail[TX.REVIEWED - rightStart] = tail[TX.REVIEWED - rightStart] === true;
      right.push(tail);
    });
    sh.getRange(2, 1, n, leftW).setValues(left);
    sh.getRange(2, rightStart, n, rightW).setValues(right);
  }
  const extra = tx.used - n;
  if (extra > 0) {
    sh.getRange(n + 2, 1, extra, leftW).clearContent();
    sh.getRange(n + 2, rightStart, extra, rightW).clearContent();
  }
  tx.rows = rows;
  tx.used = n;
}

/** A new transaction array with sensible defaults. `fields` is keyed by TX column name. */
function newTxRow_(fields) {
  const r = [];
  for (let i = 0; i < TX_WIDTH; i++) r.push('');
  r[TX.STATUS - 1] = STATUS.VISIBLE;
  r[TX.REVIEWED - 1] = false;
  Object.keys(fields).forEach(function (k) { r[TX[k] - 1] = fields[k]; });
  if (!r[TX.ID - 1]) r[TX.ID - 1] = newTxId_(r[TX.SOURCE - 1]);
  if (!r[TX.MKEY - 1]) r[TX.MKEY - 1] = merchantKey_(r[TX.DESC - 1]);
  return r;
}

function newTxId_(source) {
  const prefix = { Manual: 'man', Statement: 'stm', 'Pay Stub': 'pay' }[source] || 'gen';
  return prefix + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
}

/**
 * A repayment or refund linked to an expense always has that expense's
 * category, so changing the expense's category carries them along, and no
 * rule can pull them away from it. Pay stub rows are linked to a paycheck but
 * keep their own categories. Mutates `tx`.
 * @return {Object} month keys of rows that changed
 */
function syncLinkedCategories_(tx) {
  const byId = txById_(tx);
  const touched = {};
  let typeOf = null;
  tx.rows.forEach(function (r) {
    const link = String(r[TX.LINKED - 1]);
    if (!link || r[TX.SOURCE - 1] === 'Pay Stub') return;
    const parent = byId[link];
    if (!parent || parent === r) return;
    const category = String(parent[TX.CATEGORY - 1]);
    if (!category || String(r[TX.CATEGORY - 1]) === category) return;
    typeOf = typeOf || categoryTypes_();
    setCategory_(r, category, typeOf);
    // Money coming back always lowers the expense, so it stays negative.
    // A repayment is stored negative. A group member is spending and stays positive.
    if (typeOf[category] !== 'Income' && Number(r[TX.AMOUNT - 1]) > 0 && !isGroupRow_(parent)) r[TX.AMOUNT - 1] = -Number(r[TX.AMOUNT - 1]);
    r[TX.CAT_SOURCE - 1] = 'Edited';
    const d = r[TX.DATE - 1];
    if (d instanceof Date) touched[monthKey_(d)] = true;
  });
  return touched;
}

/** Category name -> type, for every category on Settings. */
function categoryTypes_() {
  const out = {};
  readCategories_().forEach(function (k) { out[k.name] = k.type; });
  return out;
}

/**
 * Sets a row's category. Income is stored positive, while a bank reports
 * money coming in as negative, so a bank row changes sign when it moves into
 * or out of an Income category. Rows typed by hand are left as typed.
 */
function setCategory_(row, category, typeOf) {
  const wasIncome = typeOf[row[TX.CATEGORY - 1]] === 'Income';
  const isIncome = typeOf[category] === 'Income';
  row[TX.CATEGORY - 1] = category;
  const source = row[TX.SOURCE - 1];
  if (wasIncome !== isIncome && (source === 'Plaid' || source === 'Statement') && typeof row[TX.AMOUNT - 1] === 'number') {
    row[TX.AMOUNT - 1] = -row[TX.AMOUNT - 1];
  }
}

/** The last four digits an account name ends with, or '' when it has none. */
function last4_(account) {
  return (/(\d{4})\s*$/.exec(String(account || '')) || [])[1] || '';
}

function txById_(tx) {
  const map = {};
  tx.rows.forEach(function (r) { if (r[TX.ID - 1] !== '') map[String(r[TX.ID - 1])] = r; });
  return map;
}

/** "2026-07" for any date in July 2026. */
function monthKey_(date) {
  return date.getFullYear() + '-' + ('0' + (date.getMonth() + 1)).slice(-2);
}

function monthKeyToDate_(key) {
  const parts = key.split('-');
  return new Date(Number(parts[0]), Number(parts[1]) - 1, 1);
}

// ------------------------------------------------------------- Date overrides
//
// A date the owner set by hand on a bank or statement row. Syncs keep updating
// the amount and pending state but leave this date alone. Stored per
// transaction id in Document Properties as {d: chosen date, bank: the bank's
// date}, both YYYY-MM-DD, so "Use bank date" can put the bank's date back.

const DATE_LOCK_PREFIX = 'DATE_LOCK_';

function dateLocks_() {
  const all = PropertiesService.getDocumentProperties().getProperties();
  const out = {};
  Object.keys(all).forEach(function (k) {
    if (k.indexOf(DATE_LOCK_PREFIX) !== 0) return;
    try { out[k.slice(DATE_LOCK_PREFIX.length)] = JSON.parse(all[k]); } catch (err) { /* skip */ }
  });
  return out;
}

function dateLock_(id) {
  const raw = PropertiesService.getDocumentProperties().getProperty(DATE_LOCK_PREFIX + id);
  try { return raw ? JSON.parse(raw) : null; } catch (err) { return null; }
}

function saveDateLock_(id, lock) {
  const props = PropertiesService.getDocumentProperties();
  if (lock) props.setProperty(DATE_LOCK_PREFIX + id, JSON.stringify(lock));
  else props.deleteProperty(DATE_LOCK_PREFIX + id);
}

/** Only rows a sync can rewrite need their date protected. */
function datesCanLock_(row) {
  const source = row[TX.SOURCE - 1];
  return source === 'Plaid' || source === 'Statement';
}

/**
 * Records a hand-set date. bankDate is the date it replaced, used only the
 * first time, so the bank's own date is kept however often it is changed.
 * Setting it back to the bank's date removes the override.
 */
function lockDate_(id, date, bankDate) {
  const before = dateLock_(id);
  const bank = before ? before.bank : (bankDate instanceof Date ? ymd_(bankDate) : '');
  const chosen = ymd_(date);
  saveDateLock_(id, chosen === bank ? null : { d: chosen, bank: bank });
}

/** A date cell's old value from an edit event, which arrives as a day serial number. */
function serialToDate_(value) {
  const n = Number(value);
  if (!(n > 0)) {
    const d = value ? new Date(value) : null;
    return d && !isNaN(d.getTime()) ? new Date(d.getFullYear(), d.getMonth(), d.getDate()) : null;
  }
  const u = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
  return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate());
}
