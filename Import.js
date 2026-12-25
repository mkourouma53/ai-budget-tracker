/**
 * Statement import, for banks Plaid cannot reach and for history older than
 * Plaid provides. The file is read in the dialog and arrives here as plain
 * rows, so no Drive access is needed.
 *
 * Rows arrive in the bank's own direction: money leaving is positive, money
 * arriving is negative, exactly like Plaid.
 */

function importStatement() {
  runAction_('Import Statement', function () {
    const theme = readTheme_();
    const template = HtmlService.createTemplateFromFile('ImportDialog');
    template.boot = JSON.stringify({ colors: theme.colors, font: theme.font });
    SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(720).setHeight(270), 'Import Statement');
  });
}

/** Accounts already known, and the CSV column mapping saved for each. */
function importInfo() {
  requireEditor_();
  return importInfo_();
}

function importInfo_() {
  const ss = SpreadsheetApp.getActive();
  const accounts = {};
  readTx_().rows.forEach(function (r) {
    const a = String(r[TX.ACCOUNT - 1]).trim();
    if (a && a !== 'Cash') accounts[a] = true;
  });
  const mappings = {};
  const sh = ss.getSheetByName(TABS.IMPORTS);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
      const a = String(r[0]).trim();
      if (!a) return;
      accounts[a] = true;
      try { mappings[a] = JSON.parse(r[2]); } catch (err) { /* no usable mapping */ }
    });
  }
  return { accounts: Object.keys(accounts).sort(), mappings: mappings, aiEnabled: aiAvailable_() };
}

/**
 * Every row with its suggested category, and whether it is already here.
 * @param {string} account e.g. "Checking 1234"
 * @param {Array<{date:string, desc:string, amount:number}>} rows date is yyyy-mm-dd
 */
function importPreview(account, rows) {
  requireEditor_();
  return importPreview_(account, rows);
}

function importPreview_(account, rows) {
  const plan = planImport_(String(account || '').trim(), rows || [], readTx_());
  return plan.map(function (p) { return { category: p.category, have: p.have }; });
}

/** Adds the rows that are not already here. Importing the same file twice adds nothing. */
function importCommit(account, rows, mapping) {
  requireEditor_();
  return importCommit_(account, rows, mapping);
}

function importCommit_(account, rows, mapping) {
  account = String(account || '').trim();
  if (!account) throw new Error('Pick or name the account first.');
  return withLock_(function () {
    const tx = readTx_();
    const plan = planImport_(account, rows || [], tx);
    const months = {};
    let added = 0;
    let skipped = 0;
    const unplaced = [];
    plan.forEach(function (p) {
      if (p.have || !p.date) { skipped++; return; }
      tx.rows.push(p.row);
      if (p.row[TX.CAT_SOURCE - 1] === 'Default' && p.category === DEFAULT_CATEGORY) unplaced.push(p.row);
      months[monthKey_(p.date)] = true;
      added++;
    });
    if (unplaced.length) aiSuggestCategories_(unplaced, categoryTypes_());
    if (added) writeTx_(tx);
    if (mapping) saveImportMapping_(account, mapping);
    const refreshed = added ? refreshMonthLists_(months, tx) : 0;
    const keys = Object.keys(months).sort();
    log_('Import', account + ': ' + added + ' added, ' + skipped + ' skipped');
    return {
      added: added,
      skipped: skipped,
      months: keys.map(function (k) { return monthLabel_(monthKeyToDate_(k)); }),
      refreshed: refreshed
    };
  });
}

/**
 * Works out, for each incoming row, the Transactions row it would become and
 * whether it is already here. A match is the same account, the same amount
 * and a date within 2 days; each existing row can match only once.
 */
function planImport_(account, rows, tx) {
  const rules = readRules_();
  const typeOf = categoryTypes_();
  const words = repaymentWords_(readOptions_());
  const DAY = 24 * 60 * 60 * 1000;
  const byId = txById_(tx);
  const four = last4_(account);
  const sameAccount = tx.rows.filter(function (r) {
    if (!(r[TX.DATE - 1] instanceof Date)) return false;
    const other = String(r[TX.ACCOUNT - 1]).trim();
    return other === account || (four !== '' && last4_(other) === four);
  });
  const claimed = {};
  const seen = {};    // identical lines in one file get different ids

  return rows.map(function (raw) {
    const p = String(raw.date || '').split('-');
    const date = p.length === 3 ? new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])) : null;
    const amount = Math.round(Number(raw.amount) * 100) / 100;
    const desc = String(raw.desc || '').trim() || 'Unknown';
    if (!date || isNaN(date.getTime()) || isNaN(amount)) return { have: true, category: '', date: null };

    const base = account + '|' + raw.date + '|' + amount.toFixed(2) + '|' + normalize_(desc);
    seen[base] = (seen[base] || 0) + 1;
    const id = 'stm-' + md5_(base + '|' + seen[base]);

    let have = !!byId[id];
    if (!have) {
      for (let i = 0; i < sameAccount.length; i++) {
        const r = sameAccount[i];
        const rid = String(r[TX.ID - 1]);
        if (claimed[rid]) continue;
        if (Math.abs(Math.abs(Number(r[TX.AMOUNT - 1])) - Math.abs(amount)) > 0.005) continue;
        if (Math.abs(r[TX.DATE - 1].getTime() - date.getTime()) > 2 * DAY + 1000) continue;
        claimed[rid] = true;
        have = true;
        break;
      }
    }

    const row = newTxRow_({
      ID: id, DATE: date, DESC: desc, AMOUNT: amount, ACCOUNT: account,
      SOURCE: 'Statement', PENDING: 'No', REVIEWED: false
    });
    let res = categorize_(rules, row, { incoming: amount < 0, text: desc, words: words });
    if (!res || !typeOf[res.category]) res = { category: DEFAULT_CATEGORY, source: 'Default', hide: false };
    row[TX.CATEGORY - 1] = res.category;
    row[TX.CAT_SOURCE - 1] = res.source;
    row[TX.AMOUNT - 1] = signedAmount_(amount, res.category, typeOf);
    if (res.hide) row[TX.STATUS - 1] = STATUS.HIDDEN;
    return { have: have, category: res.category, date: date, row: row };
  });
}

function saveImportMapping_(account, mapping) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.IMPORTS);
  if (!sh) return;
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, 4).getValues().filter(function (r) {
    return String(r[0]).trim() !== '' && String(r[0]).trim() !== account;
  });
  const four = (/(\d{4})$/.exec(account) || [])[1] || '';
  rows.push([account, four, JSON.stringify(mapping), new Date()]);
  ensureSize_(sh, rows.length + 1, 4);
  if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
}

function md5_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); })
    .join('').slice(0, 20);
}
