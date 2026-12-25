/**
 * Syncing with Plaid /transactions/sync: the sync loop, continuing a long
 * import from a trigger, reconnect matching and logging.
 */

const SYNC_PENDING_PROP = 'SYNC_PENDING';
const SYNC_BUDGET_MS = 4.5 * 60 * 1000;       // stop and continue later before Apps Script's limit
const SAVINGS_SUBTYPES = ['savings', 'money market', 'cd', 'hsa'];

/** Menu: sync every bank now. */
function syncNow() {
  runAction_('Sync Now', function () {
    const lines = syncEvery_();
    SpreadsheetApp.getUi().alert('Sync finished', lines.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
  });
}

/** Syncs every bank. Returns what to tell, line by line. */
function syncEvery_() {
  plaidConfig_();
  const items = listItems_();
  if (!items.length) return ['No banks are connected yet. Choose Finance > Banks > Connect Bank.'];
  const res = syncAll_(items.map(function (it) { return it.id; }));
  return res.lines.concat(res.more ? ['', 'A large import is still running and will finish by itself in the background.'] : []);
}

/** Timer trigger, every N hours, as a backup to webhooks. */
function syncTimer() {
  const items = listItems_();
  if (!items.length) return;
  // A bank whose "history complete" webhook never arrived is treated as done after the grace period.
  const grace = (Number(readOptions_()['Connect Grace Minutes']) || 60) * 60 * 1000;
  items.forEach(function (it) {
    if (!it.historyDone && it.connectedAt && Date.now() - it.connectedAt > grace) {
      it.historyDone = true;
      saveItem_(it);
    }
  });
  try { syncAll_(items.map(function (it) { return it.id; })); }
  catch (err) { log_('Error', 'Timer sync: ' + (err && err.message ? err.message : err)); }
}

/** One time trigger: syncs the banks a webhook or an unfinished import asked for. */
function syncPending() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncPending') ScriptApp.deleteTrigger(t);
  });
  const props = PropertiesService.getScriptProperties();
  let ids = [];
  try { ids = JSON.parse(props.getProperty(SYNC_PENDING_PROP) || '[]'); } catch (err) { ids = []; }
  props.deleteProperty(SYNC_PENDING_PROP);
  if (!ids.length) return;
  try { syncAll_(ids); }
  catch (err) { log_('Error', 'Queued sync: ' + (err && err.message ? err.message : err)); }
}

/** Asks for a sync of one bank a moment from now. Safe to call many times. */
function queueSync_(itemId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    let ids = [];
    try { ids = JSON.parse(props.getProperty(SYNC_PENDING_PROP) || '[]'); } catch (err) { ids = []; }
    if (ids.indexOf(itemId) < 0) ids.push(itemId);
    props.setProperty(SYNC_PENDING_PROP, JSON.stringify(ids));
    const waiting = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'syncPending'; });
    if (!waiting) ScriptApp.newTrigger('syncPending').timeBased().after(15 * 1000).create();
  } finally {
    lock.releaseLock();
  }
}

/** Syncs the given banks one at a time within the time budget. */
function syncAll_(itemIds) {
  const deadline = Date.now() + SYNC_BUDGET_MS;
  const lines = [];
  let more = false;
  itemIds.forEach(function (id) {
    const item = getItem_(id);
    if (!item) return;
    if (Date.now() > deadline) { queueSync_(id); more = true; return; }
    try {
      const r = syncItem_(id, deadline);
      lines.push(item.name + ': ' + r.added + ' added, ' + r.modified + ' updated, ' + r.removed + ' removed');
      if (r.more) more = true;
    } catch (err) {
      lines.push(item.name + ': ' + (err.plaidCode ? err.plaidCode + '. ' : '') + 'Could not sync. See Finance > Banks > Connection Status.');
    }
  });
  return { lines: lines, more: more };
}

/**
 * Syncs one bank. Reads Transactions once, applies every page in memory,
 * then writes once and saves the cursor with it, so the sheet and the cursor
 * can never disagree. Continues from a trigger if time runs short.
 * @return {{added:number, modified:number, removed:number, more:boolean}}
 */
function syncItem_(itemId, deadline) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) { queueSync_(itemId); return { added: 0, modified: 0, removed: 0, more: true }; }
  const item = getItem_(itemId);
  try {
    if (!item) return { added: 0, modified: 0, removed: 0, more: false };
    const options = readOptions_();
    const ctx = {
      item: item,
      includePending: optionYes_(options, 'Include Pending'),
      usePosted: String(options['Date To Use']).trim() === 'Posted',
      rules: readRules_(),
      words: repaymentWords_(options),
      typeOf: categoryTypes_(),
      used: {},
      months: {},
      unplaced: [],
      accounts: {},
      locks: dateLocks_(),
      lockSaves: {}
    };
    let stats;
    let tx;
    let cursor;
    let more = false;
    let restarts = 0;

    // A page that changes under us means starting over from the last saved cursor.
    for (;;) {
      tx = readTx_();
      ctx.byId = txById_(tx);
      ctx.tx = tx;
      ctx.used = {};
      ctx.months = {};
      ctx.unplaced = [];
      stats = { added: 0, modified: 0, removed: 0 };
      cursor = item.cursor || '';
      more = false;
      try {
        let hasMore = true;
        while (hasMore) {
          if (Date.now() > deadline) { more = true; break; }
          const page = plaidPost_('/transactions/sync', {
            access_token: item.accessToken,
            cursor: cursor || undefined,
            count: 500,
            options: { include_personal_finance_category: true }
          });
          (page.accounts || []).forEach(function (a) { ctx.accounts[a.account_id] = a; });
          applySyncPage_(ctx, page, stats);
          cursor = page.next_cursor;
          hasMore = page.has_more === true;
        }
        break;
      } catch (err) {
        if (err.plaidCode === 'TRANSACTIONS_SYNC_MUTATION_DURING_PAGINATION' && restarts < 3) { restarts++; continue; }
        throw err;
      }
    }

    // Statement rows that a bank row already here duplicates are folded into it.
    const merged = mergeStatementDuplicates_(tx, ctx.months, ctx);
    if (merged) stats.removed += merged;
    // Rows that no rule or bank category could place get an AI suggestion, still unreviewed.
    if (ctx.unplaced.length) aiSuggestCategories_(ctx.unplaced, ctx.typeOf);
    if (stats.added || stats.modified || stats.removed) writeTx_(tx);
    Object.keys(ctx.lockSaves).forEach(function (id) { saveDateLock_(id, ctx.lockSaves[id]); });
    // Account names and last four digits, so the bank behind each row is known.
    const seen = Object.keys(ctx.accounts).map(function (id) {
      const a = ctx.accounts[id];
      return ((a.name || 'Account') + ' ' + (a.mask || '')).trim();
    });
    if (seen.length) item.accounts = seen.sort();
    item.cursor = cursor;
    item.lastSync = Date.now();
    item.error = '';
    if (!more) item.replacing = false;        // reconnect matching only applies to the first full sync
    saveItem_(item);

    if (stats.added || stats.modified || stats.removed) {
      bumpRules_(ctx.used);
      refreshMonthLists_(ctx.months, tx);
    }
    log_('Sync', item.name + ': ' + stats.added + ' added, ' + stats.modified + ' modified, ' + stats.removed + ' removed' +
      (more ? ', continuing' : ''));
    if (more) queueSync_(itemId);
    return { added: stats.added, modified: stats.modified, removed: stats.removed, more: more };
  } catch (err) {
    if (item) {
      item.error = (err.plaidCode || 'Error') +
        (err.plaidCode === 'ITEM_LOGIN_REQUIRED' ? ': sign in expired, run Fix Connection' : ': last sync failed');
      saveItem_(item);
    }
    log_('Error', 'Sync ' + (item ? item.name : itemId) + ': ' + (err.plaidCode ? err.plaidCode + ' ' : '') + (err.message || err));
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/** Applies one /transactions/sync page to the in memory transactions. */
function applySyncPage_(ctx, page, stats) {
  const tx = ctx.tx;
  const byId = ctx.byId;
  const touch = function (row) {
    const d = row[TX.DATE - 1];
    if (d instanceof Date) ctx.months[monthKey_(d)] = true;
  };

  (page.added || []).forEach(function (t) {
    if (byId[t.transaction_id]) return;
    if (t.pending && !ctx.includePending) return;

    // A pending row that has now posted is updated in place, keeping the owner's edits.
    const pendingRow = t.pending_transaction_id ? byId[t.pending_transaction_id] : null;
    // After a reconnect the bank sends brand new ids for rows already here.
    const takeover = pendingRow || (ctx.item.replacing ? findReconnectMatch_(ctx, t) : null);
    // Already here from a statement upload: the bank's copy takes that row over instead of adding a second one.
    const imported = takeover ? null : findStatementMatch_(ctx, t);
    if (imported) {
      touch(imported);
      delete byId[String(imported[TX.ID - 1])];
      adoptStatementRow_(ctx, imported, t);
      byId[t.transaction_id] = imported;
      touch(imported);
      stats.modified++;
      return;
    }
    if (takeover) {
      touch(takeover);
      delete byId[String(takeover[TX.ID - 1])];
      moveDateLock_(ctx, String(takeover[TX.ID - 1]), t.transaction_id);
      takeover[TX.ID - 1] = t.transaction_id;
      setBankDate_(ctx, takeover, t);
      takeover[TX.AMOUNT - 1] = signedAmount_(t.amount, takeover[TX.CATEGORY - 1], ctx.typeOf);
      takeover[TX.PENDING - 1] = t.pending ? 'Yes' : 'No';
      byId[t.transaction_id] = takeover;
      touch(takeover);
      stats.modified++;
      return;
    }

    const row = plaidToRow_(ctx, t);
    tx.rows.push(row);
    byId[t.transaction_id] = row;
    touch(row);
    stats.added++;
  });

  (page.modified || []).forEach(function (t) {
    const row = byId[t.transaction_id];
    if (!row) return;
    touch(row);
    // The description is only replaced if it was never renamed by hand.
    const mine = merchantKey_(row[TX.DESC - 1]) !== String(row[TX.MKEY - 1]);
    if (!mine) {
      row[TX.DESC - 1] = t.merchant_name || t.name || row[TX.DESC - 1];
      row[TX.MKEY - 1] = merchantKey_(row[TX.DESC - 1]);
    }
    setBankDate_(ctx, row, t);
    row[TX.AMOUNT - 1] = signedAmount_(t.amount, row[TX.CATEGORY - 1], ctx.typeOf);
    row[TX.PENDING - 1] = t.pending ? 'Yes' : 'No';
    touch(row);
    stats.modified++;
  });

  (page.removed || []).forEach(function (t) {
    const row = byId[t.transaction_id];
    if (!row) return;                          // already replaced by its posted version
    touch(row);
    const i = tx.rows.indexOf(row);
    if (i >= 0) tx.rows.splice(i, 1);
    delete byId[t.transaction_id];
    stats.removed++;
  });
}

/** A new Transactions row from a Plaid transaction, categorized. */
function plaidToRow_(ctx, t) {
  const account = ctx.accounts[t.account_id] || {};
  const pfc = t.personal_finance_category || {};
  const desc = t.merchant_name || t.name || 'Unknown';
  const mkey = merchantKey_(desc);
  const row = newTxRow_({
    ID: t.transaction_id,
    DATE: plaidDate_(ctx, t),
    DESC: desc,
    AMOUNT: t.amount,
    ACCOUNT: ((account.name || 'Account') + ' ' + (account.mask || '')).trim(),
    SOURCE: 'Plaid',
    MKEY: mkey,
    PLAID_CAT: pfc.detailed || pfc.primary || '',
    PENDING: t.pending ? 'Yes' : 'No',
    REVIEWED: false
  });

  // Rules see the bank's original text as well as the merchant name.
  let res = null;
  const hit = matchRules_(ctx.rules, (t.name || '') + ' ' + (t.merchant_name || ''), mkey,
    row[TX.ACCOUNT - 1] + ' ' + (ctx.item.name || ''));
  if (hit) res = { category: hit.category, source: 'Rule', hide: hit.hide, ruleRow: hit.row };
  else res = categorize_([], row, { incoming: t.amount < 0, text: (t.name || '') + ' ' + (t.merchant_name || ''), words: ctx.words });
  // A rule or bank mapping that names a category no longer on Settings is not used.
  if (!res || !ctx.typeOf[res.category]) res = { category: DEFAULT_CATEGORY, source: 'Default', hide: false, ruleRow: 0 };
  if (res.ruleRow) ctx.used[res.ruleRow] = (ctx.used[res.ruleRow] || 0) + 1;
  if (res.source === 'Default' && res.category === DEFAULT_CATEGORY) ctx.unplaced.push(row);

  // Money arriving in a linked savings or investment account is the other
  // side of a transfer already counted when it left the first account.
  const type = ctx.typeOf[res.category];
  const savingsLike = account.type === 'investment' || SAVINGS_SUBTYPES.indexOf(String(account.subtype)) >= 0;
  if (t.amount < 0 && savingsLike && (type === 'Savings' || type === 'Investments')) {
    res = { category: TRANSFER_CATEGORY, source: res.source, hide: false };
    row[TX.NOTES - 1] = 'other side of transfer';
  }

  row[TX.CATEGORY - 1] = res.category;
  row[TX.CAT_SOURCE - 1] = res.source;
  row[TX.AMOUNT - 1] = signedAmount_(t.amount, res.category, ctx.typeOf);
  if (res.hide) row[TX.STATUS - 1] = STATUS.HIDDEN;
  return row;
}

/**
 * Plaid reports money leaving as positive and money arriving as negative.
 * That is already how spending, refunds and repayments are stored. Income is
 * stored positive, so it is flipped.
 */
function signedAmount_(plaidAmount, category, typeOf) {
  return typeOf[category] === 'Income' ? -plaidAmount : plaidAmount;
}

/**
 * Puts the bank's date on a row, unless the owner set the date by hand. Then
 * the owner's date stays and only the remembered bank date is updated.
 */
function setBankDate_(ctx, row, t) {
  const id = String(row[TX.ID - 1]);
  const bank = plaidDate_(ctx, t);
  const lock = ctx.locks[id];
  if (!lock) { row[TX.DATE - 1] = bank; return; }
  const chosen = isoToDate_(lock.d);
  row[TX.DATE - 1] = chosen || bank;
  if (lock.bank !== ymd_(bank)) {
    lock.bank = ymd_(bank);
    ctx.lockSaves[id] = lock;
  }
}

/** A row's id changes when a pending charge posts or a statement row is adopted; its date override follows. */
function moveDateLock_(ctx, oldId, newId) {
  const lock = ctx.locks[oldId];
  if (!lock || oldId === newId) return;
  delete ctx.locks[oldId];
  ctx.locks[newId] = lock;
  ctx.lockSaves[oldId] = null;
  ctx.lockSaves[newId] = lock;
}

/** The date the bank gave a row, even when the owner moved it. */
function bankDateOf_(ctx, row) {
  const lock = ctx.locks[String(row[TX.ID - 1])];
  return (lock && lock.bank && isoToDate_(lock.bank)) || row[TX.DATE - 1];
}

/** The date chosen by the Date To Use option, as a date with no time. */
function plaidDate_(ctx, t) {
  const text = (!ctx.usePosted && t.authorized_date) ? t.authorized_date : t.date;
  const p = String(text).split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

/**
 * Reconnect matching: an existing Plaid row on the same date, for the same
 * amount, on an account with the same last four digits, that has not already
 * been claimed during this sync.
 */
function findReconnectMatch_(ctx, t) {
  const account = ctx.accounts[t.account_id] || {};
  const mask = String(account.mask || '');
  if (!mask) return null;
  const date = plaidDate_(ctx, t).getTime();
  ctx.claimed = ctx.claimed || {};
  const rows = ctx.tx.rows;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const id = String(r[TX.ID - 1]);
    if (r[TX.SOURCE - 1] !== 'Plaid' || ctx.claimed[id]) continue;
    const d = bankDateOf_(ctx, r);
    if (!(d instanceof Date) || d.getTime() !== date) continue;
    if (Math.abs(Math.abs(Number(r[TX.AMOUNT - 1])) - Math.abs(t.amount)) > 0.005) continue;
    const acct = String(r[TX.ACCOUNT - 1]);
    if (acct.slice(-mask.length) !== mask) continue;
    ctx.claimed[t.transaction_id] = true;
    return r;
  }
  return null;
}

/**
 * A statement row that is this same bank transaction: an account ending in
 * the same four digits, the same amount, and a date within 2 days. The
 * closest date wins, and each statement row can be claimed once.
 */
function findStatementMatch_(ctx, t) {
  const mask = String((ctx.accounts[t.account_id] || {}).mask || '');
  if (!mask) return null;
  const DAY = 24 * 60 * 60 * 1000;
  const when = plaidDate_(ctx, t).getTime();
  let best = null;
  let bestGap = Infinity;
  ctx.tx.rows.forEach(function (r) {
    if (r[TX.SOURCE - 1] !== 'Statement' || last4_(r[TX.ACCOUNT - 1]) !== mask) return;
    const d = bankDateOf_(ctx, r);
    if (!(d instanceof Date)) return;
    if (Math.abs(Math.abs(Number(r[TX.AMOUNT - 1])) - Math.abs(t.amount)) > 0.005) return;
    const gap = Math.abs(d.getTime() - when);
    if (gap > 2 * DAY + 1000 || gap >= bestGap) return;
    best = r;
    bestGap = gap;
  });
  return best;
}

/** Turns a statement row into the bank's row, keeping the category, review state, links and notes already set. */
function adoptStatementRow_(ctx, row, t) {
  const account = ctx.accounts[t.account_id] || {};
  const pfc = t.personal_finance_category || {};
  // The bank's name is cleaner than statement text, unless the row was renamed by hand.
  const renamed = merchantKey_(row[TX.DESC - 1]) !== String(row[TX.MKEY - 1]);
  if (!renamed) {
    row[TX.DESC - 1] = t.merchant_name || t.name || row[TX.DESC - 1];
    row[TX.MKEY - 1] = merchantKey_(row[TX.DESC - 1]);
  }
  moveDateLock_(ctx, String(row[TX.ID - 1]), t.transaction_id);
  row[TX.ID - 1] = t.transaction_id;
  row[TX.SOURCE - 1] = 'Plaid';
  row[TX.ACCOUNT - 1] = ((account.name || 'Account') + ' ' + (account.mask || '')).trim();
  setBankDate_(ctx, row, t);
  row[TX.AMOUNT - 1] = signedAmount_(t.amount, row[TX.CATEGORY - 1], ctx.typeOf);
  row[TX.PLAID_CAT - 1] = pfc.detailed || pfc.primary || '';
  row[TX.PENDING - 1] = t.pending ? 'Yes' : 'No';
}

/**
 * Cleans up statement rows that duplicate a bank row already on the tab
 * (same last four digits, same amount, within 2 days, paired one to one with
 * the closest date first). The bank row stays. If the statement row had been reviewed or
 * categorized and the bank row had not, those choices move over,
 * and anything linked to the statement row is re-pointed.
 * @return {number} statement rows removed
 */
function mergeStatementDuplicates_(tx, months, ctx) {
  const DAY = 24 * 60 * 60 * 1000;
  const key = function (r) { return last4_(r[TX.ACCOUNT - 1]) + '|' + Math.abs(Number(r[TX.AMOUNT - 1]) || 0).toFixed(2); };
  const bank = {};
  tx.rows.forEach(function (r) {
    if (r[TX.SOURCE - 1] !== 'Plaid' || !(r[TX.DATE - 1] instanceof Date) || !last4_(r[TX.ACCOUNT - 1])) return;
    (bank[key(r)] = bank[key(r)] || []).push(r);
  });
  const claimed = {};
  const drop = [];
  const moved = {};     // statement id -> bank id
  tx.rows.forEach(function (st) {
    if (st[TX.SOURCE - 1] !== 'Statement' || !(st[TX.DATE - 1] instanceof Date) || !last4_(st[TX.ACCOUNT - 1])) return;
    let best = null;
    let bestGap = Infinity;
    (bank[key(st)] || []).forEach(function (b) {
      if (claimed[String(b[TX.ID - 1])]) return;
      const gap = Math.abs(b[TX.DATE - 1].getTime() - st[TX.DATE - 1].getTime());
      if (gap > 2 * DAY + 1000 || gap >= bestGap) return;
      best = b;
      bestGap = gap;
    });
    if (!best) return;
    claimed[String(best[TX.ID - 1])] = true;
    const mine = st[TX.REVIEWED - 1] === true || st[TX.CAT_SOURCE - 1] === 'Edited';
    const theirs = best[TX.REVIEWED - 1] === true || best[TX.CAT_SOURCE - 1] === 'Edited';
    if (mine && !theirs) {
      [TX.CATEGORY, TX.CAT_SOURCE, TX.REVIEWED, TX.STATUS, TX.LINKED].forEach(function (c) { best[c - 1] = st[c - 1]; });
      // Both rows stored the amount for their own category; keep it right for the one carried over.
      best[TX.AMOUNT - 1] = st[TX.AMOUNT - 1];
    }
    if (st[TX.NOTES - 1] && !best[TX.NOTES - 1]) best[TX.NOTES - 1] = st[TX.NOTES - 1];
    moved[String(st[TX.ID - 1])] = String(best[TX.ID - 1]);
    // A date set by hand on the statement row carries over too.
    if (ctx && ctx.locks[String(st[TX.ID - 1])] && !ctx.locks[String(best[TX.ID - 1])]) {
      const lock = ctx.locks[String(st[TX.ID - 1])];
      lock.bank = ymd_(best[TX.DATE - 1]);
      moveDateLock_(ctx, String(st[TX.ID - 1]), String(best[TX.ID - 1]));
      best[TX.DATE - 1] = isoToDate_(lock.d) || best[TX.DATE - 1];
    }
    drop.push(st);
    [st, best].forEach(function (r) { months[monthKey_(r[TX.DATE - 1])] = true; });
  });
  if (!drop.length) return 0;
  tx.rows = tx.rows.filter(function (r) { return drop.indexOf(r) < 0; });
  tx.rows.forEach(function (r) {
    const link = String(r[TX.LINKED - 1]);
    if (link && moved[link]) r[TX.LINKED - 1] = moved[link];
  });
  return drop.length;
}
