/**
 * Rules tab: every categorization rule in one visible, editable list.
 */

function buildRulesTab_(ss) {
  let sh = ss.getSheetByName(TABS.RULES);
  if (sh) ruleColumns_(sh);             // an older layout is moved over before the header is written
  else sh = ss.insertSheet(TABS.RULES);
  const width = RULE_HEADERS.length;
  ensureSize_(sh, 1000, width);
  sh.getRange(1, 1, 1, width).setValues([RULE_HEADERS]);

  // Starter rules are seeded once, in category order.
  if (sh.getRange(2, RULE.MATCH).isBlank()) {
    const rows = [];
    STARTER_CATEGORIES.forEach(function (c) {
      c.words.forEach(function (w) {
        rows.push(ruleRow_({ match: w, type: 'Contains', category: c.name, by: 'Starter' }));
      });
    });
    sh.getRange(2, 1, rows.length, width).setValues(rows);
  }

  dressRuleRows_(ss, sh);
  sh.setFrozenRows(1);
  return sh;
}

/** Dropdowns and checkboxes on the rules in use plus a few blank lines, and nowhere else. */
function dressRuleRows_(ss, sh) {
  const rows = sh.getMaxRows() - 1;
  const col = function (c) { return sh.getRange(2, c, rows, 1); };
  col(RULE.MATCH).setNumberFormat('@');
  col(RULE.LAST_USED).setNumberFormat('m/d/yyyy');
  col(RULE.TIMES_USED).setNumberFormat('0');
  const names = col(RULE.MATCH).getValues();
  let used = 0;
  for (let i = names.length - 1; i >= 0; i--) { if (String(names[i][0]).trim() !== '') { used = i + 1; break; } }
  const live = Math.min(rows, used + SPARE_ROWS);
  const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  const accounts = ruleAccountChoices_();
  const rules = [
    [RULE.MATCH_TYPE, SpreadsheetApp.newDataValidation().requireValueInList(['Merchant', 'Contains'], true).setAllowInvalid(false).build()],
    // A typed value still works (it only shows a warning), so the last four digits alone are fine too.
    [RULE.ACCOUNT, SpreadsheetApp.newDataValidation().requireValueInList(accounts.length ? accounts : ['(no accounts yet)'], true)
      .setAllowInvalid(true).setHelpText('Pick a bank or account to limit this rule to it. Leave blank for every account.').build()],
    [RULE.CATEGORY, categoryValidation_(ss)],
    [RULE.ALSO_HIDE, checkbox],
    [RULE.ACTIVE, checkbox]
  ];
  rules.forEach(function (r) {
    sh.getRange(2, r[0], live, 1).setDataValidation(r[1]);
    if (rows > live) sh.getRange(2 + live, r[0], rows - live, 1).clearDataValidations();
  });
  // An unticked checkbox holds the value FALSE; without its checkbox that would show as text on the unused rows.
  if (rows > live) {
    sh.getRange(2 + live, RULE.ALSO_HIDE, rows - live, 1).clearContent();
    sh.getRange(2 + live, RULE.ACTIVE, rows - live, 1).clearContent();
  }
}

/** Lowercase, symbols turned into spaces, repeated spaces collapsed. */
function normalize_(text) {
  return String(text == null ? '' : text).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

/** Drop words with digits and single letters, keep the first three words. */
function merchantKey_(text) {
  return normalize_(text).split(' ')
    .filter(function (w) { return w.length > 1 && !/\d/.test(w); })
    .slice(0, 3).join(' ');
}

/**
 * Active rules in sheet order.
 * @return {Array<{row:number, match:string, type:string, category:string, hide:boolean}>}
 */
function readRules_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.RULES);
  if (!sh) return [];
  ruleColumns_(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const out = [];
  sh.getRange(2, 1, last - 1, RULE_HEADERS.length).getValues().forEach(function (r, i) {
    const match = normalize_(r[RULE.MATCH - 1]);
    const category = String(r[RULE.CATEGORY - 1]).trim();
    if (!match || !category || r[RULE.ACTIVE - 1] !== true) return;
    out.push({
      row: i + 2,
      match: match,
      type: String(r[RULE.MATCH_TYPE - 1]).trim(),
      category: category,
      hide: r[RULE.ALSO_HIDE - 1] === true,
      account: normalize_(r[RULE.ACCOUNT - 1])
    });
  });
  return out;
}

/**
 * Merchant rules first, then Contains rules top to bottom. Contains rules
 * match whole words, so "bar" does not catch "barber".
 * @return {{row:number, category:string, hide:boolean}|null}
 */
function matchRules_(rules, description, merchantKey, account) {
  const key = merchantKey || merchantKey_(description);
  const padded = ' ' + normalize_(description) + ' ';
  const acct = ' ' + normalize_(account) + ' ';
  // A rule with an Account only applies to rows from that account, and beats one without.
  const fits = function (r, scoped) {
    return scoped ? (r.account !== '' && accountFits_(r.account, acct)) : r.account === '';
  };
  const passes = [
    function (r) { return r.type === 'Merchant' && r.match === key; },
    function (r) { return r.type === 'Contains' && padded.indexOf(' ' + r.match + ' ') >= 0; }
  ];
  for (let p = 0; p < passes.length; p++) {
    for (let s = 0; s < 2; s++) {
      for (let i = 0; i < rules.length; i++) {
        if (passes[p](rules[i]) && fits(rules[i], s === 0)) return rules[i];
      }
    }
  }
  return null;
}

/** True when every word of a rule's Account appears in a row's account text, so "Wells Fargo" covers all its accounts. */
function accountFits_(ruleAccount, accountText) {
  const padded = ' ' + normalize_(accountText) + ' ';
  return normalize_(ruleAccount).split(' ').every(function (w) { return w === '' || padded.indexOf(' ' + w + ' ') >= 0; });
}

/** How an account is named in a rule: its bank and its name, for example "Wells Fargo · CLEAR ACCESS 1234". */
function accountLabel_(account) {
  const bank = bankNames_()[String(account)];
  return bank ? bank + ' · ' + account : String(account);
}

/** The Account dropdown: each connected bank, then each of its accounts, then accounts known only from imports. */
function ruleAccountChoices_() {
  const out = [];
  const seen = {};
  const add = function (v) { if (v && !seen[v]) { seen[v] = true; out.push(v); } };
  try {
    listItems_().forEach(function (it) {
      add(it.name);
      (it.accounts || []).forEach(function (a) { add(it.name + ' · ' + a); });
    });
  } catch (err) { /* nothing connected */ }
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.TX);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, TX.ACCOUNT, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      const a = String(r[0]).trim();
      if (a && !bankNames_()[a]) add(a);
    });
  }
  return out.slice(0, 450);
}

/** One rule as a Rules tab row, in column order. */
function ruleRow_(o) {
  const r = [];
  for (let i = 0; i < RULE_HEADERS.length; i++) r.push('');
  r[RULE.MATCH - 1] = o.match;
  r[RULE.MATCH_TYPE - 1] = o.type;
  r[RULE.ACCOUNT - 1] = o.account || '';
  r[RULE.CATEGORY - 1] = o.category;
  r[RULE.ALSO_HIDE - 1] = !!o.hide;
  r[RULE.CREATED_BY - 1] = o.by;
  r[RULE.TIMES_USED - 1] = 0;
  r[RULE.LAST_USED - 1] = o.lastUsed || '';
  r[RULE.ACTIVE - 1] = true;
  return r;
}

/** A row's account with its bank's name, which is what an Account rule is matched against. */
function accountText_(row) {
  const account = String(row[TX.ACCOUNT - 1] || '');
  return account + ' ' + (bankNames_()[account] || '');
}

/** Account name -> bank name, from what each connected bank last reported. Read once per run. */
let BANK_NAMES_ = null;
function bankNames_() {
  if (BANK_NAMES_) return BANK_NAMES_;
  BANK_NAMES_ = {};
  try {
    listItems_().forEach(function (it) {
      (it.accounts || []).forEach(function (a) { BANK_NAMES_[a] = it.name; });
    });
  } catch (err) { /* nothing connected */ }
  return BANK_NAMES_;
}

/**
 * The category a row should get from what is known about it, or null when
 * nothing matches. Steps, first match wins: Rules tab, transfer detection,
 * repayment detection, Plaid's own category.
 * @param {{incoming:boolean, text:string, words:string[]}=} bank what the bank
 *   said about a new row; only then can a repayment be recognized
 * @return {{category:string, source:string, hide:boolean, ruleRow:number}|null}
 */
function categorize_(rules, row, bank) {
  const hit = matchRules_(rules, row[TX.DESC - 1], row[TX.MKEY - 1], accountText_(row));
  if (hit) return { category: hit.category, source: 'Rule', hide: hit.hide, ruleRow: hit.row };

  const plaid = String(row[TX.PLAID_CAT - 1] || '');
  for (let i = 0; i < PLAID_TRANSFER_PREFIXES.length; i++) {
    if (plaid.indexOf(PLAID_TRANSFER_PREFIXES[i]) === 0) {
      return { category: TRANSFER_CATEGORY, source: 'Plaid', hide: false, ruleRow: 0 };
    }
  }
  // Money arriving through Zelle, Venmo and the like is usually a friend paying the owner back.
  if (bank && bank.incoming && isPersonToPerson_(bank.text, bank.words)) {
    return { category: REPAYMENT_CATEGORY, source: 'Default', hide: false, ruleRow: 0 };
  }
  if (!plaid) return null;
  if (plaid.indexOf('INCOME') === 0) {
    // Other incoming money is answered in Review as "What is this deposit?"
    return plaid.indexOf('INCOME_WAGES') === 0 ? { category: WAGES_CATEGORY, source: 'Plaid', hide: false, ruleRow: 0 } : null;
  }
  // Longest key first so TRANSFER_OUT is not mistaken for something shorter.
  const keys = Object.keys(PLAID_CATEGORY_MAP).sort(function (a, b) { return b.length - a.length; });
  for (let i = 0; i < keys.length; i++) {
    if (plaid.indexOf(keys[i]) === 0) {
      return { category: PLAID_CATEGORY_MAP[keys[i]], source: 'Plaid', hide: false, ruleRow: 0 };
    }
  }
  return null;
}

/**
 * Reruns categorization on every row the owner has not decided. Runs by
 * itself after the Rules tab is edited.
 * @return {{changed:number, hidden:number, skipped:number, total:number}}
 */
function applyRulesNow_() {
  return withLock_(function () {
    const tx = readTx_();
    const rules = readRules_();
    const typeOf = categoryTypes_();
    const used = {};
    const months = {};
    let changed = 0;
    let hidden = 0;
    let skipped = 0;
    tx.rows.forEach(function (r) {
      if (r[TX.CAT_SOURCE - 1] === 'Edited' || isGroupRow_(r)) { skipped++; return; }
      const res = categorize_(rules, r);
      if (!res || !typeOf[res.category]) return;      // nothing matched, or it names a category that is not on Settings
      const d = r[TX.DATE - 1];
      if (res.category !== r[TX.CATEGORY - 1]) {
        setCategory_(r, res.category, typeOf);
        r[TX.CAT_SOURCE - 1] = res.source;
        changed++;
        if (res.ruleRow) used[res.ruleRow] = (used[res.ruleRow] || 0) + 1;
        if (d instanceof Date) months[monthKey_(d)] = true;
      }
      if (res.hide && r[TX.STATUS - 1] !== STATUS.HIDDEN) {
        r[TX.STATUS - 1] = STATUS.HIDDEN;
        hidden++;
        if (d instanceof Date) months[monthKey_(d)] = true;
      }
    });
    if (changed || hidden) {
      writeTx_(tx);
      refreshMonthLists_(months, tx);
      bumpRules_(used);
      log_('Rules', 'Rules applied: ' + changed + ' recategorized, ' + hidden + ' hidden');
    }
    return { changed: changed, hidden: hidden, skipped: skipped, total: tx.rows.length };
  });
}

/** Adds to Times Used and stamps Last Used. `used` is rule sheet row -> match count. */
function bumpRules_(used) {
  const rows = Object.keys(used);
  if (!rows.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.RULES);
  const last = sh.getLastRow();
  if (last < 2) return;
  const range = sh.getRange(2, RULE.TIMES_USED, last - 1, 2);
  const values = range.getValues();
  const today = new Date();
  rows.forEach(function (row) {
    const i = Number(row) - 2;
    if (i < 0 || i >= values.length) return;
    values[i][0] = (Number(values[i][0]) || 0) + used[row];
    values[i][1] = today;
  });
  range.setValues(values);
}

/**
 * Learns from category choices: saves a Merchant rule for each row's merchant
 * and moves every other row of that merchant the owner has not decided.
 * Mutates `tx`; the caller writes it.
 * @param {string} by 'Edit' or 'Review'
 * @return {{note:string, months:Object}} months holds the month keys of rows that moved
 */
function learnFromEdits_(tx, edited, by, forAccount) {
  const out = { note: '', months: {} };
  // A transaction in a group takes the group's category, so it teaches nothing.
  const byId = txById_(tx);
  edited = edited.filter(function (r) { return !groupOf_(byId, r) && !isGroupRow_(r); });
  // The same merchant on another account with a different category the owner
  // already settled (a card subscription versus a bank transfer, say) means
  // the rule is saved for this account only.
  const want = {};   // merchant key + account -> {key, account, category}, last choice wins
  edited.forEach(function (r) {
    const key = String(r[TX.MKEY - 1] || merchantKey_(r[TX.DESC - 1]));
    if (!key) return;
    const category = String(r[TX.CATEGORY - 1]);
    const account = String(r[TX.ACCOUNT - 1] || '');
    const clash = account !== '' && tx.rows.some(function (o) {
      return o !== r && String(o[TX.MKEY - 1]) === key && String(o[TX.ACCOUNT - 1] || '') !== account &&
        String(o[TX.CATEGORY - 1]) !== category && (o[TX.REVIEWED - 1] === true || o[TX.CAT_SOURCE - 1] === 'Edited') &&
        !groupOf_(byId, o) && !String(o[TX.LINKED - 1]);
    });
    const scope = (clash || (forAccount && account !== '')) ? accountLabel_(account) : '';
    want[key + '|' + scope] = { key: key, account: scope, category: category };
  });
  const keys = Object.keys(want);
  if (!keys.length) return out;

  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.RULES);
  const width = RULE_HEADERS.length;
  ruleColumns_(sh);
  const last = sh.getLastRow();
  const rules = last < 2 ? [] : sh.getRange(2, 1, last - 1, width).getValues();
  const today = new Date();
  rules.forEach(function (r) { while (r.length < width) r.push(''); });
  keys.forEach(function (k) {
    const w = want[k];
    let found = false;
    rules.forEach(function (r) {
      if (r[RULE.MATCH_TYPE - 1] === 'Merchant' && normalize_(r[RULE.MATCH - 1]) === w.key &&
          normalize_(r[RULE.ACCOUNT - 1]) === normalize_(w.account)) {
        r[RULE.CATEGORY - 1] = w.category;
        r[RULE.CREATED_BY - 1] = by;
        r[RULE.ACTIVE - 1] = true;
        found = true;
      }
    });
    if (!found) rules.push(ruleRow_({ match: w.key, type: 'Merchant', account: w.account, category: w.category, by: by, lastUsed: today }));
  });
  // Blank lines inside the list would otherwise be written back as gaps.
  const kept = rules.filter(function (r) { return String(r[RULE.MATCH - 1]).trim() !== ''; });
  if (last > 1) sh.getRange(2, 1, last - 1, width).clearContent();
  ensureSize_(sh, kept.length + 50, width);
  sh.getRange(2, 1, kept.length, width).setValues(kept);
  dressRuleRows_(SpreadsheetApp.getActive(), sh);

  let moved = 0;
  const typeOf = categoryTypes_();
  tx.rows.forEach(function (r) {
    const key = String(r[TX.MKEY - 1]);
    const label = String(r[TX.ACCOUNT - 1] || '') ? accountLabel_(r[TX.ACCOUNT - 1]) : '';
    const w = want[key + '|' + label] || want[key + '|'];
    if (!w || r[TX.CAT_SOURCE - 1] === 'Edited' || r[TX.CATEGORY - 1] === w.category || groupOf_(byId, r)) return;
    // An account wide rule leaves rows that an account rule for this merchant covers.
    if (!w.account && rules.some(function (x) {
      return x[RULE.MATCH_TYPE - 1] === 'Merchant' && normalize_(x[RULE.MATCH - 1]) === key && x[RULE.ACTIVE - 1] === true &&
        normalize_(x[RULE.ACCOUNT - 1]) !== '' && accountFits_(x[RULE.ACCOUNT - 1], accountText_(r));
    })) return;
    setCategory_(r, w.category, typeOf);
    r[TX.CAT_SOURCE - 1] = 'Rule';
    moved++;
    const d = r[TX.DATE - 1];
    if (d instanceof Date) out.months[monthKey_(d)] = true;
  });
  const one = want[keys[0]];
  out.note = keys.length === 1
    ? 'Rule saved: "' + one.key + '"' + (one.account ? ' from ' + one.account : '') + ' is ' + one.category + '.'
    : keys.length + ' rules saved.';
  if (moved) out.note += ' ' + moved + ' other ' + (moved === 1 ? 'transaction' : 'transactions') + ' changed to match.';
  return out;
}

/**
 * A Rules tab laid out before the Account column (or with it at the end) is
 * rewritten in the current column order. Every rule is kept, matched to its
 * new column by header name.
 */
function ruleColumns_(sh) {
  const width = RULE_HEADERS.length;
  if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
  const cols = sh.getMaxColumns();
  const head = sh.getRange(1, 1, 1, cols).getValues()[0].map(function (h) { return String(h).trim(); });
  if (RULE_HEADERS.every(function (h, i) { return head[i] === h; })) return;
  const at = {};
  head.forEach(function (h, i) { if (h && at[h] === undefined) at[h] = i; });
  const last = Math.max(sh.getLastRow(), 1);
  const old = last > 1 ? sh.getRange(2, 1, last - 1, cols).getValues() : [];
  const rows = old.map(function (r) {
    return RULE_HEADERS.map(function (h) { return at[h] === undefined ? '' : r[at[h]]; });
  });
  const all = sh.getRange(1, 1, last, cols);
  all.clearDataValidations();
  all.clearContent();
  all.clearNote();
  sh.getRange(1, 1, 1, width).setValues([RULE_HEADERS]);
  if (rows.length) sh.getRange(2, 1, rows.length, width).setValues(rows);
  dressRuleRows_(SpreadsheetApp.getActive(), sh);
  try { styleRules_(sh, readTheme_()); } catch (err) { /* styled at the next Repair */ }
  log_('Rules', 'Rules tab moved to the current column layout, ' + rows.length + ' rules kept');
}
