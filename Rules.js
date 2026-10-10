/**
 * Rules tab: every categorization rule in one visible, editable list.
 */

function buildRulesTab_(ss) {
  let sh = ss.getSheetByName(TABS.RULES);
  if (!sh) sh = ss.insertSheet(TABS.RULES);
  const width = RULE_HEADERS.length;
  ensureSize_(sh, 1000, width);
  sh.getRange(1, 1, 1, width).setValues([RULE_HEADERS]);

  // Starter rules are seeded once, in category order.
  if (sh.getRange(2, RULE.MATCH).isBlank()) {
    const rows = [];
    STARTER_CATEGORIES.forEach(function (c) {
      c.words.forEach(function (w) {
        rows.push([w, 'Contains', c.name, false, 'Starter', 0, '', true]);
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
  const rules = [
    [RULE.MATCH_TYPE, SpreadsheetApp.newDataValidation().requireValueInList(['Merchant', 'Contains'], true).setAllowInvalid(false).build()],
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
      hide: r[RULE.ALSO_HIDE - 1] === true
    });
  });
  return out;
}

/**
 * Merchant rules first, then Contains rules top to bottom. Contains rules
 * match whole words, so "bar" does not catch "barber".
 * @return {{row:number, category:string, hide:boolean}|null}
 */
function matchRules_(rules, description, merchantKey) {
  const key = merchantKey || merchantKey_(description);
  for (let i = 0; i < rules.length; i++) {
    if (rules[i].type === 'Merchant' && rules[i].match === key) return rules[i];
  }
  const padded = ' ' + normalize_(description) + ' ';
  for (let i = 0; i < rules.length; i++) {
    if (rules[i].type === 'Contains' && padded.indexOf(' ' + rules[i].match + ' ') >= 0) return rules[i];
  }
  return null;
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
  const hit = matchRules_(rules, row[TX.DESC - 1], row[TX.MKEY - 1]);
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
      if (r[TX.CAT_SOURCE - 1] === 'Edited') { skipped++; return; }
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
function learnFromEdits_(tx, edited, by) {
  const out = { note: '', months: {} };
  const want = {};   // merchant key -> category, last choice wins
  edited.forEach(function (r) {
    const key = String(r[TX.MKEY - 1] || merchantKey_(r[TX.DESC - 1]));
    if (key) want[key] = String(r[TX.CATEGORY - 1]);
  });
  const keys = Object.keys(want);
  if (!keys.length) return out;

  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.RULES);
  const width = RULE_HEADERS.length;
  const last = sh.getLastRow();
  const rules = last < 2 ? [] : sh.getRange(2, 1, last - 1, width).getValues();
  const today = new Date();
  keys.forEach(function (key) {
    let found = false;
    rules.forEach(function (r) {
      if (r[RULE.MATCH_TYPE - 1] === 'Merchant' && normalize_(r[RULE.MATCH - 1]) === key) {
        r[RULE.CATEGORY - 1] = want[key];
        r[RULE.CREATED_BY - 1] = by;
        r[RULE.ACTIVE - 1] = true;
        found = true;
      }
    });
    if (!found) rules.push([key, 'Merchant', want[key], false, by, 0, today, true]);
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
    if (!want[key] || r[TX.CAT_SOURCE - 1] === 'Edited' || r[TX.CATEGORY - 1] === want[key]) return;
    setCategory_(r, want[key], typeOf);
    r[TX.CAT_SOURCE - 1] = 'Rule';
    moved++;
    const d = r[TX.DATE - 1];
    if (d instanceof Date) out.months[monthKey_(d)] = true;
  });
  out.note = keys.length === 1
    ? 'Rule saved: "' + keys[0] + '" is ' + want[keys[0]] + '.'
    : keys.length + ' rules saved.';
  if (moved) out.note += ' ' + moved + ' other ' + (moved === 1 ? 'transaction' : 'transactions') + ' changed to match.';
  return out;
}
