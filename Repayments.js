/**
 * Shared costs. Money from friends through Zelle, Venmo and the like is
 * usually a repayment, not income, so it should shrink the expense it
 * covers.
 *
 * A repayment is an ordinary transaction with a negative amount. On arrival
 * it sits in the Repayment category, so total spending is right immediately.
 * Linking it gives it the category of the expense it repays and puts that
 * expense's id in Linked To. Nothing is ever linked without a click.
 */

/** The Repayment Apps option as normalized words. */
function repaymentWords_(options) {
  return String(options['Repayment Apps'] || '').split(',')
    .map(function (w) { return normalize_(w); })
    .filter(function (w) { return w !== ''; });
}

/** True when the text names one of the person to person payment apps, as whole words. */
function isPersonToPerson_(text, words) {
  const padded = ' ' + normalize_(text) + ' ';
  return (words || []).some(function (w) { return padded.indexOf(' ' + w + ' ') >= 0; });
}

/**
 * What a review card can be linked with.
 * For money that came in: the expenses it may repay, best guess first.
 * For an expense: the incoming payments that may repay it.
 * @return {{mode:string, options:Array}}
 */
function reviewCandidates(id) {
  requireEditor_();
  const tx = readTx_();
  const row = txById_(tx)[String(id)];
  if (!row) throw new Error('That transaction is no longer on the Transactions tab.');
  const options = readOptions_();
  // The window runs the same number of days before and after.
  const lookBack = Math.max(1, Number(options['Repayment Look Back Days']) || 30);
  const cats = {};
  readCategories_().forEach(function (k) { cats[k.name] = k; });
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const DAY = 24 * 60 * 60 * 1000;
  const when = row[TX.DATE - 1].getTime();
  const amount = Number(row[TX.AMOUNT - 1]) || 0;
  const type = (cats[row[TX.CATEGORY - 1]] || {}).type;
  const isRepayment = row[TX.CATEGORY - 1] === REPAYMENT_CATEGORY;
  const mode = (type === 'Expenses' && amount > 0 && !isRepayment) ? 'out' : 'in';
  const paid = Math.abs(amount);
  const out = [];

  tx.rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || r === row || r[TX.STATUS - 1] === STATUS.HIDDEN) return;
    const k = cats[r[TX.CATEGORY - 1]] || {};
    const a = Number(r[TX.AMOUNT - 1]) || 0;
    const days = Math.round((when - d.getTime()) / DAY);   // positive: r happened before this row
    let score = 0;
    let near = true;      // inside the usual window; everything else is still offered, lower down
    if (mode === 'in') {
      // Likely: expenses within the window, before or after the payment.
      if (k.type !== 'Expenses' || a <= 0 || r[TX.CATEGORY - 1] === REPAYMENT_CATEGORY) return;
      near = Math.abs(days) <= lookBack;
      score = 1 - Math.abs(days) / lookBack;
      score += a + 0.005 >= paid ? 0.5 : -1;                // the payment should fit under the expense
      const parts = a / paid;                               // $200 split four ways is $50 each
      if (parts >= 1.9 && parts <= 8.1 && Math.abs(parts - Math.round(parts)) < 0.02) score += 0.7;
      if (k.shareable) score += 0.5;
    } else {
      // Likely: money that came in within the window, before or after the expense.
      if (a >= 0 && k.type !== 'Income' && r[TX.CATEGORY - 1] !== REPAYMENT_CATEGORY) return;
      if (k.type === 'Transfer') return;
      if (k.type === 'Income' && r[TX.CAT_SOURCE - 1] === 'Edited') return;   // already confirmed as income
      const link = String(r[TX.LINKED - 1]);
      if (link && link !== String(row[TX.ID - 1])) return;  // already repaying something else
      near = Math.abs(days) <= lookBack;
      score = 1 - Math.abs(days) / lookBack;
      if (r[TX.CATEGORY - 1] === REPAYMENT_CATEGORY) score += 0.5;
      const parts = paid / Math.abs(a);
      if (parts >= 1.9 && parts <= 8.1 && Math.abs(parts - Math.round(parts)) < 0.02) score += 0.7;
    }
    out.push({
      id: String(r[TX.ID - 1]),
      date: Utilities.formatDate(d, tz, 'MMM d'),
      desc: String(r[TX.DESC - 1]),
      amount: Math.abs(a),
      category: String(r[TX.CATEGORY - 1]),
      linked: String(r[TX.LINKED - 1]) === String(row[TX.ID - 1]),
      near: near,
      away: Math.abs(days),
      score: score
    });
  });
  // Likely ones first by score, then everything else, closest in time first.
  out.sort(function (x, y) {
    if (x.near !== y.near) return x.near ? -1 : 1;
    return x.near ? y.score - x.score : x.away - y.away;
  });
  const list = out.slice(0, 500);
  list.forEach(function (o, i) {
    o.suggested = o.near && (mode === 'in' ? (i === 0 && o.score >= 1.5) : o.score >= 1.5);
    delete o.score;
    delete o.away;
  });
  return { mode: mode, options: list };
}

/**
 * Links repayments to the expense they cover. Each repayment takes the
 * expense's category, so Food of 200 with 150 repaid shows the owner's share of 50.
 * @param {{expenseId:string, repaymentIds:string[]}} a
 */
function reviewLink(a) {
  requireEditor_();
  return withLock_(function () {
    const tx = readTx_();
    const byId = txById_(tx);
    const expense = byId[String(a.expenseId)];
    if (!expense) throw new Error('That expense is no longer on the Transactions tab.');
    const typeOf = categoryTypes_();
    const months = {};
    const mark = function (r) {
      const d = r[TX.DATE - 1];
      if (d instanceof Date) months[monthKey_(d)] = true;
    };
    let total = 0;
    let count = 0;
    (a.repaymentIds || []).forEach(function (id) {
      const r = byId[String(id)];
      if (!r || r === expense) return;
      setCategory_(r, String(expense[TX.CATEGORY - 1]), typeOf);
      // Money in is always stored negative once it offsets an expense.
      if (Number(r[TX.AMOUNT - 1]) > 0) r[TX.AMOUNT - 1] = -Number(r[TX.AMOUNT - 1]);
      r[TX.LINKED - 1] = String(expense[TX.ID - 1]);
      r[TX.CAT_SOURCE - 1] = 'Edited';
      r[TX.REVIEWED - 1] = true;
      total += Math.abs(Number(r[TX.AMOUNT - 1]) || 0);
      count++;
      mark(r);
    });
    if (!count) throw new Error('Pick at least one payment to link.');
    mark(expense);
    writeTx_(tx);
    const share = (Number(expense[TX.AMOUNT - 1]) || 0) - repaidTotal_(tx, String(expense[TX.ID - 1]));
    return {
      note: count + (count === 1 ? ' payment' : ' payments') + ' totaling ' + money_(total) + ' linked to ' +
        expense[TX.DESC - 1] + '. Your share is now ' + money_(share) + '.',
      months: Object.keys(months)
    };
  });
}

/** Undoes a link: the repayment goes back to the Repayment category, unreviewed. */
function reviewUnlink(id) {
  requireEditor_();
  return withLock_(function () {
    const tx = readTx_();
    const r = txById_(tx)[String(id)];
    if (!r || String(r[TX.LINKED - 1]) === '') return { note: '', months: [] };
    r[TX.LINKED - 1] = '';
    setCategory_(r, REPAYMENT_CATEGORY, categoryTypes_());
    r[TX.CAT_SOURCE - 1] = 'Default';
    r[TX.REVIEWED - 1] = false;
    writeTx_(tx);
    const d = r[TX.DATE - 1];
    return { note: 'Unlinked. It is waiting in Repayment again.', months: d instanceof Date ? [monthKey_(d)] : [] };
  });
}

/** Everything already linked to an expense, as a positive total. */
function repaidTotal_(tx, expenseId) {
  let total = 0;
  tx.rows.forEach(function (r) {
    if (String(r[TX.LINKED - 1]) === expenseId && r[TX.STATUS - 1] !== STATUS.HIDDEN && r[TX.SOURCE - 1] !== 'Pay Stub') {
      total += -(Number(r[TX.AMOUNT - 1]) || 0);
    }
  });
  return total;
}

function money_(n) {
  const s = '$' + Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return n < 0 ? '-' + s : s;
}
