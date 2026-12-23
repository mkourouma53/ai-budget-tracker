/**
 * Transaction groups: a trip, a move, an event. A group is one header row on
 * Transactions (Source "Group", amount 0, so totals are never counted twice)
 * and its members are ordinary transactions linked to it through Linked To.
 * Every member takes the group's category. A repayment or refund can be
 * linked to one member or to the group as a whole. A group is not a rule:
 * it only ever holds the transactions put in it.
 */

const GROUP_SOURCE = 'Group';

function isGroupRow_(r) {
  return !!r && r[TX.SOURCE - 1] === GROUP_SOURCE;
}

/** The group a row belongs to as a member, or null. Repayments linked to the group (money in) are not members. */
function groupOf_(byId, r) {
  const parent = byId[String(r[TX.LINKED - 1])];
  return isGroupRow_(parent) && Number(r[TX.AMOUNT - 1]) >= 0 && !isGroupRow_(r) ? parent : null;
}

/**
 * Everything under a group: its members, repayments linked to the group, and
 * repayments linked to a member. Hidden rows and pay stub lines are left out.
 * @param {string=} month only rows dated in this month, "2026-12"
 */
function groupRows_(tx, groupId, month) {
  const members = {};
  tx.rows.forEach(function (r) {
    if (String(r[TX.LINKED - 1]) === groupId && Number(r[TX.AMOUNT - 1]) >= 0) members[String(r[TX.ID - 1])] = true;
  });
  return tx.rows.filter(function (r) {
    if (r[TX.STATUS - 1] === STATUS.HIDDEN || r[TX.SOURCE - 1] === 'Pay Stub' || isGroupRow_(r)) return false;
    const link = String(r[TX.LINKED - 1]);
    if (link !== groupId && !members[link]) return false;
    const d = r[TX.DATE - 1];
    return !month || (d instanceof Date && monthKey_(d) === month);
  });
}

/** The owner's share of a group: members less everything repaid. */
function groupNet_(tx, groupId, month) {
  return groupRows_(tx, groupId, month).reduce(function (t, r) { return t + (Number(r[TX.AMOUNT - 1]) || 0); }, 0);
}

/** Before every write: a group is dated by its first member, and a group left with nothing in it is removed. */
function tidyGroups_(tx) {
  const groups = tx.rows.filter(isGroupRow_);
  if (!groups.length) return;
  const drop = [];
  groups.forEach(function (g) {
    const id = String(g[TX.ID - 1]);
    const linked = tx.rows.filter(function (r) { return String(r[TX.LINKED - 1]) === id; });
    if (!linked.length) { drop.push(g); return; }
    let first = null;
    linked.forEach(function (r) {
      const d = r[TX.DATE - 1];
      if (d instanceof Date && (!first || d < first)) first = d;
    });
    if (first) g[TX.DATE - 1] = first;
    g[TX.AMOUNT - 1] = 0;
    g[TX.NOTES - 1] = 'Group of ' + linked.filter(function (r) { return Number(r[TX.AMOUNT - 1]) >= 0; }).length;
  });
  if (drop.length) tx.rows = tx.rows.filter(function (r) { return drop.indexOf(r) < 0; });
}

// --------------------------------------------------------------- Review side

/**
 * What the group editor needs: the group a single transaction is in, every
 * group there is, and transactions that could join, nearest in time first.
 * Ticked spending comes first, transfers included, since it was picked on
 * purpose. Ticked money in is returned apart: it goes under the group as a
 * repayment. Income cannot join a group.
 * @param {string|string[]} picked one id from a card, or the ids ticked in the list
 */
function reviewGroupOptions(picked) {
  requireEditor_();
  return reviewGroupOptions_(picked);
}

function reviewGroupOptions_(picked) {
  const tx = readTx_();
  const byId = txById_(tx);
  const ids = [].concat(picked).map(String).filter(function (id) { return byId[id]; });
  const isPicked = {};
  ids.forEach(function (id) { isPicked[id] = true; });
  const row = byId[ids[0]];
  if (!row) throw new Error('That transaction is no longer on the Transactions tab.');
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const typeOf = categoryTypes_();
  const current = ids.length === 1 ? groupOf_(byId, row) : null;
  const fmt = function (d) { return d instanceof Date ? Utilities.formatDate(d, tz, 'MMM d, yyyy') : ''; };

  const groups = tx.rows.filter(isGroupRow_).map(function (g) {
    const gid = String(g[TX.ID - 1]);
    return {
      id: gid, name: String(g[TX.DESC - 1]), category: String(g[TX.CATEGORY - 1]), date: fmt(g[TX.DATE - 1]),
      time: g[TX.DATE - 1] instanceof Date ? g[TX.DATE - 1].getTime() : 0,
      total: groupNet_(tx, gid),
      members: tx.rows.filter(function (r) { return groupOf_(byId, r) === g; }).map(function (r) { return String(r[TX.ID - 1]); })
    };
  }).sort(function (a, b) { return b.time - a.time; });

  // Spending that can join: not money in, not a transfer, not already repaying something.
  const when = row[TX.DATE - 1].getTime();
  const DAY = 24 * 60 * 60 * 1000;
  const candidates = [];
  const payments = [];
  let left = 0;            // ticked, but cannot join
  tx.rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || isGroupRow_(r) || r[TX.STATUS - 1] === STATUS.HIDDEN) return;
    const type = typeOf[r[TX.CATEGORY - 1]];
    const mine = isPicked[String(r[TX.ID - 1])] === true;
    const link = byId[String(r[TX.LINKED - 1])];
    if (type === 'Income' || (link && !isGroupRow_(link))) { if (mine) left++; return; }
    if (Number(r[TX.AMOUNT - 1]) < 0) {
      // Money in whose category is not on Settings (an unsorted paycheck, say) may be income, so it stays out.
      if (mine && type) payments.push({ id: String(r[TX.ID - 1]), amount: -Number(r[TX.AMOUNT - 1]) });
      else if (mine) left++;
      return;
    }
    if (!mine && (type === 'Transfer' || r[TX.CATEGORY - 1] === REPAYMENT_CATEGORY)) return;
    const g = groupOf_(byId, r);
    candidates.push({
      id: String(r[TX.ID - 1]), date: fmt(d), desc: String(r[TX.DESC - 1]), amount: Number(r[TX.AMOUNT - 1]) || 0,
      category: String(r[TX.CATEGORY - 1]), account: String(r[TX.ACCOUNT - 1]),
      group: g ? String(g[TX.ID - 1]) : '', groupName: g ? String(g[TX.DESC - 1]) : '',
      away: Math.abs(Math.round((d.getTime() - when) / DAY)),
      picked: mine, transfer: type === 'Transfer'
    });
  });
  candidates.sort(function (a, b) { return (b.picked - a.picked) || (a.away - b.away); });

  const categories = readCategories_().filter(function (k) {
    return k.active && k.type !== 'Transfer' && k.type !== 'Income';
  }).map(function (k) { return k.name; });
  return {
    current: current ? String(current[TX.ID - 1]) : '',
    groups: groups,
    candidates: candidates.slice(0, Math.max(600, ids.length)),
    payments: payments,
    left: left,
    categories: categories,
    suggestion: String(row[TX.CATEGORY - 1])
  };
}

/**
 * Creates or updates a group. The ids picked are the whole membership:
 * anything in the group before and not picked now leaves it, keeping the
 * category it has.
 * paymentIds are repayments or refunds to put under the group as a whole;
 * leaving them out changes nothing about the ones already there.
 * @param {{groupId:string, name:string, category:string, ids:string[], paymentIds:string[]}} a
 */
function reviewGroupSave(a) {
  requireEditor_();
  return reviewGroupSave_(a);
}

function reviewGroupSave_(a) {
  return withLock_(function () {
    const name = String(a.name || '').trim();
    const category = String(a.category || '').trim();
    if (!name) throw new Error('Give the group a name.');
    const typeOf = categoryTypes_();
    if (!typeOf[category]) throw new Error('Pick a category for the group.');
    const ids = (a.ids || []).map(String);
    if (!ids.length) throw new Error('Pick at least one transaction for the group.');

    const tx = readTx_();
    const byId = txById_(tx);
    const months = {};
    const mark = function (r) { const d = r[TX.DATE - 1]; if (d instanceof Date) months[monthKey_(d)] = true; };
    let group = a.groupId ? byId[String(a.groupId)] : null;
    if (a.groupId && !isGroupRow_(group)) throw new Error('That group is no longer on the Transactions tab.');
    if (!group) {
      group = newTxRow_({
        ID: 'grp-' + Utilities.getUuid().replace(/-/g, '').slice(0, 16), DATE: byId[ids[0]] ? byId[ids[0]][TX.DATE - 1] : new Date(),
        DESC: name, AMOUNT: 0, CATEGORY: category, SOURCE: GROUP_SOURCE, CAT_SOURCE: 'Edited',
        REVIEWED: true, ACCOUNT: '', PENDING: 'No', MKEY: ' '
      });
      tx.rows.push(group);
      byId[String(group[TX.ID - 1])] = group;
    }
    const gid = String(group[TX.ID - 1]);
    group[TX.DESC - 1] = name;
    group[TX.CATEGORY - 1] = category;

    const keep = {};
    ids.forEach(function (id) { keep[id] = true; });
    let left = 0;
    tx.rows.forEach(function (r) {
      if (groupOf_(byId, r) !== group || keep[String(r[TX.ID - 1])]) return;
      r[TX.LINKED - 1] = '';
      left++;
      mark(r);
    });
    let added = 0;
    ids.forEach(function (id) {
      const r = byId[id];
      if (!r || isGroupRow_(r) || Number(r[TX.AMOUNT - 1]) < 0) return;
      const link = byId[String(r[TX.LINKED - 1])];
      if (link && !isGroupRow_(link)) return;          // a repayment stays with what it repays
      if (String(r[TX.LINKED - 1]) !== gid) added++;
      r[TX.LINKED - 1] = gid;
      setCategory_(r, category, typeOf);
      r[TX.CAT_SOURCE - 1] = 'Edited';
      r[TX.REVIEWED - 1] = true;
      mark(r);
    });
    let paid = 0;
    (a.paymentIds || []).forEach(function (id) {
      const r = byId[String(id)];
      if (!r || isGroupRow_(r) || !(Number(r[TX.AMOUNT - 1]) < 0)) return;
      const link = byId[String(r[TX.LINKED - 1])];
      if (link && !isGroupRow_(link)) return;
      r[TX.LINKED - 1] = gid;
      setCategory_(r, category, typeOf);
      r[TX.CAT_SOURCE - 1] = 'Edited';
      r[TX.REVIEWED - 1] = true;
      paid++;
      mark(r);
    });
    writeTx_(tx);
    Object.keys(tx.touched || {}).forEach(function (k) { months[k] = true; });
    return {
      note: name + ': ' + ids.length + (ids.length === 1 ? ' transaction' : ' transactions') + ' in ' + category +
        (paid ? ', ' + paid + (paid === 1 ? ' payment' : ' payments') + ' linked to the group' : '') + ', your share ' + money_(groupNet_(tx, gid)) + '.' + (left ? ' ' + left + ' left the group and kept their category.' : ''),
      months: Object.keys(months),
      groupId: gid,
      name: name,
      category: category,
      added: added
    };
  });
}

/** Removes a group. Its transactions stay, with their category. Repayments linked to the group go back to Repayment, unreviewed. */
function reviewGroupDelete(groupId) {
  requireEditor_();
  return reviewGroupDelete_(groupId);
}

function reviewGroupDelete_(groupId) {
  return withLock_(function () {
    const tx = readTx_();
    const byId = txById_(tx);
    const group = byId[String(groupId)];
    if (!isGroupRow_(group)) throw new Error('That group is no longer on the Transactions tab.');
    const typeOf = categoryTypes_();
    const months = {};
    let freed = 0;
    let back = 0;
    tx.rows.forEach(function (r) {
      if (String(r[TX.LINKED - 1]) !== String(groupId)) return;
      const d = r[TX.DATE - 1];
      if (d instanceof Date) months[monthKey_(d)] = true;
      r[TX.LINKED - 1] = '';
      if (Number(r[TX.AMOUNT - 1]) < 0) {
        setCategory_(r, REPAYMENT_CATEGORY, typeOf);
        r[TX.CAT_SOURCE - 1] = 'Default';
        r[TX.REVIEWED - 1] = false;
        back++;
      } else freed++;
    });
    tx.rows = tx.rows.filter(function (r) { return r !== group; });
    writeTx_(tx);
    return {
      note: 'Group "' + group[TX.DESC - 1] + '" removed. ' + freed + ' transactions kept their category.' +
        (back ? ' ' + back + ' repayments are waiting in Repayment again.' : ''),
      months: Object.keys(months)
    };
  });
}
