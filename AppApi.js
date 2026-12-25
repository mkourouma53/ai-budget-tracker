/**
 * App API: lets the owner's phone app use the workbook.
 *
 * The web app has to be open to Anyone, so every call here proves who is
 * calling before anything on the sheet is read. The app signs in once with a
 * Google ID token, which is checked with Google, and gets a session token in
 * return. Only a hash of the session is stored, it expires, and it can be
 * ended from the app or from Finance > Setup > Phone App.
 *
 * Requests are plain text POSTs: { api: 1, action, session, ... }.
 * Answers are { ok: true, data, rev } or { ok: false, code, error }.
 */

const APP_PROP = { CLIENT_ID: 'APP_CLIENT_ID', OWNER: 'APP_OWNER_EMAIL', SESSIONS: 'APP_SESSIONS' };
const APP_SESSION_DAYS = 60;
const APP_MAX_SESSIONS = 5;
const APP_SIGN_INS_PER_HOUR = 20;     // checks with Google, so strangers cannot use up the daily request quota

/** Everything a signed-in app can ask for. */
const APP_ACTIONS = {
  year: function (body) { return appYear_(body.year); },
  month: function (body) { return appMonth_(body.month); },
  review: function (body) { return appReview_(body.show, body.month); },
  transactions: function () { return appTransactions_(); },
  item: function (body) { return appItem_(body.id); },
  categories: function () { return appCategories_(); },
  rules: function () { return appRules_(); },
  banks: function () { return appBanks_(); },
  log: function () { return appLog_(); },
  candidates: function (body) { return reviewCandidates_(String(body.id)); },
  groupOptions: function (body) { return reviewGroupOptions_(body.ids); },
  save: function (body) { return appSave_(body.changes); },
  settings: function () { return appSettings_(); },
  toolInfo: function () { return appToolInfo_(); },
  tool: function (body) { return appRunTool_(body); },
  job: function (body) { return appJob_(body.job); }
};

/** Called by doPost for requests that carry api: 1. */
function appApi_(body) {
  let out;
  try {
    out = appHandle_(body);
  } catch (err) {
    // Only messages written for the app go back. Anything else could name parts of the workbook.
    if (!err || !err.appCode) console.error(err && err.stack ? err.stack : err);
    out = err && err.appCode
      ? { ok: false, code: err.appCode, error: err.message }
      : { ok: false, code: 'FAILED', error: 'The workbook could not finish that. Try again in a moment.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function appHandle_(body) {
  const action = String(body.action || '');
  if (action === 'signIn') return { ok: true, data: appSignIn_(body.idToken) };
  if (Object.prototype.hasOwnProperty.call(APP_LINK, action)) return { ok: true, data: appLink_(action, body) };
  const hash = appCheckSession_(body.session);
  if (action === 'signOut') {
    appSaveSessions_(appSessions_().filter(function (s) { return s.hash !== hash; }));
    return { ok: true, data: null };
  }
  if (!Object.prototype.hasOwnProperty.call(APP_ACTIONS, action)) throw appError_('UNKNOWN', 'The app asked for something this workbook does not know.');
  const data = APP_ACTIONS[action](body);
  // The revision is a fingerprint of the answer, so it moves whenever anything
  // shown has changed, whatever changed it, and never needs to be kept up to date.
  const rev = appHash_(JSON.stringify(data)).slice(0, 16);
  return body.rev === rev ? { ok: true, same: true, rev: rev } : { ok: true, data: data, rev: rev };
}

function appError_(code, message) {
  const err = new Error(message);
  err.appCode = code;
  return err;
}

// ------------------------------------------------------------------ Sign in

/** Checks a Google ID token and starts a session. The token must be for this app and for the owner. */
function appSignIn_(idToken) {
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty(APP_PROP.CLIENT_ID);
  const owner = props.getProperty(APP_PROP.OWNER);
  if (!clientId || !owner) throw appError_('NOT_SET_UP', 'Choose Finance > Setup > Phone App in the spreadsheet first.');
  const denied = function () { return appError_('DENIED', 'This Google account cannot open the workbook.'); };

  // A first look without Google turns away anything that could never pass. It proves nothing by itself.
  const token = String(idToken || '');
  if (token.length > 4096 || !appClaimsFit_(appDecodeToken_(token), clientId, owner)) throw denied();

  const cache = CacheService.getScriptCache();
  const tries = Number(cache.get('APP_SIGN_INS') || 0);
  if (tries >= APP_SIGN_INS_PER_HOUR) throw appError_('BUSY', 'Too many sign ins. Try again in an hour.');
  cache.put('APP_SIGN_INS', String(tries + 1), 3600);

  // Google checks the signature and answers with the claims it vouches for.
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo', {
    method: 'post', payload: { id_token: token }, muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200 || !appClaimsFit_(JSON.parse(res.getContentText()), clientId, owner)) throw denied();

  const session = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const now = Date.now();
  const sessions = appSessions_();
  sessions.push({ hash: appHash_(session), expires: now + APP_SESSION_DAYS * 24 * 60 * 60 * 1000 });
  appSaveSessions_(sessions.slice(-APP_MAX_SESSIONS));
  log_('Phone App', 'Signed in');
  return { session: session };
}

/** The payload of a token, unverified, or null. */
function appDecodeToken_(token) {
  try {
    const part = token.split('.')[1];
    return JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(part)).getDataAsString());
  } catch (err) { return null; }
}

/** For this app, from Google, for the owner's verified address, and not expired. */
function appClaimsFit_(claims, clientId, owner) {
  return !!claims && claims.aud === clientId &&
    (claims.iss === 'https://accounts.google.com' || claims.iss === 'accounts.google.com') &&
    String(claims.email_verified) === 'true' &&
    String(claims.email || '').toLowerCase() === owner.toLowerCase() &&
    Number(claims.exp) * 1000 > Date.now();
}

/** Returns the session's hash, or refuses. */
function appCheckSession_(session) {
  const text = typeof session === 'string' ? session : '';
  const hash = /^[0-9a-f]{64}$/.test(text) ? appHash_(text) : '';
  if (!hash || !appSessions_().some(function (s) { return s.hash === hash; })) {
    throw appError_('SIGN_IN', 'Sign in to open the workbook.');
  }
  return hash;
}

/** Sessions that have not expired. */
function appSessions_() {
  let list = [];
  try { list = JSON.parse(PropertiesService.getScriptProperties().getProperty(APP_PROP.SESSIONS) || '[]'); } catch (err) { list = []; }
  return list.filter(function (s) { return s.expires > Date.now(); });
}

function appSaveSessions_(list) {
  PropertiesService.getScriptProperties().setProperty(APP_PROP.SESSIONS, JSON.stringify(list));
}

function appHash_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}

// -------------------------------------------------------------- Menu dialog

/** Finance > Setup > Phone App: who may sign in, and signing every phone out. */
function phoneApp() {
  runAction_('Phone App', function () {
    const ui = SpreadsheetApp.getUi();
    const props = PropertiesService.getScriptProperties();
    const ask = function (key, title, label, valid, problem) {
      const has = !!props.getProperty(key);
      const res = ui.prompt(title, label + '\n\n' + (has ? 'A value is already saved. Leave blank to keep it.' : 'Nothing saved yet.'), ui.ButtonSet.OK_CANCEL);
      if (res.getSelectedButton() !== ui.Button.OK) return false;
      const value = res.getResponseText().trim();
      if (value && !valid.test(value)) throw new Error(problem);
      if (value) props.setProperty(key, value);
      return true;
    };
    if (!ask(APP_PROP.CLIENT_ID, 'Phone App (1 of 2)', 'Google sign in client ID',
      /^[\w-]+\.apps\.googleusercontent\.com$/, 'The client ID should end in .apps.googleusercontent.com.')) return;
    if (!ask(APP_PROP.OWNER, 'Phone App (2 of 2)', 'The Google account that may sign in (email address)',
      /^[^\s@]+@[^\s@]+\.[^\s@]+$/, 'That does not look like an email address.')) return;
    const count = appSessions_().length;
    if (count && ui.alert('Phone App', 'Signed-in devices: ' + count + '. Sign all of them out?', ui.ButtonSet.YES_NO) === ui.Button.YES) {
      appSaveSessions_([]);
    }
    log_('Setup', 'Phone App settings checked');
    ui.alert('Phone App settings are saved.');
  });
}

// -------------------------------------------------------------------- Reads
//
// Tables go out as text, already worded and formatted, with a tone for each
// cell the sheet shades: 'good', 'bad', or 'over' for red text. Charts go out
// as the numbers behind them and the colors the sheet's charts use. The app
// draws; it never works out a figure.

function appTheme_() {
  const theme = readTheme_();
  return { colors: theme.colors, font: theme.font, titleFont: theme.titleFont, chart: theme.chart };
}

/** Good when `good` is true, bad when false, plain when null. */
function appTone_(good) { return good === null ? '' : (good ? 'good' : 'bad'); }

// Anything that is not a number is shown as the sheet has it: blank, or an error such as #REF!
function appMoney_(v) { return typeof v === 'number' ? money_(Math.round(v * 100) / 100 || 0) : String(v); }
function appPercent_(v, places) { return typeof v === 'number' ? (v * 100).toFixed(places) + '%' : String(v); }

const APP_FULL_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September',
  'October', 'November', 'December'];

/**
 * Year Overview. The year chosen on the sheet is read from the tab itself.
 * Any other year is added up from Transactions the way the tab's formulas do
 * it, so looking at another year on the phone never changes the sheet.
 */
function appYear_(wanted) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.YEAR);
  if (!sh) throw appError_('MISSING', 'The Year Overview tab is missing. Run Finance > Setup > Repair Workbook.');
  const grid = sh.getRange(1, 1, Math.max(sh.getLastRow(), YEAR.CAT_HEADER_ROW), YEAR.WIDTH).getValues();
  const onSheet = Number(grid[YEAR.TITLE_ROW - 1][YEAR.PICK_COL - 1]);
  const year = Number(wanted) > 1999 && Number(wanted) < 2101 ? Math.floor(Number(wanted)) : onSheet;
  const figures = year === onSheet ? appYearFromTab_(grid) : appYearFigures_(year);
  const thisYear = new Date().getFullYear();
  const years = [];
  for (let y = thisYear - 4; y <= thisYear + 1; y++) years.push(y);
  if (years.indexOf(year) < 0) years.push(year);

  const theme = appTheme_();
  const names = APP_FULL_MONTHS;
  const money = function (row) { return row.map(appMoney_); };
  const blank = function (n) { const out = []; for (let i = 0; i < n; i++) out.push(''); return out; };
  const S = figures.summary;
  const P = figures.spending;
  const T = figures.tax;
  const expenses = [];
  for (let i = 0; i < figures.categories.length && figures.categories[i].kind === 'cat'; i++) expenses.push(figures.categories[i]);

  return {
    year: year,
    years: years.sort(),
    note: String(grid[YEAR.NOTE_ROW - 1][0]),
    summary: {
      title: 'YEAR SUMMARY', headers: ['Month', 'Income', 'Taxes', 'Investments', 'Savings', 'Expenses', 'Amount Saved'], foot: 2,
      rows: S.map(function (r, i) { return [i < 12 ? names[i] : (i === 12 ? 'TOTAL' : 'AVERAGE')].concat(money(r)); }),
      tones: S.map(function (r) { return blank(6).concat(appTone_(r[5] ? r[5] > 0 : null)); })
    },
    spending: {
      title: 'MONTHLY SPENDING', headers: ['Month', 'Spent', 'Spending Change', '% Change'], foot: 2,
      rows: P.map(function (r, i) {
        return [i < 12 ? names[i] : (i === 12 ? 'TOTAL' : 'AVERAGE'), appMoney_(r[0]), appMoney_(r[1]), appPercent_(r[2], 1)];
      }),
      // Spending going up is the bad direction.
      tones: P.map(function (r, i) {
        const tone = function (v) { return i < 12 && typeof v === 'number' && v !== 0 ? appTone_(v < 0) : ''; };
        return ['', '', tone(r[1]), tone(r[2])];
      })
    },
    tax: {
      title: 'ESTIMATED TAX', headers: ['Month', 'Estimated Tax', 'Tax Paid'], foot: 2,
      rows: T.map(function (r, i) {
        return [i < 12 ? names[i] : (i === 12 ? 'TOTAL' : 'STILL TO SET ASIDE'), appMoney_(r[0]), appMoney_(r[1])];
      }),
      tones: T.map(function (r, i) { return ['', '', i === 13 ? appTone_(r[1] <= 0) : '']; })
    },
    categories: {
      title: 'CATEGORY BREAKDOWN', foot: 0,
      headers: ['Category'].concat(MONTH_NAMES, ['Total', 'Average', 'Budgeted']),
      kinds: figures.categories.map(function (r) { return r.kind; }),
      rows: figures.categories.map(function (r) { return [r.name].concat(r.kind === 'label' ? blank(15) : money(r.values)); }),
      // An expense's year total against what was budgeted for the year.
      tones: figures.categories.map(function (r, i) {
        const total = r.values[12];
        const budget = r.values[14];
        return i < expenses.length && budget > 0 && (total > budget || total > 0)
          ? blank(13).concat(appTone_(total <= budget), '', '') : blank(16);
      })
    },
    charts: {
      saved: {
        labels: MONTH_NAMES, colors: [theme.chart[3], theme.chart[1], theme.colors['Primary']],
        income: S.slice(0, 12).map(function (r) { return r[0]; }),
        expenses: S.slice(0, 12).map(function (r) { return r[4]; }),
        saved: S.slice(0, 12).map(function (r) { return r[5]; })
      },
      categories: {
        labels: expenses.map(function (r) { return r.name; }),
        colors: seriesColors_({ chart: theme.chart }, expenses.length),
        totals: expenses.map(function (r) { return r.values[12]; }),
        months: MONTH_NAMES,
        byMonth: expenses.map(function (r) { return r.values.slice(0, 12); })
      }
    },
    theme: theme
  };
}

/** The numbers on the Year Overview tab. summary, spending and tax hold 12 months, then the last two lines. */
function appYearFromTab_(grid) {
  const table = function (band, col, width) {
    return grid.slice(band + 1, band + 15).map(function (r) { return r.slice(col, col - 1 + width); });
  };
  const categories = [];
  grid.slice(YEAR.CAT_FIRST_ROW - 1).forEach(function (r) {
    if (r[0] === '') return;
    const values = r.slice(1, YEAR.WIDTH);
    const label = values.every(function (v) { return v === ''; });
    categories.push({ name: String(r[0]), kind: label ? 'label' : (/^Total /.test(r[0]) ? 'total' : 'cat'), values: values });
  });
  return {
    summary: table(YEAR.BAND_1, YEAR.SUMMARY_COL, YEAR.SUMMARY_WIDTH),
    spending: table(YEAR.BAND_2, YEAR.SPEND_COL, YEAR.SPEND_WIDTH),
    tax: table(YEAR.BAND_2, YEAR.TAX_COL, YEAR.TAX_WIDTH),
    categories: categories
  };
}

/** The same numbers for any year, following the formulas buildYearTab_ writes. */
function appYearFigures_(year) {
  const low = function (v) { return String(v).trim().toLowerCase(); };
  const cats = readCategories_();
  const rate = {};
  cats.forEach(function (k) {
    if (rate[low(k.name)] === undefined) rate[low(k.name)] = k.taxStatus === 'Before Tax' ? k.setAside / 100 : 0;
  });
  const zeros = function (n) { const out = []; for (let i = 0; i < n; i++) out.push(0); return out; };
  const months = function (n) { const out = []; for (let m = 0; m < 12; m++) out.push(zeros(n)); return out; };
  const byType = months(5);              // Income, Taxes, Investments, Savings, Expenses
  const TYPE_AT = { Income: 0, Taxes: 1, Investments: 2, Savings: 3, Expenses: 4 };
  const tax = months(2);
  const byCat = {};
  readTx_().rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || d.getFullYear() !== year || r[TX.STATUS - 1] !== STATUS.VISIBLE) return;
    const m = d.getMonth();
    const amount = Number(r[TX.AMOUNT - 1]) || 0;
    const type = TYPE_AT[r[TX.TYPE - 1]];
    if (type !== undefined) byType[m][type] += amount;
    tax[m][0] += amount * (rate[low(r[TX.CATEGORY - 1])] || 0);
    if (type === 1 && r[TX.SOURCE - 1] !== 'Pay Stub') tax[m][1] += amount;
    const name = low(r[TX.CATEGORY - 1]);
    (byCat[name] = byCat[name] || zeros(12))[m] += amount;
  });
  const cents = function (v) { return Math.round(v * 100) / 100; };
  const total = function (rows, i) { return cents(rows.reduce(function (t, r) { return t + (Number(r[i]) || 0); }, 0)); };
  const average = function (rows, i) {
    const some = rows.map(function (r) { return cents(r[i]); }).filter(function (v) { return v !== 0; });
    return some.length ? some.reduce(function (a, b) { return a + b; }, 0) / some.length : 0;
  };
  const foot = function (rows, fn) { return rows[0].map(function (_, i) { return fn(rows, i); }); };

  const summary = byType.map(function (r) { return r.map(cents).concat(cents(r[0] - r[1] - r[4])); });
  const spending = summary.map(function (r, m) {
    const before = m ? summary[m - 1][4] : 0;
    const none = !m || !r[4] || !before;
    return [r[4], none ? '' : cents(r[4] - before), none ? '' : (r[4] - before) / before];
  });
  const taxRows = tax.map(function (r) { return [r[0], cents(r[1])]; });
  const taxTotal = foot(taxRows, total);
  const active = Math.max(1, summary.filter(function (r) { return cents(r[0] + r[4]) !== 0; }).length);

  const budgeted = {};
  const saved = SpreadsheetApp.getActive().getSheetByName(TABS.BUDGETS);
  if (saved && saved.getLastRow() > 1) {
    saved.getRange(2, 1, saved.getLastRow() - 1, 3).getValues().forEach(function (r) {
      if (r[0] instanceof Date && r[0].getFullYear() === year) budgeted[low(r[1])] = (budgeted[low(r[1])] || 0) + (Number(r[2]) || 0);
    });
  }
  const categories = [];
  YEAR_SECTION_TYPES.forEach(function (type) {
    const list = cats.filter(function (k) { return k.type === type; });
    if (!list.length) return;
    if (type !== 'Expenses') categories.push({ name: type.toUpperCase(), kind: 'label', values: [] });
    const rows = list.map(function (k) {
      const line = (byCat[low(k.name)] || zeros(12)).map(cents);
      const sum = cents(line.reduce(function (a, b) { return a + b; }, 0));
      return { name: k.name, kind: 'cat', values: line.concat(sum, sum / active, budgeted[low(k.name)] || 0) };
    });
    const values = rows.map(function (r) { return r.values; });
    categories.push.apply(categories, rows);
    categories.push({
      name: 'Total ' + type, kind: 'total',
      values: values[0].map(function (_, i) { return values.reduce(function (t, r) { return t + r[i]; }, 0); })
    });
  });
  return {
    summary: summary.concat([foot(summary, total), foot(summary, average)]),
    spending: spending.concat([[total(spending, 0), '', ''], [average(spending, 0), '', '']]),
    tax: taxRows.concat([taxTotal, ['', taxTotal[0] - taxTotal[1]]]),
    categories: categories
  };
}

/** One month tab: cards, tables, charts and the transaction list. */
function appMonth_(wanted) {
  const ss = SpreadsheetApp.getActive();
  const tabs = monthTabs_(ss);
  if (!tabs.length) throw appError_('MISSING', 'There are no month tabs yet. Choose Finance > New Month in the spreadsheet.');
  const now = monthKey_(new Date());
  const find = function (key) { return tabs.filter(function (m) { return m.meta.month === key; })[0]; };
  const tab = find(String(wanted || '')) || find(now) || tabs[0];
  const L = LAYOUT;
  const meta = tab.meta;
  const B = L.LEFT_COL;
  const H = L.RIGHT_COL;
  const dailyTitle = meta.list.first - 2 + L.DAILY_CHART_ROWS + 1;
  const grid = tab.sh.getRange(1, 1, dailyTitle + 34, L.LAST_COL).getValues();
  const at = function (row, col) { return grid[row - 1][col - 1]; };
  const theme = appTheme_();
  const tz = ss.getSpreadsheetTimeZone();
  const day = function (format) { return function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, format) : ''; }; };
  const text = function (v) { return String(v); };
  const whole = function (v) { return appPercent_(v, 0); };
  const tenth = function (v) { return appPercent_(v, 1); };

  /** Reads a table by where its first row is. `spans` says how many sheet columns each column covers. */
  const table = function (title, first, count, col, spans, formats, tone) {
    const cols = [];
    let c = col;
    spans.forEach(function (s) { cols.push(c); c += s; });
    const out = { title: title, headers: cols.map(function (x) { return text(at(first - 1, x)); }), foot: 1, rows: [], tones: [] };
    for (let r = first; r <= first + count; r++) {
      const values = cols.map(function (x) { return at(r, x); });
      if (r < first + count && values[0] === '') continue;
      out.rows.push(values.map(function (v, i) { return formats[i](v); }));
      out.tones.push(values.map(function (v, i) { return tone ? tone(i, v) : ''; }));
    }
    return out;
  };
  const place = {};
  (meta.tables || []).forEach(function (t) { place[t.type] = t; });
  const m = appMoney_;
  const remaining = function (i, v) { return i === 3 && typeof v === 'number' ? appTone_(v >= 0) : ''; };
  const small = function (type) {
    return table(type.toUpperCase(), place[type].first, Math.max(1, place[type].count), H, L.SPANS_SMALL_RIGHT, [text, m, m, m], remaining);
  };
  // What is typed in the budget cells, for changing it on the phone.
  const budgets = {};
  (meta.tables || []).forEach(function (t) {
    for (let i = 0; i < t.count; i++) {
      const name = String(at(t.first + i, t.nameCol)).trim();
      if (name) budgets[name] = Number(at(t.first + i, t.inputCol)) || 0;
    }
  });
  const nExp = Math.max(1, place.Expenses.count);
  const expenses = table('EXPENSES', place.Expenses.first, nExp, H, [2, 1, 1, 2, 1], [text, m, m, m, whole], function (i, v) {
    return i === 4 ? (typeof v === 'number' && v > 1 ? 'over' : '') : remaining(i, v);
  });
  expenses.headers[4] = 'Used';

  const lines = function (first, count, col) {
    const out = [];
    for (let i = 0; i < count; i++) out.push(at(first + i, col));
    return out;
  };
  const num = function (v) { return typeof v === 'number' ? v : 0; };
  const alloc = L.BODY_ROW + 2;
  const daily = dailyTitle + 2;
  const days = lines(daily, 31, H).filter(function (v) { return v instanceof Date; }).length;
  const change = lines(daily, days, H + 6).map(num);

  // The list, in the order the tab has it.
  const tx = readTx_();
  const categories = readCategories_();
  const typeOf = {};
  categories.forEach(function (k) { typeOf[k.name] = k.type; });
  const itemOf = reviewItemMaker_(tx, typeOf);
  const list = monthListRows_(tx, meta.month, typeOf).map(function (line) {
    const item = itemOf(line.row);
    item.depth = line.depth;
    item.isGroup = isGroupRow_(line.row);
    item.manual = line.row[TX.SOURCE - 1] === 'Manual';
    item.amount = num(line.amount);
    item.print = appPrint_(line.row);
    if (item.isGroup) { item.iso = ymd_(line.date); item.date = Utilities.formatDate(line.date, tz, 'EEE, MMM d, yyyy'); }
    return item;
  });

  return {
    month: meta.month,
    label: APP_FULL_MONTHS[tab.date.getMonth()] + ' ' + tab.date.getFullYear(),
    months: tabs.map(function (t) { return { key: t.meta.month, label: monthLabel_(t.date) }; }).reverse(),
    cards: L.KPI.map(function (card) {
      const v = at(L.KPI_VALUE_ROW, card.col);
      return { label: card.label, value: m(v), tone: card.signed ? appTone_(num(v) >= 0) : '' };
    }),
    tables: {
      allocation: table('INCOME ALLOCATION', alloc, 4, H, L.SPANS_RIGHT, [text, m, tenth, m, tenth]),
      income: table('INCOME', place.Income.first, Math.max(1, place.Income.count), B, L.SPANS_LEFT, [text, day('M/d'), m, m]),
      taxes: table('TAXES', place.Taxes.first, place.Taxes.count + 1, B, L.SPANS_TAXES, [text, m, m]),
      investments: small('Investments'),
      savings: small('Savings'),
      expenses: expenses,
      daily: table('DAILY FUNDS', daily, 31, H, L.SPANS_DAILY,
        [function (v) { return v instanceof Date ? day('EEE M/d')(v) : text(v); }, m, m, m, m, m, m],
        function (i, v) { return i === 6 && typeof v === 'number' && v !== 0 ? appTone_(v > 0) : ''; })
    },
    charts: {
      allocation: {
        labels: lines(alloc, 4, H), colors: theme.chart.slice(0, 4),
        budget: lines(alloc, 4, H + 2).map(num), actual: lines(alloc, 4, H + 4).map(num)
      },
      left: { spent: num(at(L.RING_ROW + 1, L.HELPER_COL + 1)), left: num(at(L.RING_ROW + 2, L.HELPER_COL + 1)) },
      expenses: {
        labels: lines(place.Expenses.first, place.Expenses.count, H),
        colors: seriesColors_({ chart: theme.chart }, place.Expenses.count),
        budget: lines(place.Expenses.first, place.Expenses.count, H + 2).map(num),
        spent: lines(place.Expenses.first, place.Expenses.count, H + 3).map(num)
      },
      daily: { labels: change.map(function (_, i) { return String(i + 1); }), change: change }
    },
    list: list,
    budgets: budgets,
    pick: appPick_(categories),
    theme: theme
  };
}

/** What the category pickers offer. */
function appPick_(categories) {
  const active = categories.filter(function (k) { return k.active; });
  return {
    categories: active.map(function (k) { return k.name; }),
    income: active.filter(function (k) { return k.type === 'Income'; }).map(function (k) { return k.name; }),
    transfer: TRANSFER_CATEGORY
  };
}

/** The review queue the sidebar shows, for one month ("2026-12") or, without one, for every month. */
function appReview_(show, month) {
  const which = show === 'reviewed' || show === 'transactions' ? show : '';
  const queue = reviewGetQueue_(/^\d{4}-\d{2}$/.test(String(month || '')) ? month : null, which);
  const byId = txById_(readTx_());
  queue.items.forEach(function (item) { item.print = appPrint_(byId[item.id]); });
  return { items: queue.items, pick: { categories: queue.categories, income: queue.income, transfer: queue.transfer }, theme: appTheme_() };
}

// -------------------------------------------------------------------- Saves

/** A short fingerprint of what the phone shows of a row, to notice that the sheet has moved on. */
function appPrint_(r) {
  const d = r[TX.DATE - 1];
  const text = [d instanceof Date ? ymd_(d) : '', r[TX.DESC - 1], r[TX.AMOUNT - 1], r[TX.CATEGORY - 1], r[TX.STATUS - 1], r[TX.LINKED - 1]].join('\n');
  let h = 5381;
  for (let i = 0; i < text.length; i++) h = ((h * 33) ^ text.charCodeAt(i)) >>> 0;
  return h.toString(36) + text.length.toString(36);
}

function appPrints_() {
  const out = {};
  readTx_().rows.forEach(function (r) { out[String(r[TX.ID - 1])] = appPrint_(r); });
  return out;
}

/** The changes the phone can make. Each runs the function the sidebar or the month list runs. */
const APP_CHANGES = {
  approve: function (c) { return reviewApproveAll_(c.ids); },
  hide: function (c) { return reviewAct_({ id: c.id, type: 'hide' }); },
  category: function (c) {
    return reviewAct_({ id: c.id, type: 'category', category: c.category, always: c.scope !== 'none', account: c.scope === 'account' });
  },
  date: function (c) { return reviewSetDate_(c.id, c.iso); },
  link: function (c) { return reviewLink_({ expenseId: c.expenseId, repaymentIds: c.repaymentIds, replace: c.replace === true }); },
  unlink: function (c) { return reviewUnlink_(c.id); },
  group: function (c) { return reviewGroupSave_(c); },
  ungroup: function (c) { return reviewGroupDelete_(c.groupId); },
  edit: function (c) { return appEdit_(c); },
  add: function (c) { return appAdd_(c); },
  show: function (c) { return appShow_(c); },
  budget: function (c) { return appBudget_(c); },
  setCategory: function (c) { return appCategory_(c); },
  removeCategory: function (c) { return appCategoryRemove_(c); },
  addCategory: function (c) { return appCategoryAdd_(c); },
  orderCategories: function (c) { return appCategoryOrder_(c); },
  rule: function (c) { return appRule_(c); },
  deleteRule: function (c) { return appRuleDelete_(c); },
  option: function (c) { return appOption_(c); }
};

/**
 * Saves changes from the phone, in the order they were made, in one go. A
 * change to a row the sheet has changed since the phone read it is not made:
 * the sheet wins, and the phone is told. A change sent twice, because the
 * answer never arrived, is made once.
 * @param {Array<{key:string, type:string, seen:Object<string,string>}>} changes
 *   key is made up by the phone, seen is each row's fingerprint when the change was made
 * @return {{results:Array, moved:Object}} moved: row id -> [fingerprint before, fingerprint now]
 */
function appSave_(changes) {
  const list = Array.isArray(changes) ? changes.slice(0, 100) : [];
  let out;
  try { out = withLock_(function () { return appSaveAll_(list); }); }
  catch (err) {
    if (/busy/.test(String(err && err.message))) throw appError_('BUSY', 'The workbook is busy. Trying again shortly.');
    throw err;
  }
  return out;
}

function appSaveAll_(list) {
  const cache = CacheService.getScriptCache();
  const before = appPrints_();
  const months = {};
  let made = 0;
  const results = [];
  let approving = [];                  // approvals in a row are written together
  const make = function (c, places) {
    try {
      const r = APP_CHANGES[c.type](c) || {};
      (r.months || []).forEach(function (k) { months[k] = true; });
      places.forEach(function (i) {
        results[i] = { key: list[i].key, ok: true, note: r.note || '' };
        cache.put('APP_DONE_' + list[i].key, JSON.stringify(results[i]), 21600);
      });
      made += places.length;
    } catch (err) {
      if (!err || !err.appConflict) console.error(err && err.stack ? err.stack : err);
      places.forEach(function (i) { results[i] = { key: list[i].key, ok: false, conflict: !!(err && err.appConflict), error: String(err && err.message ? err.message : err) }; });
    }
  };
  const approveWaiting = function () {
    if (!approving.length) return;
    const places = approving;
    approving = [];
    make({ type: 'approve', ids: [].concat.apply([], places.map(function (i) { return list[i].ids || []; })) }, places);
  };
  list.forEach(function (c, i) {
    const key = String(c && c.key || '');
    if (!/^[0-9a-f]{16,40}$/.test(key) || !Object.prototype.hasOwnProperty.call(APP_CHANGES, c.type)) {
      results[i] = { key: key, ok: false, error: 'The app sent a change this workbook does not know.' };
      return;
    }
    const done = cache.get('APP_DONE_' + key);
    if (done) { results[i] = JSON.parse(done); return; }
    const seen = c.seen || {};
    const gone = Object.keys(seen).some(function (id) { return !before[id]; });
    if (gone || Object.keys(seen).some(function (id) { return before[id] !== seen[id]; })) {
      results[i] = { key: key, ok: false, conflict: true, error: gone
        ? 'That transaction is no longer in the sheet.'
        : 'That transaction changed in the sheet, so the sheet\'s version was kept.' };
      return;
    }
    if (c.type === 'approve') { approving.push(i); return; }
    approveWaiting();
    make(c, [i]);
  });
  approveWaiting();
  const moved = {};
  if (made) {
    // The totals follow by themselves. Only the month lists are written, once for everything.
    try { if (Object.keys(months).length) refreshMonthLists_(months, null); }
    catch (err) { log_('Error', 'Phone App: month lists: ' + (err && err.message ? err.message : err)); }
    const after = appPrints_();
    Object.keys(after).forEach(function (id) { if (before[id] && before[id] !== after[id]) moved[id] = [before[id], after[id]]; });
    log_('Phone App', made + (made === 1 ? ' change' : ' changes') + ' saved');
  }
  return { results: results, moved: moved };
}

/** Name, amount and Hide, as typed on a month list. Also the category of a group's own row. */
function appEdit_(c) {
  const tx = readTx_();
  const byId = txById_(tx);
  const row = byId[String(c.id)];
  if (!row) throw new Error('That transaction is no longer on the Transactions tab.');
  const months = {};
  const d = row[TX.DATE - 1];
  if (d instanceof Date) months[monthKey_(d)] = true;
  // A group can hold rows from other months, whose lists show its name and category too.
  if (isGroupRow_(row)) groupRows_(tx, String(c.id)).forEach(function (r) {
    if (r[TX.DATE - 1] instanceof Date) months[monthKey_(r[TX.DATE - 1])] = true;
  });
  const done = { changed: 0, reverted: 0, hidden: 0, groupKept: 0, recategorized: [] };
  const typeOf = categoryTypes_();
  if (c.category && !(isGroupRow_(row) && typeOf[c.category])) throw new Error('That category cannot be set here.');
  applyRowEdit_({ tx: tx, byId: byId, typeOf: typeOf, months: months, done: done }, row, {
    date: d,
    desc: typeof c.desc === 'string' ? c.desc.trim() : '',
    category: c.category ? String(c.category) : '',
    amount: typeof c.amount === 'number' && isFinite(c.amount) ? c.amount : row[TX.AMOUNT - 1],
    hide: c.hide === true
  });
  if (done.reverted) throw new Error('Amounts come from the bank. Only rows added by hand can change them.');
  // Members follow their group first, so a repayment linked to a member follows in the same write.
  if (isGroupRow_(row)) syncLinkedCategories_(tx);
  if (done.changed) writeTx_(tx);
  Object.keys(tx.touched || {}).forEach(function (k) { months[k] = true; });
  return { note: '', months: Object.keys(months) };
}

/** A transaction typed on the phone. */
function appAdd_(c) {
  const date = isoToDate_(c.iso);
  const desc = String(c.desc || '').trim();
  const category = String(c.category || '').trim();
  if (!date || !desc || typeof c.amount !== 'number' || !isFinite(c.amount)) throw new Error('A transaction needs a date, a description and an amount.');
  if (category && !categoryTypes_()[category]) throw new Error('That category is not on Settings.');
  const tx = readTx_();
  const id = 'man-' + String(c.key).slice(0, 16);
  if (!txById_(tx)[id]) {
    tx.rows.push(manualRow_(readRules_(), { id: id, date: date, desc: desc, category: category, amount: c.amount, hide: false }));
    writeTx_(tx);
  }
  return { note: 'Added ' + desc + '.', months: [monthKey_(date)] };
}
