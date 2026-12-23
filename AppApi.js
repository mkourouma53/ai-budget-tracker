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
  year: function () { return appYear_(); }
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

/** Year Overview exactly as the sheet shows it. The app never works out a figure itself. */
function appYear_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.YEAR);
  if (!sh) throw appError_('MISSING', 'The Year Overview tab is missing. Run Finance > Setup > Repair Workbook.');
  const shown = sh.getRange(1, 1, Math.max(sh.getLastRow(), YEAR.CAT_HEADER_ROW), YEAR.WIDTH).getDisplayValues();
  const table = function (band, col, width) {
    const part = shown.slice(band - 1, band - 1 + YEAR.TABLE_ROWS).map(function (r) { return r.slice(col - 1, col - 1 + width); });
    return { title: part[0][0], headers: part[1], rows: part.slice(2) };
  };
  const theme = readTheme_();
  return {
    year: shown[YEAR.TITLE_ROW - 1][YEAR.PICK_COL - 1],
    note: shown[YEAR.NOTE_ROW - 1][0],
    summary: table(YEAR.BAND_1, YEAR.SUMMARY_COL, YEAR.SUMMARY_WIDTH),
    spending: table(YEAR.BAND_2, YEAR.SPEND_COL, YEAR.SPEND_WIDTH),
    tax: table(YEAR.BAND_2, YEAR.TAX_COL, YEAR.TAX_WIDTH),
    categories: {
      title: shown[YEAR.CAT_TITLE_ROW - 1][0],
      headers: shown[YEAR.CAT_HEADER_ROW - 1],
      rows: shown.slice(YEAR.CAT_FIRST_ROW - 1).filter(function (r) { return r[0] !== ''; })
    },
    theme: { colors: theme.colors, font: theme.font, titleFont: theme.titleFont }
  };
}
