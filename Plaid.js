/**
 * Plaid: the request helper, connected bank storage, link tokens and the
 * bank menus. Keys and access tokens live in Script Properties only and are
 * never written to a cell, a log line or an alert.
 */

const ITEM_PREFIX = 'ITEM_';
const LINK_CODE_PROP = 'LINK_CODE';
const LINK_CODE_MINUTES = 10;

function plaidConfig_() {
  const props = PropertiesService.getScriptProperties();
  const clientId = props.getProperty(PROP.PLAID_CLIENT_ID);
  const secret = props.getProperty(PROP.PLAID_SECRET);
  if (!clientId || !secret) {
    throw new Error('Plaid keys are not set yet. Choose Finance > Setup > API Keys.');
  }
  return { clientId: clientId, secret: secret, env: props.getProperty(PROP.PLAID_ENV) || 'production' };
}

function webAppUrl_() {
  const url = PropertiesService.getScriptProperties().getProperty(PROP.WEBAPP_URL);
  if (!url) {
    throw new Error('The web app URL is not set yet. Deploy the web app from the script editor, then paste its URL in Finance > Setup > API Keys.');
  }
  return url;
}

/**
 * The single way to call Plaid. Adds credentials, parses the reply, and on
 * failure throws an Error carrying Plaid's error code as `plaidCode`.
 */
function plaidPost_(path, body) {
  const cfg = plaidConfig_();
  const payload = { client_id: cfg.clientId, secret: cfg.secret };
  Object.keys(body || {}).forEach(function (k) { payload[k] = body[k]; });
  const res = UrlFetchApp.fetch('https://' + cfg.env + '.plaid.com' + path, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  let data = {};
  try { data = JSON.parse(res.getContentText()); } catch (err) { /* not JSON: handled below */ }
  if (res.getResponseCode() >= 400 || data.error_code) {
    const e = new Error(data.error_message || ('Plaid returned HTTP ' + res.getResponseCode()));
    e.plaidCode = data.error_code || 'HTTP_' + res.getResponseCode();
    throw e;
  }
  return data;
}

// ------------------------------------------------------------ Bank storage
// One Script Property per connected bank, keyed by Plaid item_id.
// { accessToken, name, institutionId, cursor, connectedAt, historyDone, replacing, error, lastSync }

function listItems_() {
  const all = PropertiesService.getScriptProperties().getProperties();
  const out = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf(ITEM_PREFIX) !== 0) return;
    try {
      const item = JSON.parse(all[k]);
      item.id = k.slice(ITEM_PREFIX.length);
      out.push(item);
    } catch (err) { /* skip anything unreadable */ }
  });
  return out.sort(function (a, b) { return String(a.name).localeCompare(String(b.name)); });
}

function getItem_(itemId) {
  const raw = PropertiesService.getScriptProperties().getProperty(ITEM_PREFIX + itemId);
  if (!raw) return null;
  const item = JSON.parse(raw);
  item.id = itemId;
  return item;
}

function saveItem_(item) {
  const copy = {};
  Object.keys(item).forEach(function (k) { if (k !== 'id') copy[k] = item[k]; });
  PropertiesService.getScriptProperties().setProperty(ITEM_PREFIX + item.id, JSON.stringify(copy));
}

function deleteItem_(itemId) {
  PropertiesService.getScriptProperties().deleteProperty(ITEM_PREFIX + itemId);
}

// ------------------------------------------------------------- Link tokens

/**
 * @param {string|null} itemId set to open Link in update mode for that bank
 * @param {string=} page where a bank's own sign in returns to, when Link runs on the phone app's page
 */
function createLinkToken_(itemId, page) {
  const props = PropertiesService.getScriptProperties();
  const body = {
    client_name: 'Budget Tracker',
    language: 'en',
    country_codes: ['US'],
    user: { client_user_id: props.getProperty(PROP.CLIENT_USER_ID) },
    webhook: webAppUrl_()
  };
  if (itemId) {
    const item = getItem_(itemId);
    if (!item) throw new Error('That bank is no longer connected.');
    body.access_token = item.accessToken;
  } else {
    body.products = ['transactions'];
    body.transactions = { days_requested: Math.min(730, Math.max(1, Number(readOptions_()['History Days']) || 730)) };
  }
  // Only needed if a bank's OAuth window is blocked; it must also be registered in the Plaid dashboard.
  const redirect = page || props.getProperty('PLAID_REDIRECT_URI');
  if (redirect) body.redirect_uri = redirect;
  return plaidPost_('/link/token/create', body).link_token;
}

/** A one time code that lets the web app page open Link. Expires in ten minutes. */
function newLinkCode_(itemId, page) {
  const code = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty(LINK_CODE_PROP, JSON.stringify({
    code: code,
    expires: Date.now() + LINK_CODE_MINUTES * 60 * 1000,
    itemId: itemId || null,
    page: page || ''
  }));
  return code;
}

/** The stored code record if `code` is valid and unused, otherwise null. */
function checkLinkCode_(code) {
  const raw = PropertiesService.getScriptProperties().getProperty(LINK_CODE_PROP);
  if (!raw || !code) return null;
  let rec;
  try { rec = JSON.parse(raw); } catch (err) { return null; }
  if (!rec || rec.code !== String(code) || Date.now() > rec.expires) return null;
  return rec;
}

function useLinkCode_() {
  PropertiesService.getScriptProperties().deleteProperty(LINK_CODE_PROP);
}

// -------------------------------------------------------------------- Menus

function connectBank() {
  runAction_('Connect Bank', function () {
    plaidConfig_();
    showLinkDialog_(null, 'Connect Bank');
  });
}

function fixConnection() {
  runAction_('Fix Connection', function () {
    plaidConfig_();
    const item = pickBank_('Fix Connection', 'Which bank needs its sign in repaired?');
    if (!item) return;
    showLinkDialog_(item.id, 'Fix ' + item.name);
  });
}

/**
 * Plaid Link in a dialog on the sheet. Some banks sign in through their own
 * window, which a sheet dialog can block, so the dialog also offers the same
 * page in a browser tab.
 */
function showLinkDialog_(itemId, title) {
  const code = newLinkCode_(itemId);
  const template = HtmlService.createTemplateFromFile('LinkPage');
  template.boot = JSON.stringify({ code: code, update: !!itemId, dialog: true, tabUrl: webAppUrl_() + '?code=' + code });
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setWidth(420).setHeight(680), title);
}

/** Asks which bank, by name. Returns the stored bank or null. */
function pickBank_(title, question) {
  const ui = SpreadsheetApp.getUi();
  const items = listItems_();
  if (!items.length) { ui.alert('No banks are connected yet. Choose Finance > Banks > Connect Bank.'); return null; }
  if (items.length === 1) {
    const ok = ui.alert(title, question + '\n\n' + items[0].name, ui.ButtonSet.OK_CANCEL);
    return ok === ui.Button.OK ? items[0] : null;
  }
  const lines = items.map(function (it, i) { return (i + 1) + '. ' + it.name; });
  const res = ui.prompt(title, question + '\n\n' + lines.join('\n') + '\n\nType its number.', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return null;
  const n = Number(res.getResponseText().trim());
  if (!(n >= 1 && n <= items.length)) throw new Error('Type a number from 1 to ' + items.length + '.');
  return items[n - 1];
}

function connectionStatus() {
  runAction_('Connection Status', function () {
    const items = listItems_();
    if (!items.length) { SpreadsheetApp.getUi().alert('No banks are connected yet.'); return; }
    const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    const lines = items.map(function (it) {
      const state = it.error ? it.error : (it.historyDone ? 'OK' : 'Importing history');
      const last = it.lastSync ? Utilities.formatDate(new Date(it.lastSync), tz, 'MMM d, h:mm a') : 'never';
      return it.name + '\n    ' + state + '\n    Last sync: ' + last;
    });
    SpreadsheetApp.getUi().alert('Connection Status', lines.join('\n\n'), SpreadsheetApp.getUi().ButtonSet.OK);
  });
}

function disconnectBank() {
  runAction_('Disconnect Bank', function () {
    const ui = SpreadsheetApp.getUi();
    const item = pickBank_('Disconnect Bank', 'Which bank should be disconnected? Its transactions stay on the Transactions tab.');
    if (!item) return;
    ui.alert(disconnectItem_(item));
  });
}

/** Disconnects a bank. Returns what to tell. */
function disconnectItem_(item) {
  removeItem_(item);
  log_('Plaid', 'Disconnected ' + item.name);
  return item.name + ' is disconnected. Its transactions were kept.';
}

/** Removes the Item at Plaid and forgets it here. A bank Plaid already dropped is still forgotten. */
function removeItem_(item) {
  try {
    plaidPost_('/item/remove', { access_token: item.accessToken });
  } catch (err) {
    if (err.plaidCode !== 'ITEM_NOT_FOUND' && err.plaidCode !== 'INVALID_ACCESS_TOKEN') throw err;
  }
  deleteItem_(item.id);
}

/** Pushes the current web app URL to every connected bank. */
function updateWebhooks() {
  runAction_('Update Webhooks', function () { SpreadsheetApp.getUi().alert(updateWebhooks_()); });
}

/** Tells Plaid the web app URL for every bank. Returns what to tell. */
function updateWebhooks_() {
  const url = webAppUrl_();
  const items = listItems_();
  const failed = [];
  items.forEach(function (it) {
    try { plaidPost_('/item/webhook/update', { access_token: it.accessToken, webhook: url }); }
    catch (err) { failed.push(it.name + ' (' + (err.plaidCode || 'error') + ')'); }
  });
  log_('Plaid', 'Webhooks updated for ' + (items.length - failed.length) + ' of ' + items.length + ' banks');
  return failed.length
    ? 'Updated ' + (items.length - failed.length) + ' banks. These failed: ' + failed.join(', ')
    : 'Webhook updated for ' + items.length + (items.length === 1 ? ' bank.' : ' banks.');
}
