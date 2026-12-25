/**
 * The web app. doGet serves the page that opens Plaid Link, and only with a
 * valid one time code. doPost receives Plaid webhooks and the phone app's calls.
 *
 * The web app must be open to Anyone so Plaid can reach it. Without a valid
 * code doGet returns plain text, which carries no way to call the script.
 */

function doGet(e) {
  const code = e && e.parameter ? e.parameter.code : '';
  const rec = checkLinkCode_(code);
  if (!rec) {
    return ContentService.createTextOutput(
      'This link has expired or was already used. Go back to the spreadsheet and choose Finance > Banks > Connect Bank again.');
  }
  const template = HtmlService.createTemplateFromFile('LinkPage');
  template.boot = JSON.stringify({ code: code, update: !!rec.itemId, dialog: false, tabUrl: '' });
  return template.evaluate()
    .setTitle('Connect a bank')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Called by the Link page. Returns a link token for the code's purpose. */
function linkStart(code) {
  const rec = checkLinkCode_(code);
  if (!rec) throw new Error('This link has expired. Choose Connect Bank again.');
  return { linkToken: createLinkToken_(rec.itemId, rec.page), update: !!rec.itemId };
}

/** Called by the Link page before finishing: is this institution already connected? */
function linkCheck(code, institutionId) {
  if (!checkLinkCode_(code)) throw new Error('This link has expired. Choose Connect Bank again.');
  const match = listItems_().filter(function (it) { return institutionId && it.institutionId === institutionId; })[0];
  return match ? { name: match.name } : null;
}

/**
 * Called by the Link page when Link succeeds.
 * @param {string} publicToken null in update mode, where nothing needs exchanging
 * @param {{institutionId:string, name:string, replace:boolean}} info
 */
function linkFinish(code, publicToken, info) {
  const rec = checkLinkCode_(code);
  if (!rec) throw new Error('This link has expired. Choose Connect Bank again.');
  info = info || {};
  let item;

  if (rec.itemId) {
    // Update mode: the same Item works again.
    item = getItem_(rec.itemId);
    if (!item) throw new Error('That bank is no longer connected.');
    item.error = '';
    saveItem_(item);
    log_('Plaid', 'Connection repaired: ' + item.name);
  } else {
    const res = plaidPost_('/item/public_token/exchange', { public_token: String(publicToken) });
    let replacing = false;
    if (info.replace) {
      listItems_().forEach(function (old) {
        if (info.institutionId && old.institutionId === info.institutionId) { removeItem_(old); replacing = true; }
      });
    }
    item = {
      id: res.item_id,
      accessToken: res.access_token,
      name: String(info.name || 'Bank').slice(0, 60),
      institutionId: String(info.institutionId || ''),
      cursor: '',
      connectedAt: Date.now(),
      historyDone: false,
      replacing: replacing,
      error: '',
      lastSync: 0
    };
    saveItem_(item);
    log_('Plaid', 'Connected ' + item.name + (replacing ? ' (replacing the old connection)' : ''));
  }
  useLinkCode_();

  // A short first sync. Plaid keeps preparing history for a while; the webhook and the timer bring in the rest.
  let added = 0;
  try {
    added = syncItem_(item.id, Date.now() + 60 * 1000).added;
  } catch (err) {
    queueSync_(item.id);
  }
  return { name: item.name, added: added, update: !!rec.itemId };
}

/**
 * Plaid webhooks. Apps Script cannot read request headers, so Plaid's
 * signature cannot be checked. Every webhook is therefore treated as a hint
 * only: it can ask for a sync of a bank already connected, and nothing else.
 * Always answers quickly; the sync itself runs from a trigger a moment later.
 */
function doPost(e) {
  try {
    const body = JSON.parse(e && e.postData && e.postData.contents ? e.postData.contents : '{}');
    if (body && body.api) return appApi_(body);          // the phone app, which signs in
    const type = String(body.webhook_type || '');
    const code = String(body.webhook_code || '');
    const item = body.item_id ? getItem_(String(body.item_id)) : null;
    if (!item) {
      log_('Webhook', 'Ignored ' + type + ' ' + code + ' for an unknown bank');
    } else if (type === 'TRANSACTIONS' && code === 'SYNC_UPDATES_AVAILABLE') {
      if (body.historical_update_complete === true && !item.historyDone) {
        item.historyDone = true;
        saveItem_(item);
      }
      queueSync_(item.id);
      log_('Webhook', 'Sync requested for ' + item.name);
    } else if (type === 'ITEM' && code === 'ERROR') {
      const err = body.error || {};
      item.error = String(err.error_code || 'ERROR') + ': run Fix Connection';
      saveItem_(item);
      log_('Webhook', item.name + ' reported ' + String(err.error_code || 'an error'));
    } else if (type === 'ITEM' && code === 'PENDING_EXPIRATION') {
      item.error = 'Access expiring, run Fix Connection';
      saveItem_(item);
      log_('Webhook', item.name + ' access is expiring');
    } else if (type === 'ITEM' && code === 'USER_PERMISSION_REVOKED') {
      item.error = 'Access revoked, reconnect';
      saveItem_(item);
      log_('Webhook', item.name + ' access was revoked');
    }
  } catch (err) {
    try { log_('Error', 'Webhook: ' + (err && err.message ? err.message : err)); } catch (ignore) { /* nothing more to do */ }
  }
  return ContentService.createTextOutput('ok');
}
