/**
 * App API: connecting and fixing a bank from the phone. The signed in app gets
 * a one time code, and the app's Link page in Safari uses that code instead of
 * a sign in. The work itself is done by the functions the sheet's Link page uses.
 */

const APP_LINK = {
  linkStart: function (b) { return linkStart(b.code); },
  linkCheck: function (b) { return linkCheck(b.code, String(b.institutionId || '')); },
  linkFinish: function (b) { return appLinkFinish_(b); },
  linkJob: function (b) { return appJob_(appLinkKey_(b.code)); }
};

function appBankById_(id) {
  const item = getItem_(String(id || ''));
  if (!item) throw new Error('That bank is no longer connected.');
  return item;
}

/** A code for connecting a bank, or for repairing the one named. `page` is the app's Link page. */
function appLinkCode_(a) {
  plaidConfig_();
  webAppUrl_();
  if (!/^https:\/\/[a-z0-9.-]+\/link$/.test(String(a.page || ''))) throw new Error('The app sent an address this workbook cannot use.');
  return { code: newLinkCode_(a.id ? appBankById_(a.id).id : null, a.page) };
}

/** Runs one step for the Link page. Every step checks the code itself. */
function appLink_(action, body) {
  try {
    return APP_LINK[action](body);
  } catch (err) {
    if (err && err.plaidCode) log_('Error', 'Connect Bank: ' + err.plaidCode + ': ' + err.message);
    throw appError_('LINK', (err && err.plaidCode ? err.plaidCode + ': ' : '') + (err && err.message ? err.message : String(err)));
  }
}

function appLinkKey_(code) { return appHash_('link ' + String(code || '')).slice(0, 32); }

/** Finishes once per code. The result is kept, so the page can ask again if the answer never arrived. */
function appLinkFinish_(b) {
  const key = appLinkKey_(b.code);
  const earlier = appJob_(key);
  if (earlier.state === 'running' || earlier.state === 'done') return earlier;
  if (!checkLinkCode_(b.code)) throw new Error('This link has expired. Choose Connect Bank again.');
  appKeepJob_(key, { state: 'running' });
  try {
    const out = { state: 'done', result: linkFinish(b.code, b.publicToken || null, b.info) };
    appKeepJob_(key, out);
    return out;
  } catch (err) {
    appKeepJob_(key, { state: 'failed', error: err && err.message ? err.message : String(err) });
    throw err;
  }
}
