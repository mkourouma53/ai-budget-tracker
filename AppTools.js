/**
 * App API: the Finance menu on the phone. Each tool runs the function its
 * menu item or dialog runs. Tools can take minutes, longer than a phone keeps
 * a call open, so the result is also kept for a while under a key the phone
 * made up, and the phone asks for it if the answer never arrived.
 */

const APP_JOB_SECONDS = 1800;

const APP_TOOLS = {
  newMonth: function (a) { return appNewMonth_(String(a.month || '')); },
  sync: function () { return { title: 'Sync finished', lines: syncEvery_() }; },
  webhooks: function () { return { title: 'Update Webhooks', lines: [updateWebhooks_()] }; },
  repair: function () {
    return withLock_(function () {
      buildWorkbook_();
      return { title: 'Repair Workbook', lines: [REPAIR_DONE] };
    });
  },
  keys: function (a) { return appKeys_(a.keys || {}); },
  importPdf: function (a) { return importReadPdf_(a.file || {}); },
  importPreview: function (a) { return importPreview_(a.account, a.rows); },
  importCommit: function (a) { return importCommit_(a.account, a.rows, a.mapping); },
  payStubRead: function (a) { return payStubRead_(a.file || {}); },
  payStubFind: function (a) { return payStubFind_(a); },
  payStubSave: function (a) { return payStubSave_(a); },
  addCategory: function (a) { return addCategoryNamed_(a.name, a.type); },
  chatOpen: function () { aiConfig_(); return readChat_(); },
  chatNew: function () { return assistantNewChat_(); },
  chatAsk: function (a) {
    if (!/^\d{4}-\d{2}$/.test(String(a.month))) throw new Error('Pick a month first.');
    return assistantAsk_(a.question, a.month);
  },
  chatApply: function (a) { return assistantApply_(a.proposal || {}); },
  theme: function (a) { return appThemeSave_(a.values || {}); },
  linkCode: function (a) { return appLinkCode_(a); },
  disconnect: function (a) { return { title: 'Disconnect Bank', lines: [disconnectItem_(appBankById_(a.id))] }; }
};
const APP_TOOL_NAMES = {
  newMonth: 'New Month', sync: 'Sync Now', webhooks: 'Update Webhooks', repair: 'Repair Workbook', keys: 'API Keys',
  importPdf: 'Import Statement', importPreview: 'Import Statement', importCommit: 'Import Statement',
  payStubRead: 'Upload Pay Stub', payStubFind: 'Upload Pay Stub', payStubSave: 'Upload Pay Stub', addCategory: 'Upload Pay Stub',
  chatOpen: 'Ask AI', chatNew: 'Ask AI', chatAsk: 'Ask AI', chatApply: 'Ask AI', theme: 'Theme',
  linkCode: 'Connect Bank', disconnect: 'Disconnect Bank'
};

/** Runs a tool. A failure is told to the phone and logged, as the menu does. */
function appRunTool_(body) {
  const tool = String(body.tool || '');
  if (!Object.prototype.hasOwnProperty.call(APP_TOOLS, tool)) throw appError_('UNKNOWN', 'The app asked for something this workbook does not know.');
  const key = String(body.job || '');
  if (!/^[0-9a-f]{32}$/.test(key)) throw appError_('UNKNOWN', 'The app sent a call this workbook does not know.');
  const earlier = appJob_(key);
  if (earlier.state !== 'unknown') return earlier;       // sent twice: once is enough
  appKeepJob_(key, { state: 'running' });
  let out;
  try {
    out = { state: 'done', result: APP_TOOLS[tool](body.args || {}) };
  } catch (err) {
    const msg = (err && err.plaidCode ? err.plaidCode + ': ' : '') + (err && err.message ? err.message : String(err));
    try { log_('Error', APP_TOOL_NAMES[tool] + ': ' + msg); } catch (ignore) { /* log tab may not exist yet */ }
    out = { state: 'failed', error: msg };
  }
  appKeepJob_(key, out);
  return out;
}

function appKeepJob_(key, job) {
  const cache = CacheService.getScriptCache();
  try { cache.put('APP_JOB_' + key, JSON.stringify(job), APP_JOB_SECONDS); }
  catch (err) {                                          // over the cache's size limit
    cache.put('APP_JOB_' + key, JSON.stringify({ state: 'failed', error: 'It finished, but the answer was too long to keep. Try again with the app open.' }), APP_JOB_SECONDS);
  }
}

/** How a tool the phone started is doing. */
function appJob_(key) {
  const kept = /^[0-9a-f]{32}$/.test(String(key)) ? CacheService.getScriptCache().get('APP_JOB_' + key) : null;
  return kept ? JSON.parse(kept) : { state: 'unknown' };
}

/** What the tools' screens need to open. Keys only ever show as set or not. */
function appToolInfo_() {
  const props = PropertiesService.getScriptProperties();
  const next = nextMonth_(monthTabs_(SpreadsheetApp.getActive()));
  const info = importInfo_();
  const stub = payStubInfo_();
  return {
    nextMonth: monthKey_(next),
    accounts: info.accounts, mappings: info.mappings, ai: info.aiEnabled,
    stub: { lines: stub.lines, groups: stub.groups, income: stub.income },
    keys: KEY_FIELDS.map(function (f) { return { key: f[0], label: f[1], set: !!props.getProperty(f[0]) }; }),
    theme: appTheme_()
  };
}

function appNewMonth_(text) {
  const date = parseMonth_(text);
  if (!date) throw new Error('Pick a month.');
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive();
    const label = monthLabel_(date);
    const have = monthTabs_(ss).some(function (m) { return m.meta.month === monthKey_(date); });
    if (!have) {
      addMonth_(ss, date);
      log_('Phone App', label + ' created');
    }
    return { month: monthKey_(date), note: have ? label + ' already has a tab.' : label + ' is ready. Budgets are prefilled from Settings.' };
  });
}

/** Saves the keys that were typed. Blank ones keep what is stored. Values are never sent back or logged. */
function appKeys_(typed) {
  const values = {};
  KEY_FIELDS.forEach(function (f) {
    const value = checkKey_(f[0], String(typed[f[0]] || '').trim());
    if (value) values[f[0]] = value;
  });
  const saved = saveKeys_(values);
  return { title: 'API Keys', lines: [saved.length ? 'Saved: ' + saved.join(', ') + '.' : 'Nothing was changed.'] };
}
