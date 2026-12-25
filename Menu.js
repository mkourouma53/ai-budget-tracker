/**
 * The Finance menu and its small handlers.
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu('Finance');
  // Until Setup has run there is nothing else that can work.
  if (!SpreadsheetApp.getActive().getSheetByName(TABS.SETTINGS)) {
    menu.addItem('Run Setup', 'runSetup').addToUi();
    // A fresh copy of the template is an empty sheet, so say what to do next.
    SpreadsheetApp.getActive().toast('Choose Finance > Run Setup in the menu bar to build the workbook.', 'Budget Tracker', 30);
    return;
  }
  const exists = function (item) { return typeof globalThis[item[1]] === 'function'; };
  MENU_TOP.filter(exists).forEach(function (item) { menu.addItem(item[0], item[1]); });
  let separated = false;
  MENU_SUBS.forEach(function (group) {
    const items = group.items.filter(exists);
    if (!items.length) return;
    if (!separated) { menu.addSeparator(); separated = true; }
    const sub = ui.createMenu(group.name);
    items.forEach(function (item) { sub.addItem(item[0], item[1]); });
    menu.addSubMenu(sub);
  });
  menu.addToUi();
  bankWarning_();
  taxReminder_();
}

/** On open, names any bank whose connection needs attention. */
function bankWarning_() {
  try {
    const broken = listItems_().filter(function (it) { return it.error; });
    if (!broken.length) return;
    SpreadsheetApp.getActive().toast(
      broken.map(function (it) { return it.name + ': ' + it.error; }).join('\n') +
      '\nFinance > Banks > Fix Connection', 'Bank connection', 15);
  } catch (err) { /* not authorized yet, or nothing connected */ }
}

function viewLog() {
  runAction_('View Log', function () {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(TABS.LOG);
    if (!sh) throw new Error('The log tab is missing. Run Finance > Repair Workbook.');
    sh.showSheet();
    ss.setActiveSheet(sh);
    ss.toast('Showing the log. It hides again the next time Repair Workbook runs.', 'Finance');
  });
}

const KEY_FIELDS = [
  ['PLAID_CLIENT_ID', 'Plaid client id'],
  ['PLAID_SECRET', 'Plaid secret'],
  ['PLAID_ENV', 'Plaid environment (production or sandbox)'],
  ['ANTHROPIC_API_KEY', 'Anthropic API key'],
  ['WEBAPP_URL', 'Web app URL (from Deploy > Manage deployments in the script editor, ends in /exec)']
];

/**
 * Prompts for each key and stores it in Script Properties. A blank answer
 * keeps what is stored. Stored values are never shown back.
 */
function apiKeys() {
  runAction_('API Keys', function () {
    const ui = SpreadsheetApp.getUi();
    const props = PropertiesService.getScriptProperties();
    const fields = KEY_FIELDS;
    const saved = [];
    for (let i = 0; i < fields.length; i++) {
      const key = fields[i][0];
      const label = fields[i][1];
      const has = !!props.getProperty(key);
      const res = ui.prompt('API Keys (' + (i + 1) + ' of ' + fields.length + ')',
        label + '\n\n' + (has ? 'A value is already saved. Leave blank to keep it.' : 'Nothing saved yet. Leave blank to skip.'),
        ui.ButtonSet.OK_CANCEL);
      if (res.getSelectedButton() !== ui.Button.OK) break;
      const value = checkKey_(key, res.getResponseText().trim());
      if (!value) continue;
      props.setProperty(key, value);
      saved.push(keyName_(label));
    }
    keysSaved_(saved);
    ui.alert(saved.length ? 'Saved: ' + saved.join(', ') + '.' : 'Nothing was changed.');
  });
}

function keyName_(label) { return label.replace(/ \(.*\)$/, ''); }

/** The value as it should be stored, or an error saying what is wrong with it. */
function checkKey_(key, value) {
  if (value && key === PROP.PLAID_ENV) {
    value = value.toLowerCase();
    if (value !== 'production' && value !== 'sandbox') throw new Error('Plaid environment must be production or sandbox.');
  }
  if (value && key === PROP.WEBAPP_URL && !/^https:\/\/script\.google\.com\/.+\/exec$/.test(value)) {
    throw new Error('The web app URL should start with https://script.google.com/ and end in /exec.');
  }
  return value;
}

/** After keys were stored: the default environment, and a line in the log with their names only. */
function keysSaved_(names) {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PROP.PLAID_ENV)) props.setProperty(PROP.PLAID_ENV, 'production');
  log_('Setup', 'API keys updated: ' + (names.length ? names.join(', ') : 'none'));
}

/** Stores several keys at once. Returns their names. */
function saveKeys_(values) {
  const names = KEY_FIELDS.filter(function (f) { return values[f[0]]; }).map(function (f) {
    PropertiesService.getScriptProperties().setProperty(f[0], values[f[0]]);
    return keyName_(f[1]);
  });
  keysSaved_(names);
  return names;
}
