/**
 * Run Setup and Repair Workbook. Both are safe to run again: they never
 * touch data, and they never create duplicate triggers.
 */

function runSetup() {
  runAction_('Run Setup', function () {
    buildWorkbook_();
    onOpen();
    SpreadsheetApp.getUi().alert(
      'Setup is done.\n\n' +
      'Next: Finance > API Keys to enter your Plaid and Anthropic keys.\n\n' +
      'Keep this spreadsheet private. Anyone with edit access can open the script and read the stored keys.');
  });
}

const REPAIR_DONE = 'Workbook repaired. Missing tabs, named ranges, validation and triggers were recreated. No data was changed.';

function repairWorkbook() {
  runAction_('Repair Workbook', function () {
    buildWorkbook_();
    onOpen();
    SpreadsheetApp.getUi().alert(REPAIR_DONE);
  });
}

function buildWorkbook_() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('America/New_York');

  // Settings first: every other tab reads its named ranges.
  buildSettingsTab_(ss);
  buildTransactionsTab_(ss);
  buildRulesTab_(ss);
  buildHiddenTab_(ss, TABS.IMPORTS, ['Account', 'Last Four', 'Mapping', 'Updated']);
  buildHiddenTab_(ss, TABS.BUDGETS, ['Month', 'Category', 'Amount']);
  buildHiddenTab_(ss, TABS.LOG, ['Time', 'Event', 'Detail']);

  // The blank sheet a new spreadsheet starts with.
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  styleWorkbook_(ss, readTheme_());
  orderTabs_(ss);
  installTriggers_();

  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PROP.CLIENT_USER_ID)) {
    props.setProperty(PROP.CLIENT_USER_ID, Utilities.getUuid());
  }
  log_('Setup', 'Workbook built or repaired');
}

function buildHiddenTab_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name, ss.getNumSheets());
  ensureSize_(sh, 2, headers.length);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  if (name === TABS.BUDGETS) {
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('mmm yyyy');
    sh.getRange(2, 3, sh.getMaxRows() - 1, 1).setNumberFormat('$#,##0.00');
  }
  if (name === TABS.LOG) {
    sh.getRange(2, 1, sh.getMaxRows() - 1, 1).setNumberFormat('m/d/yyyy h:mm:ss');
    sh.setColumnWidth(1, 150);
    sh.setColumnWidth(3, 700);
  }
  sh.hideSheet();
  return sh;
}

/** Year Overview, month tabs newest first, Transactions, Rules, Settings. */
function orderTabs_(ss) {
  const active = ss.getActiveSheet();
  const months = monthTabs_(ss).map(function (m) { return m.sh.getName(); });
  const order = [TABS.YEAR].concat(months, [TABS.TX, TABS.RULES, TABS.SETTINGS]);
  let pos = 1;
  order.forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.isSheetHidden()) return;
    if (sh.getIndex() !== pos) {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(pos);
    }
    pos++;
  });
  if (active && !active.isSheetHidden()) ss.setActiveSheet(active);
}

/** Installs each trigger whose handler exists, replacing any earlier copy. */
function installTriggers_() {
  const ss = SpreadsheetApp.getActive();
  const wanted = TRIGGER_SPECS.filter(function (s) { return typeof globalThis[s.fn] === 'function'; });
  const names = wanted.map(function (s) { return s.fn; });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (names.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  wanted.forEach(function (s) {
    if (s.kind === 'edit') ScriptApp.newTrigger(s.fn).forSpreadsheet(ss).onEdit().create();
    else if (s.kind === 'change') ScriptApp.newTrigger(s.fn).forSpreadsheet(ss).onChange().create();
    else if (s.kind === 'timer') {
      const hours = Number(readOptions_()['Sync Every (hours)']) || 6;
      ScriptApp.newTrigger(s.fn).timeBased().everyHours(hours).create();
    }
  });
}

function ensureSize_(sh, rows, cols) {
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() < cols) sh.insertColumnsAfter(sh.getMaxColumns(), cols - sh.getMaxColumns());
}

/**
 * Wraps a menu action: a clear alert on failure, and a line in _Log.
 * Error text only, never request bodies or keys.
 */
function runAction_(name, fn) {
  try {
    return fn();
  } catch (err) {
    const msg = (err && err.plaidCode ? err.plaidCode + ': ' : '') + (err && err.message ? err.message : String(err));
    try { log_('Error', name + ': ' + msg); } catch (ignore) { /* log tab may not exist yet */ }
    SpreadsheetApp.getUi().alert(name + ' did not finish.\n\n' + msg);
  }
}

/** Newest first, trimmed to LOG_MAX_ROWS. */
function log_(event, detail) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.LOG);
  if (!sh) return;
  sh.insertRowAfter(1);
  sh.getRange(2, 1, 1, 3).setValues([[new Date(), event, String(detail).slice(0, 1000)]]);
  const extra = sh.getMaxRows() - (LOG_MAX_ROWS + 1);
  if (extra > 0) sh.deleteRows(LOG_MAX_ROWS + 2, extra);
}
