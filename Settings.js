/**
 * Settings tab: build it, and read its three blocks into plain objects.
 * Everything is reached through named ranges, never cell addresses.
 */

function buildSettingsTab_(ss) {
  let sh = ss.getSheetByName(TABS.SETTINGS);
  if (!sh) sh = ss.insertSheet(TABS.SETTINGS);
  ensureSize_(sh, SET.FIRST_ROW + SET.CAT_ROWS - 1, SET.ACTIVE_COL);

  // Titles and headers are not user data, so they are rewritten every time.
  sh.getRange(SET.TITLE_ROW, SET.CAT_COL).setValue('Categories');
  sh.getRange(SET.TITLE_ROW, SET.THEME_COL).setValue('Theme');
  sh.getRange(SET.TITLE_ROW, SET.OPT_COL).setValue('Options');
  sh.getRange(SET.HEADER_ROW, SET.CAT_COL, 1, SET.CAT_WIDTH).setValues([CAT_HEADERS]);
  sh.getRange(SET.HEADER_ROW, SET.THEME_COL, 1, SET.THEME_WIDTH).setValues([['Setting', 'Color']]);
  sh.getRange(SET.HEADER_ROW, SET.OPT_COL, 1, SET.OPT_WIDTH).setValues([['Option', 'Value', 'Meaning']]);

  const catRange = sh.getRange(SET.FIRST_ROW, SET.CAT_COL, SET.CAT_ROWS, SET.CAT_WIDTH);
  const themeRange = sh.getRange(SET.FIRST_ROW, SET.THEME_COL, SET.THEME_ROWS, SET.THEME_WIDTH);
  const optRange = sh.getRange(SET.FIRST_ROW, SET.OPT_COL, SET.OPT_ROWS, SET.OPT_WIDTH);

  // Categories are seeded once. After that the list is mine to edit.
  if (catRange.getCell(1, 1).isBlank()) {
    const rows = STARTER_CATEGORIES.map(function (c) {
      return [c.name, c.type, 0, c.taxStatus || '', c.setAside || '', !!c.shareable, true];
    });
    sh.getRange(SET.FIRST_ROW, SET.CAT_COL, rows.length, SET.CAT_WIDTH).setValues(rows);
  }
  seedThemeBlock_(themeRange);
  seedKeyed_(optRange, DEFAULT_OPTIONS.map(function (r) { return [r[0], r[1], r[2]]; }));
  refreshOptionNotes_(optRange);

  // Helper list of active category names, used by every Category dropdown.
  const firstA1 = sh.getRange(SET.FIRST_ROW, SET.CAT_COL, SET.CAT_ROWS, 1).getA1Notation();
  const activeA1 = sh.getRange(SET.FIRST_ROW, SET.CAT_COL + SET.CAT_WIDTH - 1, SET.CAT_ROWS, 1).getA1Notation();
  sh.getRange(1, SET.ACTIVE_COL).setValue('Active categories');
  sh.getRange(2, SET.ACTIVE_COL).setFormula(
    '=IFERROR(FILTER(' + firstA1 + ',' + activeA1 + '=TRUE,' + firstA1 + '<>""),)');
  sh.hideColumns(SET.ACTIVE_COL);

  ss.setNamedRange(NAMED.CATEGORIES, catRange);
  ss.setNamedRange(NAMED.THEME, themeRange);
  ss.setNamedRange(NAMED.OPTIONS, optRange);
  ss.setNamedRange(NAMED.ACTIVE, sh.getRange(2, SET.ACTIVE_COL, SET.CAT_ROWS, 1));

  // Validation
  const list = function (values, strict) {
    return SpreadsheetApp.newDataValidation().requireValueInList(values.map(String), true)
      .setAllowInvalid(!strict).build();
  };
  const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  dressCategoryRows_(sh);
  sh.getRange(SET.FIRST_ROW, SET.CAT_COL + 2, SET.CAT_ROWS, 1).setNumberFormat('$#,##0.00');
  sh.getRange(SET.FIRST_ROW, SET.CAT_COL + 4, SET.CAT_ROWS, 1).setNumberFormat('0.##"%"');

  // Theme: a preset dropdown, a palette dropdown on every color (any hex can
  // still be typed), and a font dropdown.
  const themeValue = function (i, n) { return sh.getRange(SET.FIRST_ROW + i, SET.THEME_COL + 1, n, 1); };
  themeRange.clearDataValidations();
  DEFAULT_THEME.forEach(function (r, i) {
    if (r[0] === 'Preset') themeValue(i, 1).setDataValidation(list(Object.keys(THEME_PRESETS).concat([THEME_CUSTOM]), true));
    else if (THEME_TEXT_ROWS.indexOf(r[0]) >= 0) themeValue(i, 1).setDataValidation(list(FONT_CHOICES, false));
    else themeValue(i, 1).setDataValidation(list(COLOR_CHOICES, false));
  });

  const optNames = optRange.getValues().map(function (r) { return String(r[0]).trim(); });
  DEFAULT_OPTIONS.forEach(function (o) {
    const i = optNames.indexOf(o[0]);
    if (i < 0 || !o[3]) return;
    sh.getRange(SET.FIRST_ROW + i, SET.OPT_COL + 1).setDataValidation(list(o[3], true));
  });

  sh.setFrozenRows(SET.HEADER_ROW);
  return sh;
}

/**
 * The Meaning column is documentation, not user data, so it always shows the
 * current wording. Also moves the repayment window from its first default of
 * 14 days to 30; any other value that was typed is left alone.
 */
function refreshOptionNotes_(optRange) {
  const values = optRange.getValues();
  const notes = {};
  DEFAULT_OPTIONS.forEach(function (o) { notes[o[0]] = o[2]; });
  const sh = optRange.getSheet();
  values.forEach(function (r, i) {
    const name = String(r[0]).trim();
    if (!notes[name]) return;
    if (r[2] !== notes[name]) sh.getRange(optRange.getRow() + i, optRange.getColumn() + 2).setValue(notes[name]);
    if (name === 'Repayment Look Back Days' && Number(r[1]) === 14) {
      sh.getRange(optRange.getRow() + i, optRange.getColumn() + 1).setValue(30);
    }
  });
}

/**
 * Writes the theme rows in their fixed order (Preset first, Font last),
 * keeping whatever values are already on the sheet.
 */
function seedThemeBlock_(blockRange) {
  const have = {};
  blockRange.getDisplayValues().forEach(function (r) {
    const k = r[0].trim();
    if (k && r[1].trim()) have[k] = r[1].trim();
  });
  const rows = DEFAULT_THEME.map(function (r) { return [r[0], have[r[0]] || r[1]]; });
  blockRange.clearContent();
  blockRange.getSheet()
    .getRange(blockRange.getRow(), blockRange.getColumn(), rows.length, 2)
    .setNumberFormat('@')
    .setValues(rows);
}

/** Sheet row of a theme setting, by its position in DEFAULT_THEME. */
function themeRow_(name) {
  for (let i = 0; i < DEFAULT_THEME.length; i++) {
    if (DEFAULT_THEME[i][0] === name) return SET.FIRST_ROW + i;
  }
  return -1;
}

/** How many rows of a block are in use, going by its first column. */
function usedRows_(sh, col, max) {
  const values = sh.getRange(SET.FIRST_ROW, col, max, 1).getValues();
  for (let i = values.length - 1; i >= 0; i--) { if (String(values[i][0]).trim() !== '') return i + 1; }
  return 0;
}

/**
 * Dropdowns and checkboxes on the categories in use plus a few blank lines
 * ready for a new one, and nowhere else.
 * @return {number} rows dressed
 */
function dressCategoryRows_(sh) {
  const live = Math.min(SET.CAT_ROWS, usedRows_(sh, SET.CAT_COL, SET.CAT_ROWS) + SPARE_ROWS);
  const list = function (values) {
    return SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build();
  };
  const checkbox = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  const rules = [
    [SET.CAT_COL + 1, 1, list(TYPES)],
    [SET.CAT_COL + 3, 1, list(['After Tax', 'Before Tax'])],
    [SET.CAT_COL + 5, 2, checkbox]
  ];
  rules.forEach(function (r) {
    sh.getRange(SET.FIRST_ROW, r[0], live, r[1]).setDataValidation(r[2]);
    if (SET.CAT_ROWS > live) sh.getRange(SET.FIRST_ROW + live, r[0], SET.CAT_ROWS - live, r[1]).clearDataValidations();
  });
  // An unticked checkbox holds the value FALSE; without its checkbox that would show as text on the unused rows.
  if (SET.CAT_ROWS > live) sh.getRange(SET.FIRST_ROW + live, SET.CAT_COL + 5, SET.CAT_ROWS - live, 2).clearContent();
  return live;
}

/** Adds any [key, ...] rows whose key is not already in the block's first column. */
function seedKeyed_(blockRange, rows) {
  const values = blockRange.getValues();
  const have = {};
  let used = 0;
  values.forEach(function (r, i) {
    const k = String(r[0]).trim();
    if (k) { have[k] = true; used = i + 1; }
  });
  const missing = rows.filter(function (r) { return !have[r[0]]; });
  if (!missing.length) return;
  blockRange.getSheet()
    .getRange(blockRange.getRow() + used, blockRange.getColumn(), missing.length, missing[0].length)
    .setValues(missing);
}

/** @return {Array<{name,type,budget,taxStatus,setAside,shareable,active}>} in sheet order */
function readCategories_() {
  const values = SpreadsheetApp.getActive().getRangeByName(NAMED.CATEGORIES).getValues();
  const out = [];
  values.forEach(function (r) {
    const name = String(r[0]).trim();
    if (!name) return;
    out.push({
      name: name,
      type: String(r[1]).trim(),
      budget: Number(r[2]) || 0,
      taxStatus: String(r[3]).trim(),
      setAside: Number(r[4]) || 0,
      shareable: r[5] === true,
      active: r[6] === true
    });
  });
  return out;
}

/**
 * @return {{colors:Object<string,string>, font:string, chart:string[], invalid:string[]}}
 * Invalid hex values fall back to the default and are listed in `invalid`.
 */
function readTheme_() {
  const defaults = {};
  DEFAULT_THEME.forEach(function (r) { defaults[r[0]] = r[1]; });
  const theme = { colors: {}, font: defaults['Font'], titleFont: defaults['Title Font'], chart: [], invalid: [] };
  Object.keys(defaults).forEach(function (k) {
    if (THEME_TEXT_ROWS.indexOf(k) < 0) theme.colors[k] = defaults[k];
  });

  const range = SpreadsheetApp.getActive().getRangeByName(NAMED.THEME);
  if (range) {
    range.getDisplayValues().forEach(function (r) {
      const name = r[0].trim();
      const value = r[1].trim();
      if (!name) return;
      if (name === 'Preset') return;
      if (name === 'Title Font') { if (value) theme.titleFont = value; return; }
      if (name === 'Font') { if (value) theme.font = value; return; }
      if (isHex_(value)) theme.colors[name] = value.toUpperCase();
      else theme.invalid.push(name);
    });
  }
  for (let i = 1; i <= 8; i++) theme.chart.push(theme.colors['Chart ' + i]);
  return theme;
}

/** @return {Object<string,*>} option name -> value */
function readOptions_() {
  const out = {};
  DEFAULT_OPTIONS.forEach(function (o) { out[o[0]] = o[1]; });
  const range = SpreadsheetApp.getActive().getRangeByName(NAMED.OPTIONS);
  if (range) {
    range.getValues().forEach(function (r) {
      const name = String(r[0]).trim();
      if (name && r[1] !== '') out[name] = r[1];
    });
  }
  return out;
}

function optionYes_(options, name) {
  return String(options[name]).trim().toLowerCase() === 'yes';
}

function isHex_(s) {
  return /^#[0-9a-fA-F]{6}$/.test(String(s));
}
