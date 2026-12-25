/**
 * App API: the Theme and Options blocks on Settings. Categories, the third
 * block, are in AppLists.js.
 */

/** Both blocks as the sheet has them, with the choices its dropdowns offer. */
function appSettings_() {
  const ss = SpreadsheetApp.getActive();
  const have = {};
  ss.getRangeByName(NAMED.THEME).getDisplayValues().forEach(function (r) { have[r[0].trim()] = r[1].trim(); });
  const presets = {};
  Object.keys(THEME_PRESETS).forEach(function (name) {
    presets[name] = {};
    THEME_PRESET_KEYS.forEach(function (k, i) { presets[name][k] = THEME_PRESETS[name][i]; });
  });
  const theme = readTheme_();
  const values = readOptions_();
  return {
    look: DEFAULT_THEME.map(function (r) {
      const text = THEME_TEXT_ROWS.indexOf(r[0]) >= 0;
      return { name: r[0], value: r[0] === 'Font' ? theme.font : r[0] === 'Title Font' ? theme.titleFont : text ? have[r[0]] || r[1] : theme.colors[r[0]] };
    }),
    presets: presets, custom: THEME_CUSTOM, fonts: FONT_CHOICES,
    options: DEFAULT_OPTIONS.map(function (o) {
      return {
        name: o[0], value: String(values[o[0]]), meaning: o[2], choices: (o[3] || []).map(String),
        kind: String(o[1]).charAt(0) === '=' ? 'shown' : o[3] ? 'pick' : typeof o[1] === 'number' ? 'number' : 'text'
      };
    }),
    theme: appTheme_()
  };
}

/** Writes theme values and restyles every tab, as editing them on Settings does. */
function appThemeSave_(values) {
  const names = Object.keys(values);
  if (!names.length) throw new Error('Nothing was changed.');
  names.forEach(function (name) {
    const value = String(values[name]);
    const known = DEFAULT_THEME.some(function (r) { return r[0] === name; });
    const ok = name === 'Preset' ? value === THEME_CUSTOM || Object.prototype.hasOwnProperty.call(THEME_PRESETS, value)
      : THEME_TEXT_ROWS.indexOf(name) >= 0 ? FONT_CHOICES.indexOf(value) >= 0 : isHex_(value);
    if (!known || !ok) throw new Error('"' + value + '" cannot be used for ' + name + '.');
  });
  return withLock_(function () {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(TABS.SETTINGS);
    const put = function (name, value) { sh.getRange(themeRow_(name), SET.THEME_COL + 1).setValue(value); };
    if (THEME_PRESETS[values.Preset]) fillPreset_(sh, THEME_PRESETS[values.Preset]);
    names.forEach(function (name) { put(name, name === 'Preset' || THEME_TEXT_ROWS.indexOf(name) >= 0 ? values[name] : String(values[name]).toUpperCase()); });
    // A hand picked color means the preset no longer describes the theme.
    if (THEME_PRESET_KEYS.some(function (k) { return k in values; })) put('Preset', THEME_CUSTOM);
    const theme = readTheme_();
    styleWorkbook_(ss, theme);
    log_('Phone App', 'Theme changed');
    return { note: themeApplied_(theme) };
  });
}

/** One option, unless the sheet has a newer value than the phone showed. */
function appOption_(c) {
  const def = DEFAULT_OPTIONS.filter(function (o) { return o[0] === c.name; })[0];
  if (!def || String(def[1]).charAt(0) === '=') throw new Error('That option cannot be changed.');
  let value = String(c.value).trim();
  if (def[3]) {
    const at = def[3].map(String).indexOf(value);
    if (at < 0) throw new Error('"' + value + '" is not a choice for ' + def[0] + '.');
    value = def[3][at];
  } else if (typeof def[1] === 'number') {
    value = Number(value);
    if (!(value > 0) || value % 1) throw new Error(def[0] + ' needs a whole number above zero.');
  } else if (!value || /^[=+]/.test(value)) throw new Error(def[0] + ' needs some words.');
  if (String(readOptions_()[def[0]]) !== String(c.was)) throw appConflict_(def[0]);
  const range = SpreadsheetApp.getActive().getRangeByName(NAMED.OPTIONS);
  const at = range.getValues().map(function (r) { return String(r[0]).trim(); }).indexOf(def[0]);
  if (at < 0) throw new Error('That option is missing on Settings. Run Repair Workbook.');
  range.getSheet().getRange(range.getRow() + at, range.getColumn() + 1).setValue(value);
  return { note: def[0] === 'Sync Every (hours)' ? 'Saved. The timer changes the next time Repair Workbook runs.' : '' };
}
