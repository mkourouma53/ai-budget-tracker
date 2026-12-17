/**
 * Restyles every tab and chart from the Theme block on Settings. Runs by
 * itself whenever a theme cell is edited, and as part of Repair Workbook.
 */

function styleWorkbook_(ss, theme) {
  ss.getSheets().forEach(function (sh) {
    const name = sh.getName();
    if (name === TABS.YEAR) return;
    if (name === TABS.SETTINGS || name === TABS.TX || name === TABS.RULES || name.charAt(0) === '_') {
      sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily(theme.font);
    }
    if (name === TABS.SETTINGS) styleSettings_(sh, theme);
    else if (name === TABS.TX) styleTransactions_(sh, theme);
    else if (name === TABS.RULES) styleRules_(sh, theme);
    else if (name.charAt(0) === '_') styleHeaderRow_(sh, sh.getLastColumn() || 1, theme);
    else {
      // Month tabs carry their colors in formulas and charts, so they are rebuilt.
      const meta = monthMeta_(sh);
      if (meta) { rebuildMonthTab_(ss, sh, meta); return; }
    }
  });
  // Year Overview holds no data of its own, so it is rebuilt with the new colors.
  buildYearTab_(ss, theme);
  // Sidebars read the theme from here.
  PropertiesService.getDocumentProperties().setProperty('THEME', JSON.stringify(theme));
}

/** Title bar in Primary, in the title font. Merges the given range. */
function styleTitleBar_(range, theme) {
  range.merge()
    .setBackground(theme.colors['Primary'])
    .setFontColor(theme.colors['Primary Text'])
    .setFontFamily(theme.titleFont)
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
}

/** Column header row in Table Header color. */
function styleHeaderCells_(range, theme) {
  range.setBackground(theme.colors['Table Header'])
    .setFontColor('#000000')
    .setFontWeight('bold')
    .setVerticalAlignment('middle')
    .setWrap(true);
}

function styleHeaderRow_(sh, width, theme) {
  styleHeaderCells_(sh.getRange(1, 1, 1, width), theme);
}

function borders_(range, theme) {
  range.setBorder(true, true, true, true, true, true, theme.colors['Border'], SpreadsheetApp.BorderStyle.SOLID);
}

/** Outline only, no inner lines. */
function outline_(range, theme) {
  range.setBorder(true, true, true, true, null, null, theme.colors['Border'], SpreadsheetApp.BorderStyle.SOLID);
}

function styleSettings_(sh, theme) {
  sh.setHiddenGridlines(true);
  // Each block is boxed only as far down as it is in use. Categories keep a few blank lines ready.
  const blocks = [
    { col: SET.CAT_COL, width: SET.CAT_WIDTH, rows: SET.CAT_ROWS, used: dressCategoryRows_(sh) },
    { col: SET.THEME_COL, width: SET.THEME_WIDTH, rows: SET.THEME_ROWS, used: usedRows_(sh, SET.THEME_COL, SET.THEME_ROWS) },
    { col: SET.OPT_COL, width: SET.OPT_WIDTH, rows: SET.OPT_ROWS, used: usedRows_(sh, SET.OPT_COL, SET.OPT_ROWS) }
  ];
  blocks.forEach(function (b) {
    styleTitleBar_(sh.getRange(SET.TITLE_ROW, b.col, 1, b.width), theme);
    styleHeaderCells_(sh.getRange(SET.HEADER_ROW, b.col, 1, b.width), theme);
    sh.getRange(SET.HEADER_ROW, b.col, b.rows + 1, b.width).setBorder(false, false, false, false, false, false);
    borders_(sh.getRange(SET.HEADER_ROW, b.col, b.used + 1, b.width), theme);
  });
  sh.setRowHeight(SET.TITLE_ROW, 28);
  paintThemePreviews_(sh);

  sh.getRange(SET.FIRST_ROW, SET.OPT_COL + 1, SET.OPT_ROWS, 1).setHorizontalAlignment('left').setWrap(true);
  sh.getRange(SET.FIRST_ROW, SET.OPT_COL + 2, SET.OPT_ROWS, 1).setWrap(true).setFontColor('#666666');

  const widths = [170, 110, 110, 100, 90, 85, 65, 24, 130, 130, 24, 190, 230, 420];
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

/** Each color cell shows its own color. */
function paintThemePreviews_(sh) {
  const range = sh.getRange(SET.FIRST_ROW, SET.THEME_COL + 1, SET.THEME_ROWS, 1);
  const bgs = [];
  const fonts = [];
  range.getDisplayValues().forEach(function (r) {
    const v = r[0].trim();
    if (isHex_(v)) { bgs.push([v]); fonts.push([contrast_(v)]); }
    else { bgs.push([null]); fonts.push(['#000000']); }
  });
  range.setBackgrounds(bgs).setFontColors(fonts).setHorizontalAlignment('center');
  sh.getRange(SET.FIRST_ROW, SET.THEME_COL + 2, SET.THEME_ROWS, 1).setBackground(null);
}

function styleTransactions_(sh, theme) {
  sh.setHiddenGridlines(true);
  styleHeaderRow_(sh, TX_WIDTH, theme);
  const rows = sh.getMaxRows() - 1;
  const all = sh.getRange(2, 1, rows, TX_WIDTH);
  const amount = sh.getRange(2, TX.AMOUNT, rows, 1);
  const rule = function (formula, range) {
    return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setRanges([range]);
  };
  // Earlier rules win where they set the same property.
  sh.setConditionalFormatRules([
    rule('=$G2="' + STATUS.HIDDEN + '"', all).setFontColor('#999999').setStrikethrough(true).build(),
    rule('=$Q2="Yes"', all).setItalic(true).build(),
    rule('=AND(ISNUMBER($C2),$C2<0)', amount).setFontColor(theme.colors['Negative Text']).build(),
    rule('=AND($A2<>"",$G2="' + STATUS.VISIBLE + '",$H2<>TRUE)', all).setBackground(theme.colors['Unreviewed']).build(),
    rule('=AND($A2<>"",ISEVEN(ROW()))', all).setBackground(theme.colors['Band']).build()
  ]);
  const widths = [90, 260, 100, 150, 100, 85, 80, 80, 130, 90, 120, 200, 200, 160, 220, 110, 70];
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

function styleRules_(sh, theme) {
  const width = RULE_HEADERS.length;
  sh.setHiddenGridlines(true);
  styleHeaderRow_(sh, width, theme);
  const all = sh.getRange(2, 1, sh.getMaxRows() - 1, width);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A2<>"",$' + String.fromCharCode(64 + RULE.ACTIVE) + '2<>TRUE)').setRanges([all])
      .setFontColor('#999999').setStrikethrough(true).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($A2<>"",ISEVEN(ROW()))').setRanges([all])
      .setBackground(theme.colors['Band']).build()
  ]);
  [220, 100, 150, 160, 80, 90, 85, 95, 60].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}

/** Alternating white and Band backgrounds for a block of rows. */
function bandRows_(rows, width, theme) {
  const out = [];
  for (let i = 0; i < rows; i++) {
    const row = [];
    for (let c = 0; c < width; c++) row.push(i % 2 ? theme.colors['Band'] : '#FFFFFF');
    out.push(row);
  }
  return out;
}

/** Chart 1 to Chart 8 in order, then lighter and darker rounds of the same eight when more are needed. */
function seriesColors_(theme, n) {
  const rounds = [0, 0.45, -0.3, 0.7];
  const out = [];
  for (let i = 0; i < n; i++) {
    const shift = rounds[Math.floor(i / theme.chart.length) % rounds.length];
    out.push(shade_(theme.chart[i % theme.chart.length], shift));
  }
  return out;
}

/** Mixes a color toward white (amount > 0) or black (amount < 0). */
function shade_(hex, amount) {
  if (!amount) return hex;
  const target = amount > 0 ? 255 : 0;
  const k = Math.abs(amount);
  let out = '#';
  for (let i = 1; i < 7; i += 2) {
    const v = Math.round(parseInt(hex.substr(i, 2), 16) * (1 - k) + target * k);
    out += ('0' + v.toString(16)).slice(-2);
  }
  return out.toUpperCase();
}

/** Black or white, whichever reads better on the given background. */
function contrast_(hex) {
  const r = parseInt(hex.substr(1, 2), 16);
  const g = parseInt(hex.substr(3, 2), 16);
  const b = parseInt(hex.substr(5, 2), 16);
  return (0.299 * r + 0.587 * g + 0.114 * b) > 150 ? '#000000' : '#FFFFFF';
}
