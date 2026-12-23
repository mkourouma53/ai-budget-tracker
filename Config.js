/**
 * Constants shared by every file. Nothing here is a secret: keys and tokens
 * live in Script Properties only.
 */

const TABS = {
  YEAR: 'Year Overview',
  TX: 'Transactions',
  RULES: 'Rules',
  SETTINGS: 'Settings',
  IMPORTS: '_Imports',
  BUDGETS: '_Budgets',
  LOG: '_Log'
};

// Transactions tab columns, 1-based.
const TX = {
  DATE: 1, DESC: 2, AMOUNT: 3, CATEGORY: 4, TYPE: 5, MONTH: 6, STATUS: 7,
  REVIEWED: 8, ACCOUNT: 9, SOURCE: 10, LINKED: 11, NOTES: 12, ID: 13,
  MKEY: 14, PLAID_CAT: 15, CAT_SOURCE: 16, PENDING: 17
};
const TX_WIDTH = 17;
const TX_HEADERS = [
  'Date', 'Description', 'Amount', 'Category',
  '={"Type";ARRAYFORMULA(IF(D2:D="",,IFERROR(VLOOKUP(D2:D,SettingsCategories,2,FALSE))))}',
  '={"Month";ARRAYFORMULA(IF(A2:A="",,EOMONTH(A2:A,-1)+1))}',
  'Status', 'Reviewed', 'Account', 'Source', 'Linked To', 'Notes',
  'Transaction ID', 'Merchant Key', 'Plaid Category', 'Category Source', 'Pending'
];

// Rules tab columns, 1-based.
// Account limits a rule to one bank or account. Blank means any account.
const RULE = {
  MATCH: 1, MATCH_TYPE: 2, ACCOUNT: 3, CATEGORY: 4, ALSO_HIDE: 5, CREATED_BY: 6,
  TIMES_USED: 7, LAST_USED: 8, ACTIVE: 9
};
const RULE_HEADERS = ['Match', 'Match Type', 'Account', 'Category', 'Also Hide', 'Created By', 'Times Used', 'Last Used', 'Active'];

const TYPES = ['Expenses', 'Investments', 'Savings', 'Income', 'Taxes', 'Transfer'];
const STATUS = { VISIBLE: 'Visible', HIDDEN: 'Hidden' };

// Settings tab: three blocks side by side so each can grow downward.
const SET = {
  TITLE_ROW: 1, HEADER_ROW: 2, FIRST_ROW: 3,
  CAT_COL: 1, CAT_WIDTH: 7, CAT_ROWS: 100,
  THEME_COL: 9, THEME_WIDTH: 2, THEME_ROWS: 30,
  OPT_COL: 12, OPT_WIDTH: 3, OPT_ROWS: 30,
  ACTIVE_COL: 16
};
const CAT_HEADERS = ['Category', 'Type', 'Default Budget', 'Tax Status', 'Set Aside %', 'Shareable', 'Active'];
const NAMED = {
  CATEGORIES: 'SettingsCategories',
  THEME: 'SettingsTheme',
  OPTIONS: 'SettingsOptions',
  ACTIVE: 'ActiveCategories'
};

const DEFAULT_THEME = [
  ['Preset', 'Forest Green'],
  ['Primary', '#1F5C46'],
  ['Primary Text', '#FFFFFF'],
  ['Accent', '#B7E1CD'],
  ['Accent Text', '#1F5C46'],
  ['Table Header', '#E8F0EC'],
  ['Band', '#F6F8F7'],
  ['Input', '#FFF2CC'],
  ['Unreviewed', '#FCE8B2'],
  ['Good', '#B7E1CD'],
  ['Bad', '#F4CCCC'],
  ['Negative Text', '#CC0000'],
  ['Border', '#B7B7B7'],
  ['Chart 1', '#4285F4'],
  ['Chart 2', '#EA4335'],
  ['Chart 3', '#FBBC04'],
  ['Chart 4', '#34A853'],
  ['Chart 5', '#FF6D01'],
  ['Chart 6', '#46BDC6'],
  ['Chart 7', '#7BAAF7'],
  ['Chart 8', '#F07B72'],
  ['Title Font', 'Montserrat'],
  ['Font', 'Arial']
];
const THEME_TEXT_ROWS = ['Preset', 'Title Font', 'Font'];   // the theme rows that are not colors

// Choosing a preset on Settings fills these six colors and restyles the workbook.
const THEME_PRESET_KEYS = ['Primary', 'Primary Text', 'Accent', 'Accent Text', 'Table Header', 'Band'];
const THEME_PRESETS = {
  'Forest Green': ['#1F5C46', '#FFFFFF', '#B7E1CD', '#1F5C46', '#E8F0EC', '#F6F8F7'],
  'Emerald': ['#0B6E4F', '#FFFFFF', '#BFE8D6', '#0B6E4F', '#E3F4EC', '#F4FAF7'],
  'Sage': ['#6B8F71', '#FFFFFF', '#D5E3D6', '#3F5E45', '#EAF1EA', '#F6F9F6'],
  'Olive': ['#5B6B2F', '#FFFFFF', '#DDE5C1', '#3E4A1F', '#EEF2E0', '#F8FAF1'],
  'Teal': ['#00696B', '#FFFFFF', '#B2DFDB', '#004D4F', '#E0F2F1', '#F3FAFA'],
  'Ocean': ['#0B5394', '#FFFFFF', '#BBD7F0', '#083D6E', '#E1EDF8', '#F4F8FC'],
  'Sky': ['#3D85C6', '#FFFFFF', '#CFE2F3', '#1C4587', '#E8F1FA', '#F6FAFD'],
  'Navy': ['#1F3A5F', '#FFFFFF', '#C9DAF8', '#1F3A5F', '#E6ECF5', '#F5F7FA'],
  'Midnight': ['#14213D', '#FFFFFF', '#C5CAE9', '#14213D', '#E8EAF6', '#F5F6FB'],
  'Indigo': ['#3F3D8F', '#FFFFFF', '#D1D0F0', '#2C2A6B', '#EBEAF8', '#F7F7FD'],
  'Lavender': ['#6B5B95', '#FFFFFF', '#DCD3F0', '#4A3D73', '#EEEAF7', '#F8F6FC'],
  'Plum': ['#6A1B5E', '#FFFFFF', '#E6C5E0', '#4A1042', '#F5E6F2', '#FBF5FA'],
  'Burgundy': ['#7B1E3A', '#FFFFFF', '#EBC4CF', '#5A1229', '#F7E6EB', '#FCF5F7'],
  'Blush Pink': ['#B5657A', '#FFFFFF', '#F8D7DF', '#8C3F55', '#FBE9ED', '#FDF6F8'],
  'Rose Gold': ['#B76E79', '#FFFFFF', '#F4D9D0', '#8A4B55', '#FAEBE6', '#FDF7F5'],
  'Coral': ['#E0604F', '#FFFFFF', '#FAD1CA', '#A63A2C', '#FCE8E5', '#FEF6F5'],
  'Peach': ['#E08A5B', '#FFFFFF', '#FBDCC8', '#9C5328', '#FDEEE3', '#FEF8F3'],
  'Terracotta': ['#A0522D', '#FFFFFF', '#F6D5C3', '#7A3B1E', '#FAEDE5', '#FDF8F5'],
  'Mocha': ['#5D4037', '#FFFFFF', '#D7CCC8', '#3E2723', '#EFEBE9', '#F9F7F6'],
  'Sand': ['#A68A64', '#FFFFFF', '#EADFCB', '#6B5536', '#F5EFE3', '#FBF8F2'],
  'Gold': ['#B8860B', '#FFFFFF', '#F5E3A8', '#7A5A00', '#FAF1D4', '#FDF9EC'],
  'Black Gold': ['#1C1C1C', '#E6C35C', '#F2E2A9', '#1C1C1C', '#EFEFEF', '#F8F8F8'],
  'Charcoal Gold': ['#2B2B2B', '#F5D98B', '#F5E6B8', '#2B2B2B', '#EFEFEF', '#F8F8F8'],
  'Graphite': ['#424242', '#FFFFFF', '#E0E0E0', '#212121', '#EEEEEE', '#F7F7F7'],
  'Slate': ['#37474F', '#FFFFFF', '#CFD8DC', '#263238', '#ECEFF1', '#F7F9FA'],
  'Mono': ['#000000', '#FFFFFF', '#E0E0E0', '#000000', '#F0F0F0', '#FAFAFA']
};
const THEME_CUSTOM = 'Custom';

// Offered in each color cell's dropdown. Any other hex can still be typed.
const COLOR_CHOICES = [
  '#FFFFFF', '#F8F8F8', '#EFEFEF', '#D9D9D9', '#B7B7B7', '#666666', '#2B2B2B', '#000000',
  '#1F5C46', '#34A853', '#0B8043', '#B7E1CD', '#E8F0EC', '#F6F8F7',
  '#1F3A5F', '#4285F4', '#7BAAF7', '#C9DAF8', '#E6ECF5', '#46BDC6',
  '#B5657A', '#F07B72', '#EA4335', '#CC0000', '#F4CCCC', '#F8D7DF',
  '#6B5B95', '#8E7CC3', '#DCD3F0', '#EEEAF7',
  '#A0522D', '#FF6D01', '#F6D5C3', '#FBBC04', '#FCE8B2', '#FFF2CC',
  '#37474F', '#CFD8DC', '#ECEFF1'
];
const FONT_CHOICES = ['Arial', 'Roboto', 'Montserrat', 'Lato', 'Poppins', 'Nunito', 'Inter', 'Open Sans', 'Oswald', 'Raleway', 'Bebas Neue', 'Georgia', 'Playfair Display', 'Merriweather', 'Lora', 'DM Serif Display'];

const AI_MODELS = {
  'Claude Fable 5.1': 'claude-fable-5-1',
  'Claude Opus 5.5': 'claude-opus-5-5',
  'Claude Sonnet 5.5': 'claude-sonnet-5-5',
  'Claude Haiku 5.5': 'claude-haiku-5-5'
};

// [name, default, meaning, dropdown choices or null]
const DEFAULT_OPTIONS = [
  ['Date To Use', 'Authorized', 'Authorized date when Plaid has one, else posted date. Alternative: Posted', ['Authorized', 'Posted']],
  ['Include Pending', 'Yes', 'Sync pending transactions and replace them when they post', ['Yes', 'No']],
  ['Sync Every (hours)', 6, 'Timer trigger interval, as a backup to webhooks', [1, 2, 4, 6, 8, 12]],
  ['History Days', 730, 'Days requested when a bank is first connected', null],
  ['Connect Grace Minutes', 60, 'Minutes before a new bank is treated as done importing if the webhook never arrives', null],
  ['Repayment Look Back Days', 30, 'How many days before or after a repayment to look for the expense it covers', null],
  ['Repayment Apps', 'zelle, venmo, cash app, cashapp, square cash, paypal, apple cash', 'Words that mark a transaction as a person to person payment', null],
  ['AI Enabled', 'Yes', 'Turns the assistant, AI category suggestions and PDF reading on or off', ['Yes', 'No']],
  ['AI Model', 'Claude Sonnet 5.5', 'Model used for every AI call', Object.keys(AI_MODELS)],
  ['AI Category Suggestions', 'Yes', 'Ask AI for a category when no rule matches, shown as a suggestion in Review', ['Yes', 'No']],
  ['AI Calls This Month', '=COUNTIFS(\'_Log\'!B:B,"AI",\'_Log\'!A:A,">="&(EOMONTH(TODAY(),-1)+1))', 'Running count from the log. Each call is billed to your Anthropic account', null]
];

// Plaid primary category -> budget category. INCOME and transfers are handled in code.
// A mapping only applies while a category of that name exists on Settings.
const PLAID_CATEGORY_MAP = {
  FOOD_AND_DRINK: 'Food',
  TRANSPORTATION: 'Travel',
  TRAVEL: 'Travel',
  PERSONAL_CARE: 'Self Care',
  MEDICAL: 'Health',
  ENTERTAINMENT: 'Entertainment',
  RENT_AND_UTILITIES: 'Utilities',
  LOAN_PAYMENTS: 'Loan',
  TRANSFER_IN: 'Transfer',
  TRANSFER_OUT: 'Transfer'
};
const PLAID_TRANSFER_PREFIXES = [
  'TRANSFER_OUT_ACCOUNT_TRANSFER',
  'TRANSFER_IN_ACCOUNT_TRANSFER',
  'LOAN_PAYMENTS_CREDIT_CARD_PAYMENT'
];
const DEFAULT_CATEGORY = 'Miscellaneous';
const REPAYMENT_CATEGORY = 'Repayment';
const TRANSFER_CATEGORY = 'Transfer';
const WAGES_CATEGORY = 'Paycheck';

// Starting point for a new workbook. Everything here can be changed on the
// Settings and Rules tabs afterwards. Seed order matters: rules are matched
// top to bottom, so Credit Card Payment sits above Investments (a card
// payment to a brokerage must not count as investing).
// { name, type, taxStatus, setAside, shareable, words }
const STARTER_CATEGORIES = [
  { name: 'Housing', type: 'Expenses', words: ['rent', 'mortgage'] },
  { name: 'Utilities', type: 'Expenses', words: ['electric', 'water', 'gas company', 'utility'] },
  { name: 'Groceries', type: 'Expenses', words: ['grocery', 'supermarket', 'market'] },
  { name: 'Food', type: 'Expenses', shareable: true, words: ['restaurant', 'cafe', 'coffee', 'pizza', 'grill', 'doordash', 'grubhub'] },
  { name: 'Travel', type: 'Expenses', shareable: true, words: ['airline', 'hotel', 'airbnb', 'uber', 'lyft', 'transit', 'parking'] },
  { name: 'Car', type: 'Expenses', words: ['auto service', 'oil change', 'car wash', 'tire'] },
  { name: 'Subscriptions', type: 'Expenses', words: ['subscription', 'recurring payment', 'spotify', 'netflix', 'hulu'] },
  { name: 'Health', type: 'Expenses', words: ['doctor', 'pharmacy', 'clinic', 'dental'] },
  { name: 'Self Care', type: 'Expenses', words: ['salon', 'barber', 'spa'] },
  { name: 'Gym', type: 'Expenses', words: ['gym', 'fitness'] },
  { name: 'Entertainment', type: 'Expenses', shareable: true, words: ['cinema', 'theatre', 'concert', 'bar'] },
  { name: 'Clothes', type: 'Expenses', words: ['clothing', 'apparel'] },
  { name: 'Education', type: 'Expenses', words: ['tuition', 'course', 'school'] },
  { name: 'Loan', type: 'Expenses', words: ['student loan', 'loan payment'] },
  { name: 'Gifts', type: 'Expenses', shareable: true, words: ['gift', 'flowers'] },
  { name: 'Repayment', type: 'Expenses', words: [] },
  { name: 'Miscellaneous', type: 'Expenses', words: [] },
  { name: 'Credit Card Payment', type: 'Transfer', words: ['card payment', 'online payment', 'payment thank you', 'autopay'] },
  { name: 'Stocks', type: 'Investments', words: ['brokerage'] },
  { name: '401K', type: 'Investments', words: [] },
  { name: 'Savings', type: 'Savings', words: ['savings transfer'] },
  { name: 'Transfer', type: 'Transfer', words: [] },
  { name: 'Paycheck', type: 'Income', taxStatus: 'After Tax', words: ['payroll', 'direct deposit'] },
  { name: 'Freelance', type: 'Income', taxStatus: 'Before Tax', setAside: 25, words: [] },
  { name: 'Federal Tax', type: 'Taxes', words: ['irs'] },
  { name: 'State Tax', type: 'Taxes', words: [] },
  { name: 'Social Security', type: 'Taxes', words: [] },
  { name: 'Medicare', type: 'Taxes', words: [] }
];

// Finance menu. Day to day actions sit at the top level; things used rarely
// sit in a submenu. An item only appears once its handler exists, so the menu
// grows as each build stage lands. Theme, category and rule changes apply
// themselves, so they have no menu items.
const MENU_TOP = [
  ['New Month', 'newMonth'], ['Review', 'openReview'], ['Sync Now', 'syncNow'],
  ['Import Statement', 'importStatement'], ['Upload Pay Stub', 'uploadPayStub'], ['Ask AI', 'openAssistant']
];
const MENU_SUBS = [
  { name: 'Banks', items: [['Connect Bank', 'connectBank'], ['Connection Status', 'connectionStatus'],
    ['Fix Connection', 'fixConnection'], ['Disconnect Bank', 'disconnectBank']] },
  { name: 'Setup', items: [['API Keys', 'apiKeys'], ['Update Webhooks', 'updateWebhooks'],
    ['Phone App', 'phoneApp'], ['Repair Workbook', 'repairWorkbook'], ['View Log', 'viewLog']] }
];

// Installable triggers. Like the menu, each is installed once its handler exists.
// kind: 'edit' | 'change' | 'timer'
const TRIGGER_SPECS = [
  { fn: 'handleEdit', kind: 'edit' },
  { fn: 'handleChange', kind: 'change' },
  { fn: 'syncTimer', kind: 'timer' }
];

const PROP = {
  PLAID_CLIENT_ID: 'PLAID_CLIENT_ID',
  PLAID_SECRET: 'PLAID_SECRET',
  PLAID_ENV: 'PLAID_ENV',
  ANTHROPIC_KEY: 'ANTHROPIC_API_KEY',
  CLIENT_USER_ID: 'CLIENT_USER_ID',
  WEBAPP_URL: 'WEBAPP_URL'
};

const LOG_MAX_ROWS = 500;

// Dropdowns and checkboxes are kept on the rows in use plus this many blank lines ready to type into,
// so empty rows stay empty.
const SPARE_ROWS = 5;

// Month tab: every cell position lives here.
// Left block B:F holds the stacked tables and the transaction list.
// Right block H:N holds Income Allocation, Expenses and Daily Funds.
const LAYOUT = {
  META_CELL: 'A1',          // hidden column A: layout note in A1, list transaction ids below
  ID_COL: 1,
  LEFT_COL: 2,
  RIGHT_COL: 8,
  HELPER_COL: 16,           // P:Q, a sliver wide with white text, feed two charts (charts ignore hidden columns)
  LAST_COL: 17,
  COL_WIDTHS: [20, 90, 210, 140, 95, 95, 16, 130, 80, 80, 80, 80, 80, 80, 16, 5, 5],
  BANNER_ROW: 2,
  MONTH_CELL: '$B$2',
  MONTH_ROW: 2, MONTH_COL: 2,
  BUTTONS: [
    { key: 'review', fn: 'openReview', col: 11 },      // K:L
    { key: 'askai', fn: 'openAssistant', col: 13 }     // M:N
  ],
  KPI_LABEL_ROW: 5,
  KPI_VALUE_ROW: 6,
  KPI: [
    { key: 'income', label: 'INCOME', col: 2, span: 2 },
    { key: 'budget', label: 'BUDGET', col: 4, span: 3 },
    { key: 'spent', label: 'AMOUNT SPENT', col: 8, span: 2 },
    // Signed cards: Good color at zero or more, Bad color with red figures below zero.
    { key: 'left', label: 'LEFT TO SPEND', col: 10, span: 2, signed: true },
    { key: 'saved', label: 'AMOUNT SAVED', col: 12, span: 3, signed: true }
  ],
  RING_ROW: 5,              // helper rows for the Left To Spend ring
  ROW_PX: 21,
  CHART_GAP: 12,
  // Top group, where income comes from and where it is meant to go. Both columns end on the same row:
  //   left    Income Allocation chart, Income, Taxes
  //   right   Income Allocation table, Budget vs Actual chart, Investments, Savings
  // Bottom group, spending and the long lists:
  //   band B  Expenses table (right) beside its three charts (left)
  //   band C  Transactions list (left) beside Daily Cash Flow above Daily Funds (right)
  BODY_ROW: 8,
  TOP_CHART_MIN_ROWS: 9,
  PAIR_ROWS: 11,            // Left To Spend and Expenses Percentage sit side by side above Expenses Spend
  BAND_B_MIN_ROWS: 22,
  DAILY_CHART_ROWS: 11,
  // Logical column -> how many sheet columns it spans
  SPANS_LEFT: [2, 1, 1, 1],        // Income
  SPANS_SMALL_RIGHT: [3, 1, 1, 2], // Investments, Savings
  SPANS_TAXES: [3, 1, 1],
  SPANS_RIGHT: [2, 1, 1, 1, 2],    // Income Allocation
  SPANS_EXPENSES: [2, 1, 1, 1, 1, 1],  // ... Remaining, Used bar, Used %
  SPANS_DAILY: [1, 1, 1, 1, 1, 1, 1],
  LIST: { DATE: 2, DESC: 3, CATEGORY: 4, AMOUNT: 5, HIDE: 6, WIDTH: 5 },
  ADD_ROWS: 5
};
