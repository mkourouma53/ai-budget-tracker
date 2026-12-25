/**
 * Everything that talks to the Anthropic Messages API: the request helper,
 * the assistant's tools and tool loop, category suggestions, and reading pay
 * stubs and PDF statements.
 *
 * The key lives in Script Properties. The assistant can read everything the
 * owner sees on the sheet: transactions with their account names, rules,
 * settings, bank connection status and the log. Keys, bank access tokens and
 * the web app URL are never read by any tool.
 * Uploaded pay stubs and PDFs are sent whole, and the dialogs say so first.
 * Each call is logged with its feature name and token counts, never content.
 */

const AI_URL = 'https://api.anthropic.com/v1/messages';
const AI_MAX_ROUNDS = 8;
const AI_SUGGEST_BATCH = 60;
const AI_SUGGEST_MAX_BATCHES = 2;
const CHAT_PROP = 'ASSISTANT_CHAT';
const CHAT_KEEP = 12;                    // messages remembered between questions

/** True when AI is switched on and a key is saved. */
function aiAvailable_() {
  return optionYes_(readOptions_(), 'AI Enabled') &&
    !!PropertiesService.getScriptProperties().getProperty(PROP.ANTHROPIC_KEY);
}

function aiConfig_() {
  const options = readOptions_();
  if (!optionYes_(options, 'AI Enabled')) {
    throw new Error('AI is switched off. Set "AI Enabled" to Yes on the Settings tab to use this.');
  }
  const key = PropertiesService.getScriptProperties().getProperty(PROP.ANTHROPIC_KEY);
  if (!key) throw new Error('The Anthropic API key is not set yet. Choose Finance > Setup > API Keys.');
  const name = String(options['AI Model']).trim();
  const model = AI_MODELS[name];
  if (!model) throw new Error('"' + name + '" is not a model this workbook knows. Pick one from the AI Model dropdown on Settings.');
  return { key: key, model: model };
}

/**
 * One Messages API call. Adds the model and headers, retries once when the
 * API is busy, logs token counts, and throws a plain worded error otherwise.
 * @param {string} feature short name for the log, e.g. "Assistant"
 * @param {Object} body messages, system, tools, max_tokens, output_config
 */
function aiCall_(feature, body) {
  const cfg = aiConfig_();
  const payload = { model: cfg.model, max_tokens: 16000 };
  Object.keys(body).forEach(function (k) { payload[k] = body[k]; });
  const headers = { 'x-api-key': cfg.key, 'anthropic-version': '2023-06-01' };
  // If a safety check declines a request, let the API retry it on the model
  // Anthropic recommends. Haiku has no such fallback.
  if (cfg.model.indexOf('haiku') < 0) {
    headers['anthropic-beta'] = 'server-side-fallback-2026-07-01';
    payload.fallbacks = 'default';
  }
  const request = {
    method: 'post',
    contentType: 'application/json',
    headers: headers,
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  let res = UrlFetchApp.fetch(AI_URL, request);
  if (res.getResponseCode() === 429 || res.getResponseCode() >= 500) {
    Utilities.sleep(3000);
    res = UrlFetchApp.fetch(AI_URL, request);
  }
  const code = res.getResponseCode();
  let data = {};
  try { data = JSON.parse(res.getContentText()); } catch (err) { /* handled below */ }
  if (code >= 400 || data.type === 'error') {
    const detail = (data.error && data.error.message) || ('HTTP ' + code);
    const type = (data.error && data.error.type) || ('http_' + code);
    log_('Error', 'AI ' + feature + ': ' + type);
    if (code === 401) throw new Error('Anthropic did not accept the API key. Re-enter it in Finance > Setup > API Keys.');
    if (code === 429) throw new Error('Anthropic is rate limiting this key right now. Try again in a minute.');
    if (code >= 500) throw new Error('Anthropic is having trouble right now. Try again in a minute.');
    throw new Error('The AI request was not accepted: ' + detail);
  }
  const usage = data.usage || {};
  log_('AI', feature + ': ' + (usage.input_tokens || 0) + ' in, ' + (usage.output_tokens || 0) + ' out tokens');
  if (data.stop_reason === 'refusal') throw new Error('The AI declined that request.');
  return data;
}

function aiText_(data) {
  return (data.content || [])
    .filter(function (b) { return b.type === 'text'; })
    .map(function (b) { return b.text; })
    .join('\n').trim();
}

/** A call whose answer must be JSON matching `schema`. */
function aiJson_(feature, content, schema, system) {
  const data = aiCall_(feature, {
    system: system,
    messages: [{ role: 'user', content: content }],
    output_config: { effort: 'low', format: { type: 'json_schema', schema: schema } }
  });
  if (data.stop_reason === 'max_tokens') throw new Error('That was too long to read in one go. Try a shorter file.');
  try { return JSON.parse(aiText_(data)); }
  catch (err) { throw new Error('The AI answer could not be read. Try again.'); }
}

// ----------------------------------------------------------- Assistant chat

function openAssistant() {
  runAction_('Ask AI', function () {
    aiConfig_();
    const ss = SpreadsheetApp.getActive();
    const meta = monthMeta_(ss.getActiveSheet());
    const theme = readTheme_();
    const template = HtmlService.createTemplateFromFile('AssistantSidebar');
    template.boot = JSON.stringify({
      month: meta ? meta.month : monthKey_(new Date()),
      monthLabel: monthLabel_(meta ? monthKeyToDate_(meta.month) : new Date()),
      colors: theme.colors,
      font: theme.font
    });
    SpreadsheetApp.getUi().showSidebar(template.evaluate().setTitle('Ask AI'));
  });
}

/** The conversation so far, so closing the sidebar does not lose it. */
function assistantHistory() {
  requireEditor_();
  return readChat_();
}

function assistantNewChat() {
  requireEditor_();
  return assistantNewChat_();
}

function assistantNewChat_() {
  PropertiesService.getUserProperties().deleteProperty(CHAT_PROP);
  return true;
}

function readChat_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty(CHAT_PROP) || '[]'); }
  catch (err) { return []; }
}

function saveChat_(chat) {
  let keep = chat.slice(-CHAT_KEEP);
  // One property holds about 9,000 characters.
  while (keep.length > 2 && JSON.stringify(keep).length > 8500) keep = keep.slice(2);
  PropertiesService.getUserProperties().setProperty(CHAT_PROP, JSON.stringify(keep));
}

/**
 * One question from the sidebar. Runs the tool loop and returns the answer
 * with any proposals the assistant made. Nothing is written here.
 * @param {string} question
 * @param {string} month the month tab the sidebar was opened from, "2026-07"
 * @return {{text:string, proposals:Array}}
 */
function assistantAsk(question, month) {
  requireEditor_();
  return assistantAsk_(question, month);
}

function assistantAsk_(question, month) {
  question = String(question || '').trim();
  if (!question) throw new Error('Type a question first.');
  const chat = readChat_();
  const ctx = aiToolContext_();
  const proposals = [];
  const messages = chat.map(function (m) { return { role: m.role, content: m.text }; });
  messages.push({ role: 'user', content: question });

  let text = '';
  for (let round = 0; round < AI_MAX_ROUNDS; round++) {
    const data = aiCall_('Assistant', {
      system: assistantSystem_(ctx, month),
      tools: ASSISTANT_TOOLS,
      messages: messages,
      output_config: { effort: 'medium' }
    });
    // If the request fell back to another model part way, the blocks before
    // the switch that only the first model can read are left out when echoing.
    const content = data.content || [];
    let boundary = -1;
    content.forEach(function (b, i) { if (b.type === 'fallback') boundary = i; });
    const echoed = content.filter(function (b, i) { return i > boundary || b.type === 'text'; });
    const calls = echoed.filter(function (b) { return b.type === 'tool_use'; });
    text = aiText_({ content: echoed });
    if (data.stop_reason !== 'tool_use' || !calls.length) break;

    messages.push({ role: 'assistant', content: echoed });
    messages.push({
      role: 'user',
      content: calls.map(function (call) {
        let result;
        let failed = false;
        try { result = runAssistantTool_(ctx, call.name, call.input || {}, proposals); }
        catch (err) { result = { error: err.message || String(err) }; failed = true; }
        const block = { type: 'tool_result', tool_use_id: call.id, content: JSON.stringify(result) };
        if (failed) block.is_error = true;
        return block;
      })
    });
    if (round === AI_MAX_ROUNDS - 1) text = text || 'That took more steps than I am allowed. Try a narrower question.';
  }
  if (!text) text = proposals.length ? 'Here is what I suggest.' : 'I could not find an answer to that.';

  chat.push({ role: 'user', text: question });
  chat.push({ role: 'assistant', text: text });
  saveChat_(chat);
  return { text: text, proposals: proposals };
}

function assistantSystem_(ctx, month) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const cats = ctx.cats.filter(function (k) { return k.active; })
    .map(function (k) { return k.name + ' (' + k.type + ')'; }).join(', ');
  return [
    'You are the assistant inside a personal budget spreadsheet. You help its one owner understand their own money.',
    'Today is ' + Utilities.formatDate(new Date(), tz, 'EEEE, MMMM d, yyyy') + '. The month tab they have open is ' + month + '.',
    '',
    'Every figure you state must come from a tool result in this conversation. The tools read the same transactions the spreadsheet\'s tables do, so your numbers will match what the owner sees. If the tools return nothing for what was asked, say the data is missing rather than estimating.',
    '',
    'How amounts are stored:',
    '- Spending, investment contributions, savings contributions and taxes are positive.',
    '- Income is positive.',
    '- Refunds and repayments from friends are negative and carry the category of the expense they reduce, so a category total is already the owner\'s real share.',
    '- Transfers between the owner\'s own accounts and hidden transactions are never counted, and the tools already leave them out.',
    '',
    'Categories: ' + cats + '.',
    '',
    'You cannot change anything yourself. When a change would help (recategorizing transactions, adding a rule, linking a repayment or refund to its expense, changing a budget, hiding a duplicate), call propose_action. Before proposing, look the transactions up in this turn so the proposal matches their current category and state.' + ' ' +
    ' The owner sees each proposal as a card with Apply and Dismiss, and nothing is written unless they press Apply, so describe proposals as suggestions.',
    '',
    'Be concise. Answer the question directly and include only what is needed to support the answer. Skip general background, caveats and advice unless asked or unless they change the answer. If data is missing, say so once and say where to check. Give more detail only when the question needs it, such as a breakdown or an explanation of how something works.',
    'Write for a narrow sidebar: plain language, dollar amounts with two decimals, no tables and no headings. Tax figures are simple estimates from the set aside percentages, not tax advice; say so briefly when you give one.',
    '',
    'You can look up rules, settings, bank connections and the log with your tools, and you can explain how the workbook works from this guide:',
    WORKBOOK_GUIDE
  ].join('\n');
}

/** How the workbook works, so the assistant can explain any menu item or button. */
const WORKBOOK_GUIDE = [
  '- Tabs: Transactions is the master record of every transaction; every table and chart is a formula over it. Each month tab has income, taxes, investments, savings and expenses tables with budgets, charts, and an editable transaction list whose edits write back to Transactions. Year Overview sums the months. Rules holds categorization rules. Settings holds categories, theme and options.',
  '- Finance > New Month: builds the tab for a month. Review: opens the review sidebar. Sync Now: pulls new transactions from every connected bank now. Import Statement: loads CSV, OFX, QFX or PDF statements, skipping rows already present. Upload Pay Stub: turns a net paycheck into gross pay, taxes and deductions. Ask AI: this assistant.',
  '- Finance > Banks: Connect Bank links a bank through Plaid. Connection Status shows each bank\'s state and last sync. Fix Connection reopens the bank login when a bank needs it (for example after a password change, new card, or a bank merger). Disconnect Bank stops syncing a bank; its transactions stay.',
  '- Finance > Setup: API Keys stores the Plaid and Anthropic keys and the web app URL. Update Webhooks points every bank at the current web app URL. Repair Workbook rebuilds tabs, dropdowns and charts without touching transactions or budgets. View Log shows the log tab.',
  '- Syncing: Plaid notifies the workbook through a webhook when a bank has new transactions; a timer on Settings (Sync Every) is a backup. Banks report new transactions a few times a day, so they can arrive hours or days after the purchase, and pending ones are replaced when they post.',
  '- Categorizing: a rule first (merchant rules, then keyword rules), then transfer detection, then repayment detection for person to person apps, then the bank\'s category, then an AI suggestion. Changing a category on a transaction saves a merchant rule and applies it to past and future rows.',
  '- Review: new transactions wait unreviewed (highlighted) until approved. Show transactions lists everything waiting, transfers and card payments included. Show reviewed lists everything already reviewed. Ticking rows in the list allows approving them or adding them to a group together. Hide removes a row from every total without deleting it. Repayments and refunds are linked to the expense they offset and take its category; they stay in step if the expense\'s category changes.',
  '- Dates: a date changed by hand on Transactions, a month list or a Review card stays through syncs; Use bank date on the Review card undoes it. Amounts on bank rows cannot be changed.',
  '- Groups: transactions can be grouped in Review (Add to a group), for a trip for example. The group shows as one row with its transactions under it, every member takes the group\'s category, and a repayment can be linked to one member or the whole group. Groups are not rules.',
  '- Account rules: a rule with an Account on the Rules tab only applies to that account (words from the account or bank name, or its last four digits) and beats a rule without one. The Account column is a dropdown of the accounts on the Transactions tab. In Review, changing a category offers: this merchant on every account, this merchant from this account only, or just this transaction. Changing a category on the month list or Transactions saves a rule for every account, unless the same merchant has a different settled category on another account, in which case it is saved for this account only.',
  '- Month cards: Budget, Amount Spent and Left To Spend are expenses only. Amount Saved is income less taxes and expenses, so investments and savings count as saved.',
  '- Duplicates: a row from both a statement and a bank sync is merged automatically when the account last four, amount and date (within two days) match.',
  '- Taxes: income marked Before Tax on Settings gets an estimated set aside at its percentage, shown on month tabs and the Year Overview.'
].join('\n');

const ASSISTANT_TOOLS = [
  {
    name: 'get_month_summary',
    description: 'Totals for one month: income, taxes, investments, savings and expenses, plus budget, actual and remaining for every category with activity or a budget. Use this for any question about how a month is going.',
    input_schema: {
      type: 'object',
      properties: { month: { type: 'string', description: 'The month as YYYY-MM' } },
      required: ['month']
    }
  },
  {
    name: 'query_transactions',
    description: 'Lists individual transactions matching the filters, newest first, with a count and sum of everything that matched. Use it to see what makes up a total, to find specific purchases, or to get transaction ids for a proposal. Hidden transactions and transfers are left out unless status says otherwise.',
    input_schema: {
      type: 'object',
      properties: {
        start_date: { type: 'string', description: 'First day to include, YYYY-MM-DD' },
        end_date: { type: 'string', description: 'Last day to include, YYYY-MM-DD' },
        category: { type: 'string', description: 'Exact category name' },
        text: { type: 'string', description: 'Words to look for in the description, account name, bank name or notes, case insensitive' },
        min_amount: { type: 'number' },
        max_amount: { type: 'number' },
        status: { type: 'string', enum: ['Visible', 'Hidden', 'Any'], description: 'Defaults to Visible' },
        limit: { type: 'integer', description: 'Rows to return, at most 200. Defaults to 50' }
      }
    }
  },
  {
    name: 'get_category_history',
    description: 'Monthly totals of one category over the last N months, oldest first. Use it for trends and "since" questions.',
    input_schema: {
      type: 'object',
      properties: {
        category: { type: 'string', description: 'Exact category name' },
        months: { type: 'integer', description: 'How many months back, counting the current one. At most 36' }
      },
      required: ['category', 'months']
    }
  },
  {
    name: 'get_recurring',
    description: 'Merchants that repeat monthly with similar amounts over the last six months: subscriptions and regular bills, with their usual day of the month and usual amount.',
    input_schema: { type: 'object', properties: {} }
  },
  {
    name: 'forecast_month',
    description: 'Where a month is heading: spent so far, recurring bills still expected, and a projection from average daily spending for the days left. Use it for "am I on track" questions.',
    input_schema: {
      type: 'object',
      properties: { month: { type: 'string', description: 'The month as YYYY-MM' } },
      required: ['month']
    }
  },
  {
    name: 'get_tax_status',
    description: 'Estimated tax for a year: what the set aside percentages say is owed on Before Tax income, what has been paid, and the next quarterly due date.',
    input_schema: {
      type: 'object',
      properties: { year: { type: 'integer', description: 'Four digit year' } },
      required: ['year']
    }
  },
  {
    name: 'get_rules',
    description: 'Every rule on the Rules tab: what it matches, how (Merchant is the exact merchant, Contains is whole words), the account it is limited to (any, or words from an account or bank name), the category it sets, whether it also hides, how often it has been used, and whether it is active. Use it to explain why a transaction got its category or before proposing a rule.',
    input_schema: { type: 'object', properties: {} }
  },
  {
    name: 'get_settings',
    description: 'The Settings tab: every category with its type, default budget, tax status, set aside percent, shareable and active flags, plus every option with its value and meaning.',
    input_schema: { type: 'object', properties: {} }
  },
  {
    name: 'get_bank_connections',
    description: 'Each connected bank: its name, state (OK, importing history, or the error that needs fixing), last sync time, and the accounts it provides. Use it for any question about connections, missing or late transactions, or which bank an account belongs to.',
    input_schema: { type: 'object', properties: {} }
  },
  {
    name: 'get_log',
    description: 'Recent log entries, newest first: syncs with counts, imports, repairs, errors and AI calls. Use it to explain when something happened or why something failed.',
    input_schema: {
      type: 'object',
      properties: {
        text: { type: 'string', description: 'Only entries containing these words, case insensitive' },
        limit: { type: 'integer', description: 'Entries to return, at most 200. Defaults to 40' }
      }
    }
  },
  {
    name: 'propose_action',
    description: 'Suggests one change for the owner to approve. It is shown as a card with Apply and Dismiss and is NOT applied by this call. Fill in only the fields its type needs. recategorize: transaction_ids and category. create_rule: match, match_type and category. link_repayment: expense_id and repayment_ids (also right for a refund that belongs to one purchase). change_budget: month, category and amount. hide: transaction_ids; hiding removes them from every total without deleting them, which is the way to deal with a duplicate. When two rows look like one purchase counted twice, propose hiding only the extra one and say which you are keeping.',
    input_schema: {
      type: 'object',
      properties: {
        type: { type: 'string', enum: ['recategorize', 'create_rule', 'link_repayment', 'change_budget', 'hide'] },
        summary: { type: 'string', description: 'One plain sentence telling the owner what this would do and why' },
        transaction_ids: { type: 'array', items: { type: 'string' }, description: 'Ids from query_transactions' },
        category: { type: 'string', description: 'Exact category name' },
        match: { type: 'string', description: 'For a rule: the words to match in a description' },
        match_type: { type: 'string', enum: ['Merchant', 'Contains'] },
        expense_id: { type: 'string' },
        repayment_ids: { type: 'array', items: { type: 'string' } },
        month: { type: 'string', description: 'YYYY-MM' },
        amount: { type: 'number', description: 'The new budget' }
      },
      required: ['type', 'summary']
    }
  }
];

/** Everything the tools need, read once per question. */
function aiToolContext_() {
  const ss = SpreadsheetApp.getActive();
  const cats = readCategories_();
  const typeOf = {};
  const byName = {};
  cats.forEach(function (k) { typeOf[k.name] = k.type; byName[k.name] = k; });
  // Which bank each account name belongs to, from what each bank last reported.
  const bankOf = {};
  try {
    listItems_().forEach(function (it) {
      (it.accounts || []).forEach(function (a) { bankOf[a] = it.name; });
    });
  } catch (err) { /* nothing connected */ }
  return { ss: ss, tx: readTx_(), cats: cats, typeOf: typeOf, byName: byName, bankOf: bankOf };
}

function ymd_(d) {
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function cents_(n) { return Math.round(n * 100) / 100; }

/** Visible, dated, non transfer rows: what every total on the tabs counts. */
function countedRows_(ctx) {
  return ctx.tx.rows.filter(function (r) {
    return r[TX.DATE - 1] instanceof Date && r[TX.STATUS - 1] !== STATUS.HIDDEN &&
      ctx.typeOf[r[TX.CATEGORY - 1]] && ctx.typeOf[r[TX.CATEGORY - 1]] !== 'Transfer';
  });
}

function runAssistantTool_(ctx, name, input, proposals) {
  if (name === 'get_month_summary') return toolMonthSummary_(ctx, String(input.month));
  if (name === 'query_transactions') return toolQuery_(ctx, input);
  if (name === 'get_category_history') return toolHistory_(ctx, String(input.category), Number(input.months) || 6);
  if (name === 'get_recurring') return { recurring: recurring_(ctx) };
  if (name === 'forecast_month') return toolForecast_(ctx, String(input.month));
  if (name === 'get_tax_status') return toolTax_(ctx, Number(input.year) || new Date().getFullYear());
  if (name === 'get_rules') return toolRules_();
  if (name === 'get_settings') return toolSettings_(ctx);
  if (name === 'get_bank_connections') return toolBanks_();
  if (name === 'get_log') return toolLog_(ctx, input);
  if (name === 'propose_action') {
    proposals.push(checkProposal_(ctx, input));
    return { shown: true, note: 'Shown to the owner as a card. Not applied unless they press Apply.' };
  }
  throw new Error('Unknown tool ' + name);
}

function toolMonthSummary_(ctx, month) {
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('month must be YYYY-MM');
  const totals = { Income: 0, Taxes: 0, Investments: 0, Savings: 0, Expenses: 0 };
  const actual = {};
  let rows = 0;
  countedRows_(ctx).forEach(function (r) {
    if (monthKey_(r[TX.DATE - 1]) !== month) return;
    const cat = r[TX.CATEGORY - 1];
    const amount = Number(r[TX.AMOUNT - 1]) || 0;
    totals[ctx.typeOf[cat]] += amount;
    actual[cat] = (actual[cat] || 0) + amount;
    rows++;
  });
  const budgets = readBudgets_(ctx.ss, month);
  const hasBudgets = Object.keys(budgets).length > 0;
  const categories = [];
  ctx.cats.forEach(function (k) {
    if (k.type === 'Transfer') return;
    const budget = hasBudgets ? (budgets[k.name] || 0) : (k.active ? k.budget : 0);
    const spent = actual[k.name] || 0;
    if (!budget && !spent) return;
    categories.push({ category: k.name, type: k.type, budget: cents_(budget), actual: cents_(spent), remaining: cents_(budget - spent) });
  });
  Object.keys(totals).forEach(function (k) { totals[k] = cents_(totals[k]); });
  return {
    month: month,
    transactions: rows,
    totals: totals,
    amount_saved: cents_(totals.Income - totals.Taxes - totals.Expenses),
    budgets_from: hasBudgets ? 'this month\'s tab' : 'the defaults on Settings (this month has no tab yet)',
    categories: categories
  };
}

function toolQuery_(ctx, q) {
  const start = q.start_date ? isoToDate_(q.start_date) : null;
  const end = q.end_date ? isoToDate_(q.end_date) : null;
  const text = q.text ? String(q.text).toLowerCase() : '';
  const status = q.status || 'Visible';
  const limit = Math.min(200, Math.max(1, Number(q.limit) || 50));
  const byId = txById_(ctx.tx);
  const matched = ctx.tx.rows.filter(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || isGroupRow_(r)) return false;
    const hidden = r[TX.STATUS - 1] === STATUS.HIDDEN;
    if (status === 'Visible' && hidden) return false;
    if (status === 'Hidden' && !hidden) return false;
    if (!q.category && ctx.typeOf[r[TX.CATEGORY - 1]] === 'Transfer') return false;
    if (start && d < start) return false;
    if (end && d > end) return false;
    if (q.category && r[TX.CATEGORY - 1] !== q.category) return false;
    if (text) {
      const account = String(r[TX.ACCOUNT - 1]);
      const hay = (r[TX.DESC - 1] + ' ' + account + ' ' + (ctx.bankOf[account] || '') + ' ' + r[TX.NOTES - 1]).toLowerCase();
      if (hay.indexOf(text) < 0) return false;
    }
    const a = Number(r[TX.AMOUNT - 1]) || 0;
    if (q.min_amount !== undefined && a < q.min_amount) return false;
    if (q.max_amount !== undefined && a > q.max_amount) return false;
    return true;
  });
  const sum = matched.reduce(function (t, r) { return t + (Number(r[TX.AMOUNT - 1]) || 0); }, 0);
  return {
    matched: matched.length,
    sum: cents_(sum),
    returned: Math.min(limit, matched.length),
    transactions: matched.slice(0, limit).map(function (r) {
      return {
        id: String(r[TX.ID - 1]),
        date: ymd_(r[TX.DATE - 1]),
        description: String(r[TX.DESC - 1]),
        amount: Number(r[TX.AMOUNT - 1]) || 0,
        category: String(r[TX.CATEGORY - 1]),
        type: ctx.typeOf[r[TX.CATEGORY - 1]] || '',
        account: String(r[TX.ACCOUNT - 1]),
        bank: ctx.bankOf[String(r[TX.ACCOUNT - 1])] || undefined,
        source: String(r[TX.SOURCE - 1]),
        notes: String(r[TX.NOTES - 1]) || undefined,
        reviewed: r[TX.REVIEWED - 1] === true,
        linked_to: (String(r[TX.LINKED - 1]) && !isGroupRow_(byId[String(r[TX.LINKED - 1])])) ? String(r[TX.LINKED - 1]) : undefined,
        group: groupOf_(byId, r) ? String(groupOf_(byId, r)[TX.DESC - 1]) : undefined
      };
    })
  };
}

function toolHistory_(ctx, category, months) {
  if (!ctx.typeOf[category]) throw new Error('"' + category + '" is not a category. Use an exact name from the list.');
  months = Math.min(36, Math.max(1, months));
  const now = new Date();
  const out = [];
  const index = {};
  for (let i = months - 1; i >= 0; i--) {
    const key = monthKey_(new Date(now.getFullYear(), now.getMonth() - i, 1));
    index[key] = out.length;
    out.push({ month: key, total: 0 });
  }
  ctx.tx.rows.forEach(function (r) {
    const d = r[TX.DATE - 1];
    if (!(d instanceof Date) || r[TX.STATUS - 1] === STATUS.HIDDEN || r[TX.CATEGORY - 1] !== category) return;
    const i = index[monthKey_(d)];
    if (i !== undefined) out[i].total += Number(r[TX.AMOUNT - 1]) || 0;
  });
  out.forEach(function (o) { o.total = cents_(o.total); });
  return { category: category, months: out };
}

/** Merchants seen in at least three of the last six months with amounts close to their median. */
function recurring_(ctx) {
  const now = new Date();
  const from = new Date(now.getFullYear(), now.getMonth() - 6, 1);
  const groups = {};
  countedRows_(ctx).forEach(function (r) {
    const d = r[TX.DATE - 1];
    const type = ctx.typeOf[r[TX.CATEGORY - 1]];
    const amount = Number(r[TX.AMOUNT - 1]) || 0;
    const key = String(r[TX.MKEY - 1]);
    if (d < from || !key || amount <= 0 || type === 'Income') return;
    (groups[key] = groups[key] || []).push(r);
  });
  const out = [];
  Object.keys(groups).forEach(function (key) {
    const rows = groups[key];
    const months = {};
    rows.forEach(function (r) { months[monthKey_(r[TX.DATE - 1])] = true; });
    if (Object.keys(months).length < 3) return;
    const amounts = rows.map(function (r) { return Number(r[TX.AMOUNT - 1]); }).sort(function (a, b) { return a - b; });
    const median = amounts[Math.floor(amounts.length / 2)];
    const steady = amounts.filter(function (a) { return Math.abs(a - median) <= median * 0.15; }).length;
    // Regular bills arrive about once a month; a coffee shop visited weekly does not qualify.
    if (steady < rows.length * 0.7 || rows.length > Object.keys(months).length * 1.5) return;
    const days = rows.map(function (r) { return r[TX.DATE - 1].getDate(); }).sort(function (a, b) { return a - b; });
    const latest = rows.reduce(function (a, r) { return r[TX.DATE - 1] > a[TX.DATE - 1] ? r : a; });
    out.push({
      merchant: String(latest[TX.DESC - 1]),
      merchant_key: key,
      category: String(latest[TX.CATEGORY - 1]),
      usual_amount: cents_(median),
      usual_day: days[Math.floor(days.length / 2)],
      months_seen: Object.keys(months).length,
      last_date: ymd_(latest[TX.DATE - 1]),
      yearly_cost: cents_(median * 12)
    });
  });
  return out.sort(function (a, b) { return b.usual_amount - a.usual_amount; });
}

function toolForecast_(ctx, month) {
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('month must be YYYY-MM');
  const first = monthKeyToDate_(month);
  const daysInMonth = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
  const now = new Date();
  const nowKey = monthKey_(now);
  const elapsed = month < nowKey ? daysInMonth : (month > nowKey ? 0 : now.getDate());
  let spent = 0;
  const seen = {};
  countedRows_(ctx).forEach(function (r) {
    if (monthKey_(r[TX.DATE - 1]) !== month || ctx.typeOf[r[TX.CATEGORY - 1]] !== 'Expenses') return;
    spent += Number(r[TX.AMOUNT - 1]) || 0;
    seen[String(r[TX.MKEY - 1])] = true;
  });
  const expected = month < nowKey ? [] : recurring_(ctx).filter(function (b) {
    return !seen[b.merchant_key] && ctx.typeOf[b.category] === 'Expenses';
  });
  const bills = expected.reduce(function (t, b) { return t + b.usual_amount; }, 0);
  const left = daysInMonth - elapsed;
  const daily = elapsed > 0 ? spent / elapsed : 0;
  const summary = toolMonthSummary_(ctx, month);
  const budget = summary.categories.filter(function (c) { return c.type === 'Expenses'; })
    .reduce(function (t, c) { return t + c.budget; }, 0);
  const projected = spent + daily * left + bills;
  return {
    month: month,
    days_in_month: daysInMonth,
    days_elapsed: elapsed,
    days_left: left,
    spent_so_far: cents_(spent),
    average_daily_spending: cents_(daily),
    recurring_still_expected: expected.map(function (b) { return { merchant: b.merchant, usual_amount: b.usual_amount, usual_day: b.usual_day }; }),
    recurring_still_expected_total: cents_(bills),
    projected_month_end_spending: cents_(projected),
    expenses_budget: cents_(budget),
    projected_over_or_under_budget: cents_(budget - projected),
    note: elapsed === 0 ? 'This month has not started, so there is nothing to project from.' :
      'Projection = spent so far + average daily spending for the days left + recurring bills not yet seen. A rough guide, not a promise.'
  };
}

function toolTax_(ctx, year) {
  let owed = 0;
  let paid = 0;
  let income = 0;
  countedRows_(ctx).forEach(function (r) {
    if (r[TX.DATE - 1].getFullYear() !== year) return;
    const k = ctx.byName[r[TX.CATEGORY - 1]];
    const amount = Number(r[TX.AMOUNT - 1]) || 0;
    if (k.type === 'Income' && k.taxStatus === 'Before Tax') { income += amount; owed += amount * (k.setAside || 0) / 100; }
    if (k.type === 'Taxes' && r[TX.SOURCE - 1] !== 'Pay Stub') paid += amount;
  });
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const dates = [];
  [now.getFullYear(), now.getFullYear() + 1].forEach(function (y) {
    QUARTERLY_DUE.forEach(function (md) { dates.push(new Date(y, md[0], md[1])); });
  });
  const next = dates.filter(function (d) { return d >= today; })[0];
  return {
    year: year,
    before_tax_income: cents_(income),
    estimated_tax_owed: cents_(owed),
    tax_paid: cents_(paid),
    still_to_set_aside: cents_(owed - paid),
    next_quarterly_due_date: ymd_(next),
    note: 'Owed is Before Tax income times each category\'s Set Aside % from Settings. A simple estimate, not tax advice.'
  };
}

/** Tidies a proposal and checks it refers to real things, so a card never offers something that cannot be applied. */
function checkProposal_(ctx, p) {
  const byId = txById_(ctx.tx);
  const out = { type: String(p.type), summary: String(p.summary || '').slice(0, 400) };
  const needCategory = function () {
    if (!ctx.typeOf[p.category]) throw new Error('"' + p.category + '" is not a category. Use an exact name.');
    out.category = String(p.category);
  };
  const ids = function (list) {
    const good = (list || []).map(String).filter(function (id) { return byId[id]; });
    if (!good.length) throw new Error('None of those transaction ids exist. Get ids from query_transactions.');
    return good;
  };
  if (out.type === 'recategorize') {
    needCategory();
    out.transaction_ids = ids(p.transaction_ids);
  } else if (out.type === 'hide') {
    out.transaction_ids = ids(p.transaction_ids);
  } else if (out.type === 'create_rule') {
    needCategory();
    out.match = normalize_(p.match);
    if (!out.match) throw new Error('A rule needs the words to match.');
    out.match_type = p.match_type === 'Merchant' ? 'Merchant' : 'Contains';
  } else if (out.type === 'link_repayment') {
    if (!byId[String(p.expense_id)]) throw new Error('That expense id does not exist.');
    out.expense_id = String(p.expense_id);
    out.repayment_ids = ids(p.repayment_ids);
  } else if (out.type === 'change_budget') {
    needCategory();
    if (!/^\d{4}-\d{2}$/.test(String(p.month))) throw new Error('month must be YYYY-MM');
    if (!(Number(p.amount) >= 0)) throw new Error('amount must be zero or more');
    out.month = String(p.month);
    out.amount = cents_(Number(p.amount));
  } else {
    throw new Error('Unknown proposal type.');
  }
  return out;
}

/** The owner pressed Apply on a proposal card. This is the only place the assistant's ideas become changes. */
function assistantApply(p) {
  requireEditor_();
  return assistantApply_(p);
}

function assistantApply_(p) {
  const ss = SpreadsheetApp.getActive();
  if (p.type === 'link_repayment') return { note: reviewLinkAndRefresh_(p.expense_id, p.repayment_ids) };

  if (p.type === 'create_rule') {
    const sh = ss.getSheetByName(TABS.RULES);
    const typeOf = categoryTypes_();
    if (!typeOf[p.category]) throw new Error('That category no longer exists.');
    withLock_(function () {
      const row = Math.max(sh.getLastRow(), 1) + 1;
      ensureSize_(sh, row + 10, RULE_HEADERS.length);
      sh.getRange(row, 1, 1, RULE_HEADERS.length)
        .setValues([ruleRow_({ match: String(p.match), type: p.match_type === 'Merchant' ? 'Merchant' : 'Contains', category: String(p.category), by: 'Me' })]);
      dressRuleRows_(ss, sh);
    });
    const res = applyRulesNow_();
    return { note: 'Rule added. ' + res.changed + ' transactions changed category.' };
  }

  if (p.type === 'recategorize') {
    return withLock_(function () {
      const tx = readTx_();
      const byId = txById_(tx);
      const typeOf = categoryTypes_();
      if (!typeOf[p.category]) throw new Error('That category no longer exists.');
      const months = {};
      let count = 0;
      (p.transaction_ids || []).forEach(function (id) {
        const r = byId[String(id)];
        if (!r) return;
        setCategory_(r, String(p.category), typeOf);
        r[TX.CAT_SOURCE - 1] = 'Edited';
        r[TX.REVIEWED - 1] = true;
        if (r[TX.DATE - 1] instanceof Date) months[monthKey_(r[TX.DATE - 1])] = true;
        count++;
      });
      if (count) { writeTx_(tx); refreshMonthLists_(months, tx); }
      return { note: count + (count === 1 ? ' transaction is' : ' transactions are') + ' now ' + p.category + '.' };
    });
  }

  if (p.type === 'hide') {
    return withLock_(function () {
      const tx = readTx_();
      const byId = txById_(tx);
      const months = {};
      let count = 0;
      (p.transaction_ids || []).forEach(function (id) {
        const r = byId[String(id)];
        if (!r || r[TX.STATUS - 1] === STATUS.HIDDEN) return;
        r[TX.STATUS - 1] = STATUS.HIDDEN;
        r[TX.REVIEWED - 1] = true;
        if (r[TX.DATE - 1] instanceof Date) months[monthKey_(r[TX.DATE - 1])] = true;
        count++;
      });
      if (count) { writeTx_(tx); refreshMonthLists_(months, tx); }
      return { note: count + (count === 1 ? ' transaction' : ' transactions') + ' hidden. Set Status back to Visible on Transactions to undo.' };
    });
  }

  if (p.type === 'change_budget') {
    return withLock_(function () {
      const budgets = readBudgets_(ss, p.month);
      const tab = monthTabs_(ss).filter(function (m) { return m.meta.month === p.month; })[0];
      let onTab = false;
      if (tab) {
        // The tab's own cell is the budget; change it there so the tables follow.
        const all = readTabBudgets_(tab.sh, tab.meta);
        Object.keys(all).forEach(function (k) { budgets[k] = all[k]; });
        (tab.meta.tables || []).forEach(function (tbl) {
          if (!tbl.count) return;
          const names = tab.sh.getRange(tbl.first, tbl.nameCol, tbl.count, 1).getValues();
          names.forEach(function (r, i) {
            if (String(r[0]).trim() === p.category) { tab.sh.getRange(tbl.first + i, tbl.inputCol).setValue(Number(p.amount)); onTab = true; }
          });
        });
      }
      budgets[p.category] = Number(p.amount);
      saveBudgets_(ss, p.month, budgets);
      const label = monthLabel_(monthKeyToDate_(p.month));
      return { note: p.category + ' budget for ' + label + ' is now ' + money_(Number(p.amount)) + '.' +
        (tab && !onTab ? ' It will show on the tab once that category has activity there.' : '') };
    });
  }
  throw new Error('That proposal cannot be applied.');
}

function reviewLinkAndRefresh_(expenseId, repaymentIds) {
  const res = reviewLink_({ expenseId: expenseId, repaymentIds: repaymentIds });
  reviewRefresh_(res.months);
  return res.note;
}

// ----------------------------------------------------- Category suggestions

/**
 * Asks for a category for rows no rule or bank category could place. Sets
 * Category Source to AI and leaves the rows unreviewed, so every suggestion
 * still passes through Review. Never throws: syncing must not fail because
 * a suggestion did.
 * @param {Array<Array>} rows transaction arrays, changed in place
 * @return {number} how many rows were given a category
 */
function aiSuggestCategories_(rows, typeOf) {
  let placed = 0;
  try {
    const options = readOptions_();
    if (!rows.length || !aiAvailable_() || !optionYes_(options, 'AI Category Suggestions')) return 0;
    const cats = readCategories_().filter(function (k) {
      return k.active && k.type !== 'Transfer' && k.name !== REPAYMENT_CATEGORY;
    });
    const names = cats.map(function (k) { return k.name; });
    const schema = {
      type: 'object',
      properties: {
        items: {
          type: 'array',
          items: {
            type: 'object',
            properties: { n: { type: 'integer' }, category: { type: 'string', enum: names.concat(['']) } },
            required: ['n', 'category'],
            additionalProperties: false
          }
        }
      },
      required: ['items'],
      additionalProperties: false
    };
    const system = 'You sort bank transactions into one person\'s budget categories. For each numbered line choose the single best ' +
      'category from the list, or an empty string when nothing fits well: a wrong category is worse than none. ' +
      'A positive amount is money leaving the account, a negative amount is money arriving. ' +
      'Categories: ' + cats.map(function (k) { return k.name + ' (' + k.type + ')'; }).join(', ') + '.';
    for (let b = 0; b < AI_SUGGEST_MAX_BATCHES && b * AI_SUGGEST_BATCH < rows.length; b++) {
      const batch = rows.slice(b * AI_SUGGEST_BATCH, (b + 1) * AI_SUGGEST_BATCH);
      const lines = batch.map(function (r, i) {
        const income = typeOf[r[TX.CATEGORY - 1]] === 'Income';
        const bank = income ? -Number(r[TX.AMOUNT - 1]) : Number(r[TX.AMOUNT - 1]);
        return (i + 1) + ' | ' + ymd_(r[TX.DATE - 1]) + ' | ' + String(r[TX.DESC - 1]).slice(0, 80) + ' | ' + bank.toFixed(2);
      });
      const res = aiJson_('Category suggestions', lines.join('\n'), schema, system);
      (res.items || []).forEach(function (it) {
        const r = batch[Number(it.n) - 1];
        if (!r || !it.category || names.indexOf(it.category) < 0) return;
        setCategory_(r, it.category, typeOf);
        r[TX.CAT_SOURCE - 1] = 'AI';
        placed++;
      });
    }
  } catch (err) {
    try { log_('Error', 'AI Category suggestions: ' + (err && err.message ? err.message : err)); } catch (ignore) { /* nothing more to do */ }
  }
  return placed;
}

// ------------------------------------------------- Reading uploaded files

function fileBlock_(file) {
  const mime = String(file.mime || '');
  const data = String(file.data || '');
  if (!data) throw new Error('The file did not arrive. Try again.');
  if (mime === 'application/pdf') return { type: 'document', source: { type: 'base64', media_type: mime, data: data } };
  if (/^image\/(png|jpeg|gif|webp)$/.test(mime)) return { type: 'image', source: { type: 'base64', media_type: mime, data: data } };
  throw new Error('Use a PDF, or a PNG or JPEG photo.');
}

/**
 * Reads a pay stub. The dialog shows what was read so it can be confirmed.
 * @param {{data:string, mime:string}} file base64 contents
 */
function payStubRead(file) {
  requireEditor_();
  return payStubRead_(file);
}

function payStubRead_(file) {
  const money = { type: 'number' };
  const schema = {
    type: 'object',
    properties: {
      pay_date: { type: 'string', description: 'YYYY-MM-DD, or empty if not shown' },
      gross_pay: money, net_pay: money, federal_tax: money, state_tax: money, local_tax: money,
      social_security: money, medicare: money, retirement_401k: money, health_insurance: money, other_deductions: money
    },
    required: ['pay_date', 'gross_pay', 'net_pay', 'federal_tax', 'state_tax', 'local_tax', 'social_security',
      'medicare', 'retirement_401k', 'health_insurance', 'other_deductions'],
    additionalProperties: false
  };
  return aiJson_('Pay stub', [
    fileBlock_(file),
    { type: 'text', text: 'Read this pay stub. Report the amounts for THIS pay period, not the year to date column. ' +
      'Use 0 for anything the stub does not show. health_insurance covers medical, dental and vision premiums. ' +
      'other_deductions is the total of every deduction not named in another field.' }
  ], schema, 'You read pay stubs accurately. Copy figures exactly as printed; never estimate one.');
}

/**
 * Reads a PDF statement into rows for the import preview.
 * @return {Array<{date:string, desc:string, amount:number}>} money leaving is positive
 */
function importReadPdf(file) {
  requireEditor_();
  return importReadPdf_(file);
}

function importReadPdf_(file) {
  if (String(file.mime) !== 'application/pdf') throw new Error('Choose a PDF statement.');
  const schema = {
    type: 'object',
    properties: {
      transactions: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            date: { type: 'string', description: 'YYYY-MM-DD' },
            description: { type: 'string' },
            amount: { type: 'number', description: 'Positive when money left the account, negative when money arrived' }
          },
          required: ['date', 'description', 'amount'],
          additionalProperties: false
        }
      }
    },
    required: ['transactions'],
    additionalProperties: false
  };
  const res = aiJson_('PDF statement', [
    fileBlock_(file),
    { type: 'text', text: 'List every transaction on this statement, in order. Leave out balances, totals, summaries and interest ' +
      'rate tables. For a credit card, purchases are money leaving (positive) and payments or refunds are money arriving (negative). ' +
      'Use the statement year for dates printed without one.' }
  ], schema, 'You transcribe bank and card statements exactly. Never invent, merge or skip a transaction.');
  return (res.transactions || []).map(function (t) {
    return { date: String(t.date), desc: String(t.description), amount: Number(t.amount) };
  });
}

function toolRules_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS.RULES);
  if (!sh || sh.getLastRow() < 2) return { rules: [] };
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const rules = [];
  sh.getRange(2, 1, sh.getLastRow() - 1, RULE_HEADERS.length).getValues().forEach(function (r) {
    if (!String(r[RULE.MATCH - 1]).trim()) return;
    const last = r[RULE.LAST_USED - 1];
    rules.push({
      match: String(r[RULE.MATCH - 1]),
      match_type: String(r[RULE.MATCH_TYPE - 1]),
      category: String(r[RULE.CATEGORY - 1]),
      also_hide: r[RULE.ALSO_HIDE - 1] === true,
      created_by: String(r[RULE.CREATED_BY - 1]),
      times_used: Number(r[RULE.TIMES_USED - 1]) || 0,
      last_used: last instanceof Date ? Utilities.formatDate(last, tz, 'yyyy-MM-dd') : undefined,
      active: r[RULE.ACTIVE - 1] === true,
      account: String(r[RULE.ACCOUNT - 1] || '') || 'any'
    });
  });
  return { count: rules.length, rules: rules };
}

function toolSettings_(ctx) {
  const options = readOptions_();
  return {
    categories: ctx.cats.map(function (k) {
      return { name: k.name, type: k.type, default_budget: k.budget, tax_status: k.taxStatus || undefined,
        set_aside_percent: k.setAside || undefined, shareable: k.shareable, active: k.active };
    }),
    options: DEFAULT_OPTIONS.map(function (o) { return { name: o[0], value: options[o[0]], meaning: o[2] }; })
  };
}

/** Bank names, state, last sync and accounts. Tokens and ids are never included. */
function toolBanks_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const items = listItems_();
  return {
    connected: items.length,
    banks: items.map(function (it) {
      return {
        name: it.name,
        state: it.error ? it.error : (it.historyDone ? 'OK' : 'Importing history'),
        last_sync: it.lastSync ? Utilities.formatDate(new Date(it.lastSync), tz, 'yyyy-MM-dd h:mm a') : 'never',
        connected_on: it.connectedAt ? Utilities.formatDate(new Date(it.connectedAt), tz, 'yyyy-MM-dd') : undefined,
        accounts: it.accounts || 'not known until the next sync'
      };
    })
  };
}

function toolLog_(ctx, q) {
  const sh = ctx.ss.getSheetByName(TABS.LOG);
  if (!sh || sh.getLastRow() < 2) return { entries: [] };
  const tz = ctx.ss.getSpreadsheetTimeZone();
  const text = q.text ? String(q.text).toLowerCase() : '';
  const limit = Math.min(200, Math.max(1, Number(q.limit) || 40));
  const out = [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (let i = 0; i < rows.length && out.length < limit; i++) {
    const r = rows[i];
    const line = (r[1] + ' ' + r[2]).toLowerCase();
    if (text && line.indexOf(text) < 0) continue;
    out.push({
      when: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd h:mm a') : String(r[0]),
      event: String(r[1]),
      // Belt and braces: nothing that looks like a token or key leaves the sheet.
      detail: String(r[2]).replace(/\b(access|link|public)-(production|sandbox|development)-[\w-]+/g, '[token]')
        .replace(/sk-ant-[\w-]+/g, '[key]')
    });
  }
  return { entries: out };
}
