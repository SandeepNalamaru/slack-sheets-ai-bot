/**
 * Slack -> AI -> Google Sheets inventory bot (Google Apps Script)
 *
 * Tag the bot in Slack:
 *   @inventory ordered 3 Apples WMT-12302027          adds 3 to that CAT # (creates the row if new)
 *   @inventory used 2 WMT-12302027                    subtracts 2
 *   @inventory WMT-12302027 should be 10              sets the quantity to exactly 10
 *   @inventory remove WMT-12302027                    deletes the row
 *
 * How it works:
 *   1. Slack sends each @mention to doPost(). It is saved to a queue and Slack gets an instant "OK".
 *   2. Every minute, processQueue() sends each queued message to the AI (Gemini or Claude), which
 *      returns the requested changes as JSON in a fixed format.
 *   3. Plain code checks the AI's answer (CAT # really in the message, valid qty/date, item exists...),
 *      does the arithmetic, updates the sheet, writes a Log row, and replies in the Slack thread.
 *
 * Script Properties (Apps Script -> Project Settings -> Script Properties):
 *   GEMINI_API_KEY            required for Gemini (aistudio.google.com -> Get API key)
 *   SLACK_BOT_TOKEN           required  (starts with xoxb-)
 *   SLACK_VERIFICATION_TOKEN  required  (Slack app -> Basic Information -> App Credentials)
 *   AI_PROVIDER               optional  "gemini" (default) or "claude"
 *   GEMINI_MODEL              optional  overrides CONFIG.GEMINI_MODEL
 *   ANTHROPIC_API_KEY         required only if AI_PROVIDER = claude
 *   CLAUDE_MODEL              optional  overrides CONFIG.CLAUDE_MODEL
 *   ANTHROPIC_WORKSPACE_ID    optional  only for Anthropic keys not scoped to a workspace
 *
 * See README.md for setup and customization.
 */

// ============================================================================
// CONFIG: the main things you might want to change
// ============================================================================
var CONFIG = {
  INVENTORY_TAB: 'Inventory',
  LOG_TAB: 'Log',

  GEMINI_MODEL: 'gemini-flash-latest',            // pin a specific version for stable behaviour
  GEMINI_BACKUP_MODEL: 'gemini-flash-lite-latest', // tried once if the main model is busy
  CLAUDE_MODEL: 'claude-opus-5-5',                // claude-haiku-5-5 is much cheaper

  MAX_ATTEMPTS: 3,           // tries per message if the AI is busy (one try per minute)
  DONE_MEMORY_DAYS: 7,       // how long handled messages are remembered (duplicate protection)
  RUN_TIME_BUDGET_MS: 270000 // stop starting new messages after 4.5 min (Apps Script limit is 6)
};

// Inventory columns. To add/reorder columns, change these together (see README "Customizing").
var INVENTORY_HEADERS = ['Item Name', 'CAT #', 'Quantity', 'Last Ordered', 'Last Updated By'];
var COL = { ITEM: 1, CAT: 2, QTY: 3, LAST_ORDERED: 4, UPDATED_BY: 5 };

var LOG_HEADERS = ['Timestamp', 'Who', 'Action', 'CAT #', 'Item Name', 'Change', 'Qty Before', 'Qty After', 'Slack Message'];

// Shown when a message isn't understood.
var EXAMPLES = [
  '`@inventory ordered 3 Apples WMT-12302027`',
  '`@inventory used 2 WMT-12302027`',
  '`@inventory WMT-12302027 should be 10`',
  '`@inventory remove WMT-12302027`'
];

// Instructions sent to the AI with every message.
var SYSTEM_PROMPT = [
  'You read lab inventory messages posted in Slack and turn them into a list of changes.',
  'For each product mentioned, choose one action:',
  '- "add": an order or reorder was placed (ordered, bought, reordered, got). Adds qty.',
  '- "subtract": some was used up, consumed, broken or given away. Removes qty.',
  '- "set": the person states the exact correct amount (should be, set to, actually have, fix to).',
  '- "delete": remove the product from the sheet entirely (remove, delete, discontinue). qty is null.',
  'Rules:',
  '- Copy the catalog (CAT) number exactly as written. Never guess, complete or "fix" it. If none is written, use null.',
  '- qty is the number of units (e.g. "2x 500 mL bottles" -> qty 2, and put the size in item: "... 500 mL").',
  '- order_date (only for "add"): YYYY-MM-DD; "today"/"yesterday" are relative to the message date. If not mentioned, null.',
  '  If a date is ambiguous (03/04 could be March 4 or April 3), use null and explain in "problem".',
  '- is_inventory is false if the message is not about inventory at all.',
  '- "problem": a short note only if something needed is genuinely unclear (e.g. it is unclear whether to add or set); otherwise null.'
].join('\n');

// ============================================================================
// Editor helpers: run these from the Apps Script editor
// ============================================================================

// Checks that the script runs and the AI key works.
function ping() {
  Logger.log('1. Script runs OK');
  var props = PropertiesService.getScriptProperties();
  if (provider_() === 'gemini') {
    var gkey = props.getProperty('GEMINI_API_KEY');
    Logger.log('2. Gemini key set: ' + (gkey ? 'yes' : 'NO'));
    if (!gkey) return;
    var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + geminiModel_(), {
      headers: { 'x-goog-api-key': gkey }, muteHttpExceptions: true
    });
    Logger.log('3. Gemini replied: ' + r.getResponseCode() + (r.getResponseCode() === 200 ? ' (key works, model found)' : ' ' + r.getContentText().slice(0, 300)));
  } else {
    var key = props.getProperty('ANTHROPIC_API_KEY');
    Logger.log('2. Anthropic key set: ' + (key ? 'yes' : 'NO'));
    if (!key) return;
    var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/models', {
      headers: anthropicHeaders_(), muteHttpExceptions: true
    });
    Logger.log('3. Anthropic replied: ' + res.getResponseCode() + (res.getResponseCode() === 200 ? ' (key works)' : ' ' + res.getContentText().slice(0, 300)));
  }
}

// One-time setup (safe to run again): creates the tabs and the 1-minute timer.
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  props.deleteProperty('QUEUE'); // queue format used by earlier versions
  ensureTab_(ss, CONFIG.INVENTORY_TAB, INVENTORY_HEADERS);
  ensureTab_(ss, CONFIG.LOG_TAB, LOG_HEADERS);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processQueue') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(1).create();
  Logger.log('Setup done: tabs "%s" and "%s" ready, 1-minute timer created.', CONFIG.INVENTORY_TAB, CONFIG.LOG_TAB);
}

// Shows what the bot WOULD do for a sample message. Does not change the sheet.
function testAI() {
  var msg = 'ordered 3 Apples WMT-12302027 and 2 boxes nitrile gloves M, CAT 40101-346. Also remove TGT-11302026';
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var ex = askAI_(msg, today);
  Logger.log(provider_() + ' read:\n' + JSON.stringify(ex, null, 2));
  Logger.log('Plan:\n' + JSON.stringify(planChanges(ex, msg, today, readInventory_().rows), null, 2));
}

// ============================================================================
// Slack -> queue
// ============================================================================

// Slack sends every event here. Slack retries if it doesn't get an answer in 3 seconds,
// so this only saves the message; the real work happens in processQueue().
function doPost(e) {
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return text_('bad request');
  }
  if (body.type === 'url_verification') return text_(body.challenge);

  if (body.token !== PropertiesService.getScriptProperties().getProperty('SLACK_VERIFICATION_TOKEN')) return text_('forbidden');

  var ev = body.event;
  if (body.type !== 'event_callback' || !ev || ev.type !== 'app_mention' || ev.bot_id) return text_('ignored');

  enqueueOnce_(ev);
  return text_('ok');
}

// Each queued message is its own Script Property ("q_<id>"); handled messages are remembered
// as "d_<id>" for CONFIG.DONE_MEMORY_DAYS, so Slack's retries never create duplicates.
function enqueueOnce_(ev) {
  var id = ev.channel + '_' + ev.ts;
  return withScriptLock_(function () {
    var props = PropertiesService.getScriptProperties();
    if (props.getProperty('q_' + id) || props.getProperty('d_' + id)) return false; // duplicate
    props.setProperty('q_' + id, JSON.stringify({
      id: id, channel: ev.channel, ts: ev.ts, user: ev.user,
      text: String(ev.text || '').slice(0, 2500), // stay under the 9 KB per-property limit
      attempts: 0
    }));
    return true;
  });
}

function listQueued_() {
  var all = PropertiesService.getScriptProperties().getProperties();
  var items = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('q_') === 0) {
      try { items.push(JSON.parse(all[k])); } catch (err) { console.error('Bad queue entry ' + k); }
    }
  });
  return items.sort(function (a, b) { return Number(a.ts) - Number(b.ts); });
}

function saveQueued_(msg) {
  withScriptLock_(function () {
    PropertiesService.getScriptProperties().setProperty('q_' + msg.id, JSON.stringify(msg));
  });
}

function markDone_(msg) {
  withScriptLock_(function () {
    var props = PropertiesService.getScriptProperties();
    props.deleteProperty('q_' + msg.id);
    props.setProperty('d_' + msg.id, String(Date.now()));
  });
  msg.done = true;
}

function purgeOldDone_() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  var cutoff = Date.now() - CONFIG.DONE_MEMORY_DAYS * 86400000;
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('d_') === 0 && Number(all[k]) < cutoff) props.deleteProperty(k);
  });
}

// ============================================================================
// Queue -> AI -> checks -> sheet -> Slack reply   (runs every minute)
// ============================================================================
function processQueue() {
  var workLock = LockService.getDocumentLock(); // one run at a time works on the sheet
  if (!workLock.tryLock(1000)) return;
  var started = Date.now();
  try {
    purgeOldDone_();
    var queued = listQueued_();
    for (var i = 0; i < queued.length; i++) {
      if (Date.now() - started > CONFIG.RUN_TIME_BUDGET_MS) break; // the rest wait for the next run
      var msg = queued[i];

      if (msg.attempts >= CONFIG.MAX_ATTEMPTS) {
        markDone_(msg);
        slackReply_(msg, ':x: I couldn\'t process this after ' + msg.attempts + ' tries, so *nothing was changed*. Please tag me again in a new message.');
        continue;
      }
      msg.attempts++;
      saveQueued_(msg); // count the attempt first, so a crash can't retry forever

      try {
        handleMessage_(msg);
      } catch (err) {
        console.error(err);
        var partial = err.partial && err.partial.length;
        if (!partial && err.retryable !== false && msg.attempts < CONFIG.MAX_ATTEMPTS) continue; // retry next minute
        markDone_(msg);
        slackReply_(msg, failureText_(err));
      }
    }
  } finally {
    workLock.releaseLock();
  }
}

function handleMessage_(msg) {
  var text = cleanSlackText_(msg.text);
  var messageDate = Utilities.formatDate(new Date(Number(msg.ts) * 1000), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  // Slow calls first, so the sheet is read just before it's written.
  var extraction = askAI_(text, messageDate);
  var who = slackUserName_(msg.user);
  var link = slackLink_(msg);

  var inv = readInventory_();
  var plan = planChanges(extraction, text, messageDate, inv.rows);

  if (plan.notInventory) {
    markDone_(msg);
    slackReply_(msg, ':grey_question: I didn\'t find an inventory update in that message. Examples:\n' + EXAMPLES.join('\n'));
    return;
  }
  if (plan.problems.length) {
    markDone_(msg);
    slackReply_(msg, ':grey_question: I couldn\'t do this yet, so *nothing was changed*:\n• ' + plan.problems.join('\n• ') +
      '\nPlease post a new message with the fix and tag me again.');
    return;
  }

  applyChanges_(inv, plan.changes, who, link); // throws with err.partial if it fails midway
  markDone_(msg); // before replying: a failed reply must never cause the change to be applied twice
  slackReply_(msg, ':white_check_mark: Updated the inventory sheet:\n' + plan.changes.map(describeChange).join('\n'));
}

function failureText_(err) {
  if (err.partial && err.partial.length) {
    return ':warning: Something went wrong partway, so *only some changes were saved*:\n' +
      err.partial.map(describeChange).join('\n') +
      '\nNot saved: the rest of your message. Error: ' + err.message +
      '\nPlease check the sheet (the Log tab lists exactly what was saved).';
  }
  return ':x: Something went wrong, so *nothing was changed*: ' + err.message + '\nPlease tag me again in a new message.';
}

// ============================================================================
// AI: turns the message into structured JSON. Everything it returns is checked afterwards.
// ============================================================================
function provider_() {
  return (PropertiesService.getScriptProperties().getProperty('AI_PROVIDER') || 'gemini').toLowerCase();
}

function geminiModel_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || CONFIG.GEMINI_MODEL;
}

function askAI_(text, messageDate) {
  return provider_() === 'claude' ? askClaude_(text, messageDate) : askGemini_(text, messageDate);
}

function userPrompt_(text, messageDate) {
  return 'Message date: ' + messageDate + '\n<slack_message>\n' + text + '\n</slack_message>';
}

// The fixed answer format (JSON Schema, used by Claude).
var CHANGE_SCHEMA = {
  type: 'object',
  properties: {
    is_inventory: { type: 'boolean' },
    items: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          action: { type: 'string', enum: ['add', 'subtract', 'set', 'delete'] },
          item: { type: ['string', 'null'] },
          cat: { type: ['string', 'null'] },
          qty: { type: ['number', 'null'] },
          order_date: { type: ['string', 'null'] }
        },
        required: ['action', 'item', 'cat', 'qty', 'order_date'],
        additionalProperties: false
      }
    },
    problem: { type: ['string', 'null'] }
  },
  required: ['is_inventory', 'items', 'problem'],
  additionalProperties: false
};

// The same format in Gemini's schema dialect.
var GEMINI_SCHEMA = {
  type: 'OBJECT',
  properties: {
    is_inventory: { type: 'BOOLEAN' },
    items: {
      type: 'ARRAY',
      items: {
        type: 'OBJECT',
        properties: {
          action: { type: 'STRING', enum: ['add', 'subtract', 'set', 'delete'] },
          item: { type: 'STRING', nullable: true },
          cat: { type: 'STRING', nullable: true },
          qty: { type: 'NUMBER', nullable: true },
          order_date: { type: 'STRING', nullable: true }
        },
        required: ['action', 'item', 'cat', 'qty', 'order_date'],
        propertyOrdering: ['action', 'item', 'cat', 'qty', 'order_date']
      }
    },
    problem: { type: 'STRING', nullable: true }
  },
  required: ['is_inventory', 'items', 'problem'],
  propertyOrdering: ['is_inventory', 'items', 'problem']
};

function askGemini_(text, messageDate) {
  var payload = {
    systemInstruction: { parts: [{ text: SYSTEM_PROMPT }] },
    contents: [{ role: 'user', parts: [{ text: userPrompt_(text, messageDate) }] }],
    generationConfig: { responseMimeType: 'application/json', responseSchema: GEMINI_SCHEMA, temperature: 0 }
  };
  // If the main model is busy (429/500/503), try the backup model once.
  var models = [geminiModel_()];
  if (models[0] !== CONFIG.GEMINI_BACKUP_MODEL) models.push(CONFIG.GEMINI_BACKUP_MODEL);
  var res, code;
  for (var m = 0; m < models.length; m++) {
    res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[m] + ':generateContent', {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': props_('GEMINI_API_KEY') },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    code = res.getResponseCode();
    if ([429, 500, 503].indexOf(code) === -1) break;
    console.warn('Gemini ' + models[m] + ' returned ' + code + (m + 1 < models.length ? ', trying ' + models[m + 1] : ''));
  }
  if (code === 429) throw error_('Gemini free-tier limit reached; I\'ll keep retrying for a few minutes.', true);
  if (code >= 500) throw error_('Gemini is overloaded right now.', true);
  var data = JSON.parse(res.getContentText());
  if (code !== 200) throw error_('Gemini API error ' + code + ': ' + (data.error ? data.error.message : res.getContentText().slice(0, 300)), false);
  if (data.promptFeedback && data.promptFeedback.blockReason) throw error_('Gemini blocked this message (' + data.promptFeedback.blockReason + ').', false);

  var cand = (data.candidates || [])[0];
  if (!cand || !cand.content) throw error_('Gemini returned no answer' + (cand && cand.finishReason ? ' (' + cand.finishReason + ')' : '') + '.', true);
  if (cand.finishReason === 'MAX_TOKENS') throw error_('Gemini\'s answer was cut off.', true);
  var out = (cand.content.parts || []).filter(function (p) { return p.text && !p.thought; })
    .map(function (p) { return p.text; }).join('');
  if (!out) throw error_('Gemini returned an empty answer.', true);
  return JSON.parse(out);
}

// Models that support Anthropic's server-side refusal fallback (Haiku does not).
var CLAUDE_FALLBACK_MODELS = ['claude-opus-5-5', 'claude-opus-5', 'claude-sonnet-5-5', 'claude-fable-5-2', 'claude-fable-5-1'];

function anthropicHeaders_() {
  var h = { 'x-api-key': props_('ANTHROPIC_API_KEY'), 'anthropic-version': '2023-06-01' };
  var ws = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_WORKSPACE_ID');
  if (ws) h['anthropic-workspace-id'] = ws;
  return h;
}

function askClaude_(text, messageDate) {
  var model = PropertiesService.getScriptProperties().getProperty('CLAUDE_MODEL') || CONFIG.CLAUDE_MODEL;
  var payload = {
    model: model,
    max_tokens: 4000,
    system: SYSTEM_PROMPT,
    output_config: { effort: 'low', format: { type: 'json_schema', schema: CHANGE_SCHEMA } },
    messages: [{ role: 'user', content: userPrompt_(text, messageDate) }]
  };
  var headers = anthropicHeaders_();
  if (CLAUDE_FALLBACK_MODELS.indexOf(model) !== -1) {
    payload.fallbacks = 'default'; // if the model declines, the API retries on a fallback model
    headers['anthropic-beta'] = 'server-side-fallback-2026-07-01';
  }
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', headers: headers,
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code === 429 || code >= 500) throw error_('Claude is busy right now (' + code + ').', true);
  var data = JSON.parse(res.getContentText());
  if (code !== 200) throw error_('Claude API error ' + code + ': ' + (data.error ? data.error.message : res.getContentText()), false);
  if (data.stop_reason === 'refusal') throw error_('Claude declined to read this message.', false);
  if (data.stop_reason === 'max_tokens') throw error_('Claude\'s answer was cut off.', true);
  var textBlock = (data.content || []).filter(function (b) { return b.type === 'text'; })[0];
  if (!textBlock) throw error_('Claude returned no answer.', true);
  return JSON.parse(textBlock.text);
}

// ============================================================================
// Checks: work out exactly what will change. Nothing changes unless every item passes.
// inventoryRows: [{row, item, cat, qty}]   (row = sheet row number)
// ============================================================================
function planChanges(extraction, sourceText, messageDate, inventoryRows) {
  var out = { notInventory: false, problems: [], changes: [] };
  if (!extraction || !extraction.is_inventory || !extraction.items || !extraction.items.length) {
    out.notInventory = true;
    return out;
  }
  if (extraction.problem) out.problems.push(extraction.problem);

  var pending = {}; // CAT key -> running qty, so two lines for the same CAT combine correctly

  extraction.items.forEach(function (it, i) {
    var label = it.item ? '"' + it.item + '"' : 'Item ' + (i + 1);
    var cat = it.cat ? String(it.cat).trim() : '';
    var key = norm_(cat);

    if (!cat) { out.problems.push(label + ': missing CAT number'); return; }
    if (!catAppearsIn_(cat, sourceText)) {
      out.problems.push(label + ': I read the CAT number as "' + cat + '" but couldn\'t match it to your message. Please re-type it.');
      return;
    }

    var existing = null;
    for (var r = 0; r < inventoryRows.length; r++) {
      if (norm_(inventoryRows[r].cat) === key) { existing = inventoryRows[r]; break; }
    }
    var before = key in pending ? pending[key] : (existing ? existing.qty : null);
    var name = it.item ? String(it.item).trim() : (existing ? existing.item : '');
    label = name ? '"' + name + '" (' + cat + ')' : cat;

    if (it.action === 'delete') {
      if (!existing) { out.problems.push(label + ': not in the sheet, so there\'s nothing to remove'); return; }
      out.changes.push({ action: 'delete', key: key, cat: existing.cat, item: name, before: before, after: null });
      pending[key] = null;
      return;
    }

    if (typeof it.qty !== 'number' || !(it.qty >= 0) || (it.action !== 'set' && it.qty === 0)) {
      out.problems.push(label + ': missing or invalid quantity');
      return;
    }

    var date = null;
    if (it.action === 'add') {
      date = it.order_date || messageDate;
      if (!isValidDate_(date)) { out.problems.push(label + ': couldn\'t understand the order date. Please use YYYY-MM-DD.'); return; }
      if (date > addDays_(messageDate, 1)) { out.problems.push(label + ': order date ' + date + ' is in the future'); return; }
    }

    if ((it.action === 'subtract' || it.action === 'set') && !existing) {
      out.problems.push(label + ': not in the sheet yet. To add it, say it was ordered.');
      return;
    }

    var base = before == null ? 0 : before;
    var after = round_(it.action === 'add' ? base + it.qty : it.action === 'subtract' ? base - it.qty : it.qty);
    if (after < 0) {
      out.problems.push(label + ': that would make the quantity negative (' + base + ' - ' + it.qty + ')');
      return;
    }

    out.changes.push({ action: it.action, key: key, cat: existing ? existing.cat : cat, item: name,
      qty: it.qty, before: before, after: after, date: date });
    pending[key] = after;
  });

  if (out.problems.length) out.changes = [];
  return out;
}

// True only if the CAT # appears in the message as a whole code, not as part of a longer one.
// Spaces, dashes, dots, slashes and case are ignored: "179124-1L" matches "179124 1l",
// but "1234" does NOT match "41234-5".
function catAppearsIn_(cat, source) {
  var chars = norm_(cat).split('');
  if (chars.length < 3) return false;
  var re = new RegExp('(^|[^a-z0-9])' + chars.join('[\\s\\-_./#]*') + '(?![a-z0-9])');
  return re.test(String(source || '').toLowerCase());
}

function describeChange(c) {
  var name = (c.item || '(no name)') + ' (' + c.cat + ')';
  if (c.action === 'delete') return '• Removed ' + name;
  if (c.before == null) return '• New: ' + name + ', qty ' + c.after;
  var sign = c.action === 'add' ? ' (+' + c.qty + ')' : c.action === 'subtract' ? ' (-' + c.qty + ')' : ' (set)';
  return '• ' + name + ': ' + c.before + ' → ' + c.after + sign;
}

// ============================================================================
// Sheet read/write
// ============================================================================
function readInventory_() {
  var ss = SpreadsheetApp.openById(props_('SHEET_ID'));
  var sheet = ss.getSheetByName(CONFIG.INVENTORY_TAB);
  if (!sheet) throw error_('Tab "' + CONFIG.INVENTORY_TAB + '" not found. Run setup().', false);
  var rows = [];
  var last = sheet.getLastRow();
  if (last > 1) {
    sheet.getRange(2, 1, last - 1, INVENTORY_HEADERS.length).getDisplayValues().forEach(function (v, i) {
      var cat = v[COL.CAT - 1];
      if (cat !== '') {
        rows.push({ row: i + 2, item: v[COL.ITEM - 1], cat: cat, qty: Number(String(v[COL.QTY - 1]).replace(/,/g, '')) || 0 });
      }
    });
  }
  return { ss: ss, sheet: sheet, rows: rows };
}

// Applies changes one at a time and writes a Log row right after each one, so the Log always
// matches what really happened. If something fails midway, the error carries the list of
// changes that WERE saved (err.partial), so the Slack reply can say so honestly.
function applyChanges_(inv, changes, who, link) {
  var sheet = inv.sheet;
  var log = inv.ss.getSheetByName(CONFIG.LOG_TAB) || ensureTab_(inv.ss, CONFIG.LOG_TAB, LOG_HEADERS);
  var rowOf = {};
  inv.rows.forEach(function (r) { if (!(norm_(r.cat) in rowOf)) rowOf[norm_(r.cat)] = r.row; });

  var applied = [];
  var deletes = [];
  try {
    changes.forEach(function (c) {
      var row = rowOf[c.key];
      if (c.action === 'delete') { deletes.push({ row: row, change: c }); return; }
      if (row) {
        sheet.getRange(row, COL.QTY).setValue(c.after);
        if (c.action === 'add') sheet.getRange(row, COL.LAST_ORDERED).setValue(c.date);
        sheet.getRange(row, COL.UPDATED_BY).setValue(safeCell_(who));
        if (c.item && !sheet.getRange(row, COL.ITEM).getDisplayValue()) sheet.getRange(row, COL.ITEM).setValue(safeCell_(c.item));
      } else {
        var values = INVENTORY_HEADERS.map(function () { return ''; });
        values[COL.ITEM - 1] = safeCell_(c.item);
        values[COL.CAT - 1] = "'" + c.cat; // keep CAT # as text (no number/date conversion)
        values[COL.QTY - 1] = c.after;
        values[COL.LAST_ORDERED - 1] = c.date || '';
        values[COL.UPDATED_BY - 1] = safeCell_(who);
        sheet.appendRow(values);
        rowOf[c.key] = sheet.getLastRow();
      }
      log.appendRow(logRow_(c, who, link));
      applied.push(c);
    });
    // Delete bottom-up so the other row numbers stay valid.
    deletes.sort(function (a, b) { return b.row - a.row; }).forEach(function (d) {
      sheet.deleteRow(d.row);
      log.appendRow(logRow_(d.change, who, link));
      applied.push(d.change);
    });
  } catch (err) {
    err.partial = applied;
    if (applied.length) err.retryable = false;
    throw err;
  }
}

function logRow_(c, who, link) {
  var change = c.action === 'delete' ? '' : (c.action === 'set' ? '=' : c.action === 'add' ? '+' : '-') + c.qty;
  return [new Date(), safeCell_(who), c.action, "'" + c.cat, safeCell_(c.item), change,
    c.before == null ? '' : c.before, c.after == null ? '' : c.after, link];
}

function ensureTab_(ss, name, headers) {
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

// ============================================================================
// Slack helpers
// ============================================================================
function slackApi_(method, params) {
  var res = UrlFetchApp.fetch('https://slack.com/api/' + method, {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    headers: { Authorization: 'Bearer ' + props_('SLACK_BOT_TOKEN') },
    payload: JSON.stringify(params),
    muteHttpExceptions: true
  });
  var data = JSON.parse(res.getContentText());
  if (!data.ok) console.error('Slack ' + method + ' failed: ' + data.error);
  return data;
}

function slackGet_(method, query) {
  var res = UrlFetchApp.fetch('https://slack.com/api/' + method + '?' + query, {
    headers: { Authorization: 'Bearer ' + props_('SLACK_BOT_TOKEN') }, muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}

function slackReply_(msg, text) {
  slackApi_('chat.postMessage', { channel: msg.channel, thread_ts: msg.ts, text: text });
}

function slackLink_(msg) {
  var data = slackGet_('chat.getPermalink', 'channel=' + encodeURIComponent(msg.channel) + '&message_ts=' + encodeURIComponent(msg.ts));
  return data.ok ? data.permalink : '';
}

function slackUserName_(userId) {
  var data = slackGet_('users.info', 'user=' + encodeURIComponent(userId));
  if (!data.ok) return userId;
  var p = data.user.profile || {};
  return p.real_name || p.display_name || data.user.name || userId;
}

// Removes @mentions and decodes Slack's escaping (&amp; &lt; &gt;).
function cleanSlackText_(s) {
  return String(s || '').replace(/<@[A-Z0-9]+>/g, '')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').trim();
}

// ============================================================================
// Small helpers
// ============================================================================
function norm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

function round_(x) { return Math.round(x * 1e6) / 1e6; }

function isValidDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  var p = s.split('-').map(Number);
  var d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  return d.getUTCFullYear() === p[0] && d.getUTCMonth() === p[1] - 1 && d.getUTCDate() === p[2];
}

function addDays_(isoDate, n) {
  var p = isoDate.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2] + n)).toISOString().slice(0, 10);
}

// Stops values like "=HYPERLINK(...)" from being treated as formulas.
function safeCell_(v) {
  var s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function props_(name) {
  var v = PropertiesService.getScriptProperties().getProperty(name);
  if (!v) throw error_('Script Property ' + name + ' is not set. Check Project Settings -> Script Properties.', false);
  return v;
}

function error_(message, retryable) {
  var e = new Error(message);
  e.retryable = retryable;
  return e;
}

function withScriptLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function text_(s) { return ContentService.createTextOutput(String(s)); }
