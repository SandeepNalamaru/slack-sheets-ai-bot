// Offline tests for Code.gs. Run with:  node tests/logic.test.js
// Google Apps Script services, Slack and the AI are replaced with small fakes,
// so this checks the bot's logic (queue, checks, arithmetic, sheet writes, replies) without any accounts.

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

// ---------------------------------------------------------------------------
// Fakes
// ---------------------------------------------------------------------------
function makeEnv() {
  const props = {};
  const slackPosts = [];
  const aiAnswers = []; // queue of {code, body} the fake AI returns
  const failOn = { appendRowCall: 0 }; // make the Nth sheet.appendRow throw (0 = never)
  let appendCalls = 0;

  function makeSheet(name, rows) {
    const s = {
      name, rows,
      getLastRow: () => s.rows.length,
      appendRow: (v) => {
        appendCalls++;
        if (failOn.appendRowCall && appendCalls === failOn.appendRowCall) throw new Error('Sheets timed out');
        s.rows.push(v.map(String));
      },
      deleteRow: (r) => { s.rows.splice(r - 1, 1); },
      setFrozenRows: () => {},
      getRange: (row, col, nr = 1, nc = 1) => ({
        getDisplayValues: () => s.rows.slice(row - 1, row - 1 + nr).map(r => {
          const out = [];
          for (let c = 0; c < nc; c++) out.push(String(r[col - 1 + c] ?? '').replace(/^'/, ''));
          return out;
        }),
        getDisplayValue: () => String(s.rows[row - 1][col - 1] ?? '').replace(/^'/, ''),
        setValue: (v) => { s.rows[row - 1][col - 1] = String(v); },
        setFontWeight: () => {}
      })
    };
    return s;
  }
  const sheets = {
    Inventory: makeSheet('Inventory', [['Item Name', 'CAT #', 'Quantity', 'Last Ordered', 'Last Updated By']]),
    Log: makeSheet('Log', [['Timestamp', 'Who', 'Action', 'CAT #', 'Item Name', 'Change', 'Qty Before', 'Qty After', 'Slack Message']])
  };
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet(n, [])), getId: () => 'sheet1' };
  const lock = { waitLock() {}, tryLock() { return true; }, releaseLock() {} };

  const ctx = {
    console: { log() {}, warn() {}, error() {} },
    PropertiesService: { getScriptProperties: () => ({
      getProperty: (k) => (k in props ? props[k] : null),
      setProperty: (k, v) => { props[k] = String(v); },
      deleteProperty: (k) => { delete props[k]; },
      getProperties: () => Object.assign({}, props)
    }) },
    LockService: { getScriptLock: () => lock, getDocumentLock: () => lock },
    Utilities: { formatDate: (d) => d.toISOString().slice(0, 10) },
    Session: { getScriptTimeZone: () => 'UTC' },
    SpreadsheetApp: { openById: () => ss, getActiveSpreadsheet: () => ss },
    ContentService: { createTextOutput: (s) => ({ text: s }) },
    UrlFetchApp: { fetch: (url, opts) => {
      const resp = (code, body) => ({ getResponseCode: () => code, getContentText: () => JSON.stringify(body) });
      if (url.includes('generativelanguage')) {
        const a = aiAnswers.shift();
        if (!a) throw new Error('test forgot to queue an AI answer');
        return resp(a.code, a.body);
      }
      if (url.includes('chat.postMessage')) { slackPosts.push(JSON.parse(opts.payload)); return resp(200, { ok: true }); }
      if (url.includes('users.info')) return resp(200, { ok: true, user: { profile: { real_name: 'Sam' } } });
      if (url.includes('chat.getPermalink')) return resp(200, { ok: true, permalink: 'https://slack.example/p1' });
      throw new Error('unexpected fetch ' + url);
    } }
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), ctx);
  props.SHEET_ID = 'sheet1';
  props.SLACK_VERIFICATION_TOKEN = 'vtok';
  props.SLACK_BOT_TOKEN = 'xoxb-test';
  props.GEMINI_API_KEY = 'gkey';

  return {
    ctx, props, sheets, slackPosts, aiAnswers, failOn,
    // Queue an AI answer that reads as the given items.
    ai: (items, extra = {}) => aiAnswers.push({ code: 200, body: { candidates: [{ content: { parts: [{ text: JSON.stringify(Object.assign({ is_inventory: true, items, problem: null }, extra)) }] } }] } }),
    aiBusy: () => { aiAnswers.push({ code: 503, body: {} }); aiAnswers.push({ code: 503, body: {} }); }, // main + backup
    post: (ts, text) => ctx.doPost({ postData: { contents: JSON.stringify({ token: 'vtok', type: 'event_callback', event: { type: 'app_mention', channel: 'C1', ts, user: 'U1', text: '<@UBOT> ' + text } }) } }),
    inventory: () => sheets.Inventory.rows.slice(1).map(r => [r[0], r[1].replace(/^'/, ''), Number(r[2])]),
    lastReply: () => (slackPosts[slackPosts.length - 1] || {}).text || ''
  };
}

const I = (action, item, cat, qty, order_date = null) => ({ action, item, cat, qty, order_date });

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------
const tests = {
  'new item, reorder adds, use subtracts'() {
    const t = makeEnv();
    t.ai([I('add', 'Apples', 'WMT-12302027', 5)]); t.post('1000.1', 'ordered 5 Apples WMT-12302027'); t.ctx.processQueue();
    t.ai([I('add', 'apples', 'WMT-12302027', 3)]); t.post('1000.2', 'reordered 3 apples WMT-12302027'); t.ctx.processQueue();
    t.ai([I('subtract', null, 'WMT-12302027', 2)]); t.post('1000.3', 'used 2 WMT-12302027'); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), [['Apples', 'WMT-12302027', 6]]);
    assert.strictEqual(t.sheets.Log.rows.length - 1, 3);
    assert.match(t.lastReply(), /8 → 6 \(-2\)/);
  },

  'set and delete'() {
    const t = makeEnv();
    t.ai([I('add', 'Apples', 'WMT-1', 5)]); t.post('1.1', 'ordered 5 WMT-1'); t.ctx.processQueue();
    t.ai([I('set', null, 'WMT-1', 10)]); t.post('1.2', 'WMT-1 should be 10'); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), [['Apples', 'WMT-1', 10]]);
    t.ai([I('delete', null, 'WMT-1', null)]); t.post('1.3', 'remove WMT-1'); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), []);
  },

  'Slack retries never create duplicates'() {
    const t = makeEnv();
    t.ai([I('add', 'Apples', 'WMT-12302027', 5)]);
    t.post('2.1', 'ordered 5 WMT-12302027'); t.post('2.1', 'ordered 5 WMT-12302027'); // same message twice
    t.ctx.processQueue();
    t.post('2.1', 'ordered 5 WMT-12302027'); // retry after it was handled
    t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), [['Apples', 'WMT-12302027', 5]]);
  },

  'busy AI: message stays queued and is retried next run (not lost)'() {
    const t = makeEnv();
    t.aiBusy(); t.post('3.1', 'ordered 5 WMT-12302027'); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), []);
    assert.strictEqual(t.slackPosts.length, 0, 'no error reply yet, it will retry');
    t.ai([I('add', 'Apples', 'WMT-12302027', 5)]); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), [['Apples', 'WMT-12302027', 5]]);
  },

  'busy AI every time: gives up after MAX_ATTEMPTS with one reply'() {
    const t = makeEnv();
    t.post('4.1', 'ordered 5 WMT-12302027');
    for (let i = 0; i < 3; i++) { t.aiBusy(); t.ctx.processQueue(); }
    assert.strictEqual(t.slackPosts.length, 1);
    assert.match(t.lastReply(), /nothing was changed/);
    t.ctx.processQueue(); // nothing left
    assert.strictEqual(t.slackPosts.length, 1);
  },

  'many queued messages do not overflow a single property'() {
    const t = makeEnv();
    for (let i = 0; i < 200; i++) t.post('5.' + i, 'ordered 1 CAT-' + i + ' ' + 'x'.repeat(200));
    const queued = Object.keys(t.props).filter(k => k.startsWith('q_'));
    assert.strictEqual(queued.length, 200);
    assert.ok(Object.values(t.props).every(v => v.length < 9000));
  },

  'CAT check: a shortened CAT # is rejected'() {
    assert.strictEqual(makeEnv().ctx.catAppearsIn_('1234', 'ordered 2 of 41234-5'), false);
    assert.strictEqual(makeEnv().ctx.catAppearsIn_('41234-5', 'ordered 2 of 41234-5'), true);
    assert.strictEqual(makeEnv().ctx.catAppearsIn_('179124-1L', 'cat 179124 1l please'), true);
    assert.strictEqual(makeEnv().ctx.catAppearsIn_('WMT-1230', 'WMT-12302027'), false);
  },

  'CAT check blocks the whole message'() {
    const t = makeEnv();
    t.ai([I('add', 'Apples', 'WMT-12302027', 1), I('add', 'Pears', '1234', 1)]);
    t.post('6.1', '1 apples WMT-12302027 and 1 pears 41234-5'); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), []);
    assert.match(t.lastReply(), /couldn't match it/);
  },

  'partial failure is reported honestly'() {
    const t = makeEnv();
    t.failOn.appendRowCall = 3; // 1st item: inventory row + log row OK, 2nd item's inventory row fails
    t.ai([I('add', 'Apples', 'WMT-1', 1), I('add', 'Pears', 'PRS-2', 1)]);
    t.post('7.1', '1 WMT-1 and 1 PRS-2'); t.ctx.processQueue();
    assert.deepStrictEqual(t.inventory(), [['Apples', 'WMT-1', 1]]);
    assert.match(t.lastReply(), /only some changes were saved/);
    assert.match(t.lastReply(), /Apples/);
    assert.strictEqual(t.sheets.Log.rows.length - 1, 1, 'log matches what was saved');
  },

  'validation messages'() {
    const t = makeEnv();
    const plan = (items, src) => t.ctx.planChanges({ is_inventory: true, problem: null, items }, src, '2026-11-30', [{ row: 2, item: 'Apples', cat: 'WMT-1', qty: 5 }]);
    assert.match(plan([I('add', 'x', null, 1)], 'x').problems[0], /missing CAT/);
    assert.match(plan([I('add', 'x', 'ABC123', 0)], 'ABC123').problems[0], /invalid quantity/);
    assert.match(plan([I('add', 'x', 'ABC123', 1, '2026-02-30')], 'ABC123').problems[0], /order date/);
    assert.match(plan([I('add', 'x', 'ABC123', 1, '2026-12-25')], 'ABC123').problems[0], /future/);
    assert.match(plan([I('subtract', null, 'WMT-1', 9)], 'WMT-1').problems[0], /negative/);
    assert.match(plan([I('subtract', null, 'NEW-9', 1)], 'NEW-9').problems[0], /not in the sheet/);
    assert.strictEqual(plan([I('add', null, 'WMT-1', 0.1), I('add', null, 'WMT-1', 0.2)], 'WMT-1').changes[1].after, 5.3);
  },

  'not an inventory message gets the help reply'() {
    const t = makeEnv();
    t.aiAnswers.push({ code: 200, body: { candidates: [{ content: { parts: [{ text: '{"is_inventory":false,"items":[],"problem":null}' }] } }] } });
    t.post('8.1', 'hello!'); t.ctx.processQueue();
    assert.match(t.lastReply(), /didn't find an inventory update/);
  },

  'bad verification token is rejected'() {
    const t = makeEnv();
    const r = t.ctx.doPost({ postData: { contents: JSON.stringify({ token: 'wrong', type: 'event_callback', event: { type: 'app_mention', channel: 'C', ts: '9', user: 'U', text: 'x' } }) } });
    assert.strictEqual(r.text, 'forbidden');
    assert.strictEqual(Object.keys(t.props).filter(k => k.startsWith('q_')).length, 0);
  }
};

let failed = 0;
for (const [name, fn] of Object.entries(tests)) {
  try { fn(); console.log('PASS  ' + name); } catch (e) { failed++; console.log('FAIL  ' + name + '\n      ' + e.message); }
}
console.log(`\n${Object.keys(tests).length - failed}/${Object.keys(tests).length} passed`);
process.exit(failed ? 1 : 0);
