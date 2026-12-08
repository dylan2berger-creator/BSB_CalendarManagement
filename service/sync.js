#!/usr/bin/env node
'use strict';
/*
 * Keeps each shop's BSB calendar in step with its hail schedule workbook,
 * without a Google user account: Google Sheets is read and written as a
 * service account, and this runs on any machine or scheduler with Node 18+.
 *
 *   node service/sync.js auto                         scheduled run, every shop that is on
 *   node service/sync.js check [--shop NAME]          mark rows, show counts, send nothing
 *   node service/sync.js send --shop NAME --confirm N send one shop's changes, at most N
 *                                                     (N from check; use it to release
 *                                                     held cancellations)
 *   node service/sync.js calendars --shop NAME        list the shop's BSB calendars
 *   node service/sync.js slots FILE                   save a calendar's slot pattern
 *
 * Settings (see README.md):
 *   config/shops.json             shops: name, workbook, env, calendarId, on
 *                                 (or the same JSON in BSB_SHOPS_JSON)
 *   config/slots/<calendar>.json  slot patterns of managed calendars
 *   GOOGLE_SERVICE_ACCOUNT_JSON   service account key (or GOOGLE_APPLICATION_CREDENTIALS)
 *   BSB_API_KEYS                  {"<shop name>": "<BSB Open API key>", ...}
 *   ALERT_WEBHOOK_URL             optional: chat webhook for problems ({"text": ...})
 *   BSB_STATE_FILE                optional: remembers which problems were reported
 *   BSB_LOG_DETAIL                "counts" (default under GitHub Actions) or "full".
 *                                 With counts, output and the run summary hold no
 *                                 customer names; details go to the alert webhook
 *                                 and the workbook's BSB Sync Log tab only.
 */
const fs = require('fs');
const path = require('path');
const host = require('./host');
const { Sheets } = require('./google');
const tzlib = require('./tz');

const ROOT = path.join(__dirname, '..');

function fail(msg, code) { process.stderr.write(msg + '\n'); process.exit(code === undefined ? 1 : code); }

function args(argv) {
  const out = { _: [] };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a.indexOf('--') === 0) { const k = a.slice(2); out[k] = argv[i + 1] && argv[i + 1].indexOf('--') !== 0 ? argv[++i] : true; }
    else out._.push(a);
  }
  return out;
}

function configDir(env) { return env.BSB_CONFIG_DIR || path.join(ROOT, 'config'); }

function loadShops(env, ctx) {
  const file = path.join(configDir(env), 'shops.json');
  let raw;
  if (env.BSB_SHOPS_JSON) raw = env.BSB_SHOPS_JSON;
  else if (fs.existsSync(file)) raw = fs.readFileSync(file, 'utf8');
  else fail('No shops: set BSB_SHOPS_JSON or create ' + file + ' (see config/shops.example.json).');
  let list;
  try { list = JSON.parse(raw).shops || []; } catch (e) { fail('The shop list is not valid JSON: ' + e.message); }
  let keys = {};
  if (env.BSB_API_KEYS) {
    try { keys = JSON.parse(env.BSB_API_KEYS); } catch (e) { fail('BSB_API_KEYS is not valid JSON ({"<shop name>": "<key>"}).'); }
  }
  return list.map(function (s) {
    return {
      name: String(s.name || '').trim(), workbook: String(s.workbook || ''),
      id: ctx.workbookId_(s.workbook), env: String(s.env || '').toUpperCase(),
      calendarId: String(s.calendarId || '').trim(), on: s.on === true,
      key: keys[String(s.name || '').trim()] || null,
    };
  });
}

/** config/slots/<calendarId>.json (a calendarPatterns response) -> slot map, or null. */
function loadSlots(env, calendarId) {
  const file = path.join(configDir(env), 'slots', calendarId + '.json');
  if (!calendarId || !fs.existsSync(file)) return null;
  return slotMap(JSON.parse(fs.readFileSync(file, 'utf8')));
}

function slotMap(parsed) {
  const pattern = (parsed && parsed.data && parsed.data.currentCalendarPattern) || parsed || {};
  const days = pattern.bodyShopCalendarPatternDay;
  if (!Array.isArray(days)) throw new Error('Not a calendarPatterns response (no bodyShopCalendarPatternDay).');
  const tz = pattern.siteTimeZone || 'America/Chicago';
  const map = {};
  days.forEach(function (d) {
    (d.patternItems || []).forEach(function (it) {
      if (!it || !it._id || !it.StartTime) return;
      const day = String(d.dateType || '').toUpperCase();
      map[day + '|' + tzlib.format(new Date(it.StartTime), tz, 'HH:mm')] =
        { id: String(it._id), day: day, end: tzlib.format(new Date(it.EndTime || it.StartTime), tz, 'HH:mm') };
    });
  });
  return { map: map, calendarId: String(pattern.calendarId || ''), count: Object.keys(map).length };
}

function readState(env) {
  const f = env.BSB_STATE_FILE || path.join(process.cwd(), '.bsb-state.json');
  try { return { file: f, data: JSON.parse(fs.readFileSync(f, 'utf8')) }; } catch (e) { return { file: f, data: {} }; }
}

async function alert(env, text, log) {
  if (!env.ALERT_WEBHOOK_URL) return;
  try {
    const r = await fetch(env.ALERT_WEBHOOK_URL, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ text: text }) });
    if (!r.ok) log('Alert webhook answered ' + r.status);
  } catch (e) { log('Alert webhook failed: ' + e.message); }
}

/** Summary lines without the warnings, which name customers. */
function countsOnly(summary, warnings) {
  return String(summary).split('\n\nWARNINGS')[0] + ((warnings || []).length ? '\nWarnings: ' + warnings.length : '');
}

function summaryFile(env, md) { if (env.GITHUB_STEP_SUMMARY) fs.appendFileSync(env.GITHUB_STEP_SUMMARY, md + '\n'); }

async function main(argv, env) {
  const a = args(argv);
  const cmd = a._[0];
  const out = function (s) { process.stdout.write(s + '\n'); };
  const brief = (env.BSB_LOG_DETAIL || (env.GITHUB_ACTIONS === 'true' ? 'counts' : 'full')) === 'counts';
  if (!cmd || ['auto', 'check', 'send', 'calendars', 'slots'].indexOf(cmd) === -1) {
    fail('Usage: node service/sync.js auto | check [--shop NAME] | send --shop NAME --confirm N | calendars --shop NAME | slots FILE', 2);
  }

  if (cmd === 'slots') {
    if (!a._[1]) fail('Usage: node service/sync.js slots FILE', 2);
    const parsed = JSON.parse(fs.readFileSync(a._[1], 'utf8'));
    const m = slotMap(parsed);
    if (!m.calendarId) fail('The pattern has no calendarId.');
    if (!m.count) fail('The pattern has no slots.');
    const dir = path.join(configDir(env), 'slots');
    fs.mkdirSync(dir, { recursive: true });
    fs.writeFileSync(path.join(dir, m.calendarId + '.json'), JSON.stringify(parsed, null, 2) + '\n');
    out('Saved ' + m.count + ' slots for calendar ' + m.calendarId + ' in config/slots/' + m.calendarId + '.json. Commit it.');
    return 0;
  }

  const ctx = host.load({ log: function () {} });
  const shops = loadShops(env, ctx);
  const pick = function () {
    if (!a.shop) return null;
    const s = shops.filter(function (x) { return x.name.toLowerCase() === String(a.shop).toLowerCase(); })[0];
    if (!s) fail('No shop named "' + a.shop + '" in config/shops.json. Shops: ' + shops.map(function (x) { return x.name; }).join(', '));
    return s;
  };
  const base = function (s) { return env.BSB_BASE_URL || ctx.baseUrls_()[s.env]; };

  if (cmd === 'calendars') {
    const s = pick() || fail('Usage: node service/sync.js calendars --shop NAME', 2);
    if (!s.key) fail('No API key for ' + s.name + ' in BSB_API_KEYS.');
    if (!base(s)) fail(s.name + ': env must be one of ' + Object.keys(ctx.baseUrls_()).join(', '));
    const r = host.httpSync([{ url: base(s) + '/calendars', method: 'get', headers: { 'X-Booster-API-Key': s.key } }])[0];
    if (r.error) fail('Could not reach BSB: ' + r.error);
    const list = r.code === 200 && (JSON.parse(r.body).data || {}).openApiBookingCalendars;
    if (!Array.isArray(list)) {
      fail('BSB answered ' + r.code + ' from ' + base(s) + '/calendars: ' + ctx.redact_(r.body, s.key).substring(0, 500) +
        (r.code === 401 ? '\nThe key must come from the same BSB environment and region as env (' + s.env + ').' : ''));
    }
    out(list.length ? list.map(function (c) { return c.id + '  ' + c.name + (c.description ? '  (' + c.description + ')' : ''); }).join('\n')
      : '(BSB returned no calendars)');
    return 0;
  }

  const mode = cmd;
  let targets;
  if (mode === 'send') {
    const s = pick();
    const n = Number(a.confirm);
    if (!s || a.confirm === undefined || !(n >= 0)) fail('Usage: node service/sync.js send --shop NAME --confirm N   (N = the count from check)', 2);
    targets = [s];
  } else {
    targets = a.shop ? [pick()] : shops.filter(function (s) { return s.on; });
  }
  if (!targets.length) { out('No shop is on in config/shops.json.'); return 0; }

  let sheets;
  try { sheets = new Sheets(env); } catch (e) { fail(e.message); }
  const current = { book: null, token: null };
  const run = host.load({
    commit: function () { if (current.book) sheets.commitSync(current.book, current.token); },
    now: env.BSB_NOW ? function () { return new Date(env.BSB_NOW); } : undefined, // tests only
  });
  const state = readState(env);
  state.data.alerted = state.data.alerted || {};
  const results = [];
  const shown = function (r) {
    if (!brief || r.error) return r.attention;
    return 'yes, ' + r.attention.split('\n').length + ' item(s). Details: the alert and the "BSB Sync Log" tab of the workbook.';
  };

  for (const s of targets) {
    let res;
    try {
      if (!s.id) throw new Error('workbook must be the link to the shop\'s workbook.');
      if (!base(s)) throw new Error('env must be one of ' + Object.keys(run.baseUrls_()).join(', ') + '.');
      if (mode !== 'check' && !s.key) throw new Error('No API key in BSB_API_KEYS for "' + s.name + '".');
      if (mode !== 'check' && !s.calendarId) throw new Error('No calendarId. Use: node service/sync.js calendars --shop "' + s.name + '"');
      const slots = loadSlots(env, s.calendarId);
      const book = await sheets.read(s.id);
      current.book = book;
      current.token = await sheets.accessToken();
      res = run.run_(mode, { name: s.name, ss: book, key: s.key, env: s.env, calendarId: s.calendarId,
        slots: slots ? slots.map : null, base: base(s) },
      { t0: Date.now(), maxTotal: mode === 'send' ? Number(a.confirm) : undefined });
      sheets.commitSync(book, current.token);
    } catch (e) {
      res = { error: run.redact_(e.message, s.key) };
    } finally {
      current.book = null;
    }
    res.shop = s;
    res.attention = res.error || res.attention || '';
    results.push(res);
    out('== ' + s.name + ' (' + s.env + ') ==\n' + (res.error ? 'ERROR: ' + res.error
      : mode === 'check' ? (brief ? countsOnly(res.summary, res.warnings) : res.summary) + '\nChanges to send: ' + res.total
        : res.doneMsg + (res.attention ? '\nNEEDS ATTENTION: ' + shown(res) : '')) + '\n');
  }

  summaryFile(env, '### BSB sync: ' + mode + '\n\n| Shop | Result | Needs attention |\n|---|---|---|\n' + results.map(function (r) {
    const cell = function (x) { return String(x || '').replace(/\|/g, '/').replace(/\n+/g, '<br>'); };
    return '| ' + cell(r.shop.name) + ' | ' + cell(r.error ? 'ERROR' : mode === 'check' ? r.total + ' change(s) to send' : r.oneLine) + ' | ' + cell(r.attention && shown(r)) + ' |';
  }).join('\n'));

  if (mode !== 'check') {
    const fresh = [];
    results.forEach(function (r) {
      const k = r.shop.name;
      if (!r.attention) { delete state.data.alerted[k]; return; }
      const h = run.hash_(r.attention);
      if (state.data.alerted[k] === h) return;
      state.data.alerted[k] = h;
      fresh.push(r);
    });
    if (fresh.length) {
      await alert(env, 'BSB hail sync: ' + fresh.length + ' shop(s) need attention\n\n' +
        fresh.map(function (r) { return r.shop.name + ': ' + r.attention; }).join('\n\n'), out);
    }
    try { fs.writeFileSync(state.file, JSON.stringify(state.data, null, 2)); } catch (e) { out('Could not save ' + state.file + ': ' + e.message); }
  }
  return results.length && results.every(function (r) { return r.error; }) ? 1 : 0;
}

if (require.main === module) {
  main(process.argv.slice(2), process.env).then(function (code) { process.exitCode = code; },
    function (e) { fail('Failed: ' + e.message); });
}

module.exports = { main, slotMap };
