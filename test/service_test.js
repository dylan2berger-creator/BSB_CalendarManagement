'use strict';
// End-to-end tests of the Node service (service/sync.js): it runs as a separate
// process against a fake Google Sheets API and a fake BSB API served here.
//   node test/service_test.js "/path/to/Yukon Ranchwood - Hi-Tech Hail Schedule.xlsx"
const fs = require('fs');
const os = require('os');
const path = require('path');
const http = require('http');
const crypto = require('crypto');
const assert = require('assert');
const { spawn } = require('child_process');
const { readXlsx } = require('./xlsx');
const { makeBsb } = require('./mocks');
const tzlib = require('../service/tz');

const XLSX_PATH = process.argv[2] || process.env.BSB_SAMPLE_XLSX;
if (!XLSX_PATH || !fs.existsSync(XLSX_PATH)) { console.error('Pass the sample workbook path.'); process.exit(2); }
const WORKBOOK = readXlsx(XLSX_PATH);
const TZ = 'America/Chicago';
const SYNC = path.join(__dirname, '..', 'service', 'sync.js');
const NOW = '2026-12-08T13:00:00.000Z'; // Tue Dec 8 2026, 7:00 am Chicago

// ---- Fake Google: token endpoint + Sheets API ------------------------------------

const { publicKey, privateKey } = crypto.generateKeyPairSync('rsa', { modulusLength: 2048 });

/** One workbook held the way the Sheets API stores it. */
function makeBook(id, sheets) {
  let nextId = 100;
  return {
    id: id,
    sheets: sheets.map(function (s) {
      return {
        props: { sheetId: nextId++, title: s.name, hidden: false, gridProperties: { rowCount: 1000, columnCount: 26 } },
        cells: (s.cells || []).map(function (r) { return (r || []).map(function (c) { return c && c.d !== '' ? { v: c.v, f: c.d, type: null } : null; }); }),
        hiddenCols: {},
      };
    }),
  };
}
function sheetById(book, id) { return book.sheets.find(function (s) { return s.props.sheetId === id; }); }
function bookSheet(book, title) { return book.sheets.find(function (s) { return s.props.title === title; }); }
function cellAt(sh, r, c) { return (sh.cells[r] || [])[c] || null; }
function setCell(sh, r, c, x) { while (sh.cells.length <= r) sh.cells.push([]); sh.cells[r][c] = x; }
/** Value shown at 1-based row/column, by header name. */
function shown(book, title, row, header) {
  const sh = bookSheet(book, title);
  const head = (sh.cells[0] || []).map(function (x) { return x ? String(x.f).trim() : ''; });
  const c = head.indexOf(header);
  if (c === -1) return undefined;
  const x = cellAt(sh, row - 1, c);
  return x ? x.f : '';
}
function typeIn(book, title, row, header, value) {
  const sh = bookSheet(book, title);
  const head = (sh.cells[0] || []).map(function (x) { return x ? String(x.f).trim() : ''; });
  const c = typeof header === 'number' ? header - 1 : head.indexOf(header);
  setCell(sh, row - 1, c, value === '' ? null : { v: value, f: String(value), type: null });
}

function toApi(book) {
  return {
    spreadsheetId: book.id, properties: { title: 'Book ' + book.id, timeZone: TZ },
    sheets: book.sheets.map(function (s) {
      return { properties: s.props, data: [{ rowData: s.cells.map(function (r) {
        return { values: (r || []).map(function (x) {
          if (!x) return {};
          const ev = typeof x.v === 'number' ? { numberValue: x.v } : typeof x.v === 'boolean' ? { boolValue: x.v } : { stringValue: String(x.v) };
          return { formattedValue: x.f, effectiveValue: ev, effectiveFormat: x.type ? { numberFormat: { type: x.type } } : undefined };
        }) };
      }) }] };
    }),
  };
}

function applyRequests(book, reqs) {
  reqs.forEach(function (q) {
    if (q.addSheet) {
      book.sheets.push({ props: Object.assign({ hidden: false }, q.addSheet.properties), cells: [], hiddenCols: {} });
    } else if (q.updateSheetProperties) {
      Object.assign(sheetById(book, q.updateSheetProperties.properties.sheetId).props, { hidden: q.updateSheetProperties.properties.hidden });
    } else if (q.appendDimension) {
      sheetById(book, q.appendDimension.sheetId).props.gridProperties.columnCount += q.appendDimension.length;
    } else if (q.updateDimensionProperties) {
      const r = q.updateDimensionProperties.range;
      sheetById(book, r.sheetId).hiddenCols[r.startIndex] = true;
    } else if (q.repeatCell) {
      const r = q.repeatCell.range, nf = q.repeatCell.cell.userEnteredFormat.numberFormat;
      if (!nf || nf.type !== 'DATE_TIME') return;
      const sh = sheetById(book, r.sheetId);
      for (let i = r.startRowIndex; i < r.endRowIndex; i++) for (let j = r.startColumnIndex; j < r.endColumnIndex; j++) {
        const x = cellAt(sh, i, j);
        if (x && typeof x.v === 'number') { x.type = 'DATE_TIME'; x.f = tzlib.format(tzlib.fromSerial(x.v, TZ), TZ, 'yyyy-MM-dd HH:mm'); }
      }
    } else if (q.updateCells) {
      const u = q.updateCells;
      if (u.range && !u.start) { sheetById(book, u.range.sheetId).cells = []; return; }
      const sh = sheetById(book, u.start.sheetId);
      if (u.start.columnIndex + Math.max.apply(null, u.rows.map(function (r) { return r.values.length; })) > sh.props.gridProperties.columnCount) {
        throw new Error('write past the last column');
      }
      u.rows.forEach(function (row, i) {
        row.values.forEach(function (cell, j) {
          const uv = cell.userEnteredValue;
          if (!uv) { setCell(sh, u.start.rowIndex + i, u.start.columnIndex + j, null); return; }
          const v = uv.stringValue !== undefined ? uv.stringValue : uv.numberValue !== undefined ? uv.numberValue : uv.boolValue;
          setCell(sh, u.start.rowIndex + i, u.start.columnIndex + j, { v: v, f: String(v), type: null });
        });
      });
    } else {
      throw new Error('fake Sheets: unsupported request ' + Object.keys(q)[0]);
    }
  });
}

function startGoogle(books) {
  const g = { books: books, reads: 0, writes: 0, denied: {} };
  g.server = http.createServer(function (req, res) {
    let body = '';
    req.on('data', function (c) { body += c; });
    req.on('end', function () {
      const send = function (code, obj) { res.writeHead(code, { 'Content-Type': 'application/json' }); res.end(JSON.stringify(obj)); };
      if (req.url === '/token') {
        const jwt = decodeURIComponent(body.match(/assertion=([^&]+)/)[1]).split('.');
        const ok = crypto.createVerify('RSA-SHA256').update(jwt[0] + '.' + jwt[1])
          .verify(publicKey, Buffer.from(jwt[2].replace(/-/g, '+').replace(/_/g, '/'), 'base64'));
        const claims = JSON.parse(Buffer.from(jwt[1], 'base64').toString());
        if (!ok || claims.scope !== 'https://www.googleapis.com/auth/spreadsheets') return send(400, { error: 'invalid_grant' });
        return send(200, { access_token: 'tok-123', expires_in: 3600 });
      }
      if (req.headers.authorization !== 'Bearer tok-123') return send(401, { error: 'unauthenticated' });
      const m = req.url.match(/^\/v4\/spreadsheets\/([^/?:]+)(:batchUpdate)?/);
      const book = m && books[decodeURIComponent(m[1])];
      if (!book || g.denied[m[1]]) return send(404, { error: { message: 'Requested entity was not found.' } });
      if (m[2]) {
        try { applyRequests(book, JSON.parse(body).requests); } catch (e) { return send(400, { error: { message: e.message } }); }
        g.writes++;
        return send(200, { spreadsheetId: book.id, replies: [] });
      }
      g.reads++;
      return send(200, toApi(book));
    });
  });
  return g;
}

// ---- Fake BSB over HTTP -------------------------------------------------------

function startBsb(onRequest) {
  const env = { apiRoot: '', otherRoots: [], clockMs: 0 };
  const bsb = makeBsb(env);
  bsb.hooks = [];
  const server = http.createServer(function (req, res) {
    let body = '';
    req.on('data', function (c) { body += c; });
    req.on('end', function () {
      const params = { method: req.method, headers: { 'X-Booster-API-Key': req.headers['x-booster-api-key'] },
        contentType: req.headers['content-type'], payload: body || undefined };
      if (onRequest) onRequest(req.method, req.url, body);
      const r = bsb.handle(env.apiRoot + req.url.replace(/^\/open-api/, ''), params);
      res.writeHead(r.getResponseCode(), { 'Content-Type': 'application/json' });
      res.end(r.getContentText());
    });
  });
  return { bsb: bsb, env: env, server: server };
}

// ---- Harness ------------------------------------------------------------------------

function listen(server) { return new Promise(function (ok) { server.listen(0, '127.0.0.1', function () { ok(server.address().port); }); }); }

async function setup(opts) {
  opts = opts || {};
  const books = { shopYukon0000000000000000: makeBook('shopYukon0000000000000000', WORKBOOK) };
  if (opts.second) books.shopMustang00000000000000 = makeBook('shopMustang00000000000000', WORKBOOK);
  const google = startGoogle(books);
  const hooks = [];
  const fakeBsb = startBsb(function (m, u, b) { hooks.forEach(function (h) { h(m, u, b); }); });
  const webhook = { posts: [] };
  webhook.server = http.createServer(function (req, res) {
    let b = ''; req.on('data', function (c) { b += c; });
    req.on('end', function () { webhook.posts.push(JSON.parse(b)); res.writeHead(200); res.end('ok'); });
  });
  const gp = await listen(google.server), bp = await listen(fakeBsb.server), wp = await listen(webhook.server);
  fakeBsb.env.apiRoot = 'http://127.0.0.1:' + bp + '/open-api';
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'bsb-svc-'));
  fs.mkdirSync(path.join(dir, 'slots'));
  const shops = [{ name: 'Yukon', workbook: 'https://docs.google.com/spreadsheets/d/shopYukon0000000000000000/edit', env: 'STAGING', calendarId: 'cal_hail1', on: true }];
  if (opts.second) shops.push({ name: 'Mustang', workbook: 'shopMustang00000000000000', env: 'PROD', calendarId: 'cal_m1', on: true });
  fs.writeFileSync(path.join(dir, 'shops.json'), JSON.stringify({ shops: shops }));
  fakeBsb.bsb.otherKeys.push('key-two');
  const keys = { Yukon: fakeBsb.bsb.key, Mustang: opts.mustangKey || 'key-two' };
  const t = {
    google: google, bsb: fakeBsb.bsb, hooks: hooks, webhook: webhook, dir: dir, yukon: books.shopYukon0000000000000000,
    mustang: books.shopMustang00000000000000,
    env: Object.assign({}, process.env, {
      GOOGLE_SERVICE_ACCOUNT_JSON: JSON.stringify({ type: 'service_account', client_email: 'sync@example.iam.gserviceaccount.com',
        private_key: privateKey.export({ type: 'pkcs8', format: 'pem' }), token_uri: 'http://127.0.0.1:' + gp + '/token' }),
      GOOGLE_SHEETS_BASE: 'http://127.0.0.1:' + gp,
      BSB_BASE_URL: fakeBsb.env.apiRoot + '/v1',
      BSB_API_KEYS: JSON.stringify(keys),
      BSB_CONFIG_DIR: dir,
      BSB_STATE_FILE: path.join(dir, 'state.json'),
      ALERT_WEBHOOK_URL: 'http://127.0.0.1:' + wp + '/hook',
      BSB_NOW: NOW,
      GITHUB_ACTIONS: '', BSB_LOG_DETAIL: '', BSB_SHOPS_JSON: '',
      GITHUB_STEP_SUMMARY: path.join(dir, 'summary.md'),
    }),
  };
  t.run = function () {
    const argv = Array.prototype.slice.call(arguments);
    return new Promise(function (ok) {
      const p = spawn(process.execPath, [SYNC].concat(argv), { env: t.env });
      let out = '', err = '';
      p.stdout.on('data', function (c) { out += c; });
      p.stderr.on('data', function (c) { err += c; });
      p.on('close', function (code) { ok({ code: code, out: out, err: err }); });
    });
  };
  t.close = function () { [google.server, fakeBsb.server, webhook.server].forEach(function (s) { s.close(); }); };
  return t;
}

const tests = [];
function test(name, fn, opts) { tests.push({ name: name, fn: fn, opts: opts }); }
const F18 = 'Fri 12-18', T8 = 'Tues 12-8';

// ---- Tests --------------------------------------------------------------------------

test('auto: posts rows with a phone, writes status, IDs and BSB columns back to the sheet', async function (t) {
  typeIn(t.yukon, T8, 2, 5, 'call 405-555-0142');            // NOTES of 8:00 am
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0, r.err + r.out);
  const head = bookSheet(t.yukon, F18).cells[0].map(function (x) { return x && x.f; });
  assert.deepStrictEqual(head.slice(-8), ['Phone', 'Email', 'BSB Status', 'BSB Repair ID', 'BSB Booking ID', 'BSB Response', 'BSB Posted At', 'BSB Fingerprint']);
  assert(bookSheet(t.yukon, F18).hiddenCols[head.indexOf('BSB Fingerprint')], 'fingerprint column hidden');
  assert.strictEqual(shown(t.yukon, F18, 5, 'BSB Status'), 'POSTED');
  assert(/^bk_\d+$/.test(shown(t.yukon, F18, 5, 'BSB Booking ID')));
  assert.strictEqual(shown(t.yukon, T8, 2, 'BSB Status'), 'POSTED');
  assert.strictEqual(shown(t.yukon, T8, 2, 'Phone'), '4055550142');
  assert.strictEqual(shown(t.yukon, T8, 3, 'BSB Status'), 'NEEDS PHONE OR EMAIL');
  assert.strictEqual(t.bsb.live().length, 2);
  const post = t.bsb.requests.find(function (q) { return q.method === 'POST' && q.path === '/bookings' && q.body.bookingInfo.startTime === '2026-12-08T14:00:00.000Z'; });
  assert(post, 'Tues 8:00 am Chicago = 14:00Z');
  const reg = bookSheet(t.yukon, 'BSB Registry');
  assert(reg && reg.props.hidden, 'hidden registry tab');
  const log = bookSheet(t.yukon, 'BSB Sync Log');
  assert(log && log.cells.some(function (r) { return (r || []).some(function (x) { return x && /Automatic sync/.test(x.f); }); }), 'run logged in the workbook');
  assert(/\| Yukon \| New bookings: 2/.test(fs.readFileSync(path.join(t.dir, 'summary.md'), 'utf8')));
  // second run: nothing new is sent
  const n = t.bsb.requests.length;
  const r2 = await t.run('auto');
  assert.strictEqual(r2.code, 0);
  assert.strictEqual(t.bsb.requests.length, n);
});

test('the repair ID is in the sheet before the booking is sent', async function (t) {
  const seen = [];
  t.hooks.push(function (method, url, body) {
    if (method !== 'POST' || !/\/bookings$/.test(url)) return;
    const id = JSON.parse(body).repairInfo.id;
    seen.push(shown(t.yukon, F18, 5, 'BSB Repair ID') === id);
  });
  await t.run('auto');
  assert.deepStrictEqual(seen, [true]);
});

test('dates survive the round trip: a deleted row is cancelled from the registry', async function (t) {
  await t.run('auto');
  const bid = shown(t.yukon, F18, 5, 'BSB Booking ID');
  const reg = bookSheet(t.yukon, 'BSB Registry');
  assert.strictEqual(reg.cells[1][2].type, 'DATE_TIME', 'Start stored as a date');
  // the whole row is deleted
  bookSheet(t.yukon, F18).cells.splice(4, 1);
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0, r.err);
  assert(t.bsb.bookings[bid].cancelled, r.out);
});

test('check marks rows and sends nothing; send needs the confirmed count', async function (t) {
  typeIn(t.yukon, T8, 2, 5, '405-555-0142');
  typeIn(t.yukon, T8, 3, 5, '405-555-0143');
  const c = await t.run('check');
  assert.strictEqual(c.code, 0, c.err);
  assert(/Changes to send: 3/.test(c.out), c.out);
  assert.strictEqual(t.bsb.requests.length, 0);
  assert.strictEqual(shown(t.yukon, T8, 2, 'BSB Status'), 'READY');
  const bad = await t.run('send', '--shop', 'Yukon');
  assert.strictEqual(bad.code, 2);
  const low = await t.run('send', '--shop', 'yukon', '--confirm', '2');
  assert(/sheet changed after the check \(3 changes now, 2 confirmed\)/.test(low.out), low.out);
  assert.strictEqual(t.bsb.requests.length, 0);
  const ok = await t.run('send', '--shop', 'yukon', '--confirm', '3');
  assert(/New bookings: 3/.test(ok.out), ok.out);
});

test('two shops: own key, own calendar, own address; a bad key alerts once', async function (t) {
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0, r.err);
  assert(/== Yukon \(STAGING\) ==[\s\S]*== Mustang \(PROD\) ==/.test(r.out), r.out);
  const posts = t.bsb.requests.filter(function (q) { return q.method === 'POST' && q.path === '/bookings'; });
  assert.deepStrictEqual(posts.map(function (q) { return q.body.bookingInfo.calendarId; }).sort(), ['cal_hail1', 'cal_m1']);
  assert(posts.every(function (q) { return q.headers['X-Booster-API-Key'] === (q.body.bookingInfo.calendarId === 'cal_m1' ? 'stale' : t.bsb.key); }));
  assert.strictEqual(shown(t.mustang, F18, 5, 'BSB Status'), 'ERROR 401');
  assert.strictEqual(t.webhook.posts.length, 1);
  assert(/Mustang: 1 error\(s\) from BSB/.test(t.webhook.posts[0].text), t.webhook.posts[0].text);
  assert(t.webhook.posts[0].text.indexOf('stale') === -1, 'no key in the alert');
  await t.run('auto');
  assert.strictEqual(t.webhook.posts.length, 1, 'same problem not reported again');
}, { second: true, mustangKey: 'stale' });

test('a workbook not shared with the service account: other shops still sync', async function (t) {
  t.google.denied.shopMustang00000000000000 = true;
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0);
  assert(/Mustang \(PROD\) ==\nERROR: Cannot open the workbook \(404\)\. Share it with sync@example\.iam\.gserviceaccount\.com/.test(r.out), r.out);
  assert.strictEqual(shown(t.yukon, F18, 5, 'BSB Status'), 'POSTED');
  assert(/Mustang: Cannot open/.test(t.webhook.posts[0].text));
}, { second: true });

test('managed calendar: slots command saves the pattern; bookings carry slot and weekday', async function (t) {
  const days = ['SUNDAY', 'MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY'];
  const pattern = { data: { currentCalendarPattern: { calendarId: 'cal_hail1', siteTimeZone: TZ,
    bodyShopCalendarPatternDay: days.map(function (day, di) {
      const items = [];
      for (let m = 480; m <= 1020; m += 30) {
        const st = tzlib.zoned(2026, 12, 6 + di, Math.floor(m / 60), m % 60, TZ);
        items.push({ StartTime: st.toISOString(), EndTime: new Date(st.getTime() + 1800000).toISOString(), _id: 'slot_' + day + '_' + m });
      }
      return { dateType: day, patternItems: items };
    }) } } };
  const f = path.join(t.dir, 'pattern.json');
  fs.writeFileSync(f, JSON.stringify(pattern));
  const s = await t.run('slots', f);
  assert(/Saved 133 slots for calendar cal_hail1/.test(s.out), s.out + s.err);
  assert(fs.existsSync(path.join(t.dir, 'slots', 'cal_hail1.json')));
  t.bsb.managed.cal_hail1 = [].concat.apply([], pattern.data.currentCalendarPattern.bodyShopCalendarPatternDay.map(function (d) { return d.patternItems.map(function (i) { return i._id; }); }));
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0, r.err);
  const p = t.bsb.requests.find(function (q) { return q.method === 'POST' && q.path === '/bookings'; });
  assert.strictEqual(p.body.bookingInfo.calendarPatternItemId, 'slot_FRIDAY_570');
  assert.strictEqual(p.body.bookingInfo.dateType, 'FRIDAY');
  assert.strictEqual(shown(t.yukon, F18, 5, 'BSB Status'), 'POSTED');
});

test('under GitHub Actions the output holds counts, not customer names', async function (t) {
  await t.run('auto');
  const post = t.bsb.requests.find(function (q) { return q.method === 'POST' && q.path === '/bookings'; });
  const last = post.body.customerInfo.lastName;
  assert(last, 'test needs a customer name');
  bookSheet(t.yukon, F18).props.title = 'Friday';              // tab without a date: warning names the customer
  t.env.GITHUB_ACTIONS = 'true';
  fs.writeFileSync(t.env.GITHUB_STEP_SUMMARY, '');
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0, r.err);
  assert(/NEEDS ATTENTION: yes, 1 item\(s\)/.test(r.out), r.out);
  const c = await t.run('check');
  assert(/Warnings: 1/.test(c.out), c.out);
  [r.out, c.out, fs.readFileSync(t.env.GITHUB_STEP_SUMMARY, 'utf8')].forEach(function (text) {
    assert(text.toUpperCase().indexOf(last.toUpperCase()) === -1, 'name leaked: ' + text);
  });
  assert(t.webhook.posts[0].text.toUpperCase().indexOf(last.toUpperCase()) !== -1, 'the alert has the details');
  t.env.BSB_LOG_DETAIL = 'full';
  const full = await t.run('check');
  assert(full.out.toUpperCase().indexOf(last.toUpperCase()) !== -1);
});

test('the shop list can come from BSB_SHOPS_JSON instead of a file', async function (t) {
  t.env.BSB_SHOPS_JSON = fs.readFileSync(path.join(t.dir, 'shops.json'), 'utf8');
  fs.unlinkSync(path.join(t.dir, 'shops.json'));
  const r = await t.run('auto');
  assert.strictEqual(r.code, 0, r.err);
  assert(/New bookings: 1/.test(r.out), r.out);
  t.env.BSB_SHOPS_JSON = '{nope';
  const bad = await t.run('auto');
  assert(/not valid JSON/.test(bad.err));
});

test('calendars lists the shop\'s BSB calendars; a wrong key explains itself', async function (t) {
  const r = await t.run('calendars', '--shop', 'Yukon');
  assert.strictEqual(r.code, 0, r.err);
  assert(/^cal_hail1  Hail Estimates  \(Estimator 1\)$/m.test(r.out), r.out);
  t.env.BSB_API_KEYS = JSON.stringify({ Yukon: 'nope' });
  const bad = await t.run('calendars', '--shop', 'Yukon');
  assert.strictEqual(bad.code, 1);
  assert(/BSB answered 401[\s\S]*same BSB environment/.test(bad.err), bad.err);
  assert(bad.err.indexOf('nope') === -1);
});

test('missing settings are reported, not crashed on', async function (t) {
  t.env.BSB_API_KEYS = '{}';
  const r = await t.run('auto');
  assert.strictEqual(r.code, 1, 'every shop failed');
  assert(/No API key in BSB_API_KEYS for "Yukon"/.test(r.out), r.out);
  delete t.env.GOOGLE_SERVICE_ACCOUNT_JSON;
  t.env.BSB_API_KEYS = JSON.stringify({ Yukon: t.bsb.key });
  const g = await t.run('auto');
  assert.strictEqual(g.code, 1);
  assert(/No Google credentials/.test(g.err));
});

// ---- Run ------------------------------------------------------------------------------

(async function () {
  let passed = 0;
  for (const tc of tests) {
    const t = await setup(tc.opts);
    try { await tc.fn(t); passed++; console.log('ok   ' + tc.name); }
    catch (e) { console.log('FAIL ' + tc.name + '\n     ' + String(e.stack || e).split('\n').slice(0, 6).join('\n     ')); }
    finally { t.close(); }
  }
  console.log('\n' + passed + '/' + tests.length + ' passed');
  process.exitCode = passed === tests.length ? 0 : 1;
})();
