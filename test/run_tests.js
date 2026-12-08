'use strict';
// Runs bsb_hail_schedule.gs against mocked Apps Script services and a fake BSB
// API, using a sample workbook export (.xlsx). The workbook holds customer
// data, so it is not kept in the repository. Usage:
//   node test/run_tests.js "/path/to/Yukon Ranchwood - Hi-Tech Hail Schedule.xlsx"
// or set BSB_SAMPLE_XLSX to that path.
process.env.TZ = 'America/Chicago'; // the Apps Script project's time zone
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const { readXlsx } = require('./xlsx');
const { makeEnv, zoned } = require('./mocks');

const ROOT = path.join(__dirname, '..');
const SCRIPT = fs.readFileSync(path.join(ROOT, 'bsb_hail_schedule.gs'), 'utf8');
const XLSX_PATH = process.argv[2] || process.env.BSB_SAMPLE_XLSX ||
  path.join(ROOT, 'Yukon Ranchwood - Hi-Tech Hail Schedule.xlsx');
if (!fs.existsSync(XLSX_PATH)) {
  console.error('Sample workbook not found: ' + XLSX_PATH +
    '\nPass its path: node test/run_tests.js "/path/to/workbook.xlsx" (or set BSB_SAMPLE_XLSX).');
  process.exit(2);
}
const WORKBOOK = readXlsx(XLSX_PATH);
const TZ = 'America/Chicago';
const DOMAIN = 'hail.example-shop.com';

// ---- Loader -------------------------------------------------------------------

function setConst(src, name, value) {
  const re = new RegExp('const ' + name + ' = [^;]+;');
  assert(re.test(src), 'config constant ' + name + ' not found');
  return src.replace(re, 'const ' + name + ' = ' + JSON.stringify(value) + ';');
}

/** Fresh workbook + mocks + loaded script. */
function load(opts) {
  opts = opts || {};
  const sheets = JSON.parse(JSON.stringify(opts.sheets || WORKBOOK));
  const env = makeEnv(sheets, { tz: TZ });
  let src = SCRIPT;
  if (opts.placeholder) src = setConst(src, 'PLACEHOLDER_EMAIL_DOMAIN', DOMAIN);
  if (opts.config) Object.keys(opts.config).forEach(function (k) { src = setConst(src, k, opts.config[k]); });
  const ctx = vm.createContext(Object.assign({}, env.globals));
  vm.runInContext(src, ctx, { filename: 'bsb_hail_schedule.gs' });
  const g = {};
  ['onOpen', 'setUpHub', 'prepareShopWorkbooks', 'setApiKey', 'setAlertEmail', 'listCalendars', 'checkRows', 'postBookings',
    'postOneShop', 'tabDate_', 'parseTime_', 'splitName_', 'extractPhone_', 'nameKey_', 'fingerprint_',
    'masterPhones_', 'deepFind_', 'loadCalendarSlots', 'saveCalendarSlots'].forEach(function (f) { g[f] = ctx[f]; });
  env.now = opts.now || zoned(2026, 12, 8, 7, 0, TZ); // Tue Dec 8 2026, 7:00 am, before the first slot
  ctx.now_ = function () { return new Date(env.now.getTime()); };
  ctx.clock_ = function () { return env.clockMs; };
  env.g = g;
  env.ctx = ctx;
  // Hub with one shop: the sample workbook (env.ss).
  env.addShop = function (name, book, o) {
    o = o || {};
    const sh = env.hub.getSheetByName('BSB Shops') || env.hub.insertSheet('BSB Shops');
    if (!sh.getLastRow()) ['Shop', 'Workbook', 'BSB environment', 'Calendar ID', 'On'].forEach(function (h, i) { sh.set(1, i + 1, h); });
    const r = sh.getLastRow() + 1;
    sh.set(r, 1, name); sh.set(r, 2, book.getUrl()); sh.set(r, 3, o.env || 'STAGING');
    sh.set(r, 4, o.calendarId === undefined ? 'cal_hail1' : o.calendarId); sh.set(r, 5, o.on === false ? 'No' : 'Yes');
    if (o.key !== null) env.props['BSB_API_KEY:' + book.getId()] = o.key || env.bsb.key;
    return r;
  };
  env.setKey = function (v) { env.props['BSB_API_KEY:' + env.ss.getId()] = v; };
  if (opts.setup !== false) env.addShop('Yukon', env.ss);
  env.addSecondShop = function (o) {
    const book = env.addBook(JSON.parse(JSON.stringify(WORKBOOK)), 'shopMustang00000000000000', o && o.tz);
    env.bsb.otherKeys.push('key-two');
    env.addShop('Mustang', book, Object.assign({ calendarId: 'cal_m1', key: 'key-two' }, o || {}));
    return book;
  };
  env.check = function () { env.alerts.length = 0; g.checkRows(); return env.alerts[env.alerts.length - 1]; };
  env.post = function () { env.alerts.length = 0; env.clockMs = 0; g.postBookings(); return env.alerts.slice(); };
  env.reqs = function (method, re) {
    return env.bsb.requests.filter(function (r) { return (!method || r.method === method) && (!re || re.test(r.path)); });
  };
  return env;
}

const ADDED = ['Phone', 'Email', 'BSB Status', 'BSB Repair ID', 'BSB Booking ID', 'BSB Response', 'BSB Posted At', 'BSB Fingerprint'];

// Sample-workbook rows the tests use, by position. Names, phones and claim
// numbers are read from the workbook at run time, so no customer data is kept
// in this file. The 'sample workbook shape' test checks these assumptions.
const T8 = 'Tues 12-8', W9 = 'Wed 12-9', F18 = 'Fri 12-18';
const ROW = { t8_0800: 2, t8_0830: 3, t8_0930: 5, t8_1300: 10, t8_comma: 11, w9_0800: 2, f18_notesPhone: 5 };
function wb(tab, r, c) {
  const sh = WORKBOOK.find(function (s) { return s.name === tab; });
  const x = sh && (sh.cells[r - 1] || [])[c - 1];
  return x ? String(x.d) : '';
}
const NOTES_PHONE = wb(F18, ROW.f18_notesPhone, 5).replace(/\D/g, '').slice(-10);
/** Move a row's cells B.. to another row (what cut + paste of B:end does). */
function moveRow(env, fromTab, fromRow, toTab, toRow) {
  const a = env.ss.sheet(fromTab), b = env.ss.sheet(toTab);
  const width = Math.max(a.getLastColumn(), b.getLastColumn());
  const vals = [];
  for (let c = 2; c <= width; c++) vals.push(a.val(fromRow, c));
  for (let c = 2; c <= width; c++) a.set(fromRow, c, '');
  // destination columns are matched by header, as a scheduler would paste whole rows between identical tabs
  const ha = a.header(), hb = b.header();
  for (let c = 2; c <= width; c++) {
    const name = ha[c - 1];
    const dest = name ? hb.findIndex(function (h) { return h.trim() === name.trim(); }) + 1 : c;
    if (dest > 0) b.set(toRow, dest, vals[c - 2]);
  }
}
function lastAlert(env) { return env.alerts[env.alerts.length - 1] || ''; }
function sentCount(alerts) {
  const a = alerts.find(function (x) { return /^Send \d+ change/.test(x); });
  return a ? Number(a.match(/^Send (\d+)/)[1]) : 0;
}

// ---- Tests --------------------------------------------------------------------

const tests = [];
function test(name, fn) { tests.push({ name: name, fn: fn }); }

test('sample workbook shape the other tests rely on', function () {
  [[T8, ROW.t8_0800, '8:00 AM'], [T8, ROW.t8_0830, '8:30 AM'], [T8, ROW.t8_0930, '9:30 AM'], [T8, ROW.t8_1300, '1:00 PM'],
    [T8, ROW.t8_comma, '1:30 PM'], [W9, ROW.w9_0800, '8:00 AM'], [F18, ROW.f18_notesPhone, '9:30 AM']].forEach(function (x) {
    assert.strictEqual(wb(x[0], x[1], 1), x[2], x[0] + ' row ' + x[1] + ' time');
    assert(wb(x[0], x[1], 2).trim(), x[0] + ' row ' + x[1] + ' has a name');
  });
  assert(/^[^,]+,[^,]+$/.test(wb(T8, ROW.t8_comma, 2)), 'a "LAST, FIRST" name');
  assert(/^\d{10}$/.test(NOTES_PHONE), 'a phone in the NOTES cell');
  assert.strictEqual(wb(F18, ROW.f18_notesPhone, 2).trim().split(/\s+/).length, 2, 'a two-word name');
  assert.strictEqual(wb(T8, 18, 2), ' ', 'a name cell holding only a space');
});

test('tab names parse to dates, year closest to today', function () {
  const env = load();
  const td = env.g.tabDate_;
  const dec8 = zoned(2026, 12, 8, 7, 0, TZ);
  assert.strictEqual(td('Tues 12-8', dec8), '2026-12-08');
  assert.strictEqual(td('Thurs  12-10 ', dec8), '2026-12-10');
  assert.strictEqual(td('Fri  12-11 ', dec8), '2026-12-11');
  assert.strictEqual(td('Sun 12-20', dec8), '2026-12-20');
  assert.strictEqual(td('Mon 12/14', dec8), '2026-12-14');
  assert.strictEqual(td('Mon 1-4', zoned(2026, 12, 30, 9, 0, TZ)), '2027-01-04');
  assert.strictEqual(td('Tues 12-29', zoned(2027, 1, 2, 9, 0, TZ)), '2026-12-29');
  assert.strictEqual(td('Yukon Ranchwood', dec8), null);
  assert.strictEqual(td('BSB Calendars', dec8), null);
  assert.strictEqual(td('Mon 2-30', dec8), null, 'impossible date');
  assert.strictEqual(td('Mon 13-1', dec8), null);
  assert.strictEqual(td('Tues 123-8', dec8), null);
  // every day tab in the sample workbook is found, master tab is not
  const names = WORKBOOK.map(function (s) { return s.name; });
  const found = names.filter(function (n) { return td(n, dec8); });
  assert.strictEqual(found.length, 13);
  assert(found.indexOf('Yukon Ranchwood') === -1);
});

test('time parsing', function () {
  const pt = load().g.parseTime_;
  const t = function (s) { const r = pt(s); return r ? r.h + ':' + r.m : null; };
  assert.strictEqual(t('8:00 AM'), '8:0');
  assert.strictEqual(t('8:00:00 AM'), '8:0');
  assert.strictEqual(t('1:30 PM'), '13:30');
  assert.strictEqual(t('12:00 PM'), '12:0');
  assert.strictEqual(t('12:30 am'), '0:30');
  assert.strictEqual(t('5:00 p.m.'), '17:0');
  assert.strictEqual(t('13:30'), '13:30');
  assert.strictEqual(t('8am'), '8:0');
  assert.strictEqual(t('4 PM'), '16:0');
  assert.strictEqual(t(''), null);
  assert.strictEqual(t('Time'), null);
  assert.strictEqual(t('Estimator # 1'), null);
  assert.strictEqual(t('25:00'), null);
  assert.strictEqual(t('13:00 PM'), null);
  assert.strictEqual(t('8:75 AM'), null);
});

test('name splitting', function () {
  const sn = load().g.splitName_;
  const s = function (x) { const r = sn(x); return r.first + ' / ' + r.last; };
  assert.strictEqual(s('Sam Carter'), 'Sam / Carter');
  assert.strictEqual(s('CARTER, SAM'), 'SAM / CARTER');
  assert.strictEqual(s('RIVERA, ANA LUISA'), 'ANA LUISA / RIVERA');
  assert.strictEqual(s('NGUYEN, TOM  '), 'TOM / NGUYEN');
  assert.strictEqual(s('Lee Ortiz #405-555-0142'), 'Lee / Ortiz');
  assert.strictEqual(s("Acme's"), "Acme's / ");
  assert.strictEqual(s('Okafor #405-555-0177'), 'Okafor / ');
  assert.strictEqual(s(' Jo Baker'), 'Jo / Baker');
  const nk = load().g.nameKey_;
  assert.strictEqual(nk('CARTER, SAM'), nk('Sam Carter'));
  assert.strictEqual(nk('Lee Ortiz #405-555-0142'), nk('LEE ORTIZ'));
  assert.notStrictEqual(nk('CARTER, SAL'), nk('SAM CARTER'));
});

test('phone extraction: real phones match, claim numbers do not', function () {
  const ep = load().g.extractPhone_;
  assert.strictEqual(ep('Lee Ortiz #405-555-0142'), '4055550142');
  assert.strictEqual(ep('405-555-0187'), '4055550187');
  assert.strictEqual(ep('call (405) 555-0110 after 3'), '4055550110');
  assert.strictEqual(ep('405.555.0123'), '4055550123');
  assert.strictEqual(ep('+1 405 555 0156'), '4055550156');
  assert.strictEqual(ep('4055550199'), '4055550199');
  assert.strictEqual(ep(4055550168), '4055550168', 'number typed into a General cell');
  // claim numbers and other look-alikes, in the shapes found in shop workbooks
  // (the first two are the examples from the spec)
  ['36-0Z6N-46601', '1006-98-2692.1', 'State Farm 36-0Z9P-12301', 'Hartford PA0012345678-01',
    '71-00012345-SR-1234567', '#2812345', 'CEI / 2812346', 'AT4212345', '36-V912-3Q0', 'H1234Ab',
    '36-99X1-23X01', '1006-98-5678.1', '53-0Z9P-12301', '', 'Spanish Speaker',
    '1ST ATTEMPT: LEFT A VOICEMAIL TO SCHEDULE HAIL ESTIMATE-12/7', '123-456-7890', '12345678901234',
  ].forEach(function (s) { assert.strictEqual(ep(s), '', 'should not match: ' + s); });
});

test('prepare day tabs: adds columns once, to the right, hides fingerprint', function () {
  const env = load();
  // existing non-empty headers (Fri 12-11 has a whitespace-only cell in F25, so its F1 is an empty header)
  const before = env.ss.sheets.map(function (s) {
    const h = s.header();
    while (h.length && !h[h.length - 1].trim()) h.pop();
    return h;
  });
  env.g.prepareShopWorkbooks();
  env.g.prepareShopWorkbooks();
  env.ss.sheets.forEach(function (sh, k) {
    const h = sh.header();
    // existing headers untouched
    before[k].forEach(function (x, i) { assert.strictEqual(h[i], x, sh.name + ' col ' + (i + 1) + ' changed'); });
    if (k === 0) { assert.deepStrictEqual(h.slice(0, before[0].length), before[0], 'master tab untouched'); assert.strictEqual(h.indexOf('Phone'), -1); return; }
    ADDED.forEach(function (name) {
      assert.strictEqual(h.filter(function (x) { return x === name; }).length, 1, sh.name + ' ' + name);
      assert(h.indexOf(name) >= before[k].length, name + ' added to the right');
    });
    assert(sh.hidden[sh.col('BSB Fingerprint')], 'fingerprint hidden on ' + sh.name);
    assert.strictEqual(sh.formats[sh.col('Phone') - 1], '@');
  });
  assert(/Prepared 13 day tab/.test(lastAlert(env)));
});

test('prepare: adds grid columns when the sheet is narrow, skips stray data columns', function () {
  const env = load();
  const sh = env.ss.sheet('Fri 12-18');
  sh.maxCols = 6;
  sh.set(10, 6, 'stray note');
  env.g.prepareShopWorkbooks();
  assert.strictEqual(sh.col('Phone'), 7, 'starts after the stray data in F');
  assert(sh.getMaxColumns() >= 14);
  assert.strictEqual(sh.val(10, 6), 'stray note');
});

test('check rows: statuses on the sample workbook, nothing sent', function () {
  const env = load();
  const msg = env.check();
  assert.strictEqual(env.bsb.requests.length, 0);
  assert(/Check complete/.test(msg));
  assert(/New bookings ready: 1 \(0 with a placeholder email\)/.test(msg), msg);
  assert(/Needs phone or email: 19/.test(msg), msg);
  const fri = env.ss.sheet('Fri 12-18');
  const r = ROW.f18_notesPhone;
  assert.strictEqual(fri.get(r, 'BSB Status'), 'READY');
  assert.strictEqual(fri.get(r, 'Phone'), NOTES_PHONE, 'phone from NOTES copied to Phone');
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(ROW.t8_0800, 'BSB Status'), 'NEEDS PHONE OR EMAIL');
  assert.strictEqual(tue.get(18, 'BSB Status'), '', 'blank name (single space) skipped');
  assert.strictEqual(tue.get(2, 'BSB Repair ID'), '', 'check assigns no IDs');
});

test('master tab phones fill day-tab rows; ambiguous names are not guessed', function () {
  const env = load();
  const master = env.ss.sheet('Yukon Ranchwood');
  master.set(120, 1, 'Lee Ortiz #405-555-0142');    // phone typed after the name
  master.set(121, 1, "Acme's");                     // business booked several times,
  master.set(122, 1, "Acme's #405-555-0150");      // phone on only one of its rows
  master.set(123, 1, 'Kim Park #405-555-0160');     // same name, two different phones
  master.set(124, 1, 'Kim Park #405-555-0161');
  const tue15 = env.ss.sheet('Tues 12-15');
  tue15.set(16, 2, 'ORTIZ, LEE');                   // 4:00 pm, other name order
  const thu = env.ss.sheet('Thurs 12-17');
  thu.set(3, 2, "Acme's");
  thu.set(4, 2, 'Kim Park');
  env.check();
  assert.strictEqual(tue15.get(16, 'Phone'), '4055550142');
  assert.strictEqual(tue15.get(16, 'BSB Status'), 'READY');
  assert.strictEqual(thu.get(3, 'Phone'), '4055550150');
  assert.strictEqual(thu.get(4, 'Phone'), '', 'two phones for one name: not guessed');
  assert.strictEqual(thu.get(4, 'BSB Status'), 'NEEDS PHONE OR EMAIL');
});

test('placeholder emails off: rows without contact are never sent', function () {
  const env = load();
  const alerts = env.post();
  assert.strictEqual(sentCount(alerts), 1);
  const posts = env.reqs('POST', /^\/bookings$/);
  assert.strictEqual(posts.length, 1);
  const p = posts[0].body;
  assert.deepStrictEqual(p.customerInfo.phoneNums, [{ phoneNum: NOTES_PHONE, phoneNumExtension: '', type: 'CP' }]);
  assert.deepStrictEqual(p.customerInfo.emails, [], 'emails sent as an empty array');
  const nm = wb(F18, ROW.f18_notesPhone, 2).trim().split(/\s+/);
  assert.strictEqual(p.customerInfo.firstName, nm[0]);
  assert.strictEqual(p.customerInfo.lastName, nm[1]);
  // 9:30 am Chicago (CST, UTC-6) on Fri Dec 18 2026
  assert.strictEqual(p.bookingInfo.startTime, '2026-12-18T15:30:00.000Z');
  assert.strictEqual(p.bookingInfo.endTime, '2026-12-18T16:00:00.000Z');
  assert.strictEqual(p.bookingInfo.calendarId, 'cal_hail1');
  // description: prefix | Vehicle | Insurance & claim | NOTES
  assert.strictEqual(p.bookingInfo.description, ['Hail estimate', wb(F18, ROW.f18_notesPhone, 4).trim(),
    wb(F18, ROW.f18_notesPhone, 3).trim(), wb(F18, ROW.f18_notesPhone, 5).trim()].join(' | '));
  assert(!('isOverride' in p.bookingInfo));
  assert(!('documentId' in p.repairInfo));
  assert.strictEqual(posts[0].headers['X-Booster-API-Key'], env.bsb.key);
  // nothing anywhere carries an invented phone
  env.bsb.requests.forEach(function (r) { (r.body.customerInfo.phoneNums || []).forEach(function (x) { assert.strictEqual(x.phoneNum, NOTES_PHONE); }); });
});

test('placeholder emails on: unique per booking, stable across reruns', function () {
  const env = load({ placeholder: true });
  const msg = env.check();
  assert(/New bookings ready: 20 \(19 with a placeholder email\)/.test(msg), msg);
  assert.strictEqual(env.ss.sheet('Tues 12-8').get(2, 'BSB Status'), 'READY (placeholder email)');
  env.post();
  const posts = env.reqs('POST', /^\/bookings$/);
  assert.strictEqual(posts.length, 20);
  const emails = {};
  posts.forEach(function (r) {
    const ci = r.body.customerInfo;
    if (ci.phoneNums.length) { assert.deepStrictEqual(ci.emails, []); return; }
    assert.strictEqual(ci.emails.length, 1);
    const e = ci.emails[0].email;
    assert.strictEqual(e, 'hail-' + r.body.repairInfo.id + '@' + DOMAIN);
    assert.strictEqual(ci.emails[0].type, 'EM');
    assert(!emails[e], 'unique');
    emails[e] = true;
  });
  assert.strictEqual(Object.keys(emails).length, 19);
  // a failed row retried later keeps its repair ID, so its email does not change
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(2, 'Email'), '', 'placeholder is not written into the Email column');
});

test('post: booking IDs, fingerprints, statuses stored; second run sends nothing', function () {
  const env = load({ placeholder: true });
  const alerts = env.post();
  const confirm = alerts.find(function (a) { return /^Send/.test(a); });
  assert(/^Send 20 change\(s\) to BSB\?/.test(confirm), confirm);
  assert(/== Yukon \(STAGING\) ==\n20 new booking/.test(confirm), confirm);
  assert(/New bookings: 20/.test(lastAlert(env)));
  const tue = env.ss.sheet('Tues 12-8');
  const r = ROW.t8_comma;
  const parts = wb(T8, r, 2).split(',');
  assert.strictEqual(tue.get(r, 'BSB Status'), 'POSTED');
  assert(/^bk_\d+$/.test(tue.get(r, 'BSB Booking ID')));
  assert(/^[0-9a-f-]{36}$/.test(tue.get(r, 'BSB Repair ID')));
  assert(tue.get(r, 'BSB Fingerprint').startsWith(env.g.nameKey_(wb(T8, r, 2)) + '|2026-12-08|13:30|d'));
  assert(/^[a-z]+ [a-z]+\|/.test(tue.get(r, 'BSB Fingerprint')), 'name key is lower-case words');
  assert(tue.get(r, 'BSB Posted At') instanceof Date);
  assert(/Repair record request acknowledged/.test(tue.get(r, 'BSB Response')));
  const b = env.bsb.bookings[tue.get(r, 'BSB Booking ID')];
  assert.strictEqual(b.customerInfo.firstName, parts[1].trim());
  assert.strictEqual(b.customerInfo.lastName, parts[0].trim());
  assert.strictEqual(b.startTime, '2026-12-08T19:30:00.000Z');
  // run again: nothing new
  const n = env.bsb.requests.length;
  const again = env.post();
  assert.strictEqual(env.bsb.requests.length, n, 'no requests on rerun');
  assert(/^Nothing to send/.test(again[again.length - 1]));
  assert(/Already in BSB, unchanged: 20/.test(again[again.length - 1]));
  assert.strictEqual(Object.keys(env.bsb.repairs).length, 20);
});

test('cancel at the confirm dialog sends nothing and assigns no IDs', function () {
  const env = load({ placeholder: true });
  env.confirm = false;
  const alerts = env.post();
  assert.strictEqual(sentCount(alerts), 20);
  assert.strictEqual(env.bsb.requests.length, 0);
  assert.strictEqual(env.ss.sheet('Tues 12-8').get(2, 'BSB Repair ID'), '');
});

test('past slots are skipped', function () {
  const env = load({ placeholder: true, now: zoned(2026, 12, 8, 12, 0, TZ) });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(2, 'BSB Status'), 'PAST');
  assert.strictEqual(tue.get(ROW.t8_1300, 'BSB Status'), 'POSTED'); // 1:00 pm
  assert.strictEqual(env.reqs('POST', /^\/bookings$/).length, 20 - 5);
});

test('changed time: CHANGED on check, then GET + PUT with updatedAt', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  const from = ROW.t8_0830;
  const bid = tue.get(from, 'BSB Booking ID');
  const rid = tue.get(from, 'BSB Repair ID');
  moveRow(env, 'Tues 12-8', from, 'Tues 12-8', 7);      // to 10:30 am
  const n = env.bsb.requests.length;
  const msg = env.check();
  assert.strictEqual(env.bsb.requests.length, n, 'check sends nothing');
  assert(/Changed time, date or details: 1/.test(msg), msg);
  assert.strictEqual(tue.get(7, 'BSB Status'), 'CHANGED');
  assert.strictEqual(tue.get(from, 'BSB Status'), '', 'old row moved away entirely');
  const alerts = env.post();
  assert(/1 time\/date\/detail change/.test(alerts.find(function (a) { return /^Send/.test(a); })));
  const reqs = env.bsb.requests.slice(n);
  assert.deepStrictEqual(reqs.map(function (r) { return r.method + ' ' + r.path; }), ['GET /bookings/' + bid, 'PUT /bookings/' + bid]);
  const put = reqs[1].body;
  assert.strictEqual(put.startTime, '2026-12-08T16:30:00.000Z');
  assert.strictEqual(put.endTime, '2026-12-08T17:00:00.000Z');
  assert(put.updatedAt, 'updatedAt from the GET is sent');
  assert.deepStrictEqual(Object.keys(put).sort(), ['description', 'endTime', 'startTime', 'updatedAt']);
  assert.strictEqual(tue.get(7, 'BSB Status'), 'POSTED');
  assert(tue.get(7, 'BSB Fingerprint').startsWith(env.g.nameKey_(wb(T8, ROW.t8_0830, 2)) + '|2026-12-08|10:30'));
  assert.strictEqual(tue.get(7, 'BSB Booking ID'), bid);
  assert.strictEqual(tue.get(7, 'BSB Repair ID'), rid);
  assert.strictEqual(env.bsb.bookings[bid].startTime, '2026-12-08T16:30:00.000Z');
  assert.strictEqual(env.bsb.live().length, 20);
  const m = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, m, 'nothing on rerun');
});

test('moved to another day tab: date change goes through PUT', function () {
  const env = load({ placeholder: true });
  env.post();
  const from = ROW.t8_0930;
  const bid = env.ss.sheet('Tues 12-8').get(from, 'BSB Booking ID');
  moveRow(env, 'Tues 12-8', from, 'Thurs  12-10 ', 4); // 9:00 am Thursday
  env.post();
  const put = env.reqs('PUT')[0];
  assert.strictEqual(put.path, '/bookings/' + bid);
  assert.strictEqual(put.body.startTime, '2026-12-10T15:00:00.000Z');
  assert.strictEqual(env.ss.sheet('Thurs  12-10 ').get(4, 'BSB Status'), 'POSTED');
});

test('undoing a change before sending puts the row back to POSTED', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  moveRow(env, 'Tues 12-8', 3, 'Tues 12-8', 7);
  env.check();
  assert.strictEqual(tue.get(7, 'BSB Status'), 'CHANGED');
  moveRow(env, 'Tues 12-8', 7, 'Tues 12-8', 3);
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(tue.get(3, 'BSB Status'), 'POSTED');
  assert.strictEqual(env.bsb.requests.length, n);
});

test('name cleared: TO CANCEL on check, cancelled through the API, then the slot is reusable', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  const r = ROW.t8_0800;
  const bid = tue.get(r, 'BSB Booking ID');
  const rid = tue.get(r, 'BSB Repair ID');
  tue.set(r, 2, '');
  const msg = env.check();
  assert(/Name cleared or cancel\/reschedule note \(cancel\): 1/.test(msg), msg);
  assert.strictEqual(tue.get(r, 'BSB Status'), 'TO CANCEL');
  const n = env.bsb.requests.length;
  const alerts = env.post();
  assert(/1 cancellation/.test(alerts.find(function (a) { return /^Send/.test(a); })));
  const reqs = env.bsb.requests.slice(n);
  assert.strictEqual(reqs.length, 1);
  assert.strictEqual(reqs[0].method + ' ' + reqs[0].path, 'POST /bookings/' + bid);
  assert.deepStrictEqual(reqs[0].body, { cancelNote: 'Removed from the hail schedule sheet' });
  assert(env.bsb.bookings[bid].cancelled);
  assert.strictEqual(tue.get(r, 'BSB Status'), 'CANCELLED');
  assert.strictEqual(tue.get(r, 'BSB Booking ID'), '');
  assert.strictEqual(tue.get(r, 'BSB Repair ID'), '');
  assert.strictEqual(tue.get(r, 'BSB Fingerprint'), '');
  assert(tue.get(r, 'BSB Response').indexOf(rid) !== -1, 'old repair ID kept in the response for reference');
  assert(/Cancelled: 1/.test(lastAlert(env)));
  // rerun: nothing
  const m = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, m);
  // new customer typed into the freed slot gets a fresh record
  tue.set(r, 2, 'Dana Reyes');
  tue.setBy(r, 'Phone', '405-555-0131');
  env.post();
  const p = env.reqs('POST', /^\/bookings$/).pop();
  assert.notStrictEqual(p.body.repairInfo.id, rid);
  assert.deepStrictEqual(p.body.customerInfo.phoneNums[0].phoneNum, '4055550131');
  assert.strictEqual(tue.get(r, 'BSB Status'), 'POSTED');
});

test('different name in a booked slot: old booking cancelled, new record posted', function () {
  const env = load({ placeholder: true });
  env.post();
  const wed = env.ss.sheet('Wed 12-9');
  const r = ROW.w9_0800;
  const oldBid = wed.get(r, 'BSB Booking ID');
  const oldRid = wed.get(r, 'BSB Repair ID');
  wed.set(r, 2, 'Maria Lopez');
  wed.set(r, 5, 'cell 405-555-0122');
  const msg = env.check();
  assert(/Different name in a booked slot \(cancel \+ new\): 1/.test(msg), msg);
  assert.strictEqual(wed.get(r, 'BSB Status'), 'CHANGED');
  const n = env.bsb.requests.length;
  env.post();
  const reqs = env.bsb.requests.slice(n);
  assert.deepStrictEqual(reqs.map(function (q) { return q.method + ' ' + q.path; }), ['POST /bookings/' + oldBid, 'POST /bookings']);
  assert(env.bsb.bookings[oldBid].cancelled);
  const p = reqs[1].body;
  assert.notStrictEqual(p.repairInfo.id, oldRid, 'new repair record, so the old customer is not renamed');
  assert.strictEqual(p.customerInfo.firstName, 'Maria');
  assert.strictEqual(p.customerInfo.phoneNums[0].phoneNum, '4055550122');
  assert.strictEqual(p.bookingInfo.startTime, '2026-12-09T14:00:00.000Z');
  assert.strictEqual(wed.get(r, 'BSB Status'), 'POSTED');
  assert.notStrictEqual(wed.get(r, 'BSB Booking ID'), oldBid);
  assert(wed.get(r, 'BSB Fingerprint').startsWith('lopez maria|2026-12-09|08:00|d'));
  assert.strictEqual(env.bsb.live().length, 20);
});

test('different name with no phone or email: booking left alone and flagged', function () {
  const env = load();
  env.post();
  const fri = env.ss.sheet('Fri 12-18');
  const r = ROW.f18_notesPhone;
  fri.set(r, 2, 'Someone Else');
  fri.set(r, 5, '');
  fri.setBy(r, 'Phone', '');
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert.strictEqual(fri.get(r, 'BSB Status'), 'CHANGED');
  assert(/needs a phone or email/.test(fri.get(r, 'BSB Response')));
});

test('no booking ID returned: changes and removals are flagged for hand edits', function () {
  const env = load({ placeholder: true });
  env.bsb.returnBookingId = false;
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(2, 'BSB Status'), 'POSTED');
  assert.strictEqual(tue.get(2, 'BSB Booking ID'), '');
  moveRow(env, 'Tues 12-8', 3, 'Tues 12-8', 7);   // 8:30 -> 10:30
  tue.set(2, 2, '');                               // 8:00 removed
  const n = env.bsb.requests.length;
  const msg = env.check();
  assert(/Fix in BSB by hand: 2/.test(msg), msg);
  env.post();
  assert.strictEqual(env.bsb.requests.length, n, 'nothing sent without a booking ID');
  assert.strictEqual(tue.get(7, 'BSB Status'), 'UPDATE IN BSB BY HAND');
  assert.strictEqual(tue.get(2, 'BSB Status'), 'REMOVE IN BSB BY HAND');
  // scheduler fixes BSB, then types FIXED in BSB Status on both rows
  tue.setBy(7, 'BSB Status', 'fixed');
  tue.setBy(2, 'BSB Status', 'FIXED - removed by Dana');
  env.check();
  assert.strictEqual(tue.get(7, 'BSB Response'), 'Marked as fixed in BSB by hand.');
  assert.strictEqual(tue.get(7, 'BSB Status'), 'POSTED');
  assert(tue.get(7, 'BSB Fingerprint').startsWith(env.g.nameKey_(wb(T8, ROW.t8_0830, 2)) + '|2026-12-08|10:30'));
  assert.strictEqual(tue.get(2, 'BSB Status'), 'CANCELLED');
  assert.strictEqual(tue.get(2, 'BSB Repair ID'), '');
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
});

test('rows posted by the earlier version (no fingerprint) are adopted, not re-sent', function () {
  const env = load({ placeholder: true });
  env.post();
  env.ss.sheets.forEach(function (sh) {
    const c = sh.col('BSB Fingerprint');
    const b = sh.col('BSB Booking ID');
    if (c === -1) return;
    for (let r = 2; r <= sh.getLastRow(); r++) { sh.set(r, c, ''); sh.set(r, b, ''); }
  });
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert.strictEqual(env.ss.sheet('Tues 12-8').get(2, 'BSB Fingerprint').split('|').slice(0, 4).join('|').replace(/\|d.*$/, ''), env.g.nameKey_(wb(T8, 2, 2)) + '|2026-12-08|08:00');
});

test('a removed booking whose slot has passed is left alone', function () {
  const env = load({ placeholder: true });
  env.post();
  env.now = zoned(2026, 12, 8, 12, 0, TZ);
  const tue = env.ss.sheet('Tues 12-8');
  tue.set(2, 2, '');
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert.strictEqual(tue.get(2, 'BSB Status'), 'POSTED');
});

test('errors: status ERROR, key redacted, retry reuses the repair ID', function () {
  const env = load({ placeholder: true });
  env.bsb.failNext.push({
    match: function (q) { return q.method === 'POST' && q.path === '/bookings'; },
    code: 400,
    body: JSON.stringify({ message: 'The request could not be processed due to following validation errors',
      errors: [{ path: 'repairInfo.documentId', message: 'required (key ' + env.bsb.key + ')' }] }),
  });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(2, 'BSB Status'), 'ERROR 400');
  assert(/documentId/.test(tue.get(2, 'BSB Response')));
  assert(tue.get(2, 'BSB Response').indexOf(env.bsb.key) === -1);
  assert(/\[API key removed\]/.test(tue.get(2, 'BSB Response')));
  assert(/Errors: 1/.test(lastAlert(env)));
  const rid = tue.get(2, 'BSB Repair ID');
  env.post();
  const p = env.reqs('POST', /^\/bookings$/).pop();
  assert.strictEqual(p.body.repairInfo.id, rid);
  assert.strictEqual(tue.get(2, 'BSB Status'), 'POSTED');
  assert.strictEqual(env.bsb.live().length, 20);
});

test('a network failure inside a batch is pinned to the right row', function () {
  const env = load({ placeholder: true });
  let first = true;
  const orig = env.globals.UrlFetchApp.fetchAll;
  env.ctx.UrlFetchApp.fetchAll = function (reqs) {
    if (first) { first = false; throw new Error('Address unavailable'); }
    return orig(reqs);
  };
  env.bsb.failNext.push({ match: function (q) { return q.body && q.body.customerInfo && q.body.customerInfo.lastName === env.g.splitName_(wb(T8, 2, 2)).last; }, throws: 'DNS error' });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(2, 'BSB Status'), 'ERROR');
  assert(/DNS error/.test(tue.get(2, 'BSB Response')));
  assert.strictEqual(tue.get(3, 'BSB Status'), 'POSTED');
});

test('updatedAt conflict on PUT is reported and retried next run', function () {
  const env = load({ placeholder: true });
  env.post();
  moveRow(env, 'Tues 12-8', 3, 'Tues 12-8', 7);
  env.bsb.failNext.push({ match: function (q) { return q.method === 'PUT'; }, code: 400, body: '{"message":"stale","errors":[{"path":"updatedAt","message":"stale"}]}' });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  assert.strictEqual(tue.get(7, 'BSB Status'), 'CHANGED');
  assert(/ERROR 400/.test(tue.get(7, 'BSB Response')));
  env.post();
  assert.strictEqual(tue.get(7, 'BSB Status'), 'POSTED');
});

test('a copied posted row is not sent, and the copy is named', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet('Tues 12-8');
  const w = tue.getLastColumn();
  for (let c = 2; c <= w; c++) tue.set(8, c, tue.val(2, c)); // copy the 8:00 row to 11:00
  const n = env.bsb.requests.length;
  const msg = env.check();
  assert(/Repair ID .* is on "Tues 12-8" row 2 and "Tues 12-8" row 8/.test(msg), msg);
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert.strictEqual(tue.get(2, 'BSB Status'), 'POSTED');
});

test('the API key never reaches a cell, an alert or a log', function () {
  const env = load({ placeholder: true });
  env.bsb.failNext.push({ match: function (q) { return q.method === 'POST'; }, code: 500, body: 'echo ' + env.bsb.key });
  env.post();
  moveRow(env, 'Tues 12-8', 3, 'Tues 12-8', 7);
  env.ss.sheet('Tues 12-8').set(4, 2, '');
  env.post();
  env.g.listCalendars();
  const all = [];
  env.ss.sheets.concat(env.hub.sheets).forEach(function (sh) { sh.rows.forEach(function (r) { (r || []).forEach(function (c) { if (c) all.push(String(c.v), String(c.d)); }); }); });
  const leaks = all.concat(env.alerts, env.logs).filter(function (s) { return s.indexOf(env.bsb.key) !== -1; });
  assert.deepStrictEqual(leaks, []);
});

test('list calendars writes name, ID and description columns', function () {
  const env = load();
  env.g.listCalendars();
  const sh = env.hub.sheet('BSB Calendars');
  assert.deepStrictEqual(sh.getRange(1, 1, 3, 4).getValues(), [
    ['Shop', 'Calendar name', 'Calendar ID', 'Description'],
    ['Yukon', 'Hail Estimates', 'cal_hail1', 'Estimator 1'],
    ['Yukon', 'Body Drop-offs', 'cal_body2', ''],
  ]);
  assert(/Found 2 calendar\(s\) for Yukon/.test(lastAlert(env)));
  // bad key: shows the HTTP code and body, no key
  env.setKey('wrong');
  env.g.listCalendars();
  assert.strictEqual(sh.val(2, 2), 401);
  assert(/Unauthorized/.test(sh.val(2, 3)));
  assert(/\/open-api\/v1\/calendars$/.test(sh.val(2, 4)), 'shows the address used');
  assert(/STAGING/.test(sh.val(1, 4)), 'and which environment');
  assert(/region/.test(sh.val(3, 3)), '401 hint about environment and region');
  assert(!/wrong/.test(JSON.stringify(sh.rows)), 'no key on the sheet');
  assert(/BSB answered 401/.test(lastAlert(env)));
});

test('set API key: per shop, Script Properties only; send refuses a shop without one', function () {
  const env = load({ setup: false });
  env.addShop('Yukon', env.ss, { key: null });
  env.promptAnswers.push('  new-key-123  ');
  env.g.setApiKey();
  assert.strictEqual(env.props['BSB_API_KEY:' + env.ss.getId()], 'new-key-123');
  assert.strictEqual(env.hub.sheet('BSB Shops').get(2, 'API key'), 'set');
  env.ss.sheets.concat(env.hub.sheets).forEach(function (sh) { sh.rows.forEach(function (r) { (r || []).forEach(function (c) { assert(!c || String(c.v).indexOf('new-key-123') === -1); }); }); });
  // send refuses without a key
  const env2 = load({ setup: false });
  env2.addShop('Yukon', env2.ss, { key: null });
  env2.post();
  assert(/Nothing sent[\s\S]*Yukon \(no API key\)/.test(lastAlert(env2)), lastAlert(env2));
  assert.strictEqual(env2.bsb.requests.length, 0);
});

test('another run in progress: nothing happens', function () {
  const env = load({ placeholder: true });
  env.lockBusy = true;
  env.post();
  assert(/already running/.test(lastAlert(env)));
  assert.strictEqual(env.bsb.requests.length, 0);
});

test('optional flags: documentId and isOverride', function () {
  const env = load({ placeholder: true, config: { SEND_DOCUMENT_ID: true, BOOKING_OVERRIDE: true } });
  env.post();
  const p = env.reqs('POST', /^\/bookings$/)[0].body;
  assert.strictEqual(p.repairInfo.documentId, p.repairInfo.id);
  assert.strictEqual(p.bookingInfo.isOverride, true);
});

test('booking ID is found wherever BSB puts it', function () {
  const df = load().g.deepFind_;
  assert.strictEqual(df({ data: { message: 'x', bookingId: 'b1' } }, 'bookingId'), 'b1');
  assert.strictEqual(df({ bookingId: 'b2' }, 'bookingId'), 'b2');
  assert.strictEqual(df({ data: { booking: { bookingId: 'b3' } } }, 'bookingId'), 'b3');
  assert.strictEqual(df({ data: { message: 'Repair record request acknowledged' } }, 'bookingId'), null);
  assert.strictEqual(df(null, 'bookingId'), null);
});

// ---- Edits by other people --------------------------------------------------------

function deleteRow(env, tab, r) { env.ss.sheet(tab).rows.splice(r - 1, 1); }
function deleteTab(env, tab) { env.ss.sheets = env.ss.sheets.filter(function (s) { return s.name !== tab; }); }
function logRows(env) {
  const sh = env.ss.getSheetByName('BSB Sync Log');
  if (!sh || sh.getLastRow() < 4) return [];
  return sh.getRange(4, 1, sh.getLastRow() - 3, 8).getValues();
}
function auto(env) { env.noUi = true; env.clockMs = 0; env.alerts.length = 0; try { env.ctx.autoSync(); } finally { env.noUi = false; } }

test('time typos with a semicolon are read', function () {
  const pt = load().g.parseTime_;
  assert.strictEqual(JSON.stringify(pt('10;30AM')), '{"h":10,"m":30}');
  assert.strictEqual(JSON.stringify(pt('11;00AM')), '{"h":11,"m":0}');
});

test('cancel or reschedule note on a sent row cancels the booking', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8);
  const bid = tue.get(ROW.t8_0930, 'BSB Booking ID');
  tue.set(ROW.t8_0930, 5, 'rescheduled for 3pm 12/10');
  const msg = env.check();
  assert(/cancel\/reschedule note \(cancel\): 1/.test(msg), msg);
  assert.strictEqual(tue.get(ROW.t8_0930, 'BSB Status'), 'TO CANCEL');
  env.post();
  assert(env.bsb.bookings[bid].cancelled);
  assert.strictEqual(tue.get(ROW.t8_0930, 'BSB Status'), 'CANCELLED');
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n, 'the note keeps it cancelled; nothing re-sent');
  assert.strictEqual(tue.get(ROW.t8_0930, 'BSB Status'), 'CANCELLED');
});

test('cancel words: what counts and what does not', function () {
  const env = load();
  const re = env.ctx.CANCEL_WORDS || vm.runInContext('CANCEL_WORDS', env.ctx);
  ['CANCELLED', 'canceled', 'cust cancels', 'rescheduled for 3pm 11/5', 'RESCHEDULE', 'no show', 'NO-SHOW', 'noshow', 'Cancel']
    .forEach(function (s) { assert(re.test(s), s); });
  ['Spanish Speaker', 'Glass', 'cancellation fee?', 'call before 3', 'Cancelleri', 'LEFT A VOICEMAIL TO SCHEDULE HAIL ESTIMATE', 'scheduled estimate'].forEach(function (s) { assert(!re.test(s), s); });
});

test('a new row that already says cancelled or rescheduled is never sent', function () {
  const env = load({ placeholder: true });
  const tue = env.ss.sheet(T8);
  tue.set(ROW.t8_0800, 5, 'CANCELLED');
  env.post();
  assert.strictEqual(tue.get(ROW.t8_0800, 'BSB Status'), 'NOT SENT (cancel/reschedule note)');
  assert(!env.reqs('POST', /^\/bookings$/).some(function (q) { return q.body.bookingInfo.startTime === '2026-12-08T14:00:00.000Z'; }));
});

test('reschedule the way this shop does it: note on the old row, name on the new day', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8), thu = env.ss.sheet('Thurs  12-10 ');
  const r = ROW.t8_0930;
  const oldBid = tue.get(r, 'BSB Booking ID');
  tue.set(r, 5, 'rescheduled for 3pm 12/10');
  assert.strictEqual(thu.disp(14, 1), '3:00 PM');
  thu.set(14, 2, wb(T8, r, 2));                     // 3:00 pm Thursday
  env.post();
  assert(env.bsb.bookings[oldBid].cancelled);
  const p = env.reqs('POST', /^\/bookings$/).pop().body;
  assert.strictEqual(p.bookingInfo.startTime, '2026-12-10T21:00:00.000Z');
  assert.strictEqual(thu.get(14, 'BSB Status'), 'POSTED');
  assert.strictEqual(env.bsb.live().length, 20, 'one booking for the customer, not two');
});

test('deleted row: its booking is cancelled through the registry', function () {
  const env = load({ placeholder: true });
  env.post();
  const reg = env.ss.sheet('BSB Registry');
  assert(reg.sheetHidden, 'registry tab is hidden');
  assert.strictEqual(reg.getLastRow(), 21, 'header + 20 bookings');
  const bid = env.ss.sheet(T8).get(ROW.t8_0830, 'BSB Booking ID');
  deleteRow(env, T8, ROW.t8_0830);
  const msg = env.check();
  assert(/Row or tab deleted \(cancel\): 1/.test(msg), msg);
  const alerts = env.post();
  assert(/1 cancellation/.test(alerts.find(function (a) { return /^Send/.test(a); })));
  assert(env.bsb.bookings[bid].cancelled);
  assert.strictEqual(env.bsb.live().length, 19);
  assert(logRows(env).some(function (l) { return /CANCELLED \(row or tab deleted\)/.test(l[2]) && l[6] === bid; }));
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n, 'cancelled once');
});

test('deleted tab: every booking on it is cancelled', function () {
  const env = load({ placeholder: true });
  env.post();
  const ids = [];
  const wed = env.ss.sheet(W9);
  for (let r = 2; r <= wed.getLastRow(); r++) if (wed.get(r, 'BSB Booking ID')) ids.push(wed.get(r, 'BSB Booking ID'));
  assert.strictEqual(ids.length, 6);
  deleteTab(env, W9);
  env.post();
  ids.forEach(function (id) { assert(env.bsb.bookings[id].cancelled, id); });
  assert.strictEqual(env.bsb.live().length, 14);
});

test('renamed tab without a date: bookings are kept and a warning says why', function () {
  const env = load({ placeholder: true });
  env.post();
  env.ss.sheet(W9).name = 'Wednesday overflow';
  const n = env.bsb.requests.length;
  const msg = env.check();
  assert(/"Wednesday overflow", whose name has no date/.test(msg), msg);
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert.strictEqual(env.bsb.live().length, 20);
});

test('deleted row whose slot has passed is left alone; no booking ID means fix by hand', function () {
  const env = load({ placeholder: true });
  env.bsb.returnBookingId = false;
  env.post();
  deleteRow(env, T8, ROW.t8_0830);
  const msg = env.check();
  assert(/was deleted, and BSB gave no booking ID/.test(msg), msg);
  const env2 = load({ placeholder: true });
  env2.post();
  env2.now = zoned(2026, 12, 8, 12, 0, TZ);
  deleteRow(env2, T8, ROW.t8_0830);
  const n = env2.bsb.requests.length;
  env2.post();
  assert.strictEqual(env2.bsb.requests.length, n);
});

test('duplicated tab (template copy with old BSB columns) cancels nothing', function () {
  const env = load({ placeholder: true });
  env.post();
  const src = env.ss.sheet(T8);
  const copy = env.ss.insertSheet('Mon 12-21');
  copy.rows = JSON.parse(JSON.stringify(src.rows));
  copy.maxCols = src.maxCols;
  for (let r = 2; r <= copy.getLastRow(); r++) copy.set(r, 2, ''); // names cleared, BSB columns left
  const n = env.bsb.requests.length;
  const msg = env.check();
  assert(/Clear the BSB columns on the copy/.test(msg), msg);
  env.post();
  assert.strictEqual(env.bsb.requests.length, n, 'nothing cancelled');
  assert.strictEqual(env.bsb.live().length, 20);
});

test('vehicle, insurance or notes edited: description updated with PUT', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8);
  const bid = tue.get(ROW.t8_0800, 'BSB Booking ID');
  tue.set(ROW.t8_0800, 5, 'customer will bring 2nd car');
  const msg = env.check();
  assert(/Changed time, date or details: 1/.test(msg), msg);
  const n = env.bsb.requests.length;
  env.post();
  const reqs = env.bsb.requests.slice(n);
  assert.deepStrictEqual(reqs.map(function (q) { return q.method + ' ' + q.path; }), ['GET /bookings/' + bid, 'PUT /bookings/' + bid]);
  assert(/customer will bring 2nd car$/.test(reqs[1].body.description));
  assert.strictEqual(reqs[1].body.startTime, '2026-12-08T14:00:00.000Z', 'time unchanged');
  assert.strictEqual(tue.get(ROW.t8_0800, 'BSB Status'), 'POSTED');
  assert(logRows(env).some(function (l) { return l[2] === 'DETAILS UPDATED'; }));
  const m = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, m);
});

test('phone added after sending: contact updated on the repair record, no new booking', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8);
  const rid = tue.get(ROW.t8_0800, 'BSB Repair ID');
  tue.setBy(ROW.t8_0800, 'Phone', '405-555-0190');
  const msg = env.check();
  assert(/Changed phone or email: 1/.test(msg), msg);
  const n = env.bsb.requests.length;
  env.post();
  const reqs = env.bsb.requests.slice(n);
  assert.deepStrictEqual(reqs.map(function (q) { return q.method + ' ' + q.path; }), ['POST /v0.1/repair']);
  assert.strictEqual(reqs[0].body.repairInfo.id, rid);
  assert.deepStrictEqual(reqs[0].body.customerInfo.phoneNums, [{ phoneNum: '4055550190', phoneNumExtension: '', type: 'CP' }]);
  assert.strictEqual(tue.get(ROW.t8_0800, 'BSB Status'), 'POSTED');
  assert.strictEqual(Object.keys(env.bsb.bookings).length, 20);
  const m = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, m);
});

test('time and phone changed together: both sent; one failing keeps the row CHANGED', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8);
  moveRow(env, T8, ROW.t8_0800, T8, 8);            // 8:00 -> 11:00
  tue.setBy(8, 'Phone', '405-555-0191');
  env.bsb.failNext.push({ match: function (q) { return q.path === '/v0.1/repair'; }, code: 500, body: '{"message":"x"}' });
  env.post();
  assert.strictEqual(env.reqs('PUT').length, 1);
  assert.strictEqual(tue.get(8, 'BSB Status'), 'CHANGED', 'phone still pending');
  env.post();
  assert.strictEqual(env.reqs('PUT').length, 1, 'time not re-sent');
  assert.strictEqual(env.bsb.contactUpdates.length, 1);
  assert.strictEqual(tue.get(8, 'BSB Status'), 'POSTED');
});

test('rows from the first version (3-part fingerprint) are upgraded without sending', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8);
  for (let r = 2; r <= tue.getLastRow(); r++) {
    const fp = tue.get(r, 'BSB Fingerprint');
    if (fp) tue.setBy(r, 'BSB Fingerprint', fp.split('|').slice(0, 3).join('|'));
  }
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert(/\|d[0-9a-z]+\|c[0-9a-z]+$/.test(tue.get(2, 'BSB Fingerprint')));
});

test('automatic sync: sends without any dialog and records what it did', function () {
  const env = load({ placeholder: true });
  auto(env);
  assert.strictEqual(env.alerts.length, 0, 'no dialogs');
  assert.strictEqual(env.reqs('POST', /^\/bookings$/).length, 20);
  const log = env.ss.sheet('BSB Sync Log');
  assert(/^Automatic sync .*New bookings: 20/.test(log.val(1, 1)), log.val(1, 1));
  assert.strictEqual(logRows(env).filter(function (l) { return l[2] === 'NEW' && l[1] === 'auto'; }).length, 20);
  // someone adds an appointment, someone else moves one, a third deletes a row
  const tue = env.ss.sheet(T8);
  tue.set(8, 2, 'Pat Example'); tue.setBy(8, 'Phone', '405-555-0133');
  moveRow(env, T8, ROW.t8_0830, T8, 9);
  deleteRow(env, 'Fri 12-18', ROW.f18_notesPhone);
  auto(env);
  assert.strictEqual(env.alerts.length, 0);
  const acts = logRows(env).slice(0, 3).map(function (l) { return l[2]; }).sort();
  assert.deepStrictEqual(acts, ['CANCELLED (row or tab deleted)', 'MOVED', 'NEW']);
  assert.strictEqual(env.bsb.live().length, 20);
  // quiet run
  const n = env.bsb.requests.length;
  auto(env);
  assert.strictEqual(env.bsb.requests.length, n);
  assert(/nothing to send/.test(env.ss.sheet('BSB Sync Log').val(1, 1)));
});

test('automatic sync holds a mass cancellation until someone confirms it', function () {
  const env = load({ placeholder: true });
  env.post();
  deleteTab(env, W9);                              // 6 bookings
  auto(env);
  assert.strictEqual(env.bsb.live().length, 20, 'nothing cancelled automatically');
  const log = env.ss.sheet('BSB Sync Log');
  assert(/NEEDS ATTENTION: 6 cancellation/.test(log.val(2, 1)), log.val(2, 1));
  assert.strictEqual(logRows(env).filter(function (l) { return l[2] === 'HELD'; }).length, 6);
  // a person confirms
  const alerts = env.post();
  assert(/6 cancellation/.test(alerts.find(function (a) { return /^Send/.test(a); })));
  assert.strictEqual(env.bsb.live().length, 14);
});

test('automatic sync: other changes still go out while cancellations are held', function () {
  const env = load({ placeholder: true });
  env.post();
  deleteTab(env, W9);
  const tue = env.ss.sheet(T8);
  tue.set(8, 2, 'Pat Example'); tue.setBy(8, 'Phone', '405-555-0133');
  auto(env);
  assert.strictEqual(tue.get(8, 'BSB Status'), 'POSTED');
  assert.strictEqual(env.bsb.live().length, 21);
});

test('automatic sync without setup, or while someone is sending, does nothing', function () {
  const env = load({ setup: false });
  auto(env);
  assert(/no shop is On/.test(env.hub.sheet('BSB Hub Log').val(1, 1)));
  env.addShop('Yukon', env.ss, { key: null });
  auto(env);
  assert(/No API key/.test(env.hub.sheet('BSB Shops').get(2, 'Needs attention')));
  assert(/NEEDS ATTENTION: Yukon: No API key/.test(env.hub.sheet('BSB Hub Log').val(2, 1)));
  assert.strictEqual(env.bsb.requests.length, 0);
  const env2 = load({ placeholder: true });
  env2.lockBusy = true;
  auto(env2);
  assert.strictEqual(env2.bsb.requests.length, 0);
});

test('automatic sync errors are logged, key redacted', function () {
  const env = load({ placeholder: true });
  env.ctx.UrlFetchApp.fetchAll = function () { throw new Error('boom ' + env.bsb.key); };
  env.ctx.UrlFetchApp.fetch = function () { throw new Error('boom ' + env.bsb.key); };
  auto(env);
  const all = logRows(env).map(function (l) { return l.join(' '); }).join('\n') + env.ss.sheet('BSB Sync Log').val(1, 1);
  assert(/ERROR/.test(all));
  assert(all.indexOf(env.bsb.key) === -1);
});

test('turn automatic sync on and off', function () {
  const env = load({ placeholder: true });
  env.ctx.turnOnAutoSync();
  assert.strictEqual(env.triggers.length, 1);
  assert.strictEqual(env.triggers[0].fn, 'autoSync');
  assert.strictEqual(env.triggers[0].minutes, 10);
  env.ctx.turnOnAutoSync();
  assert.strictEqual(env.triggers.length, 1, 'not doubled');
  env.ctx.turnOffAutoSync();
  assert.strictEqual(env.triggers.length, 0);
  assert(/is off/.test(lastAlert(env)));
  env.confirm = false;
  env.ctx.turnOnAutoSync();
  assert.strictEqual(env.triggers.length, 0, 'cancelled at the dialog');
  const env2 = load({ setup: false });
  env2.addShop('Yukon', env2.ss, { key: null });
  env2.ctx.turnOnAutoSync();
  assert.strictEqual(env2.triggers.length, 0);
  assert(/No shop is ready/.test(lastAlert(env2)));
});

test('check mode creates no registry or log tab', function () {
  const env = load({ placeholder: true });
  env.check();
  assert.strictEqual(env.ss.getSheetByName('BSB Registry'), null);
  assert.strictEqual(env.ss.getSheetByName('BSB Sync Log'), null);
});

// ---- Scale: 30 day tabs ---------------------------------------------------------

function bigWorkbook() {
  const master = JSON.parse(JSON.stringify(WORKBOOK[0]));
  const tabs = [master];
  const slots = [];
  for (let h = 8; h <= 17; h++) [0, 30].forEach(function (m) { if (h === 12 || (h === 17 && m)) return; slots.push([h, m]); });
  for (let d = 0; d < 30; d++) {
    const date = new Date(Date.UTC(2026, 11, 9 + d));
    const name = ['Sun', 'Mon', 'Tues', 'Wed', 'Thurs', 'Fri', 'Sat'][date.getUTCDay()] + ' ' + (date.getUTCMonth() + 1) + '-' + date.getUTCDate();
    const cells = [[{ v: 'Estimator # 1', d: 'Estimator # 1' }, { v: 'Name', d: 'Name' }, { v: 'Insurance company & Claim # ', d: 'Insurance company & Claim # ' }, { v: 'Vehicle ', d: 'Vehicle ' }, { v: 'NOTES', d: 'NOTES' }]];
    slots.forEach(function (s, k) {
      const t = (s[0] % 12 || 12) + ':' + String(s[1]).padStart(2, '0') + ' ' + (s[0] < 12 ? 'AM' : 'PM');
      const phone = '405-3' + String(d).padStart(2, '0') + '-' + String(1000 + k);
      cells.push([{ v: (s[0] * 60 + s[1]) / 1440, d: t }, { v: 'Cust' + d + ' Num' + k, d: 'Cust' + d + ' Num' + k },
        { v: 'State Farm 36-0Z6N-' + d + k, d: 'State Farm 36-0Z6N-' + d + k }, { v: '2020 Ford F150', d: '2020 Ford F150' }, { v: phone, d: phone }]);
    });
    tabs.push({ name: name, cells: cells });
  }
  return tabs;
}

test('30 day tabs, 510 rows: batched, few sheet calls, within the time budget', function () {
  const env = load({ sheets: bigWorkbook() });
  env.bsb.latencyMs = 2500; // per batch of 20, pessimistic
  env.post();
  assert(/New bookings: 510/.test(lastAlert(env)), lastAlert(env));
  assert.strictEqual(env.fetchCalls, 0, 'no one-by-one fetches');
  assert.strictEqual(env.fetchAllCalls, Math.ceil(510 / 20));
  assert(env.clockMs < 4.5 * 60 * 1000);
  assert(env.ss.stats.writes < 2000, 'sheet writes: ' + env.ss.stats.writes);
  assert(env.ss.stats.reads < 400, 'sheet reads: ' + env.ss.stats.reads);
});

test('time budget: stops between batches, the next run finishes, nothing doubles', function () {
  const env = load({ sheets: bigWorkbook() });
  env.bsb.latencyMs = 20000; // very slow API: 13-14 batches fit in 4.5 minutes
  env.post();
  const done1 = Object.keys(env.bsb.bookings).length;
  assert(done1 > 0 && done1 < 510);
  assert(/Not sent \(ran out of time\): \d+\. Run Send to BSB again\./.test(lastAlert(env)), lastAlert(env));
  env.post();
  env.post();
  assert.strictEqual(Object.keys(env.bsb.bookings).length, 510);
  assert.strictEqual(Object.keys(env.bsb.repairs).length, 510);
  Object.keys(env.bsb.repairs).forEach(function (k) { assert.strictEqual(env.bsb.repairs[k], 1); });
});


// ---- Managed calendars (slot pattern) -------------------------------------------

/** A calendarPatterns response shaped like the live one: every day 8:00-17:00
 * local in 30-minute slots, times as UTC on the week of Sun Dec 6 2026 (CST). */
function patternResponse(calId, skip) {
  const days = ['SUNDAY', 'MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY'];
  return { data: { currentCalendarPattern: {
    _id: 'pat1', calendarId: calId, bodyShopId: 'shop1', siteTimeZone: TZ, isCurrent: true,
    bodyShopCalendarPatternDay: days.map(function (day, di) {
      const items = [];
      for (let m = 8 * 60; m <= 17 * 60; m += 30) {
        const hhmm = String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
        if (skip && skip.indexOf(day + '|' + hhmm) !== -1) continue;
        const st = zoned(2026, 12, 6 + di, Math.floor(m / 60), m % 60, TZ);
        items.push({ StartTime: st.toISOString(), EndTime: new Date(st.getTime() + 1800000).toISOString(),
          numberOfBookings: 1, RecurrenceRule: 'FREQ=WEEKLY;', isDST: false, _id: 'slot_' + day + '_' + hhmm.replace(':', '') });
      }
      return { dateType: day, patternItems: items, _id: 'day' + di };
    }),
  } } };
}
function slotIds(resp) {
  return [].concat.apply([], resp.data.currentCalendarPattern.bodyShopCalendarPatternDay.map(function (d) {
    return d.patternItems.map(function (i) { return i._id; });
  }));
}

test('managed calendar without loaded slots: BSB refuses, rows show the error', function () {
  const env = load({ placeholder: true });
  env.bsb.managed.cal_hail1 = slotIds(patternResponse('cal_hail1'));
  env.post();
  const tue = env.ss.sheet(T8);
  assert.strictEqual(tue.get(ROW.t8_0800, 'BSB Status'), 'ERROR 400');
  assert(/managed calendar/.test(tue.get(ROW.t8_0800, 'BSB Response')));
  assert.strictEqual(env.bsb.live().length, 0);
});

test('load calendar slots: dialog opens, pasted pattern saved as weekday + local time', function () {
  const env = load({ placeholder: true });
  env.g.loadCalendarSlots();
  assert.strictEqual(env.dialogs.length, 1);
  assert(/saveCalendarSlots/.test(env.dialogs[0].html), 'dialog calls the public save function');
  const msg = env.g.saveCalendarSlots(JSON.stringify(patternResponse('cal_hail1'), null, 2));
  assert.strictEqual(msg, 'Saved 133 slots for calendar cal_hail1 (Yukon).');
  const sh = env.hub.sheet('BSB Slots');
  assert.deepStrictEqual(sh.header().slice(0, 5), ['Day', 'Start', 'End', 'Slot ID', 'Calendar ID']);
  assert.deepStrictEqual([sh.val(2, 1), sh.val(2, 2), sh.val(2, 3), sh.val(2, 4), sh.val(2, 5)],
    ['SUNDAY', '08:00', '08:30', 'slot_SUNDAY_0800', 'cal_hail1']);
  // another calendar's slots are added alongside; no shop uses it yet
  const other = env.g.saveCalendarSlots(JSON.stringify(patternResponse('cal_body2')));
  assert(/133 slots for calendar cal_body2\. No shop/.test(other), other);
  assert.strictEqual(sh.getLastRow(), 1 + 266);
  // reloading a calendar replaces only its own slots
  env.g.saveCalendarSlots(JSON.stringify(patternResponse('cal_hail1', ['MONDAY|08:00'])));
  assert.strictEqual(sh.getLastRow(), 1 + 265);
  assert.throws(function () { env.g.saveCalendarSlots('{"data":{}}'); }, /not a calendarPatterns response/);
  assert.throws(function () { env.g.saveCalendarSlots('not json'); }, /not a calendarPatterns response/);
});

test('managed calendar: each booking names the slot for its weekday and time', function () {
  const env = load({ placeholder: true });
  const resp = patternResponse('cal_hail1');
  env.bsb.managed.cal_hail1 = slotIds(resp);
  env.g.saveCalendarSlots(JSON.stringify(resp));
  env.post();
  assert.strictEqual(env.bsb.live().length, 20);
  const posts = env.reqs('POST', /^\/bookings$/);
  const t8 = posts.find(function (q) { return q.body.bookingInfo.startTime === '2026-12-08T14:00:00.000Z'; });
  assert.strictEqual(t8.body.bookingInfo.calendarPatternItemId, 'slot_TUESDAY_0800');
  assert.strictEqual(t8.body.bookingInfo.dateType, 'TUESDAY');
  const w9 = posts.find(function (q) { return q.body.bookingInfo.startTime === '2026-12-09T14:00:00.000Z'; });
  assert.strictEqual(w9.body.bookingInfo.calendarPatternItemId, 'slot_WEDNESDAY_0800');
  const f18 = posts.find(function (q) { return q.body.bookingInfo.startTime === '2026-12-18T15:30:00.000Z'; });
  assert.strictEqual(f18.body.bookingInfo.calendarPatternItemId, 'slot_FRIDAY_0930');
  assert.strictEqual(f18.body.bookingInfo.endTime, '2026-12-18T16:00:00.000Z');
  // moving a row sends the new slot
  moveRow(env, W9, ROW.w9_0800, 'Thurs  12-10 ', 3);
  env.post();
  const put = env.reqs('PUT').pop();
  assert.strictEqual(put.body.calendarPatternItemId, 'slot_THURSDAY_0830');
  assert.strictEqual(put.body.dateType, 'THURSDAY');
  assert.strictEqual(put.body.startTime, '2026-12-10T14:30:00.000Z');
  assert.strictEqual(env.ss.sheet('Thurs  12-10 ').get(3, 'BSB Status'), 'POSTED');
});

test('managed calendar: a time with no slot is held back with a clear status', function () {
  const env = load({ placeholder: true });
  const resp = patternResponse('cal_hail1', ['TUESDAY|13:00']);
  env.bsb.managed.cal_hail1 = slotIds(resp);
  env.g.saveCalendarSlots(JSON.stringify(resp));
  const msg = env.check();
  assert(/No BSB calendar slot at that time: 1/.test(msg), msg);
  const tue = env.ss.sheet(T8);
  assert.strictEqual(tue.get(ROW.t8_1300, 'BSB Status'), 'NO BSB SLOT AT THIS TIME');
  assert(/tuesdays at 13:00/.test(tue.get(ROW.t8_1300, 'BSB Response')));
  env.post();
  assert.strictEqual(env.bsb.live().length, 19);
  assert.strictEqual(env.reqs('POST', /^\/bookings$/).filter(function (q) {
    return q.body.bookingInfo.startTime === '2026-12-08T19:00:00.000Z'; }).length, 0);
  // slot added in BSB and reloaded: the row goes out
  const full = patternResponse('cal_hail1');
  env.bsb.managed.cal_hail1 = slotIds(full);
  env.g.saveCalendarSlots(JSON.stringify(full));
  env.post();
  assert.strictEqual(tue.get(ROW.t8_1300, 'BSB Status'), 'POSTED');
  assert.strictEqual(env.bsb.live().length, 20);
});

test('slots loaded for a different calendar are not used', function () {
  const env = load({ placeholder: true });
  env.g.saveCalendarSlots(JSON.stringify(patternResponse('cal_body2')));
  env.post();
  const p = env.reqs('POST', /^\/bookings$/)[0];
  assert.strictEqual(p.body.bookingInfo.calendarPatternItemId, undefined);
  assert.strictEqual(p.body.bookingInfo.dateType, undefined);
  assert.strictEqual(env.bsb.live().length, 20);
});


// ---- Several shops ----------------------------------------------------------------

test('two shops: each workbook goes to its own calendar with its own key', function () {
  const env = load({ placeholder: true });
  const m = env.addSecondShop({ env: 'PROD' });
  const alerts = env.post();
  const confirm = alerts.find(function (a) { return /^Send/.test(a); });
  assert(/^Send 40 change\(s\) to BSB\?/.test(confirm), confirm);
  assert(/== Yukon \(STAGING\) ==\n20 new booking/.test(confirm) && /== Mustang \(PROD\) ==\n20 new booking/.test(confirm), confirm);
  const posts = env.reqs('POST', /^\/bookings$/);
  const y = posts.filter(function (q) { return q.body.bookingInfo.calendarId === 'cal_hail1'; });
  const mu = posts.filter(function (q) { return q.body.bookingInfo.calendarId === 'cal_m1'; });
  assert.strictEqual(y.length, 20); assert.strictEqual(mu.length, 20);
  assert(y.every(function (q) { return q.headers['X-Booster-API-Key'] === env.bsb.key && /\/\/stg\./.test(q.root); }));
  assert(mu.every(function (q) { return q.headers['X-Booster-API-Key'] === 'key-two' && /\/\/us-east-1\./.test(q.root); }));
  assert.strictEqual(m.sheet(T8).get(2, 'BSB Status'), 'POSTED');
  assert(m.getSheetByName('BSB Registry') && env.ss.getSheetByName('BSB Registry'), 'each workbook keeps its own registry');
  const shops = env.hub.sheet('BSB Shops');
  assert(/New bookings: 20/.test(shops.get(3, 'Last result')));
  assert.strictEqual(shops.get(3, 'API key'), 'set');
  assert(/== Yukon ==[\s\S]*== Mustang ==/.test(lastAlert(env)));
  assert(env.hub.sheet('BSB Hub Log').getLastRow() >= 3 + 40, 'hub log lists both shops');
  // a change in one shop only touches that shop
  m.sheet(T8).set(ROW.t8_0800, 2, '');
  const n = env.bsb.requests.length;
  env.post();
  assert.deepStrictEqual(env.bsb.requests.slice(n).map(function (q) { return q.headers['X-Booster-API-Key']; }), ['key-two']);
});

test('a shop that is Off is skipped; Send one shop picks by name', function () {
  const env = load({ placeholder: true });
  env.addSecondShop({ on: false });
  env.post();
  assert.strictEqual(env.reqs('POST', /^\/bookings$/).filter(function (q) { return q.body.bookingInfo.calendarId === 'cal_m1'; }).length, 0);
  env.alerts.length = 0;
  env.promptAnswers.push('mustang');
  env.g.postOneShop();
  assert.strictEqual(env.reqs('POST', /^\/bookings$/).filter(function (q) { return q.body.bookingInfo.calendarId === 'cal_m1'; }).length, 20);
  env.promptAnswers.push('Nowhere');
  env.g.postOneShop();
  assert(/No shop named "Nowhere"/.test(lastAlert(env)));
});

test('one shop failing does not stop the others; problems are emailed once', function () {
  const env = load({ placeholder: true });
  env.addSecondShop();
  env.props.BSB_ALERT_EMAIL = 'ops@example.com';
  delete env.books.shopMustang00000000000000;          // hub lost access to Mustang
  auto(env);
  assert.strictEqual(env.ss.sheet(T8).get(2, 'BSB Status'), 'POSTED', 'Yukon still synced');
  const shops = env.hub.sheet('BSB Shops');
  assert(/Cannot open the workbook/.test(shops.get(3, 'Needs attention')));
  assert.strictEqual(shops.get(2, 'Needs attention'), '');
  assert.strictEqual(env.mails.length, 1);
  assert(/1 shop\(s\) need attention/.test(env.mails[0].subject) && /Mustang:\nCannot open/.test(env.mails[0].body));
  auto(env);
  assert.strictEqual(env.mails.length, 1, 'same problem is not emailed again');
  env.books.shopMustang00000000000000 = env.addBook(JSON.parse(JSON.stringify(WORKBOOK)), 'shopMustang00000000000000');
  auto(env);
  assert.strictEqual(shops.get(3, 'Needs attention'), '');
  delete env.books.shopMustang00000000000000;
  auto(env);
  assert.strictEqual(env.mails.length, 2, 'it came back after clearing: emailed again');
});

test('wrong key in one shop: errors flagged and emailed, other shop fine', function () {
  const env = load({ placeholder: true });
  env.addSecondShop({ key: 'stale-key' });
  env.props.BSB_ALERT_EMAIL = 'ops@example.com';
  auto(env);
  const shops = env.hub.sheet('BSB Shops');
  assert(/20 error\(s\) from BSB/.test(shops.get(3, 'Needs attention')));
  assert.strictEqual(shops.get(2, 'Needs attention'), '');
  assert.strictEqual(env.mails.length, 1);
  assert(env.mails[0].body.indexOf('stale-key') === -1);
  assert(JSON.stringify(env.hub.sheets.map(function (s) { return s.rows; })).indexOf('stale-key') === -1);
});

test('automatic sync over many shops stops in time and starts with the rest next run', function () {
  const env = load({ placeholder: true });
  env.addSecondShop();
  env.bsb.latencyMs = 4 * 60 * 1000;                  // first shop uses up the time budget
  auto(env);
  assert.strictEqual(env.reqs('POST', /^\/bookings$/).filter(function (q) { return q.body.bookingInfo.calendarId === 'cal_m1'; }).length, 0);
  assert(/1 of 2 shop\(s\) synced/.test(env.hub.sheet('BSB Hub Log').val(1, 1)));
  auto(env);
  assert(env.reqs('POST', /^\/bookings$/).some(function (q) { return q.body.bookingInfo.calendarId === 'cal_m1'; }), 'Mustang went first');
});

test('changes made between the check and OK are not sent unseen', function () {
  const env = load({ placeholder: true });
  env.post();
  const tue = env.ss.sheet(T8);
  tue.set(8, 2, 'Pat Example');
  const orig = env.ctx.run_;
  env.ctx.run_ = function (mode, shop, opts) {
    const r = orig(mode, shop, opts);
    if (mode === 'check') { tue.set(9, 2, 'Lee Other'); }   // someone types while the dialog is open
    return r;
  };
  const n = env.bsb.requests.length;
  env.post();
  assert.strictEqual(env.bsb.requests.length, n);
  assert(/sheet changed after the check/.test(lastAlert(env)), lastAlert(env));
  env.ctx.run_ = orig;
  env.post();
  assert.strictEqual(tue.get(8, 'BSB Status'), 'POSTED');
  assert.strictEqual(tue.get(9, 'BSB Status'), 'POSTED');
});

test('set up hub and prepare shop workbooks', function () {
  const env = load({ setup: false });
  env.g.setUpHub();
  assert.deepStrictEqual(env.hub.sheet('BSB Shops').header(), ['Shop', 'Workbook', 'BSB environment', 'Calendar ID', 'On',
    'API key', 'Last run', 'Last result', 'Needs attention']);
  env.addShop('Yukon', env.ss);
  const sh = env.hub.sheet('BSB Shops');
  sh.set(3, 1, 'Broken'); sh.set(3, 2, 'not a link'); sh.set(3, 3, 'PROD'); sh.set(3, 5, 'Yes');
  env.g.prepareShopWorkbooks();
  assert(/Yukon: Prepared 13 day tab\(s\)\. Time zone America\/Chicago/.test(lastAlert(env)), lastAlert(env));
  assert(/Broken: The Workbook column needs the link/.test(lastAlert(env)));
  assert.deepStrictEqual(env.ss.sheet(T8).header().slice(-8), ADDED);
});

test('alert email can be set and cleared', function () {
  const env = load();
  env.promptAnswers.push('ops@example.com');
  env.g.setAlertEmail();
  assert.strictEqual(env.props.BSB_ALERT_EMAIL, 'ops@example.com');
  env.promptAnswers.push('');
  env.g.setAlertEmail();
  assert.strictEqual(env.props.BSB_ALERT_EMAIL, undefined);
});

// ---- Run ------------------------------------------------------------------------

let failed = 0;
tests.forEach(function (t) {
  try { t.fn(); console.log('ok   ' + t.name); }
  catch (e) { failed++; console.log('FAIL ' + t.name + '\n     ' + (e.stack || e).toString().split('\n').slice(0, 4).join('\n     ')); }
});
console.log('\n' + (tests.length - failed) + '/' + tests.length + ' passed');
process.exit(failed ? 1 : 0);
