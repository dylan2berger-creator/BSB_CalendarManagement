'use strict';
// Mocks of the Apps Script services the script uses, plus a fake BSB API that
// follows the Swagger at /open-api/swagger.json (read 2026-12-08).
const crypto = require('crypto');

// ---- Spreadsheet ------------------------------------------------------------

function displayOf(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (v instanceof Date) return v.toISOString();
  return String(v);
}

class Sheet {
  constructor(name, cells, stats) {
    this.name = name;
    this.stats = stats;
    this.rows = (cells || []).map(function (r) { return (r || []).map(function (c) { return c ? { v: c.v, d: c.d } : null; }); });
    this.maxCols = Math.max(26, this.lastColumnWithContent());
    this.maxRows = Math.max(1000, this.rows.length);
    this.hidden = {};
    this.formats = {};
  }
  getName() { return this.name; }
  cell(r, c) { const row = this.rows[r]; return row && row[c] ? row[c] : null; }
  put(r, c, v, d) {
    if (c >= this.maxCols) throw new Error('Range out of bounds: column ' + (c + 1) + ' > ' + this.maxCols + ' on "' + this.name + '"');
    while (this.rows.length <= r) this.rows.push([]);
    this.rows[r][c] = (v === '' || v === null || v === undefined) ? null : { v: v, d: d === undefined ? displayOf(v) : d };
  }
  lastColumnWithContent() {
    let last = 0;
    this.rows.forEach(function (r) { (r || []).forEach(function (c, i) { if (c && c.d !== '') last = Math.max(last, i + 1); }); });
    return last;
  }
  getLastRow() {
    for (let r = this.rows.length - 1; r >= 0; r--) {
      if ((this.rows[r] || []).some(function (c) { return c && c.d !== ''; })) return r + 1;
    }
    return 0;
  }
  getLastColumn() { return this.lastColumnWithContent(); }
  getMaxColumns() { return this.maxCols; }
  getMaxRows() { return this.maxRows; }
  insertColumnsAfter(after, n) { this.maxCols += n; }
  hideColumns(c) { this.hidden[c] = true; }
  hideSheet() { this.sheetHidden = true; return this; }
  clearContents() { this.rows = []; }
  getRange(r, c, nr, nc) {
    if (nr === undefined) nr = 1;
    if (nc === undefined) nc = 1;
    if (r < 1 || c < 1 || nr < 1 || nc < 1) throw new Error('bad range ' + [r, c, nr, nc]);
    return new Range(this, r - 1, c - 1, nr, nc);
  }
  // test helpers (1-based)
  val(r, c) { const x = this.cell(r - 1, c - 1); return x ? x.v : ''; }
  disp(r, c) { const x = this.cell(r - 1, c - 1); return x ? x.d : ''; }
  set(r, c, v) { this.put(r - 1, c - 1, v); }
  header() { return this.getRange(1, 1, 1, Math.max(this.getLastColumn(), 1)).getDisplayValues()[0]; }
  col(name) { const i = this.header().findIndex(function (h) { return h.trim().toLowerCase() === name.toLowerCase(); }); return i === -1 ? -1 : i + 1; }
  get(r, name) { const c = this.col(name); return c === -1 ? undefined : this.val(r, c); }
  setBy(r, name, v) { this.set(r, this.col(name), v); }
}

class Range {
  constructor(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  grid(f) {
    this.sh.stats.reads++;
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = [];
      for (let j = 0; j < this.nc; j++) { const x = this.sh.cell(this.r + i, this.c + j); row.push(x ? f(x) : ''); }
      out.push(row);
    }
    return out;
  }
  getDisplayValues() { return this.grid(function (x) { return x.d; }); }
  getValues() { return this.grid(function (x) { return x.v; }); }
  setValue(v) { this.sh.stats.writes++; this.sh.put(this.r, this.c, v); return this; }
  setValues(vals) {
    this.sh.stats.writes++;
    if (vals.length !== this.nr || vals.some((r) => r.length !== this.nc)) throw new Error('setValues size mismatch');
    for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.put(this.r + i, this.c + j, vals[i][j]);
    return this;
  }
  setNumberFormat(f) { this.sh.formats[this.c] = f; return this; }
  setFontWeight() { return this; }
  getRow() { return this.r + 1; }
  getNumRows() { return this.nr; }
}

class Spreadsheet {
  constructor(sheets, tz, id) {
    this.id = id || 'book_' + crypto.randomBytes(12).toString('hex');
    this.stats = { reads: 0, writes: 0 };
    const stats = this.stats;
    this.sheets = sheets.map(function (s) { return new Sheet(s.name, s.cells, stats); });
    this.tz = tz;
    this.active = null;
  }
  getSheets() { return this.sheets.slice(); }
  getSheetByName(n) { return this.sheets.find(function (s) { return s.name === n; }) || null; }
  insertSheet(n) { const s = new Sheet(n, [], this.stats); this.sheets.push(s); return s; }
  getSpreadsheetTimeZone() { return this.tz; }
  getId() { return this.id; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id + '/edit'; }
  sheet(n) { const s = this.getSheetByName(n); if (!s) throw new Error('no sheet ' + n); return s; }
}

// ---- Ui -----------------------------------------------------------------------

function makeUi(env) {
  const Button = { OK: 'OK', CANCEL: 'CANCEL', YES: 'YES', NO: 'NO' };
  return {
    Button: Button,
    ButtonSet: { OK: 'OK', OK_CANCEL: 'OK_CANCEL', YES_NO: 'YES_NO' },
    alert: function (msg) {
      // alert(message), alert(message, buttons) or alert(title, message, buttons)
      const buttons = arguments.length > 1 ? arguments[arguments.length - 1] : undefined;
      if (arguments.length === 3) msg = arguments[0] + '\n' + arguments[1];
      env.alerts.push(String(msg));
      if (buttons === 'OK_CANCEL') return env.confirm === false ? Button.CANCEL : Button.OK;
      return Button.OK;
    },
    prompt: function (title, msg) {
      const text = env.promptAnswers.shift();
      env.alerts.push('PROMPT ' + title + ': ' + msg);
      return {
        getSelectedButton: function () { return text === null ? Button.CANCEL : Button.OK; },
        getResponseText: function () { return text || ''; },
      };
    },
    showModalDialog: function (html, title) { env.dialogs.push({ title: title, html: html.content }); },
    createMenu: function () {
      const m = { addItem: function () { return m; }, addSeparator: function () { return m; }, addToUi: function () {} };
      return m;
    },
  };
}

// ---- Time zones ---------------------------------------------------------------

function tzOffsetMs(date, tz) {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
  }).formatToParts(date);
  const p = {};
  parts.forEach(function (x) { p[x.type] = x.value; });
  const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second);
  return asUtc - Math.floor(date.getTime() / 1000) * 1000;
}
/** Wall-clock time in tz -> Date. */
function zoned(y, mo, d, h, mi, tz) {
  const guess = Date.UTC(y, mo - 1, d, h, mi);
  let t = guess - tzOffsetMs(new Date(guess), tz);
  t = guess - tzOffsetMs(new Date(t), tz);
  return new Date(t);
}

function makeUtilities() {
  return {
    parseDate: function (s, tz, fmt) {
      if (fmt !== 'yyyy-MM-dd HH:mm') throw new Error('mock parseDate: unsupported format ' + fmt);
      const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/);
      if (!m) throw new Error('mock parseDate: bad input ' + s);
      return zoned(+m[1], +m[2], +m[3], +m[4], +m[5], tz);
    },
    getUuid: function () { return crypto.randomUUID(); },
    formatDate: function (d, tz, fmt) {
      if (fmt !== 'HH:mm') throw new Error('mock formatDate: unsupported format ' + fmt);
      return new Intl.DateTimeFormat('en-GB', { timeZone: tz, hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).format(d);
    },
  };
}

// ---- Fake BSB API -------------------------------------------------------------

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const ISO_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{3})?Z$/;

function makeBsb(env) {
  const bsb = {
    key: 'test-key-SECRET-7f3a',
    calendars: [{ id: 'cal_hail1', name: 'Hail Estimates', description: 'Estimator 1' },
      { id: 'cal_body2', name: 'Body Drop-offs', description: '' }],
    bookings: {},       // bookingId -> {repairId, startTime, endTime, description, cancelled, updatedAt, customerInfo}
    repairs: {},        // repairId -> count of POSTs
    contactUpdates: [], // POST /v0.1/repair bodies
    requests: [],       // every request, in order
    returnBookingId: true,
    failNext: [],       // [{match: fn(req) -> bool, code, body}]
    seq: 0,
    latencyMs: 300,
    managed: {},        // calendarId -> [slot IDs]: a calendar with a slot pattern
    otherKeys: [],      // more accepted keys (other shops)     // added to the fake clock per batch
  };
  function respond(code, obj) {
    const text = typeof obj === 'string' ? obj : JSON.stringify(obj);
    return { getResponseCode: function () { return code; }, getContentText: function () { return text; } };
  }
  function v400(errors) {
    return respond(400, { message: 'The request could not be processed due to following validation errors', errors: errors });
  }
  // Shape of the live API's answer for a managed calendar (seen 2026-12-08).
  function checkSlot(calId, itemId, dateType) {
    const ids = bsb.managed[calId];
    if (!ids) return null;
    const msg = !itemId ? 'calendarPatternItemId is required for a managed calendar.'
      : ids.indexOf(itemId) === -1 ? 'calendarPatternItemId not found.'
      : !dateType ? 'dateType is required for a managed calendar.'
      : itemId.indexOf('slot_' + dateType + '_') !== 0 ? 'dateType does not match the slot.' : '';
    return msg ? respond(400, { message: 'The request could not be processed due to following errors',
      error: [{ code: 'OpenAPIBadRequestError', message: msg }] }) : null;
  }
  bsb.handle = function (url, params) {
    params = params || {};
    const method = String(params.method || 'get').toUpperCase();
    const root = [env.apiRoot].concat(env.otherRoots).filter(function (r) { return url.indexOf(r) === 0; })[0];
    if (!root) throw new Error('mock: unexpected host ' + url);
    let path = url.slice(root.length);
    const v01 = path === '/v0.1/repair';
    if (!v01) {
      if (path.indexOf('/v1/') !== 0) return respond(404, { message: 'Not found' });
      path = path.slice(3);
    }
    const body = params.payload ? JSON.parse(params.payload) : null;
    const req = { method: method, path: path, body: body, headers: params.headers || {}, root: root };
    bsb.requests.push(req);
    for (let k = 0; k < bsb.failNext.length; k++) {
      const f = bsb.failNext[k];
      if (f.match(req)) { bsb.failNext.splice(k, 1); if (f.throws) throw new Error(f.throws); return respond(f.code, f.body); }
    }
    if ([bsb.key].concat(bsb.otherKeys).indexOf((params.headers || {})['X-Booster-API-Key']) === -1) return respond(401, { message: 'Unauthorized' });
    if (body && params.contentType !== 'application/json') return v400([{ path: '', message: 'content type' }]);

    if (v01) {
      if (method !== 'POST') return respond(404, { message: 'Not found' });
      const ci = body.customerInfo, ri = body.repairInfo;
      if (!ci || !ri || !UUID_RE.test(ri.id || '')) return v400([{ path: 'repairInfo.id', message: 'required' }]);
      if (!Array.isArray(ci.phoneNums) || !Array.isArray(ci.emails)) return v400([{ path: 'customerInfo', message: 'phoneNums and emails required' }]);
      bsb.contactUpdates.push({ repairId: ri.id, customerInfo: ci });
      return respond(200, { data: { message: 'Repair record request acknowledged' } });
    }
    if (method === 'GET' && path === '/calendars') {
      return respond(200, { data: { openApiBookingCalendars: bsb.calendars } });
    }
    if (method === 'POST' && path === '/bookings') {
      const errs = [];
      const ci = body.customerInfo || {};
      if (!Array.isArray(ci.phoneNums)) errs.push({ path: 'customerInfo.phoneNums', message: 'required' });
      if (!Array.isArray(ci.emails)) errs.push({ path: 'customerInfo.emails', message: 'required' });
      if (!((ci.phoneNums || []).length || (ci.emails || []).length)) errs.push({ path: 'customerInfo', message: 'phone or email required' });
      (ci.phoneNums || []).forEach(function (p) {
        if ((String(p.phoneNum).length > 11 || !/^\d{10}$/.test(p.phoneNum)) || p.type !== 'CP' || p.phoneNumExtension === undefined) errs.push({ path: 'customerInfo.phoneNums', message: 'bad phone' });
      });
      (ci.emails || []).forEach(function (e) { if (e.type !== 'EM' || !/@/.test(e.email)) errs.push({ path: 'customerInfo.emails', message: 'bad email' }); });
      const allowedCi = ['firstName', 'lastName', 'phoneNums', 'emails', 'address', 'companyName', 'externalSmsConsent'];
      Object.keys(ci).forEach(function (k) { if (allowedCi.indexOf(k) === -1) errs.push({ path: 'customerInfo.' + k, message: 'additional property' }); });
      Object.keys(body).forEach(function (k) { if (['customerInfo', 'repairInfo', 'bookingInfo'].indexOf(k) === -1) errs.push({ path: k, message: 'additional property' }); });
      const ri = body.repairInfo || {};
      if (!UUID_RE.test(ri.id || '')) errs.push({ path: 'repairInfo.id', message: 'must be a GUID' });
      const bi = body.bookingInfo || {};
      if (!bi.calendarId) errs.push({ path: 'bookingInfo.calendarId', message: 'required' });
      if (!ISO_RE.test(bi.startTime || '') || !ISO_RE.test(bi.endTime || '')) errs.push({ path: 'bookingInfo.startTime', message: 'ISO 8601' });
      if (errs.length) return v400(errs);
      const slotErr = checkSlot(bi.calendarId, bi.calendarPatternItemId, bi.dateType);
      if (slotErr) return slotErr;
      const id = 'bk_' + (++bsb.seq);
      bsb.repairs[ri.id] = (bsb.repairs[ri.id] || 0) + 1;
      bsb.bookings[id] = {
        repairId: ri.id, calendarId: bi.calendarId, startTime: bi.startTime, endTime: bi.endTime,
        description: bi.description, calendarPatternItemId: bi.calendarPatternItemId, cancelled: false, updatedAt: '2026-12-08T00:00:0' + (bsb.seq % 10) + '.000Z',
        customerInfo: ci,
      };
      const data = { message: 'Repair record request acknowledged', docWalletId: 'dw_' + bsb.seq, repairRecordId: 'rr_' + bsb.seq };
      if (bsb.returnBookingId) data.bookingId = id;
      return respond(200, { data: data });
    }
    const m = path.match(/^\/bookings\/([^/]+)$/);
    if (m) {
      const b = bsb.bookings[decodeURIComponent(m[1])];
      if (!b) return v400([{ path: 'bookingId', message: 'not found' }]);
      if (method === 'GET') return respond(200, { data: { bookingId: m[1], startTime: b.startTime, endTime: b.endTime, updatedAt: b.updatedAt, cancelled: b.cancelled } });
      if (method === 'PUT') {
        const allowed = ['startTime', 'endTime', 'description', 'updatedAt', 'calendarPatternItemId', 'dateType', 'isOverride'];
        const extra = Object.keys(body).filter(function (k) { return allowed.indexOf(k) === -1; });
        if (extra.length) return v400(extra.map(function (k) { return { path: k, message: 'additional property' }; }));
        if (body.updatedAt !== b.updatedAt) return v400([{ path: 'updatedAt', message: 'stale' }]);
        if (!ISO_RE.test(body.startTime || '') || !ISO_RE.test(body.endTime || '')) return v400([{ path: 'startTime', message: 'ISO 8601' }]);
        const slotErr = checkSlot(b.calendarId, body.calendarPatternItemId, body.dateType);
        if (slotErr) return slotErr;
        if (body.calendarPatternItemId) b.calendarPatternItemId = body.calendarPatternItemId;
        b.startTime = body.startTime; b.endTime = body.endTime; b.description = body.description;
        b.updatedAt = '2026-12-08T01:00:0' + ((++bsb.seq) % 10) + '.000Z';
        return respond(200, { data: { message: 'Repair record request acknowledged' } });
      }
      if (method === 'POST') {
        if (!body || typeof body.cancelNote !== 'string') return v400([{ path: 'cancelNote', message: 'required' }]);
        b.cancelled = true; b.cancelNote = body.cancelNote;
        return respond(200, { data: { message: 'Repair record request acknowledged' } });
      }
    }
    return respond(404, { message: 'Not found' });
  };
  bsb.live = function () { return Object.keys(bsb.bookings).filter(function (k) { return !bsb.bookings[k].cancelled; }); };
  return bsb;
}

// ---- Environment ------------------------------------------------------------

function makeEnv(sheets, opts) {
  opts = opts || {};
  const env = {
    alerts: [], promptAnswers: [], confirm: true, logs: [], dialogs: [],
    apiRoot: 'https://stg.us-east-1.api.bodyshopbooster.com/open-api',
    otherRoots: ['https://us-east-1.api.bodyshopbooster.com/open-api'],
    noUi: false,         // true inside a time-driven trigger
    triggers: [],
    clockMs: 0,
    lockBusy: false,
    fetchCalls: 0, fetchAllCalls: 0,
  };
  // env.ss: the shop workbook under test. env.hub: the spreadsheet holding the
  // script (getActive). env.books: every workbook openById can reach.
  env.ss = new Spreadsheet(sheets, opts.tz || 'America/Chicago', 'shopYukon0000000000000000');
  env.hub = new Spreadsheet([], opts.tz || 'America/Chicago', 'hub000000000000000000000000');
  env.books = {};
  env.books[env.ss.id] = env.ss;
  env.books[env.hub.id] = env.hub;
  env.addBook = function (sheets, id, tz) { const b = new Spreadsheet(sheets, tz || 'America/Chicago', id); env.books[id] = b; return b; };
  env.mails = [];
  env.ui = makeUi(env);
  env.bsb = makeBsb(env);
  const props = {};
  env.props = props;
  env.globals = {
    SpreadsheetApp: {
      getActive: function () { return env.hub; },
      getActiveSpreadsheet: function () { return env.hub; },
      openById: function (id) {
        if (!env.books[id]) throw new Error('You do not have permission to access the requested document.');
        return env.books[id];
      },
      getUi: function () {
        if (env.noUi) throw new Error('Cannot call SpreadsheetApp.getUi() from this context.');
        return env.ui;
      },
      flush: function () {},
    },
    HtmlService: {
      createHtmlOutput: function (h) {
        const o = { content: String(h), setWidth: function () { return o; }, setHeight: function () { return o; } };
        return o;
      },
    },
    PropertiesService: {
      getScriptProperties: function () {
        return {
          getProperty: function (k) { return Object.prototype.hasOwnProperty.call(props, k) ? props[k] : null; },
          setProperty: function (k, v) { props[k] = String(v); },
          deleteProperty: function (k) { delete props[k]; },
        };
      },
    },
    UrlFetchApp: {
      fetch: function (url, params) { env.fetchCalls++; env.clockMs += env.bsb.latencyMs; return env.bsb.handle(url, params); },
      fetchAll: function (reqs) {
        env.fetchAllCalls++;
        env.clockMs += env.bsb.latencyMs;
        return reqs.map(function (r) { return env.bsb.handle(r.url, r); });
      },
    },
    LockService: {
      getScriptLock: function () {
        return { tryLock: function () { return !env.lockBusy; }, releaseLock: function () {} };
      },
    },
    MailApp: {
      sendEmail: function (to, subject, body) { env.mails.push({ to: to, subject: subject, body: body }); },
    },
    Utilities: makeUtilities(),
    ScriptApp: {
      newTrigger: function (fn) {
        const t = { fn: fn, minutes: null, getHandlerFunction: function () { return fn; } };
        const b = {
          timeBased: function () { return b; },
          everyMinutes: function (m) {
            if ([1, 5, 10, 15, 30].indexOf(m) === -1) throw new Error('everyMinutes: 1, 5, 10, 15 or 30');
            t.minutes = m; return b;
          },
          create: function () { env.triggers.push(t); return t; },
        };
        return b;
      },
      getProjectTriggers: function () { return env.triggers.slice(); },
      deleteTrigger: function (t) { env.triggers = env.triggers.filter(function (x) { return x !== t; }); },
    },
    Logger: { log: function () { env.logs.push(Array.prototype.join.call(arguments, ' ')); } },
    console: {
      log: function () { env.logs.push(Array.prototype.join.call(arguments, ' ')); },
      warn: function () { env.logs.push(Array.prototype.join.call(arguments, ' ')); },
      error: function () { env.logs.push(Array.prototype.join.call(arguments, ' ')); },
    },
  };
  return env;
}

module.exports = { makeEnv: makeEnv, makeBsb: makeBsb, zoned: zoned };
