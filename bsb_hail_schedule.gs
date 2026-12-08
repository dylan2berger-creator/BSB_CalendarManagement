/**
 * BodyShop Booster: post hail-estimate bookings from the Hi-Tech Hail Schedule
 * workbook (one tab per calendar day) to a BSB calendar, and keep them in step
 * when the sheet changes.
 *
 * Reads every day tab (tab name contains a date like "Tues 12-8"). Each row
 * with a Name becomes one booking at that row's time slot.
 *
 * BSB Open API (Swagger: /open-api/swagger.json, read 2026-12-08):
 *   GET  /v1/calendars               list the site's booking calendars
 *   POST /v1/bookings                create/update a repair record plus a booking
 *   GET  /v1/bookings/{bookingId}    read a booking (gives updatedAt)
 *   PUT  /v1/bookings/{bookingId}    change start/end/description (needs updatedAt)
 *   POST /v1/bookings/{bookingId}    cancel a booking (body: cancelNote)
 * Auth: header X-Booster-API-Key (BSB Admin > Integrations > Open API).
 *
 * SETUP (once per workbook; one workbook = one shop = one BSB site)
 * 1. Extensions > Apps Script, paste this file, save, reload the sheet.
 * 2. BSB > Prepare day tabs      adds Phone, Email and BSB columns.
 * 3. BSB > Set API key           stored in Script Properties, not in a cell.
 * 4. BSB > List calendars        then BSB > Set calendar ID.
 * 5. BSB > Check rows            marks each row and says what is missing.
 * 6. BSB > Send to BSB           posts new rows, moves changed ones, cancels
 *                                removed ones, after you confirm the counts.
 */

// ---- Config ---------------------------------------------------------------

const ENV = 'STAGING'; // 'STAGING' (needs a sandbox key from BSB) or 'PROD'

const BASE_URLS = {
  STAGING: 'https://stg.us-east-1.api.bodyshopbooster.com/open-api/v1',
  PROD: 'https://us-east-1.api.bodyshopbooster.com/open-api/v1',
};

const SLOT_MINUTES = 30;                  // length of each booking
const DESCRIPTION_PREFIX = 'Hail estimate';
const CALENDARS_SHEET = 'BSB Calendars';
const CANCEL_NOTE = 'Removed from the hail schedule sheet';

// BSB requires a phone or email on every booking. When a row has neither and
// this is set, the script sends a unique made-up address per booking, e.g.
// hail-<repair id>@<domain>. Use a domain you control (any automated email BSB
// sends then lands with you) and leave '' to require real contact info.
const PLACEHOLDER_EMAIL_DOMAIN = '';

// BSB's Swagger lists repairInfo.documentId as required, but BSB's docs call
// it optional and the release notes say id replaced it as the required field.
// Leave false. If BSB answers 400 with a path mentioning documentId, set true:
// the repair ID is then also sent as documentId.
const SEND_DOCUMENT_ID = false;

// bookingInfo.isOverride exists in the Swagger but is not documented. It most
// likely lets a booking go past the calendar's capacity. Leave false unless BSB
// confirms what it does and you want it.
const BOOKING_OVERRIDE = false;

// Requests are sent in parallel batches. The script stops starting new
// batches after TIME_BUDGET_MS so it finishes inside Apps Script's 6-minute
// limit; anything left is sent on the next run.
const BATCH_SIZE = 20;
const TIME_BUDGET_MS = 4.5 * 60 * 1000;

const PROP_KEY = 'BSB_API_KEY';
const PROP_CAL = 'BSB_CALENDAR_ID';

// Columns the script adds to each day tab (found by header name, so they can
// be moved). Time is always column A. BSB Fingerprint is hidden.
const ADDED = ['Phone', 'Email', 'BSB Status', 'BSB Repair ID', 'BSB Booking ID',
  'BSB Response', 'BSB Posted At', 'BSB Fingerprint'];
const HIDDEN = ['BSB Fingerprint'];
const TEXT_COLS = ['Phone', 'BSB Repair ID', 'BSB Booking ID', 'BSB Fingerprint'];

const ST = {
  READY: 'READY',
  READY_PH: 'READY (placeholder email)',
  POSTED: 'POSTED',
  CHANGED: 'CHANGED',
  CANCEL: 'TO CANCEL',
  CANCELLED: 'CANCELLED',
  MISSING: 'NEEDS PHONE OR EMAIL',
  PAST: 'PAST',
  BAD_TIME: 'BAD TIME',
  UPDATE_BY_HAND: 'UPDATE IN BSB BY HAND',
  REMOVE_BY_HAND: 'REMOVE IN BSB BY HAND',
};
// Statuses meaning "this row has a live booking in BSB".
const LIVE = [ST.POSTED, ST.CHANGED, ST.CANCEL, ST.UPDATE_BY_HAND, ST.REMOVE_BY_HAND];

// ---- Menu -----------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('BSB')
    .addItem('Prepare day tabs', 'prepareDayTabs')
    .addItem('Set API key', 'setApiKey')
    .addItem('List calendars', 'listCalendars')
    .addItem('Set calendar ID', 'setCalendarId')
    .addSeparator()
    .addItem('Check rows (sends nothing)', 'checkRows')
    .addItem('Send to BSB', 'postBookings')
    .addSeparator()
    .addItem('Mark selected rows fixed by hand', 'markFixedByHand')
    .addToUi();
}

// ---- Setup ----------------------------------------------------------------

function prepareDayTabs() {
  const tabs = dayTabs_(now_());
  tabs.forEach(function (t) { ensureColumns_(t.sheet); });
  SpreadsheetApp.getUi().alert(
    'Prepared ' + tabs.length + ' day tab(s). Times are read in the spreadsheet time zone (' +
    SpreadsheetApp.getActive().getSpreadsheetTimeZone() + '). It must match the shop\'s time zone.');
}

/** Adds any missing ADDED columns to the right of the existing data. */
function ensureColumns_(sh) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const lastRow = Math.max(sh.getLastRow(), 1);
  const all = sh.getRange(1, 1, lastRow, lastCol).getDisplayValues();
  const header = all[0];
  const missing = ADDED.filter(function (h) { return findCol_(header, h) === -1; });
  if (!missing.length) return;
  // Start after the last column that has a header or any non-blank cell.
  let next = lastHeaderCol_(header);
  all.forEach(function (r) {
    for (let i = r.length - 1; i >= next; i--) if (String(r[i]).trim()) { next = i + 1; break; }
  });
  next++;
  const need = next + missing.length - 1;
  if (need > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  missing.forEach(function (h) {
    sh.getRange(1, next, 1, 1).setValue(h).setFontWeight('bold');
    if (TEXT_COLS.indexOf(h) !== -1) sh.getRange(2, next, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    if (HIDDEN.indexOf(h) !== -1) sh.hideColumns(next);
    next++;
  });
}

function setApiKey() { promptProp_(PROP_KEY, 'API key', 'Paste the BSB Open API key for this shop:'); }
function setCalendarId() { promptProp_(PROP_CAL, 'Calendar ID', 'Paste the ID of the BSB calendar to book into (from the BSB Calendars tab):'); }

function promptProp_(prop, title, msg) {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt(title, msg, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
  PropertiesService.getScriptProperties().setProperty(prop, r.getResponseText().trim());
  ui.alert(title + ' saved.');
}

/** GET /calendars -> BSB Calendars tab with Name, Calendar ID, Description. */
function listCalendars() {
  const ui = SpreadsheetApp.getUi();
  const key = PropertiesService.getScriptProperties().getProperty(PROP_KEY);
  if (!key) { ui.alert('Set the API key first.'); return; }
  let code, body;
  try {
    const res = UrlFetchApp.fetch(BASE_URLS[ENV] + '/calendars', {
      method: 'get', headers: { 'X-Booster-API-Key': key }, muteHttpExceptions: true,
    });
    code = res.getResponseCode();
    body = redact_(res.getContentText(), key);
  } catch (e) {
    ui.alert('Could not reach BSB: ' + redact_(e.message, key));
    return;
  }
  // Swagger: { data: { openApiBookingCalendars: [ { id, name, description } ] } }
  const parsed = parseJson_(body);
  const list = parsed && parsed.data && parsed.data.openApiBookingCalendars;
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CALENDARS_SHEET) || ss.insertSheet(CALENDARS_SHEET);
  sh.clearContents();
  let rows;
  if (code >= 200 && code < 300 && Array.isArray(list)) {
    rows = [['Calendar name', 'Calendar ID', 'Description']];
    list.forEach(function (c) { rows.push([c.name || '', c.id || '', c.description || '']); });
    if (rows.length === 1) rows.push(['(BSB returned no calendars)', '', '']);
  } else {
    rows = [['HTTP code', 'BSB response', ''], [code, body.substring(0, 5000), '']];
  }
  sh.getRange(1, 2, rows.length, 1).setNumberFormat('@'); // keep IDs as text
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  ui.alert(Array.isArray(list)
    ? 'Found ' + list.length + ' calendar(s). See the "' + CALENDARS_SHEET + '" tab, then use BSB > Set calendar ID.'
    : 'BSB answered ' + code + '. See the "' + CALENDARS_SHEET + '" tab.');
}

// ---- Check / send ---------------------------------------------------------

function checkRows() { withLock_(function () { run_(false); }); }
function postBookings() { withLock_(function () { run_(true); }); }

function withLock_(fn) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    SpreadsheetApp.getUi().alert('Someone else is running a BSB check or send on this workbook. Try again in a minute.');
    return;
  }
  try { fn(); } finally { lock.releaseLock(); }
}

function run_(doPost) {
  const t0 = clock_();
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const now = now_();
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty(PROP_KEY);
  const calendarId = props.getProperty(PROP_CAL);
  if (doPost && (!key || !calendarId)) { ui.alert('Set the API key and calendar ID first.'); return; }

  const phoneBook = masterPhones_(ss);
  const counts = {
    ready: 0, placeholder: 0, missing: 0, past: 0, bad: 0, already: 0, byHand: 0,
    update: 0, replace: 0, cancel: 0, posted: 0, updated: 0, cancelled: 0, failed: 0, notSent: 0,
  };
  const jobs = { create: [], update: [], replace: [], cancel: [] };
  const bufs = [];
  const warnings = [];
  const idSeen = {};

  const tabs = dayTabs_(now);
  const byDate = {};
  tabs.forEach(function (t) { (byDate[t.ymd] = byDate[t.ymd] || []).push(t.sheet.getName()); });
  Object.keys(byDate).forEach(function (d) {
    if (byDate[d].length > 1) warnings.push('More than one tab for ' + d + ': ' + byDate[d].join(', ') + '. Both are sent.');
  });

  tabs.forEach(function (t) {
    const sh = t.sheet;
    if (sh.getLastRow() < 2) return;
    const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
    if (findCol_(head, 'Name') === -1) return;
    ensureColumns_(sh);
    const buf = tabBuf_(sh);
    bufs.push(buf);
    const c = buf.cols;

    for (let i = 0; i < buf.n; i++) {
      const row = buf.display[i];
      const rowNum = i + 2;
      const where = '"' + sh.getName() + '" row ' + rowNum;
      const rawName = String(row[c.name] || '').trim();
      const status = String(buf.get('BSB Status', i)).trim();
      const live = LIVE.indexOf(status) !== -1;
      const repairId = String(buf.get('BSB Repair ID', i)).trim();
      const bookingId = String(buf.get('BSB Booking ID', i)).trim();
      const storedFp = String(buf.get('BSB Fingerprint', i)).trim();

      // A row copied with its BSB columns would point at someone else's booking.
      if (repairId) {
        if (idSeen[repairId]) {
          warnings.push('Repair ID ' + repairId + ' is on ' + idSeen[repairId].where + ' and ' + where +
            '. Clear the BSB columns on the copy. Both rows were skipped.');
          idSeen[repairId].dup = true;
          continue;
        }
        idSeen[repairId] = { where: where, dup: false, buf: buf, i: i };
      }

      // ---- Name cleared ----
      if (!rawName) {
        if (!live) {
          if (status && status !== ST.CANCELLED) buf.set('BSB Status', i, '');
          continue;
        }
        if (status === ST.REMOVE_BY_HAND) { counts.byHand++; continue; }
        const old = fpStart_(storedFp, tz);
        if (old && old.getTime() < now.getTime()) continue; // past booking: leave it
        if (!bookingId) { buf.set('BSB Status', i, ST.REMOVE_BY_HAND); counts.byHand++; continue; }
        buf.set('BSB Status', i, ST.CANCEL);
        counts.cancel++;
        jobs.cancel.push({ buf: buf, i: i, bookingId: bookingId, repairId: repairId, kind: 'cancel' });
        continue;
      }

      const time = parseTime_(row[0]);
      if (!time) {
        if (live) buf.set('BSB Response', i, 'Time in column A is not readable: "' + row[0] + '"');
        else buf.set('BSB Status', i, ST.BAD_TIME);
        counts.bad++;
        continue;
      }
      const hhmm = pad_(time.h) + ':' + pad_(time.m);
      const start = Utilities.parseDate(t.ymd + ' ' + hhmm, tz, 'yyyy-MM-dd HH:mm');
      const end = new Date(start.getTime() + SLOT_MINUTES * 60000);
      const fp = fingerprint_(rawName, t.ymd, hhmm);
      const notes = c.notes === -1 ? '' : String(row[c.notes] || '').trim();
      const desc = [
        DESCRIPTION_PREFIX,
        c.veh === -1 ? '' : String(row[c.veh] || '').trim(),
        c.ins === -1 ? '' : String(row[c.ins] || '').trim(),
        notes,
      ].filter(function (s) { return s; }).join(' | ');

      let kind = 'create';
      if (live) {
        if (!storedFp) {
          // Posted by an earlier version of this script: take the row as it is now.
          buf.set('BSB Fingerprint', i, fp);
          counts.already++;
          continue;
        }
        if (storedFp === fp) {
          if (status !== ST.POSTED) buf.set('BSB Status', i, ST.POSTED); // change was undone
          counts.already++;
          continue;
        }
        if (status === ST.UPDATE_BY_HAND) { counts.byHand++; continue; }
        if (start.getTime() < now.getTime()) { counts.past++; continue; }
        if (!bookingId) { buf.set('BSB Status', i, ST.UPDATE_BY_HAND); counts.byHand++; continue; }
        buf.set('BSB Status', i, ST.CHANGED);
        if (fpName_(storedFp) === nameKey_(rawName)) {
          counts.update++;
          jobs.update.push({
            buf: buf, i: i, bookingId: bookingId, repairId: repairId, fp: fp, kind: 'update',
            body: { startTime: start.toISOString(), endTime: end.toISOString(), description: desc },
          });
          continue;
        }
        kind = 'replace'; // different person in this booking: cancel it, post a new one
      } else if (start.getTime() < now.getTime()) {
        buf.set('BSB Status', i, ST.PAST); counts.past++; continue;
      }

      // ---- Contact info (new bookings and replacements) ----
      const phone = extractPhone_(buf.get('Phone', i)) || extractPhone_(rawName) ||
        extractPhone_(notes) || phoneBook[nameKey_(rawName)] || '';
      let email = String(buf.get('Email', i) || '').trim();
      if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) email = '';
      const placeholder = !phone && !email && !!PLACEHOLDER_EMAIL_DOMAIN;
      if (!phone && !email && !placeholder) {
        if (kind === 'replace') buf.set('BSB Response', i, 'New name needs a phone or email before the booking can be replaced.');
        else buf.set('BSB Status', i, ST.MISSING);
        counts.missing++;
        continue;
      }
      if (phone && !String(buf.get('Phone', i)).trim()) buf.set('Phone', i, phone);

      const job = {
        buf: buf, i: i, fp: fp, kind: kind, bookingId: bookingId, repairId: repairId,
        phone: phone, email: email, placeholder: placeholder, name: rawName,
        bookingInfo: { calendarId: calendarId, startTime: start.toISOString(), endTime: end.toISOString(), description: desc },
      };
      if (kind === 'replace') { counts.replace++; jobs.replace.push(job); continue; }
      counts.ready++;
      if (placeholder) counts.placeholder++;
      if (!doPost) { buf.set('BSB Status', i, placeholder ? ST.READY_PH : ST.READY); continue; }
      jobs.create.push(job);
    }
  });

  // Drop jobs whose repair ID turned out to be duplicated later in the scan.
  Object.keys(jobs).forEach(function (k) {
    jobs[k] = jobs[k].filter(function (j) { return !(j.repairId && idSeen[j.repairId] && idSeen[j.repairId].dup); });
  });
  bufs.forEach(function (b) { b.flush(); });

  const summary = function () {
    const lines = [
      'New bookings ready: ' + counts.ready + ' (' + counts.placeholder + ' with a placeholder email)',
      'Changed time or date: ' + counts.update,
      'Different name in a booked slot (cancel + new): ' + counts.replace,
      'Removed from the sheet (cancel): ' + counts.cancel,
      'Needs phone or email: ' + counts.missing,
      'Fix in BSB by hand: ' + counts.byHand,
      'Already in BSB, unchanged: ' + counts.already,
      'In the past: ' + counts.past,
      'Bad time: ' + counts.bad,
    ];
    return lines.join('\n') + (warnings.length ? '\n\nWARNINGS\n' + warnings.join('\n') : '');
  };

  if (!doPost) { ui.alert('Check complete (nothing sent).\n\n' + summary()); return; }
  const total = jobs.create.length + jobs.update.length + jobs.replace.length + jobs.cancel.length;
  if (!total) { ui.alert('Nothing to send.\n\n' + summary()); return; }
  const ok = ui.alert('Send ' + total + ' change(s) to BSB ' + ENV + '?\n\n' +
    jobs.create.length + ' new booking(s)\n' + jobs.update.length + ' time change(s)\n' +
    jobs.replace.length + ' replacement(s)\n' + jobs.cancel.length + ' cancellation(s)\n\n' + summary(),
    ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;

  const api = apiClient_(key, t0, bufs);
  const stamp = function (j) { j.buf.set('BSB Posted At', j.i, now_()); };
  const fail = function (j, r) {
    j.buf.set('BSB Response', j.i, r.code ? 'ERROR ' + r.code + ': ' + r.body : 'ERROR: ' + r.body);
    counts.failed++;
  };

  // 1. Cancellations, and the cancel half of each replacement.
  const toCreate = jobs.create.slice();
  api.run(jobs.cancel.concat(jobs.replace), function (j) {
    return { method: 'post', path: '/bookings/' + encodeURIComponent(j.bookingId), body: { cancelNote: CANCEL_NOTE } };
  }, function (j, r) {
    if (!r.ok) { fail(j, r); return; }
    j.buf.set('BSB Status', j.i, ST.CANCELLED);
    j.buf.set('BSB Response', j.i, 'Cancelled booking ' + j.bookingId + ' (repair ' + j.repairId + '). ' + r.body);
    j.buf.set('BSB Repair ID', j.i, '');
    j.buf.set('BSB Booking ID', j.i, '');
    j.buf.set('BSB Fingerprint', j.i, '');
    stamp(j);
    if (j.kind === 'replace') { j.repairId = ''; toCreate.push(j); } else counts.cancelled++;
  });

  // 2. Time/date changes: GET for updatedAt, then PUT.
  const toPut = [];
  api.run(jobs.update, function (j) {
    return { method: 'get', path: '/bookings/' + encodeURIComponent(j.bookingId) };
  }, function (j, r) {
    if (!r.ok) { fail(j, r); return; }
    j.updatedAt = deepFind_(parseJson_(r.body), 'updatedAt');
    toPut.push(j);
  });
  api.run(toPut, function (j) {
    const body = Object.assign({}, j.body);
    if (j.updatedAt) body.updatedAt = String(j.updatedAt);
    if (BOOKING_OVERRIDE) body.isOverride = true;
    return { method: 'put', path: '/bookings/' + encodeURIComponent(j.bookingId), body: body };
  }, function (j, r) {
    if (!r.ok) { fail(j, r); return; }
    j.buf.set('BSB Status', j.i, ST.POSTED);
    j.buf.set('BSB Fingerprint', j.i, j.fp);
    j.buf.set('BSB Response', j.i, r.body);
    stamp(j);
    counts.updated++;
  });

  // 3. New bookings, and the new half of each replacement. Repair IDs are
  // written to the sheet before sending, so a rerun reuses the same ID.
  toCreate.forEach(function (j) {
    if (!j.repairId) { j.repairId = Utilities.getUuid(); j.buf.set('BSB Repair ID', j.i, j.repairId); }
  });
  api.run(toCreate, function (j) {
    const email = j.placeholder ? 'hail-' + j.repairId + '@' + PLACEHOLDER_EMAIL_DOMAIN : j.email;
    const person = splitName_(j.name);
    const repairInfo = { id: j.repairId };
    if (SEND_DOCUMENT_ID) repairInfo.documentId = j.repairId;
    const bookingInfo = Object.assign({}, j.bookingInfo);
    if (BOOKING_OVERRIDE) bookingInfo.isOverride = true;
    return {
      method: 'post', path: '/bookings',
      body: {
        customerInfo: {
          firstName: person.first, lastName: person.last,
          // The Swagger marks both arrays required, the docs say either one:
          // always send both, empty when unknown.
          phoneNums: j.phone ? [{ phoneNum: j.phone, phoneNumExtension: '', type: 'CP' }] : [],
          emails: email ? [{ email: email, type: 'EM' }] : [],
        },
        repairInfo: repairInfo,
        bookingInfo: bookingInfo,
      },
    };
  }, function (j, r) {
    if (!r.ok) {
      j.buf.set('BSB Status', j.i, r.code ? 'ERROR ' + r.code : 'ERROR');
      j.buf.set('BSB Response', j.i, r.body);
      stamp(j);
      counts.failed++;
      return;
    }
    const bid = deepFind_(parseJson_(r.body), 'bookingId');
    j.buf.set('BSB Status', j.i, ST.POSTED);
    j.buf.set('BSB Booking ID', j.i, bid ? String(bid) : '');
    j.buf.set('BSB Fingerprint', j.i, j.fp);
    j.buf.set('BSB Response', j.i, r.body);
    stamp(j);
    counts.posted++;
  });
  counts.notSent = api.skipped;
  bufs.forEach(function (b) { b.flush(); });

  ui.alert('Done.\nNew bookings: ' + counts.posted + '\nTime changes: ' + counts.updated +
    '\nCancelled: ' + counts.cancelled + '\nErrors: ' + counts.failed +
    (counts.notSent ? '\n\nNot sent (ran out of time): ' + counts.notSent + '. Run Send to BSB again.' : '') +
    (counts.failed ? '\n\nSee the BSB Response column on rows with errors.' : ''));
}

/**
 * Sends requests in parallel batches. run(jobs, build, done): build(job) ->
 * {method, path, body}; done(job, {ok, code, body}). Flushes the sheet before
 * each batch (so repair IDs are saved before they are sent) and stops starting
 * batches once the time budget is spent.
 */
function apiClient_(key, t0, bufs) {
  const self = { skipped: 0 };
  self.run = function (jobs, build, done) {
    for (let s = 0; s < jobs.length; s += BATCH_SIZE) {
      if (clock_() - t0 > TIME_BUDGET_MS) { self.skipped += jobs.length - s; return; }
      bufs.forEach(function (b) { b.flush(); });
      const chunk = jobs.slice(s, s + BATCH_SIZE);
      const reqs = chunk.map(function (j) {
        const b = build(j);
        const r = {
          url: BASE_URLS[ENV] + b.path, method: b.method,
          headers: { 'X-Booster-API-Key': key }, muteHttpExceptions: true,
        };
        if (b.body) { r.contentType = 'application/json'; r.payload = JSON.stringify(b.body); }
        return r;
      });
      let results;
      try {
        results = UrlFetchApp.fetchAll(reqs).map(asResult_);
      } catch (e) {
        // One bad request fails the whole batch: retry one by one to find it.
        results = reqs.map(function (r) {
          try { return asResult_(UrlFetchApp.fetch(r.url, r)); }
          catch (e2) { return { ok: false, code: 0, body: e2.message }; }
        });
      }
      chunk.forEach(function (j, k) {
        const r = results[k];
        r.body = redact_(String(r.body), key).substring(0, 5000);
        done(j, r);
      });
    }
  };
  return self;
}

function asResult_(res) {
  const code = res.getResponseCode();
  return { ok: code >= 200 && code < 300, code: code, body: res.getContentText() };
}

/** Menu: after fixing a booking in BSB by hand, clear the flag on selected rows. */
function markFixedByHand() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const tab = dayTabs_(now_()).filter(function (t) { return t.sheet.getName() === sh.getName(); })[0];
  if (!tab) { ui.alert('Select rows on a day tab first.'); return; }
  const range = sh.getActiveRange();
  const buf = tabBuf_(sh);
  let n = 0;
  for (let r = range.getRow(); r < range.getRow() + range.getNumRows(); r++) {
    const i = r - 2;
    if (i < 0 || i >= buf.n) continue;
    const status = String(buf.get('BSB Status', i)).trim();
    if (status === ST.UPDATE_BY_HAND) {
      const time = parseTime_(buf.display[i][0]);
      const name = String(buf.display[i][buf.cols.name] || '').trim();
      if (!time || !name) continue;
      buf.set('BSB Fingerprint', i, fingerprint_(name, tab.ymd, pad_(time.h) + ':' + pad_(time.m)));
      buf.set('BSB Status', i, ST.POSTED);
      buf.set('BSB Response', i, 'Marked as updated in BSB by hand.');
      n++;
    } else if (status === ST.REMOVE_BY_HAND) {
      buf.set('BSB Status', i, ST.CANCELLED);
      buf.set('BSB Response', i, 'Marked as removed in BSB by hand (was repair ' + buf.get('BSB Repair ID', i) + ').');
      buf.set('BSB Repair ID', i, '');
      buf.set('BSB Booking ID', i, '');
      buf.set('BSB Fingerprint', i, '');
      n++;
    }
  }
  buf.flush();
  ui.alert(n ? 'Cleared ' + n + ' row(s).' : 'No selected row says "' + ST.UPDATE_BY_HAND + '" or "' + ST.REMOVE_BY_HAND + '".');
}

// ---- Helpers --------------------------------------------------------------

function now_() { return new Date(); }
function clock_() { return Date.now(); }

/**
 * One read of a day tab, edits kept in memory, one write per changed column.
 * display: display values of the whole tab (rows 2..last). get/set work on the
 * ADDED columns by header name with raw values.
 */
function tabBuf_(sh) {
  const lastRow = sh.getLastRow();
  const lastCol = sh.getLastColumn();
  const n = Math.max(lastRow - 1, 0);
  const header = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const display = n ? sh.getRange(2, 1, n, lastCol).getDisplayValues() : [];
  const raw = n ? sh.getRange(2, 1, n, lastCol).getValues() : [];
  const cols = {
    name: findCol_(header, 'Name'), ins: findColStarts_(header, 'Insurance'),
    veh: findCol_(header, 'Vehicle'), notes: findCol_(header, 'Notes'),
  };
  const added = {};
  ADDED.forEach(function (h) { added[h] = findCol_(header, h); });
  const dirty = {};
  return {
    sheet: sh, n: n, cols: cols, display: display,
    get: function (h, i) { const c = added[h]; return c === -1 || c === undefined ? '' : raw[i][c]; },
    set: function (h, i, v) {
      const c = added[h];
      if (c === -1 || c === undefined) return;
      if (raw[i][c] === v) return;
      raw[i][c] = v;
      const d = dirty[c] || (dirty[c] = { lo: i, hi: i });
      d.lo = Math.min(d.lo, i); d.hi = Math.max(d.hi, i);
    },
    flush: function () {
      Object.keys(dirty).forEach(function (k) {
        const c = Number(k), d = dirty[k];
        const vals = [];
        for (let i = d.lo; i <= d.hi; i++) vals.push([raw[i][c]]);
        sh.getRange(d.lo + 2, c + 1, vals.length, 1).setValues(vals);
        delete dirty[k];
      });
    },
  };
}

/** Day tabs: name contains M-D (e.g. "Tues 12-8"). Year = closest to today. */
function dayTabs_(now) {
  const out = [];
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    const ymd = tabDate_(sh.getName(), now);
    if (ymd) out.push({ sheet: sh, ymd: ymd });
  });
  return out;
}

/** "Thurs  12-10 " -> "2026-12-10" (year closest to now), or null. */
function tabDate_(name, now) {
  const m = String(name).match(/(?:^|[^\d])(\d{1,2})\s*[-\/]\s*(\d{1,2})(?!\d)/);
  if (!m) return null;
  const mo = Number(m[1]), d = Number(m[2]);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
  let best = null;
  [-1, 0, 1].forEach(function (off) {
    const y = now.getFullYear() + off;
    const dt = new Date(y, mo - 1, d);
    if (dt.getMonth() !== mo - 1) return; // e.g. 2-30
    const dist = Math.abs(dt.getTime() - now.getTime());
    if (!best || dist < best.dist) best = { y: y, dist: dist };
  });
  return best ? best.y + '-' + pad_(mo) + '-' + pad_(d) : null;
}

/**
 * Phones written into the Customer Name column of the master tab. A name that
 * appears with two different phones is left out rather than guessed.
 */
function masterPhones_(ss) {
  const book = {};
  const clash = {};
  ss.getSheets().forEach(function (sh) {
    if (sh.getLastRow() < 2) return;
    const head = String(sh.getRange(1, 1, 1, 1).getDisplayValues()[0][0]).trim().toLowerCase();
    if (head !== 'customer name') return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().forEach(function (r) {
      const p = extractPhone_(r[0]);
      if (!p) return;
      const k = nameKey_(r[0]);
      if (book[k] && book[k] !== p) clash[k] = true;
      book[k] = p;
    });
  });
  Object.keys(clash).forEach(function (k) { delete book[k]; });
  return book;
}

/** name key | date | time, e.g. "carter sam|2026-12-08|08:30". */
function fingerprint_(name, ymd, hhmm) { return nameKey_(name) + '|' + ymd + '|' + hhmm; }
function fpName_(fp) { return String(fp).split('|')[0]; }
function fpStart_(fp, tz) {
  const p = String(fp).split('|');
  if (p.length !== 3 || !p[1] || !p[2]) return null;
  return Utilities.parseDate(p[1] + ' ' + p[2], tz, 'yyyy-MM-dd HH:mm');
}

function parseJson_(s) { try { return JSON.parse(s); } catch (e) { return null; } }

/** First value of `key` anywhere in obj (breadth-first, a few levels deep). */
function deepFind_(obj, key) {
  let level = [obj];
  for (let depth = 0; depth < 5 && level.length; depth++) {
    const next = [];
    for (let i = 0; i < level.length; i++) {
      const o = level[i];
      if (!o || typeof o !== 'object') continue;
      if (!Array.isArray(o) && o[key] !== undefined && o[key] !== null && o[key] !== '') return o[key];
      Object.keys(o).forEach(function (k) { if (o[k] && typeof o[k] === 'object') next.push(o[k]); });
    }
    level = next;
  }
  return null;
}

function redact_(s, key) {
  s = String(s === undefined || s === null ? '' : s);
  return key ? s.split(key).join('[API key removed]') : s;
}

function norm_(s) { return String(s || '').trim().toLowerCase(); }
function findCol_(header, name) {
  for (let i = 0; i < header.length; i++) if (norm_(header[i]) === norm_(name)) return i;
  return -1;
}
function findColStarts_(header, prefix) {
  for (let i = 0; i < header.length; i++) if (norm_(header[i]).indexOf(norm_(prefix)) === 0) return i;
  return -1;
}
function lastHeaderCol_(header) {
  let last = 0;
  for (let i = 0; i < header.length; i++) if (String(header[i]).trim()) last = i + 1;
  return last;
}
function pad_(n) { return (n < 10 ? '0' : '') + n; }

/** "8:00 am", "1:30 PM", "8:00:00 AM", "8am", "13:30" -> {h, m} in 24h. */
function parseTime_(v) {
  const s = String(v || '').trim();
  let m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?\s*(?:([ap])\.?\s*m?\.?)?$/i);
  if (!m) {
    m = s.match(/^(\d{1,2})\s*([ap])\.?\s*m?\.?$/i);
    if (m) m = [m[0], m[1], '00', m[2]];
  }
  if (!m) return null;
  let h = Number(m[1]);
  const min = Number(m[2]);
  if (m[3]) {
    if (h < 1 || h > 12) return null;
    const pm = m[3].toLowerCase() === 'p';
    if (h === 12) h = pm ? 12 : 0; else if (pm) h += 12;
  }
  if (h > 23 || min > 59) return null;
  return { h: h, m: min };
}

// US/NANP number not glued to other letters or digits, so claim numbers like
// "PA0012345678-01" or "1006-98-2692.1" do not match. Area code and exchange
// start with 2-9.
const PHONE_RE = /(?<![A-Za-z0-9])(?:\+?1[\s.-]?)?\(?([2-9]\d{2})\)?[\s.-]?([2-9]\d{2})[\s.-]?(\d{4})(?![A-Za-z0-9])/;

/** First US phone in the text as E.164 (+1XXXXXXXXXX), or ''. */
function extractPhone_(v) {
  const m = String(v === undefined || v === null ? '' : v).match(PHONE_RE);
  return m ? '+1' + m[1] + m[2] + m[3] : '';
}

function cleanName_(v) {
  return String(v || '').replace(new RegExp(PHONE_RE.source, 'g'), ' ')
    .replace(/#/g, ' ').replace(/\s+/g, ' ').trim();
}

/** Order-insensitive key so "CARTER, SAM" matches "Sam Carter". */
function nameKey_(v) {
  return cleanName_(v).toLowerCase().replace(/[^a-z\s]/g, ' ').split(/\s+/)
    .filter(function (t) { return t; }).sort().join(' ');
}

/** "LAST, FIRST" or "First Last" -> {first, last}. */
function splitName_(v) {
  const s = cleanName_(v);
  if (s.indexOf(',') !== -1) {
    const parts = s.split(',');
    return { first: parts.slice(1).join(' ').trim(), last: parts[0].trim() };
  }
  const t = s.split(' ');
  return { first: t[0], last: t.slice(1).join(' ') };
}
