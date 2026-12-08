/**
 * BodyShop Booster: post hail-estimate bookings from the Hi-Tech Hail Schedule
 * workbook (one tab per calendar day) to a BSB calendar, and keep them in step
 * when the sheet changes.
 *
 * Reads every day tab (tab name contains a date like "Tues 12-8"). Each row
 * with a Name becomes one booking at that row's time slot.
 *
 * What counts as a change (anyone may edit the sheet):
 *   new name in a slot            -> new booking
 *   row moved / time or tab edited -> booking moved
 *   vehicle, insurance, notes      -> booking description updated
 *   phone or email                 -> customer's contact updated
 *   different name in a slot       -> old booking cancelled, new one made
 *   name cleared, or NOTES/Name says cancel(led), resched(uled) or no show
 *                                  -> booking cancelled
 *   row or whole tab deleted       -> booking cancelled (found via the hidden
 *                                     "BSB Registry" tab)
 *
 * BSB Open API (Swagger: /open-api/swagger.json, read 2026-12-08):
 *   GET  /v1/calendars               list the site's booking calendars
 *   POST /v1/bookings                create/update a repair record plus a booking
 *   GET  /v1/bookings/{bookingId}    read a booking (gives updatedAt)
 *   PUT  /v1/bookings/{bookingId}    change start/end/description (needs updatedAt)
 *   POST /v1/bookings/{bookingId}    cancel a booking (body: cancelNote)
 *   POST /v0.1/repair                update the repair record's customer contact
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
 * 7. Optional: BSB > Turn on automatic sync   does step 6 every 10 minutes
 *                                without a dialog (large cancellations wait).
 */

// ---- Config ---------------------------------------------------------------

// 'STAGING' or 'PROD' (US), 'STAGING_CA' or 'PROD_CA' (Canada). BSB keys only
// work in the environment AND region of the BSB account that created them
// (a Canadian account's key gets 401 from the US address, and the reverse).
const ENV = 'STAGING';

const BASE_URLS = {
  STAGING: 'https://stg.us-east-1.api.bodyshopbooster.com/open-api/v1',
  PROD: 'https://us-east-1.api.bodyshopbooster.com/open-api/v1',
  STAGING_CA: 'https://stg.ca-central-1.api.bodyshopbooster.com/open-api/v1',
  PROD_CA: 'https://ca-central-1.api.bodyshopbooster.com/open-api/v1',
};

const SLOT_MINUTES = 30;                  // length of each booking
const DESCRIPTION_PREFIX = 'Hail estimate';
const CALENDARS_SHEET = 'BSB Calendars';
const SLOTS_SHEET = 'BSB Slots'; // slot pattern of a managed calendar (BSB > Load calendar slots)
const CANCEL_NOTE = 'Removed from the hail schedule sheet';
const LOG_SHEET = 'BSB Sync Log';          // what each run did (visible)
const LOG_KEEP = 1000;                     // log rows kept
const REGISTRY_SHEET = 'BSB Registry';     // every booking sent (hidden)

// A row whose NOTES or Name contains one of these words is treated as
// cancelled: its booking is cancelled, or it is never sent.
const CANCEL_WORDS = /\b(cancel(?:l?ed|s|ling)?|resched(?:uled?)?|no[ -]?show)\b/i;

// Automatic sync (BSB > Turn on automatic sync). AUTO_SYNC_MINUTES must be 1,
// 5, 10, 15 or 30. An automatic run never cancels more than AUTO_MAX_CANCELS
// bookings: above that (e.g. a tab was deleted) all its cancellations wait for
// someone to confirm them with BSB > Send to BSB.
const AUTO_SYNC_MINUTES = 10;
const AUTO_MAX_CANCELS = 5;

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
  NO_SLOT: 'NO BSB SLOT AT THIS TIME',
  UPDATE_BY_HAND: 'UPDATE IN BSB BY HAND',
  REMOVE_BY_HAND: 'REMOVE IN BSB BY HAND',
  SKIPPED: 'NOT SENT (cancel/reschedule note)',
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
    .addItem('Load calendar slots', 'loadCalendarSlots')
    .addSeparator()
    .addItem('Check rows (sends nothing)', 'checkRows')
    .addItem('Send to BSB', 'postBookings')
    .addSeparator()
    .addItem('Turn on automatic sync', 'turnOnAutoSync')
    .addItem('Turn off automatic sync', 'turnOffAutoSync')
    .addSeparator()
    .addItem('Mark selected rows fixed by hand', 'markFixedByHand')
    .addToUi();
}

// ---- Calendar slots (managed calendars) -----------------------------------
// A BSB calendar with a slot pattern ("managed") only takes bookings that name
// one of its slots (calendarPatternItemId). The Open API has no documented way
// to read the pattern, so a person pastes the pattern the BSB web app loads
// (GET .../v1/calendars/{id}/calendarPatterns, browser Network tab) and the
// script keeps weekday + local start time -> slot ID in the "BSB Slots" tab.

const DAY_NAMES = ['SUNDAY', 'MONDAY', 'TUESDAY', 'WEDNESDAY', 'THURSDAY', 'FRIDAY', 'SATURDAY'];

function loadCalendarSlots() {
  const html = HtmlService.createHtmlOutput(
    '<div style="font:13px Arial,sans-serif">' +
    '<p>In BSB, open the calendar with the browser\'s Network tab showing (F12), find the ' +
    '<b>calendarPatterns</b> request, and paste its <b>Response</b> here. Not the Headers.</p>' +
    '<textarea id="t" style="width:100%;height:300px;font:11px monospace"></textarea>' +
    '<p><button id="b" onclick="go()">Save slots</button> <span id="m"></span></p></div>' +
    '<script>function go(){var b=document.getElementById("b"),m=document.getElementById("m");' +
    'b.disabled=true;m.textContent="Saving...";google.script.run' +
    '.withSuccessHandler(function(r){m.textContent=r;b.disabled=false;})' +
    '.withFailureHandler(function(e){m.textContent=e.message;b.disabled=false;})' +
    '.saveCalendarSlots(document.getElementById("t").value);}</script>')
    .setWidth(620).setHeight(440);
  SpreadsheetApp.getUi().showModalDialog(html, 'Load calendar slots');
}

/** Called from the dialog. Returns a message for the person. */
function saveCalendarSlots(text) {
  const parsed = parseJson_(String(text || '').trim());
  const days = parsed && deepFind_(parsed, 'bodyShopCalendarPatternDay');
  if (!Array.isArray(days)) throw new Error('That is not a calendarPatterns response (no bodyShopCalendarPatternDay found).');
  const pattern = deepFind_(parsed, 'currentCalendarPattern') || parsed;
  const ss = SpreadsheetApp.getActive();
  const tz = String(pattern.siteTimeZone || ss.getSpreadsheetTimeZone());
  const calId = String(pattern.calendarId || deepFind_(parsed, 'calendarId') || '');
  const rows = [['Day', 'Start', 'End', 'Slot ID', 'Calendar ID', 'Loaded']];
  const loaded = new Date();
  days.forEach(function (d) {
    (d.patternItems || []).forEach(function (it) {
      if (!it || !it._id || !it.StartTime) return;
      const st = new Date(it.StartTime), en = new Date(it.EndTime || it.StartTime);
      rows.push([String(d.dateType || '').toUpperCase(), Utilities.formatDate(st, tz, 'HH:mm'),
        Utilities.formatDate(en, tz, 'HH:mm'), String(it._id), calId, loaded]);
    });
  });
  if (rows.length === 1) throw new Error('The pattern has no slots.');
  const sh = ss.getSheetByName(SLOTS_SHEET) || ss.insertSheet(SLOTS_SHEET);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 5).setNumberFormat('@');
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  const cur = PropertiesService.getScriptProperties().getProperty(PROP_CAL);
  return 'Saved ' + (rows.length - 1) + ' slots.' + (cur && calId && cur !== calId
    ? ' Note: these are for calendar ' + calId + ', but the calendar ID set is ' + cur + '. Slots are only used for their own calendar.'
    : '');
}

/** weekday|HH:mm -> { id, end } for this calendar, or null if it has no loaded slots. */
function slotMap_(ss, calendarId) {
  const sh = ss.getSheetByName(SLOTS_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  const map = {};
  let any = false;
  v.forEach(function (r) {
    if (String(r[4]).trim() && String(r[4]).trim() !== calendarId) return;
    const t = parseTime_(r[1]);
    if (!t || !String(r[3]).trim()) return;
    const e = parseTime_(r[2]);
    map[String(r[0]).trim().toUpperCase() + '|' + pad_(t.h) + ':' + pad_(t.m)] =
      { id: String(r[3]).trim(), day: String(r[0]).trim().toUpperCase(), end: e ? pad_(e.h) + ':' + pad_(e.m) : '' };
    any = true;
  });
  return any ? map : null;
}

function weekday_(ymd) {
  const p = ymd.split('-');
  return DAY_NAMES[new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay()];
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
    rows = [['HTTP code', 'BSB response', 'Address used (ENV = ' + ENV + ')'],
            [code, body.substring(0, 5000), BASE_URLS[ENV] + '/calendars']];
    if (code === 401) rows.push(['', 'BSB did not accept the API key. The key must come from the same BSB ' +
      'environment (staging or production) and region (US or Canada) as ENV at the top of the script.', '']);
  }
  sh.getRange(1, 2, rows.length, 1).setNumberFormat('@'); // keep IDs as text
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  ui.alert(Array.isArray(list)
    ? 'Found ' + list.length + ' calendar(s). See the "' + CALENDARS_SHEET + '" tab, then use BSB > Set calendar ID.'
    : 'BSB answered ' + code + '. See the "' + CALENDARS_SHEET + '" tab.');
}

// ---- Check / send ---------------------------------------------------------

function checkRows() { withLock_(function () { run_('check'); }); }
function postBookings() { withLock_(function () { run_('send'); }); }

function withLock_(fn) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    SpreadsheetApp.getUi().alert('Someone else is running a BSB check or send on this workbook (or the automatic sync is running). Try again in a minute.');
    return;
  }
  try { fn(); } finally { lock.releaseLock(); }
}

// ---- Automatic sync ---------------------------------------------------------

/**
 * Time-driven trigger target. Sends new bookings, changes and cancellations
 * without a dialog. More than AUTO_MAX_CANCELS cancellations in one run are
 * held for a person to confirm with "Send to BSB". Results go to the log tab.
 */
function autoSync() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return; // someone is sending by hand; try next time
  try {
    run_('auto');
  } catch (e) {
    const key = PropertiesService.getScriptProperties().getProperty(PROP_KEY);
    writeLog_([], 'Automatic sync FAILED at ' + now_().toISOString() + ': ' + redact_(e.message, key), '');
  } finally {
    lock.releaseLock();
  }
}

function turnOnAutoSync() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty(PROP_KEY) || !props.getProperty(PROP_CAL)) { ui.alert('Set the API key and calendar ID first.'); return; }
  const ok = ui.alert('Turn on automatic sync?',
    'Every ' + AUTO_SYNC_MINUTES + ' minutes the script will send new appointments, changes and cancellations from ' +
    'the day tabs to BSB ' + ENV + ' without asking first.\n\n' +
    'If more than ' + AUTO_MAX_CANCELS + ' bookings would be cancelled in one go (for example a tab was deleted), ' +
    'those cancellations wait until someone confirms them with BSB > Send to BSB.\n\n' +
    'Each run is recorded on the "' + LOG_SHEET + '" tab. It runs under your Google account.',
    ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;
  deleteAutoTriggers_();
  ScriptApp.newTrigger('autoSync').timeBased().everyMinutes(AUTO_SYNC_MINUTES).create();
  ui.alert('Automatic sync is on. It runs every ' + AUTO_SYNC_MINUTES + ' minutes.');
}

function turnOffAutoSync() {
  const n = deleteAutoTriggers_();
  SpreadsheetApp.getUi().alert(n ? 'Automatic sync is off.' : 'Automatic sync was not on.');
}

function deleteAutoTriggers_() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoSync') { ScriptApp.deleteTrigger(t); n++; }
  });
  return n;
}

// ---- The run ---------------------------------------------------------------

/**
 * mode: 'check' (mark rows, send nothing), 'send' (confirm in a dialog, then
 * send) or 'auto' (no dialog; large cancellations held).
 */
function run_(mode) {
  const auto = mode === 'auto';
  const doPost = mode !== 'check';
  const t0 = clock_();
  const ui = auto ? null : SpreadsheetApp.getUi();
  const say = function (msg) { if (ui) ui.alert(msg); };
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const now = now_();
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty(PROP_KEY);
  const calendarId = props.getProperty(PROP_CAL);
  if (doPost && (!key || !calendarId)) {
    if (auto) writeLog_([], 'Automatic sync skipped at ' + now.toISOString() + ': set the API key and calendar ID first.', '');
    else say('Set the API key and calendar ID first.');
    return;
  }

  const phoneBook = masterPhones_(ss);
  const slots = calendarId ? slotMap_(ss, calendarId) : null;
  const counts = {
    noSlot: 0, ready: 0, placeholder: 0, missing: 0, past: 0, bad: 0, already: 0, byHand: 0, skippedNote: 0,
    update: 0, contact: 0, replace: 0, cancel: 0, orphan: 0,
    posted: 0, updated: 0, contactUpdated: 0, cancelled: 0, failed: 0, notSent: 0, held: 0,
  };
  const jobs = { create: [], update: [], contact: [], replace: [], cancel: [], orphan: [] };
  const bufs = [];
  const warnings = [];
  const idSeen = {};
  const log = [];
  const logRow = function (action, tab, row, name, bookingId, result) {
    log.push([now_(), auto ? 'auto' : 'manual', action, tab, row, name, bookingId || '', String(result || '').substring(0, 500)]);
  };
  const reg = registry_(ss, doPost);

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
      const tabName = sh.getName();
      const where = '"' + tabName + '" row ' + rowNum;
      const rawName = String(row[c.name] || '').trim();
      const status = String(buf.get('BSB Status', i)).trim();
      const live = LIVE.indexOf(status) !== -1;
      const repairId = String(buf.get('BSB Repair ID', i)).trim();
      const bookingId = String(buf.get('BSB Booking ID', i)).trim();
      const storedFp = String(buf.get('BSB Fingerprint', i)).trim();
      const notes = c.notes === -1 ? '' : String(row[c.notes] || '').trim();

      // A row copied with its BSB columns would point at someone else's booking.
      if (repairId) {
        if (idSeen[repairId]) {
          warnings.push('Repair ID ' + repairId + ' is on ' + idSeen[repairId].where + ' and ' + where +
            '. Clear the BSB columns on the copy. Both rows were skipped.');
          idSeen[repairId].dup = true;
          continue;
        }
        idSeen[repairId] = { where: where, dup: false };
      }
      if (live && repairId) reg.adopt(repairId, bookingId, tabName, rawName, fpStart_(storedFp, tz));

      // ---- Name cleared, or a cancel/reschedule note ----
      const cancelNote = !!rawName && (CANCEL_WORDS.test(notes) || CANCEL_WORDS.test(rawName));
      if (!rawName || cancelNote) {
        if (!live) {
          if (!rawName) { if (status && status !== ST.CANCELLED) buf.set('BSB Status', i, ''); }
          else if (status !== ST.CANCELLED && status !== ST.SKIPPED) { buf.set('BSB Status', i, ST.SKIPPED); counts.skippedNote++; }
          continue;
        }
        if (status === ST.REMOVE_BY_HAND) { counts.byHand++; continue; }
        const old = fpStart_(storedFp, tz);
        if (old && old.getTime() < now.getTime()) continue; // past booking: leave it
        if (!bookingId) { buf.set('BSB Status', i, ST.REMOVE_BY_HAND); counts.byHand++; continue; }
        buf.set('BSB Status', i, ST.CANCEL);
        counts.cancel++;
        jobs.cancel.push({
          buf: buf, i: i, bookingId: bookingId, repairId: repairId, kind: 'cancel', tab: tabName, row: rowNum,
          name: rawName || nameFromFp_(storedFp), why: cancelNote ? 'cancel/reschedule note' : 'name cleared',
        });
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
      // Managed calendar: the booking must name the slot at this weekday and time.
      const slot = slots ? slots[weekday_(t.ymd) + '|' + hhmm] || null : null;
      const end = slot && slot.end && slot.end > hhmm
        ? Utilities.parseDate(t.ymd + ' ' + slot.end, tz, 'yyyy-MM-dd HH:mm')
        : new Date(start.getTime() + SLOT_MINUTES * 60000);
      const noSlotMsg = 'No slot in the BSB calendar on ' + weekday_(t.ymd).toLowerCase() + 's at ' + hhmm +
        '. Add it to the calendar pattern in BSB, then BSB > Load calendar slots again.';
      const desc = [
        DESCRIPTION_PREFIX,
        c.veh === -1 ? '' : String(row[c.veh] || '').trim(),
        c.ins === -1 ? '' : String(row[c.ins] || '').trim(),
        notes,
      ].filter(function (s) { return s; }).join(' | ');

      // Contact: Phone column, Name cell, NOTES cell, master tab.
      const phone = extractPhone_(buf.get('Phone', i)) || extractPhone_(rawName) ||
        extractPhone_(notes) || phoneBook[nameKey_(rawName)] || '';
      let email = String(buf.get('Email', i) || '').trim();
      if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) email = '';
      const contact = phone || email ? phone + ' ' + email : '';
      const fp = fingerprint_(rawName, t.ymd, hhmm, desc, contact);

      let kind = 'create';
      if (live) {
        if (!storedFp) {
          // Posted by an earlier version of this script: take the row as it is now.
          buf.set('BSB Fingerprint', i, fp);
          counts.already++;
          continue;
        }
        const o = fpParts_(storedFp), nw = fpParts_(fp);
        const coreSame = o.core === nw.core;
        const descSame = o.d === null || o.d === nw.d;
        const contactSame = o.c === null || o.c === nw.c || !contact;
        if (coreSame && descSame && contactSame) {
          if (status !== ST.POSTED) buf.set('BSB Status', i, ST.POSTED); // change was undone
          if (storedFp !== fp && (o.d === null || o.c === null || !contact)) buf.set('BSB Fingerprint', i, mergeFp_(storedFp, nw, { d: o.d === null, c: o.c === null || !contact }));
          counts.already++;
          continue;
        }
        if (status === ST.UPDATE_BY_HAND) { counts.byHand++; continue; }
        if (start.getTime() < now.getTime()) { counts.past++; continue; }
        const needBooking = !coreSame || !descSame;
        if (needBooking && !bookingId) { buf.set('BSB Status', i, ST.UPDATE_BY_HAND); counts.byHand++; continue; }
        if (!coreSame && o.name !== nw.name) {
          kind = 'replace'; // different person in this booking: cancel it, post a new one
          buf.set('BSB Status', i, ST.CHANGED);
        } else {
          buf.set('BSB Status', i, ST.CHANGED);
          const base = { buf: buf, i: i, bookingId: bookingId, repairId: repairId, nw: nw, tab: tabName, row: rowNum, name: rawName, start: start };
          if (needBooking && slots && !slot) {
            buf.set('BSB Response', i, noSlotMsg); counts.noSlot++;
          } else if (needBooking) {
            counts.update++;
            const body = { startTime: start.toISOString(), endTime: end.toISOString(), description: desc };
            if (slot) { body.calendarPatternItemId = slot.id; body.dateType = slot.day; }
            jobs.update.push(Object.assign({ kind: 'update', what: coreSame ? 'details' : 'time', body: body }, base));
          }
          if (!contactSame && repairId) {
            counts.contact++;
            jobs.contact.push(Object.assign({ kind: 'contact', phone: phone, email: email }, base));
          }
          continue;
        }
      } else if (start.getTime() < now.getTime()) {
        buf.set('BSB Status', i, ST.PAST); counts.past++; continue;
      }

      // ---- New bookings and replacements ----
      if (slots && !slot) {
        if (kind === 'replace') buf.set('BSB Response', i, noSlotMsg);
        else { buf.set('BSB Status', i, ST.NO_SLOT); buf.set('BSB Response', i, noSlotMsg); }
        counts.noSlot++;
        continue;
      }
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
        phone: phone, email: email, placeholder: placeholder, name: rawName, tab: tabName, row: rowNum, start: start,
        bookingInfo: { calendarId: calendarId, startTime: start.toISOString(), endTime: end.toISOString(), description: desc },
      };
      // A managed calendar needs both the slot and its weekday (dateType).
      if (slot) { job.bookingInfo.calendarPatternItemId = slot.id; job.bookingInfo.dateType = slot.day; }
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

  // ---- Bookings whose row or tab is gone ----
  const elsewhere = repairIdsOutsideDayTabs_(ss, tabs);
  reg.liveEntries().forEach(function (e) {
    if (idSeen[e.repairId]) return;
    if (elsewhere[e.repairId]) {
      warnings.push('Booking for ' + (e.name || e.repairId) + ' is on the tab "' + elsewhere[e.repairId] +
        '", whose name has no date. Rename the tab (e.g. "12-14 Mon") or BSB will not be kept up to date.');
      return;
    }
    if (e.start && e.start.getTime() < now.getTime()) { reg.set(e.repairId, { state: 'ENDED' }); return; }
    if (!e.bookingId) {
      warnings.push('The row for ' + (e.name || e.repairId) + (e.start ? ' (' + e.start.toISOString() + ')' : '') +
        ' was deleted, and BSB gave no booking ID to cancel it with. Remove it in BSB by hand.');
      reg.set(e.repairId, { state: ST.REMOVE_BY_HAND });
      logRow('REMOVE IN BSB BY HAND', e.tab, '', e.name, '', 'Row deleted from the sheet');
      counts.byHand++;
      return;
    }
    counts.orphan++;
    jobs.orphan.push({ kind: 'orphan', bookingId: e.bookingId, repairId: e.repairId, tab: e.tab, name: e.name, why: 'row or tab deleted' });
  });

  bufs.forEach(function (b) { b.flush(); });

  const summary = function () {
    const lines = [
      'New bookings ready: ' + counts.ready + ' (' + counts.placeholder + ' with a placeholder email)',
      'Changed time, date or details: ' + counts.update,
      'Changed phone or email: ' + counts.contact,
      'Different name in a booked slot (cancel + new): ' + counts.replace,
      'Name cleared or cancel/reschedule note (cancel): ' + counts.cancel,
      'Row or tab deleted (cancel): ' + counts.orphan,
      'Needs phone or email: ' + counts.missing,
      'Not sent (cancel/reschedule note): ' + counts.skippedNote,
      'Fix in BSB by hand: ' + counts.byHand,
      'Already in BSB, unchanged: ' + counts.already,
      'In the past: ' + counts.past,
      'Bad time: ' + counts.bad,
    ];
    if (slots || counts.noSlot) lines.push('No BSB calendar slot at that time: ' + counts.noSlot);
    return lines.join('\n') + (warnings.length ? '\n\nWARNINGS\n' + warnings.join('\n') : '');
  };

  if (!doPost) { reg.save(); say('Check complete (nothing sent).\n\n' + summary()); return; }

  // Cancellations in an automatic run are held when there are too many.
  let heldNote = '';
  const destructive = jobs.cancel.length + jobs.replace.length + jobs.orphan.length;
  if (auto && destructive > AUTO_MAX_CANCELS) {
    counts.held = destructive;
    heldNote = destructive + ' cancellation(s) are waiting for a person to confirm (more than ' + AUTO_MAX_CANCELS +
      ' at once). Check the day tabs, then use BSB > Send to BSB.';
    jobs.cancel.concat(jobs.replace).forEach(function (j) { logRow('HELD', j.tab, j.row, j.name, j.bookingId, 'Cancellation waiting for confirmation'); });
    jobs.orphan.forEach(function (j) { logRow('HELD', j.tab, '', j.name, j.bookingId, 'Row deleted; cancellation waiting for confirmation'); });
    jobs.cancel = []; jobs.replace = []; jobs.orphan = [];
  }

  const total = jobs.create.length + jobs.update.length + jobs.contact.length + jobs.replace.length +
    jobs.cancel.length + jobs.orphan.length;
  if (!total) {
    reg.save();
    if (auto) writeLog_(log, 'Automatic sync ' + now.toISOString() + ': nothing to send. ' + oneLine_(counts, warnings), heldNote);
    else say('Nothing to send.\n\n' + summary());
    return;
  }
  if (!auto) {
    const ok = ui.alert('Send ' + total + ' change(s) to BSB ' + ENV + '?\n\n' +
      jobs.create.length + ' new booking(s)\n' + jobs.update.length + ' time/date/detail change(s)\n' +
      jobs.contact.length + ' phone/email change(s)\n' + jobs.replace.length + ' replacement(s)\n' +
      (jobs.cancel.length + jobs.orphan.length) + ' cancellation(s)\n\n' + summary(),
      ui.ButtonSet.OK_CANCEL);
    if (ok !== ui.Button.OK) { reg.save(); return; }
  }

  const api = apiClient_(key, t0, bufs);
  const stamp = function (j) { if (j.buf) j.buf.set('BSB Posted At', j.i, now_()); };
  const fail = function (j, r, action) {
    const msg = r.code ? 'ERROR ' + r.code + ': ' + r.body : 'ERROR: ' + r.body;
    if (j.buf) j.buf.set('BSB Response', j.i, msg);
    logRow('ERROR (' + action + ')', j.tab, j.row || '', j.name, j.bookingId, msg);
    counts.failed++;
  };

  // 1. Cancellations, deleted rows, and the cancel half of each replacement.
  const toCreate = jobs.create.slice();
  api.run(jobs.cancel.concat(jobs.replace, jobs.orphan), function (j) {
    return { method: 'post', path: '/bookings/' + encodeURIComponent(j.bookingId), body: { cancelNote: CANCEL_NOTE } };
  }, function (j, r) {
    if (!r.ok) { fail(j, r, 'cancel'); return; }
    reg.set(j.repairId, { state: 'CANCELLED' });
    logRow(j.kind === 'replace' ? 'CANCELLED (name replaced)' : 'CANCELLED (' + j.why + ')', j.tab, j.row || '', j.name || '', j.bookingId, r.body);
    if (j.kind === 'orphan') { counts.cancelled++; return; }
    j.buf.set('BSB Status', j.i, ST.CANCELLED);
    j.buf.set('BSB Response', j.i, 'Cancelled booking ' + j.bookingId + ' (repair ' + j.repairId + '). ' + r.body);
    j.buf.set('BSB Repair ID', j.i, '');
    j.buf.set('BSB Booking ID', j.i, '');
    j.buf.set('BSB Fingerprint', j.i, '');
    stamp(j);
    if (j.kind === 'replace') { j.repairId = ''; toCreate.push(j); } else counts.cancelled++;
  });

  // 2. Time/date/detail changes: GET for updatedAt, then PUT.
  const toPut = [];
  api.run(jobs.update, function (j) {
    return { method: 'get', path: '/bookings/' + encodeURIComponent(j.bookingId) };
  }, function (j, r) {
    if (!r.ok) { fail(j, r, 'update'); return; }
    j.updatedAt = deepFind_(parseJson_(r.body), 'updatedAt');
    toPut.push(j);
  });
  api.run(toPut, function (j) {
    const body = Object.assign({}, j.body);
    if (j.updatedAt) body.updatedAt = String(j.updatedAt);
    if (BOOKING_OVERRIDE) body.isOverride = true;
    return { method: 'put', path: '/bookings/' + encodeURIComponent(j.bookingId), body: body };
  }, function (j, r) {
    if (!r.ok) { fail(j, r, 'update'); return; }
    const cur = String(j.buf.get('BSB Fingerprint', j.i));
    j.buf.set('BSB Fingerprint', j.i, mergeFp_(cur, j.nw, { core: true, d: true }));
    j.buf.set('BSB Response', j.i, r.body);
    stamp(j);
    reg.set(j.repairId, { tab: j.tab, start: j.start, name: j.name });
    logRow(j.what === 'time' ? 'MOVED' : 'DETAILS UPDATED', j.tab, j.row, j.name, j.bookingId, r.body);
    counts.updated++;
  });

  // 3. Phone/email changes: update the repair record (no new booking).
  api.run(jobs.contact, function (j) {
    const person = splitName_(j.name);
    return {
      method: 'post', root: true, path: '/v0.1/repair',
      body: {
        customerInfo: {
          firstName: person.first, lastName: person.last,
          phoneNums: j.phone ? [{ phoneNum: j.phone, phoneNumExtension: '', type: 'CP' }] : [],
          emails: j.email ? [{ email: j.email, type: 'EM' }] : [],
        },
        repairInfo: { id: j.repairId },
      },
    };
  }, function (j, r) {
    if (!r.ok) { fail(j, r, 'phone/email'); return; }
    const cur = String(j.buf.get('BSB Fingerprint', j.i));
    j.buf.set('BSB Fingerprint', j.i, mergeFp_(cur, j.nw, { c: true }));
    j.buf.set('BSB Response', j.i, r.body);
    stamp(j);
    logRow('PHONE/EMAIL UPDATED', j.tab, j.row, j.name, j.bookingId, r.body);
    counts.contactUpdated++;
  });

  // 4. New bookings, and the new half of each replacement. Repair IDs are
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
      logRow('ERROR (new booking)', j.tab, j.row, j.name, '', (r.code ? 'ERROR ' + r.code + ': ' : 'ERROR: ') + r.body);
      counts.failed++;
      return;
    }
    const bid = deepFind_(parseJson_(r.body), 'bookingId');
    j.buf.set('BSB Status', j.i, ST.POSTED);
    j.buf.set('BSB Booking ID', j.i, bid ? String(bid) : '');
    j.buf.set('BSB Fingerprint', j.i, j.fp);
    j.buf.set('BSB Response', j.i, r.body);
    stamp(j);
    reg.set(j.repairId, { bookingId: bid ? String(bid) : '', tab: j.tab, start: j.start, name: j.name, state: 'LIVE' });
    logRow(j.kind === 'replace' ? 'NEW (replacing)' : 'NEW', j.tab, j.row, j.name, bid ? String(bid) : '', r.body);
    counts.posted++;
  });

  // Rows whose changes all went through: back to POSTED.
  const hadContact = {}, hadUpdate = {};
  jobs.contact.forEach(function (j) { hadContact[j.tab + '!' + j.i] = true; });
  jobs.update.forEach(function (j) { hadUpdate[j.tab + '!' + j.i] = true; });
  jobs.update.concat(jobs.contact).forEach(function (j) {
    const k = j.tab + '!' + j.i;
    const o = fpParts_(String(j.buf.get('BSB Fingerprint', j.i)));
    const updOk = !hadUpdate[k] || (o.core === j.nw.core && o.d === j.nw.d);
    const conOk = !hadContact[k] || o.c === j.nw.c;
    if (updOk && conOk) j.buf.set('BSB Status', j.i, ST.POSTED);
  });

  counts.notSent = api.skipped;
  bufs.forEach(function (b) { b.flush(); });
  reg.save();

  const doneMsg = 'New bookings: ' + counts.posted + '\nTime/date/detail changes: ' + counts.updated +
    '\nPhone/email changes: ' + counts.contactUpdated + '\nCancelled: ' + counts.cancelled + '\nErrors: ' + counts.failed +
    (counts.notSent ? '\n\nNot sent (ran out of time): ' + counts.notSent + '. Run Send to BSB again.' : '') +
    (counts.failed ? '\n\nSee the BSB Response column and the "' + LOG_SHEET + '" tab.' : '');
  writeLog_(log, (auto ? 'Automatic sync ' : 'Manual send ') + now.toISOString() + ': ' + doneMsg.replace(/\n+/g, '; ') +
    (warnings.length ? ' Warnings: ' + warnings.length + '.' : ''), [heldNote].concat(warnings).filter(function (s) { return s; }).join('\n'));
  say('Done.\n' + doneMsg);
}

function oneLine_(counts, warnings) {
  return 'needs phone/email ' + counts.missing + ', fix by hand ' + counts.byHand + ', bad time ' + counts.bad +
    (counts.noSlot ? ', no BSB slot ' + counts.noSlot : '') +
    (warnings.length ? ', warnings ' + warnings.length : '') + '.';
}

/**
 * Sends requests in parallel batches. run(jobs, build, done): build(job) ->
 * {method, path, body, root}; done(job, {ok, code, body}). Paths are under
 * /open-api/v1 unless root is set (then under /open-api). Flushes the sheet
 * before each batch (so repair IDs are saved before they are sent) and stops
 * starting batches once the time budget is spent.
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
          url: (b.root ? apiRoot_() : BASE_URLS[ENV]) + b.path, method: b.method,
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

function apiRoot_() { return BASE_URLS[ENV].replace(/\/v1$/, ''); }

function asResult_(res) {
  const code = res.getResponseCode();
  return { ok: code >= 200 && code < 300, code: code, body: res.getContentText() };
}

// ---- Registry and log --------------------------------------------------------

/**
 * Hidden tab listing every booking the script has made, so a booking whose
 * row (or whole tab) was deleted can still be found and cancelled.
 * Columns: Repair ID, Booking ID, Start, Tab, Customer, State, Updated.
 */
function registry_(ss, create) {
  const HEAD = ['Repair ID', 'Booking ID', 'Start', 'Tab', 'Customer', 'State', 'Updated'];
  let sh = ss.getSheetByName(REGISTRY_SHEET);
  const map = {};
  const order = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).getValues().forEach(function (r) {
      const id = String(r[0] || '').trim();
      if (!id || map[id]) return;
      const start = r[2] instanceof Date ? r[2] : (r[2] ? new Date(r[2]) : null);
      map[id] = { repairId: id, bookingId: String(r[1] || ''), start: start && !isNaN(start) ? start : null,
        tab: String(r[3] || ''), name: String(r[4] || ''), state: String(r[5] || ''), updated: r[6] || '' };
      order.push(id);
    });
  }
  let dirty = false;
  const self = {
    set: function (id, fields) {
      if (!id) return;
      let e = map[id];
      if (!e) { e = map[id] = { repairId: id, bookingId: '', start: null, tab: '', name: '', state: 'LIVE', updated: '' }; order.push(id); }
      Object.keys(fields).forEach(function (k) { if (fields[k] !== undefined && fields[k] !== null) e[k] = fields[k]; });
      e.updated = now_();
      dirty = true;
    },
    /** Live row seen on a day tab: make sure it is listed. */
    adopt: function (id, bookingId, tab, name, start) {
      const e = map[id];
      if (e && e.state === 'LIVE' && e.bookingId === bookingId && e.tab === tab) return;
      self.set(id, { bookingId: bookingId, tab: tab, name: name || (e && e.name) || '', start: start || (e && e.start), state: 'LIVE' });
    },
    liveEntries: function () { return order.map(function (id) { return map[id]; }).filter(function (e) { return e.state === 'LIVE'; }); },
    save: function () {
      if (!dirty) return;
      if (!sh) { if (!create) return; sh = ss.insertSheet(REGISTRY_SHEET); sh.hideSheet(); }
      const rows = [HEAD].concat(order.map(function (id) {
        const e = map[id];
        return [e.repairId, e.bookingId, e.start || '', e.tab, e.name, e.state, e.updated];
      }));
      sh.clearContents();
      sh.getRange(1, 1, rows.length, HEAD.length).setNumberFormat('@');
      sh.getRange(2, 3, Math.max(rows.length - 1, 1), 1).setNumberFormat('yyyy-mm-dd hh:mm');
      sh.getRange(1, 1, rows.length, HEAD.length).setValues(rows);
      dirty = false;
    },
  };
  return self;
}

/** Repair IDs found on tabs that have BSB columns but no date in their name. */
function repairIdsOutsideDayTabs_(ss, tabs) {
  const day = {};
  tabs.forEach(function (t) { day[t.sheet.getName()] = true; });
  const out = {};
  ss.getSheets().forEach(function (sh) {
    const name = sh.getName();
    if (day[name] || name === REGISTRY_SHEET || name === LOG_SHEET || sh.getLastRow() < 2) return;
    const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
    const c = findCol_(head, 'BSB Repair ID');
    if (c === -1) return;
    sh.getRange(2, c + 1, sh.getLastRow() - 1, 1).getDisplayValues().forEach(function (r) {
      const id = String(r[0]).trim();
      if (id) out[id] = name;
    });
  });
  return out;
}

/**
 * "BSB Sync Log" tab: A1 last run, A2 anything waiting for a person, then one
 * row per action, newest first, LOG_KEEP rows kept.
 */
function writeLog_(entries, status, attention) {
  const ss = SpreadsheetApp.getActive();
  const HEAD = ['When', 'Run', 'Action', 'Tab', 'Row', 'Customer', 'Booking ID', 'BSB answer'];
  const sh = ss.getSheetByName(LOG_SHEET) || ss.insertSheet(LOG_SHEET);
  let old = [];
  if (sh.getLastRow() > 3) old = sh.getRange(4, 1, sh.getLastRow() - 3, HEAD.length).getValues();
  const rows = entries.slice().reverse().concat(old).slice(0, LOG_KEEP);
  sh.clearContents();
  sh.getRange(1, 1, 3, HEAD.length).setValues([
    [status, '', '', '', '', '', '', ''],
    [attention ? 'NEEDS ATTENTION: ' + attention : '', '', '', '', '', '', '', ''],
    HEAD,
  ]);
  if (rows.length) sh.getRange(4, 1, rows.length, HEAD.length).setValues(rows);
}

/** Menu: after fixing a booking in BSB by hand, clear the flag on selected rows. */
function markFixedByHand() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const tab = dayTabs_(now_()).filter(function (t) { return t.sheet.getName() === sh.getName(); })[0];
  if (!tab) { ui.alert('Select rows on a day tab first.'); return; }
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const range = sh.getActiveRange();
  const buf = tabBuf_(sh);
  const reg = registry_(SpreadsheetApp.getActive(), true);
  let n = 0;
  for (let r = range.getRow(); r < range.getRow() + range.getNumRows(); r++) {
    const i = r - 2;
    if (i < 0 || i >= buf.n) continue;
    const status = String(buf.get('BSB Status', i)).trim();
    if (status === ST.UPDATE_BY_HAND) {
      const time = parseTime_(buf.display[i][0]);
      const name = String(buf.display[i][buf.cols.name] || '').trim();
      if (!time || !name) continue;
      const hhmm = pad_(time.h) + ':' + pad_(time.m);
      buf.set('BSB Fingerprint', i, fingerprint_(name, tab.ymd, hhmm));
      buf.set('BSB Status', i, ST.POSTED);
      buf.set('BSB Response', i, 'Marked as updated in BSB by hand.');
      reg.set(String(buf.get('BSB Repair ID', i)), { tab: sh.getName(), name: name,
        start: Utilities.parseDate(tab.ymd + ' ' + hhmm, tz, 'yyyy-MM-dd HH:mm') });
      n++;
    } else if (status === ST.REMOVE_BY_HAND) {
      reg.set(String(buf.get('BSB Repair ID', i)), { state: 'CANCELLED' });
      buf.set('BSB Status', i, ST.CANCELLED);
      buf.set('BSB Response', i, 'Marked as removed in BSB by hand (was repair ' + buf.get('BSB Repair ID', i) + ').');
      buf.set('BSB Repair ID', i, '');
      buf.set('BSB Booking ID', i, '');
      buf.set('BSB Fingerprint', i, '');
      n++;
    }
  }
  buf.flush();
  reg.save();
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

/**
 * What was last sent for a row: name key | date | time | d<description hash>
 * | c<contact hash>, e.g. "carter sam|2026-12-08|08:30|d1x9k2|c0f3ab".
 * Rows sent by the first version have only the first three parts.
 */
function fingerprint_(name, ymd, hhmm, desc, contact) {
  return nameKey_(name) + '|' + ymd + '|' + hhmm +
    (desc === undefined ? '' : '|d' + hash_(desc)) + (contact === undefined ? '' : '|c' + hash_(contact));
}
function fpParts_(fp) {
  const p = String(fp || '').split('|');
  const out = { name: p[0] || '', core: p.slice(0, 3).join('|'), d: null, c: null };
  p.slice(3).forEach(function (x) {
    if (x[0] === 'd') out.d = x.slice(1);
    else if (x[0] === 'c') out.c = x.slice(1);
  });
  return out;
}
/** Take the parts flagged in `which` from `nw`, the rest from `cur`. */
function mergeFp_(cur, nw, which) {
  const o = fpParts_(cur);
  const core = which.core || !o.core.replace(/\|/g, '') ? nw.core : o.core;
  const d = which.d ? nw.d : o.d;
  const c = which.c ? nw.c : o.c;
  return core + (d === null ? '' : '|d' + d) + (c === null ? '' : '|c' + c);
}
function nameFromFp_(fp) { return fpParts_(fp).name; }
function fpStart_(fp, tz) {
  const p = String(fp).split('|');
  if (p.length < 3 || !/^\d{4}-\d{2}-\d{2}$/.test(p[1]) || !/^\d{2}:\d{2}$/.test(p[2])) return null;
  return Utilities.parseDate(p[1] + ' ' + p[2], tz, 'yyyy-MM-dd HH:mm');
}
/** Short, stable hash of a string (FNV-1a, base 36). */
function hash_(s) {
  s = String(s || '');
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
  return h.toString(36);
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

/** "8:00 am", "1:30 PM", "8:00:00 AM", "8am", "13:30", "10;30AM" -> {h, m} in 24h. */
function parseTime_(v) {
  const s = String(v || '').trim().replace(/;/g, ':');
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
  // 10 digits, no +1: BSB rejects phoneNum over 11 characters ("+1..." is 12).
  return m ? m[1] + m[2] + m[3] : '';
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
