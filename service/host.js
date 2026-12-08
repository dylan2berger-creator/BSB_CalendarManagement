'use strict';
// Runs bsb_hail_schedule.gs (the same file used in Apps Script) in Node: the
// Apps Script services it needs during a sync are provided here.
//
// Sheet changes are queued on the in-memory workbook and written to Google
// Sheets before every BSB request and at the end of each shop, so a repair ID
// is saved in the sheet before the booking that uses it is sent (a rerun after
// a crash reuses it instead of creating a second booking).
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const { execFileSync } = require('child_process');
const tzlib = require('./tz');

const SCRIPT = path.join(__dirname, '..', 'bsb_hail_schedule.gs');
const WORKER = path.join(__dirname, 'http_worker.js');

/** Sends requests in parallel and waits for all of them (blocking). */
function httpSync(reqs) {
  if (!reqs.length) return [];
  const out = execFileSync(process.execPath, [WORKER], {
    input: JSON.stringify(reqs), maxBuffer: 256 * 1024 * 1024, env: process.env,
  });
  return JSON.parse(String(out));
}

function response(r) {
  return { getResponseCode: function () { return r.code; }, getContentText: function () { return r.body; } };
}

/**
 * opts.commit(): writes queued sheet changes (blocking); called before BSB
 * requests. opts.now(), opts.log(msg) optional.
 */
function load(opts) {
  opts = opts || {};
  const commit = opts.commit || function () {};
  const log = opts.log || function () {};
  const fetchAll = function (reqs) {
    commit();
    const res = httpSync(reqs.map(function (r) {
      return { url: r.url, method: r.method, headers: r.headers, contentType: r.contentType, payload: r.payload };
    }));
    const bad = res.filter(function (x) { return x.error; })[0];
    if (bad) throw new Error('Request failed: ' + bad.error); // like Apps Script: one failure fails fetchAll
    return res.map(response);
  };
  const globals = {
    UrlFetchApp: {
      fetchAll: fetchAll,
      fetch: function (url, params) { return fetchAll([Object.assign({ url: url }, params || {})])[0]; },
    },
    Utilities: {
      parseDate: function (s, tz, fmt) {
        if (fmt !== 'yyyy-MM-dd HH:mm') throw new Error('parseDate: unsupported format ' + fmt);
        const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/);
        if (!m) throw new Error('parseDate: cannot read ' + s);
        return tzlib.zoned(+m[1], +m[2], +m[3], +m[4], +m[5], tz);
      },
      formatDate: function (d, tz, fmt) { return tzlib.format(d, tz, fmt); },
      getUuid: function () { return crypto.randomUUID(); },
    },
    SpreadsheetApp: { flush: function () {} },
    Logger: { log: function () { log(Array.prototype.join.call(arguments, ' ')); } },
    console: { log: log, warn: log, error: log },
  };
  const ctx = vm.createContext(globals);
  vm.runInContext(fs.readFileSync(SCRIPT, 'utf8'), ctx, { filename: 'bsb_hail_schedule.gs' });
  if (opts.now) ctx.now_ = opts.now;
  return ctx;
}

module.exports = { load, httpSync };
