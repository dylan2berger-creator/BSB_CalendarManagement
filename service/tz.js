'use strict';
// Time-zone arithmetic with Intl only (no dependencies).

/** Milliseconds the zone is ahead of UTC at instant d. */
function offsetMs(d, tz) {
  const p = {};
  new Intl.DateTimeFormat('en-US', {
    timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit',
  }).formatToParts(d).forEach(function (x) { p[x.type] = x.value; });
  const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second);
  return asUtc - Math.floor(d.getTime() / 1000) * 1000;
}

/** Wall-clock time in tz -> Date. */
function zoned(y, mo, d, h, mi, tz, s) {
  const guess = Date.UTC(y, mo - 1, d, h, mi, s || 0);
  let t = guess - offsetMs(new Date(guess), tz);
  t = guess - offsetMs(new Date(t), tz);
  return new Date(t);
}

/** Date -> parts of its wall-clock time in tz. */
function parts(d, tz) {
  const local = new Date(d.getTime() + offsetMs(d, tz));
  return { y: local.getUTCFullYear(), mo: local.getUTCMonth() + 1, d: local.getUTCDate(),
    h: local.getUTCHours(), mi: local.getUTCMinutes(), s: local.getUTCSeconds() };
}

function pad(n) { return (n < 10 ? '0' : '') + n; }

/** Subset of Utilities.formatDate patterns: yyyy MM dd HH mm ss. */
function format(d, tz, fmt) {
  const p = parts(d, tz);
  return fmt.replace(/yyyy|MM|dd|HH|mm|ss/g, function (t) {
    return t === 'yyyy' ? String(p.y) : pad({ MM: p.mo, dd: p.d, HH: p.h, mm: p.mi, ss: p.s }[t]);
  });
}

// Sheets stores dates as days since 1899-12-30, in the spreadsheet's zone.
function toSerial(d, tz) { return (d.getTime() + offsetMs(d, tz)) / 86400000 + 25569; }
function fromSerial(n, tz) {
  const local = Math.round((n - 25569) * 86400000);
  const x = new Date(local);
  return zoned(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate(), x.getUTCHours(), x.getUTCMinutes(), tz, x.getUTCSeconds());
}

module.exports = { offsetMs, zoned, parts, format, toSerial, fromSerial };
