'use strict';
// Minimal .xlsx reader (no dependencies): sheet names, cell values and the
// text Google Sheets would display for them. Enough for the sample workbook.
const fs = require('fs');
const zlib = require('zlib');

function unzip(buf) {
  let eocd = buf.length - 22;
  while (eocd >= 0 && buf.readUInt32LE(eocd) !== 0x06054b50) eocd--;
  if (eocd < 0) throw new Error('not a zip file');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const files = {};
  for (let k = 0; k < count; k++) {
    const method = buf.readUInt16LE(p + 10);
    const csize = buf.readUInt32LE(p + 20);
    const nlen = buf.readUInt16LE(p + 28), xlen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32);
    const local = buf.readUInt32LE(p + 42);
    const name = buf.toString('utf8', p + 46, p + 46 + nlen);
    const dataAt = local + 30 + buf.readUInt16LE(local + 26) + buf.readUInt16LE(local + 28);
    const data = buf.subarray(dataAt, dataAt + csize);
    files[name] = method === 0 ? data : zlib.inflateRawSync(data);
    p += 46 + nlen + xlen + clen;
  }
  return files;
}

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
function unxml(s) {
  return s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, function (m, e) {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : Number(e.slice(1)));
    return ENT[e] !== undefined ? ENT[e] : m;
  });
}
function attr(tag, name) {
  const m = tag.match(new RegExp('\\s' + name + '="([^"]*)"'));
  return m ? unxml(m[1]) : null;
}
function texts(xml) {
  let out = '';
  xml.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, function (m, t) { out += unxml(t); return m; });
  return out;
}
function colNum(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

const TIME_IDS = [18, 19, 20, 21, 45, 46, 47];
const DATE_IDS = [14, 15, 16, 17, 22];

function fmtTime(frac) {
  let mins = Math.round(frac * 24 * 60) % (24 * 60);
  const h = Math.floor(mins / 60), m = mins % 60;
  const h12 = h % 12 === 0 ? 12 : h % 12;
  return h12 + ':' + String(m).padStart(2, '0') + ' ' + (h < 12 ? 'AM' : 'PM');
}
function fmtDate(serial) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000);
  return (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + '/' + d.getUTCFullYear();
}

/** -> [{name, cells: [[{v, d}]]}] with 0-based rows/cols, '' for empty. */
function readXlsx(path) {
  const f = unzip(fs.readFileSync(path));
  const str = function (n) { return f[n] ? f[n].toString('utf8') : ''; };
  const shared = [];
  str('xl/sharedStrings.xml').replace(/<si>([\s\S]*?)<\/si>/g, function (m, si) { shared.push(texts(si)); return m; });

  const styles = str('xl/styles.xml');
  const custom = {};
  styles.replace(/<numFmt\s[^>]*>/g, function (t) { custom[attr(t, 'numFmtId')] = attr(t, 'formatCode'); return t; });
  const xfs = [];
  const cellXfs = (styles.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/) || [])[1] || '';
  cellXfs.replace(/<xf\s[^>]*\/?>/g, function (t) { xfs.push(Number(attr(t, 'numFmtId') || 0)); return t; });
  const kind = function (s) {
    const id = xfs[s] || 0;
    if (TIME_IDS.indexOf(id) !== -1) return 'time';
    if (DATE_IDS.indexOf(id) !== -1) return 'date';
    const code = (custom[id] || '').replace(/"[^"]*"|\[[^\]]*\]/g, '').toLowerCase();
    if (/[dy]/.test(code)) return 'date';
    if (/h/.test(code)) return 'time';
    return 'num';
  };

  const rels = {};
  str('xl/_rels/workbook.xml.rels').replace(/<Relationship\s[^>]*>/g, function (t) {
    rels[attr(t, 'Id')] = attr(t, 'Target'); return t;
  });
  const sheets = [];
  str('xl/workbook.xml').replace(/<sheet\s[^>]*>/g, function (t) {
    const target = rels[attr(t, 'r:id')];
    const path = target.indexOf('/') === 0 ? target.slice(1) : 'xl/' + target;
    sheets.push({ name: attr(t, 'name'), path: path });
    return t;
  });

  return sheets.map(function (sh) {
    const cells = [];
    str(sh.path).replace(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, function (m, attrs, inner) {
      const tag = ' ' + attrs;
      const ref = attr(tag, 'r');
      const mm = ref.match(/^([A-Z]+)(\d+)$/);
      const r = Number(mm[2]) - 1, c = colNum(mm[1]) - 1;
      const t = attr(tag, 't');
      const s = Number(attr(tag, 's') || 0);
      inner = inner || '';
      const vm = inner.match(/<v>([\s\S]*?)<\/v>/);
      let v = '', d = '';
      if (t === 's') { v = d = shared[Number(vm[1])]; }
      else if (t === 'inlineStr') { v = d = texts(inner); }
      else if (t === 'str' || t === 'e') { v = d = vm ? unxml(vm[1]) : ''; }
      else if (t === 'b') { v = vm && vm[1] === '1'; d = v ? 'TRUE' : 'FALSE'; }
      else if (vm) {
        const n = Number(vm[1]);
        const k = kind(s);
        if (k === 'time' && n < 1) { v = n; d = fmtTime(n); }
        else if (k === 'date' || k === 'time') { v = n; d = Number.isInteger(n) ? fmtDate(n) : fmtDate(n) + ' ' + fmtTime(n % 1); }
        else { v = n; d = String(n); }
      }
      if (v === '' && d === '') return m;
      while (cells.length <= r) cells.push([]);
      cells[r][c] = { v: v, d: d };
      return m;
    });
    return { name: sh.name, cells: cells };
  });
}

module.exports = { readXlsx: readXlsx };
