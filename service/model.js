'use strict';
// An in-memory spreadsheet with the part of the Apps Script Spreadsheet API the
// sync logic uses. It is loaded from a Sheets API read, and every change is
// kept as a Sheets API batchUpdate request, sent by the host (see host.js).
const crypto = require('crypto');
const tzlib = require('./tz');

const DATE_TYPES = { DATE: true, DATE_TIME: true, TIME: true };

function displayOf(v, tz) {
  if (v === '' || v === null || v === undefined) return '';
  if (v instanceof Date) return tzlib.format(v, tz, 'yyyy-MM-dd HH:mm:ss');
  return String(v);
}

class Sheet {
  constructor(book, props, rows) {
    this.book = book;
    this.id = props.sheetId;
    this.name = props.title;
    this.maxRows = (props.gridProperties && props.gridProperties.rowCount) || 1000;
    this.maxCols = (props.gridProperties && props.gridProperties.columnCount) || 26;
    this.rows = rows || []; // rows[r][c] = {v, d} or null
  }
  getName() { return this.name; }
  getSheetId() { return this.id; }
  cell(r, c) { const row = this.rows[r]; return row && row[c] ? row[c] : null; }
  put(r, c, v) {
    while (this.rows.length <= r) this.rows.push([]);
    this.rows[r][c] = (v === '' || v === null || v === undefined) ? null : { v: v, d: displayOf(v, this.book.tz) };
  }
  getLastRow() {
    for (let r = this.rows.length - 1; r >= 0; r--) {
      if ((this.rows[r] || []).some(function (x) { return x && x.d !== ''; })) return r + 1;
    }
    return 0;
  }
  getLastColumn() {
    let last = 0;
    this.rows.forEach(function (r) { (r || []).forEach(function (x, i) { if (x && x.d !== '') last = Math.max(last, i + 1); }); });
    return last;
  }
  getMaxColumns() { return this.maxCols; }
  getMaxRows() { return this.maxRows; }
  insertColumnsAfter(after, n) {
    this.maxCols += n;
    this.book.ops.push({ appendDimension: { sheetId: this.id, dimension: 'COLUMNS', length: n } });
    return this;
  }
  hideColumns(c) {
    this.book.ops.push({ updateDimensionProperties: {
      range: { sheetId: this.id, dimension: 'COLUMNS', startIndex: c - 1, endIndex: c },
      properties: { hiddenByUser: true }, fields: 'hiddenByUser' } });
  }
  hideSheet() {
    this.book.ops.push({ updateSheetProperties: { properties: { sheetId: this.id, hidden: true }, fields: 'hidden' } });
    return this;
  }
  clearContents() {
    this.rows = [];
    this.book.ops.push({ updateCells: { range: { sheetId: this.id }, fields: 'userEnteredValue' } });
    return this;
  }
  getRange(r, c, nr, nc) {
    if (nr === undefined) nr = 1;
    if (nc === undefined) nc = 1;
    if (r < 1 || c < 1 || nr < 1 || nc < 1) throw new Error('Bad range ' + [r, c, nr, nc].join(','));
    if (c + nc - 1 > this.maxCols) throw new Error('Range is past the last column of "' + this.name + '"');
    return new Range(this, r - 1, c - 1, nr, nc);
  }
}

class Range {
  constructor(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  grid(f) {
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
  gridRange() {
    return { sheetId: this.sh.id, startRowIndex: this.r, endRowIndex: this.r + this.nr,
      startColumnIndex: this.c, endColumnIndex: this.c + this.nc };
  }
  setValue(v) { return this.setValues([[v]]); }
  setValues(vals) {
    if (vals.length !== this.nr || vals.some((row) => row.length !== this.nc)) throw new Error('setValues: size does not match the range');
    const tz = this.sh.book.tz;
    const dates = [];
    const rows = vals.map((row, i) => ({ values: row.map((v, j) => {
      this.sh.put(this.r + i, this.c + j, v);
      if (v instanceof Date) { dates.push([i, j]); return { userEnteredValue: { numberValue: tzlib.toSerial(v, tz) } }; }
      if (v === '' || v === null || v === undefined) return {};
      if (typeof v === 'number') return { userEnteredValue: { numberValue: v } };
      if (typeof v === 'boolean') return { userEnteredValue: { boolValue: v } };
      return { userEnteredValue: { stringValue: String(v) } }; // never read as a formula
    }) }));
    const ops = this.sh.book.ops;
    ops.push({ updateCells: { start: { sheetId: this.sh.id, rowIndex: this.r, columnIndex: this.c }, rows: rows, fields: 'userEnteredValue' } });
    dates.forEach(([i, j]) => ops.push({ repeatCell: {
      range: { sheetId: this.sh.id, startRowIndex: this.r + i, endRowIndex: this.r + i + 1, startColumnIndex: this.c + j, endColumnIndex: this.c + j + 1 },
      cell: { userEnteredFormat: { numberFormat: { type: 'DATE_TIME', pattern: 'yyyy-mm-dd hh:mm' } } },
      fields: 'userEnteredFormat.numberFormat' } }));
    return this;
  }
  setNumberFormat(f) {
    const nf = f === '@' ? { type: 'TEXT' } : { type: 'DATE_TIME', pattern: f };
    this.sh.book.ops.push({ repeatCell: { range: this.gridRange(), cell: { userEnteredFormat: { numberFormat: nf } }, fields: 'userEnteredFormat.numberFormat' } });
    return this;
  }
  setFontWeight(w) {
    this.sh.book.ops.push({ repeatCell: { range: this.gridRange(), cell: { userEnteredFormat: { textFormat: { bold: w === 'bold' } } }, fields: 'userEnteredFormat.textFormat.bold' } });
    return this;
  }
}

class Spreadsheet {
  constructor(id, tz, title) {
    this.id = id;
    this.tz = tz;
    this.title = title || '';
    this.sheets = [];
    this.ops = []; // batchUpdate requests not yet sent
  }
  getId() { return this.id; }
  getName() { return this.title; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id + '/edit'; }
  getSpreadsheetTimeZone() { return this.tz; }
  getSheets() { return this.sheets.slice(); }
  getSheetByName(n) { return this.sheets.find(function (s) { return s.name === n; }) || null; }
  insertSheet(name) {
    let id;
    do { id = crypto.randomInt(1, 2000000000); } while (this.sheets.some(function (s) { return s.id === id; }));
    const props = { sheetId: id, title: name, gridProperties: { rowCount: 1000, columnCount: 26 } };
    this.ops.push({ addSheet: { properties: props } });
    const sh = new Sheet(this, props, []);
    this.sheets.push(sh);
    return sh;
  }
  /** Requests made since the last call. */
  drainOps() { const o = this.ops; this.ops = []; return o; }
}

/** Build from a spreadsheets.get response (includeGridData). */
function fromApi(json) {
  const book = new Spreadsheet(json.spreadsheetId, json.properties.timeZone, json.properties.title);
  (json.sheets || []).forEach(function (s) {
    const rows = [];
    ((s.data && s.data[0] && s.data[0].rowData) || []).forEach(function (rd, r) {
      rows[r] = ((rd && rd.values) || []).map(function (cell) {
        if (!cell) return null;
        const ev = cell.effectiveValue;
        const d = cell.formattedValue === undefined ? '' : String(cell.formattedValue);
        if (!ev && d === '') return null;
        let v = d;
        if (ev) {
          const type = cell.effectiveFormat && cell.effectiveFormat.numberFormat && cell.effectiveFormat.numberFormat.type;
          if (ev.numberValue !== undefined) v = DATE_TYPES[type] ? tzlib.fromSerial(ev.numberValue, book.tz) : ev.numberValue;
          else if (ev.boolValue !== undefined) v = ev.boolValue;
          else if (ev.stringValue !== undefined) v = ev.stringValue;
          else if (ev.errorValue) v = d;
        }
        return { v: v, d: d };
      });
    });
    book.sheets.push(new Sheet(book, s.properties, rows));
  });
  return book;
}

const READ_FIELDS = 'spreadsheetId,properties(title,timeZone),' +
  'sheets(properties(sheetId,title,hidden,gridProperties(rowCount,columnCount)),' +
  'data(rowData(values(formattedValue,effectiveValue,effectiveFormat/numberFormat/type))))';

module.exports = { Spreadsheet, Sheet, Range, fromApi, READ_FIELDS };
