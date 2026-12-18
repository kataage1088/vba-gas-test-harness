// gas_harness.js - run Google Apps Script code in Node with an in-memory
// SpreadsheetApp stub, so entry functions (not just pure helpers) can be
// exercised end to end: read sheet -> transform -> write sheet -> assert.
//
// This is a local mock, NOT the real Google Sheets environment. Known gaps
// vs real GAS (state these to clients, see SKILL.md):
//  - Date cells: real getValues() returns Date objects; here whatever JS
//    values you seed are returned as-is. Seed Date objects to mimic real
//    behaviour when the code formats/compares dates.
//  - Number formatting, formulas (getValues returns computed values here
//    only if you seed them), permissions, triggers, quotas, and services
//    other than SpreadsheetApp/Logger/Utilities.formatDate are not modelled.
//  - setValues in real GAS throws on size mismatch; the stub does too.
//
// Usage:
//   const { createSpreadsheet, runGas } = require('./gas_harness');
//   const ss = createSpreadsheet({ '注文': [[...], [...]], '台帳': [[...]] });
//   runGas(['path/to/code.gs'], 'transferOrders', ss);
//   console.log(ss.getSheetByName('台帳').getDataRange().getValues());
'use strict';
const fs = require('fs');
const vm = require('vm');

class Range {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet; this.row = row; this.col = col;
    this.numRows = numRows || 1; this.numCols = numCols || 1;
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const row = [];
      for (let c = 0; c < this.numCols; c++) {
        const src = this.sheet.data[this.row - 1 + r] || [];
        const v = src[this.col - 1 + c];
        row.push(v === undefined ? '' : v);
      }
      out.push(row);
    }
    return out;
  }
  setValues(values) {
    if (values.length !== this.numRows ||
        values.some(r => r.length !== this.numCols)) {
      throw new Error('setValues size mismatch: range is ' +
        this.numRows + 'x' + this.numCols + ', values are ' +
        values.length + 'x' + (values[0] ? values[0].length : 0));
    }
    values.forEach((row, r) => {
      const ri = this.row - 1 + r;
      while (this.sheet.data.length <= ri) this.sheet.data.push([]);
      row.forEach((v, c) => { this.sheet.data[ri][this.col - 1 + c] = v; });
    });
    return this;
  }
  getValue() { return this.getValues()[0][0]; }
  setValue(v) { return this.setValues([[v]]); }
  clear() {
    for (let r = 0; r < this.numRows; r++)
      for (let c = 0; c < this.numCols; c++) {
        const row = this.sheet.data[this.row - 1 + r];
        if (row) row[this.col - 1 + c] = '';
      }
    return this;
  }
}

class Sheet {
  constructor(name, data) {
    this.name = name;
    this.data = (data || []).map(r => r.slice());
  }
  getName() { return this.name; }
  getDataRange() {
    const rows = Math.max(this.data.length, 1);
    const cols = Math.max(1, ...this.data.map(r => r.length));
    return new Range(this, 1, 1, rows, cols);
  }
  getRange(row, col, numRows, numCols) {
    if (typeof row === 'string') {
      const m = row.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
      if (!m) throw new Error('unsupported A1 notation: ' + row);
      const colOf = s => s.toUpperCase().split('')
        .reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
      const c1 = colOf(m[1]), r1 = +m[2];
      if (m[3]) return new Range(this, r1, c1, +m[4] - r1 + 1, colOf(m[3]) - c1 + 1);
      return new Range(this, r1, c1, 1, 1);
    }
    return new Range(this, row, col, numRows, numCols);
  }
  appendRow(row) { this.data.push(row.slice()); return this; }
  getLastRow() {
    for (let i = this.data.length - 1; i >= 0; i--)
      if (this.data[i].some(v => v !== '' && v !== undefined)) return i + 1;
    return 0;
  }
  getLastColumn() {
    return Math.max(0, ...this.data.map(r => r.length));
  }
  clear() { this.data = []; return this; }
}

class Spreadsheet {
  constructor(sheets) {
    this.sheets = {};
    Object.entries(sheets || {}).forEach(([name, data]) => {
      this.sheets[name] = new Sheet(name, data);
    });
  }
  getSheetByName(name) { return this.sheets[name] || null; }
  insertSheet(name) {
    this.sheets[name] = new Sheet(name, []);
    return this.sheets[name];
  }
  getSheets() { return Object.values(this.sheets); }
}

function createSpreadsheet(sheets) { return new Spreadsheet(sheets); }

// Load .gs files into a vm context with GAS globals stubbed, then call the
// entry function. Returns the context (so pure helpers can be called too).
function runGas(files, entry, spreadsheet) {
  const logs = [];
  const sandbox = {
    console,
    Logger: { log: (...a) => logs.push(a.join(' ')) },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => spreadsheet,
      getActive: () => spreadsheet,
    },
    Utilities: {
      formatDate(date, _tz, fmt) {
        const p = (n, w) => String(n).padStart(w || 2, '0');
        return fmt
          .replace('yyyy', date.getFullYear())
          .replace('MM', p(date.getMonth() + 1))
          .replace('dd', p(date.getDate()))
          .replace('HH', p(date.getHours()))
          .replace('mm', p(date.getMinutes()))
          .replace('ss', p(date.getSeconds()));
      },
    },
  };
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);
  for (const file of files) {
    vm.runInContext(fs.readFileSync(file, 'utf8'), sandbox, { filename: file });
  }
  if (entry) {
    if (typeof sandbox[entry] !== 'function')
      throw new Error('entry function not found: ' + entry);
    sandbox[entry]();
  }
  sandbox.__logs = logs;
  return sandbox;
}

module.exports = { createSpreadsheet, runGas, Sheet, Spreadsheet };
