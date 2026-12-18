// Case C (GAS aggregation miss) through the entry function writeSummary(),
// using the SpreadsheetApp stub. Original mock case:
'use strict';
const path = require('path');
const { createSpreadsheet, runGas } = require('../../scripts/gas_harness');

const MOCK = __dirname;

function seed() {
  return createSpreadsheet({
    '売上': [
      ['日付', 'カテゴリ', '金額', '状態'],
      ['2026-11-01', '食品', 8000, '確定'],
      ['2026-11-02', '日用品', 4500, '確定'],
      ['2026-11-03', '食品', 5000, '確定'],
      ['2026-11-04', '食品', 9999, '仮'],
      ['2026-11-05', '文具', 7200, '確定'],
    ],
    '集計': [['カテゴリ', '合計']],
  });
}

// writeSummary writes rows in Object.keys order; compare as a map.
function asMap(rows) {
  const m = {};
  rows.slice(1).forEach(r => { m[r[0]] = r[1]; });
  return m;
}
const expected = { '食品': 13000, '日用品': 4500, '文具': 7200 };

let ss = seed();
runGas([path.join(MOCK, 'buggy.gs')], 'writeSummary', ss);
const buggy = asMap(ss.getSheetByName('集計').getDataRange().getValues());
console.log('buggy summary:', JSON.stringify(buggy));
if (JSON.stringify(buggy) === JSON.stringify(expected)) {
  console.error('FAIL: buggy version unexpectedly matched expected');
  process.exit(1);
}
console.log('buggy: aggregation miss reproduced through writeSummary() (last row dropped)');

ss = seed();
runGas([path.join(MOCK, 'fixed.gs')], 'writeSummary', ss);
const fixed = asMap(ss.getSheetByName('集計').getDataRange().getValues());
console.log('fixed summary:', JSON.stringify(fixed));
if (JSON.stringify(fixed) !== JSON.stringify(expected)) {
  console.error('FAIL: fixed version does not match expected');
  process.exit(1);
}
console.log('fixed: totals match expected, provisional row excluded, last row included');
console.log('ALL CHECKS PASSED');
