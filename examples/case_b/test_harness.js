// Case B (GAS transfer misalignment) through the entry function
// transferOrders(), using the SpreadsheetApp stub. Original mock case:
'use strict';
const path = require('path');
const { createSpreadsheet, runGas } = require('../../scripts/gas_harness');

const MOCK = __dirname;

function seed() {
  return createSpreadsheet({
    '注文': [
      ['注文日', '顧客名', '商品名', '数量', '単価'],
      ['2026-11-02', '佐藤商店', 'ノートPCスタンド', 2, 3000],
      ['2026-11-03', '鈴木電機', 'ワイヤレスマウス', 5, 2500],
      ['', '', '', '', ''],
      ['2026-11-04', '佐藤商店', 'USBハブ', 3, 1800],
    ],
    '台帳': [['注文日', '商品名', '顧客名', '数量', '金額']],
  });
}

const expected = [
  ['注文日', '商品名', '顧客名', '数量', '金額'],
  ['2026-11-02', 'ノートPCスタンド', '佐藤商店', 2, 6000],
  ['2026-11-03', 'ワイヤレスマウス', '鈴木電機', 5, 12500],
  ['2026-11-04', 'USBハブ', '佐藤商店', 3, 5400],
];

let ss = seed();
runGas([path.join(MOCK, 'buggy.gs')], 'transferOrders', ss);
const buggy = ss.getSheetByName('台帳').getDataRange().getValues();
console.log('buggy ledger:', JSON.stringify(buggy));
if (JSON.stringify(buggy) === JSON.stringify(expected)) {
  console.error('FAIL: buggy version unexpectedly matched expected');
  process.exit(1);
}
console.log('buggy: misalignment reproduced through transferOrders()');

ss = seed();
runGas([path.join(MOCK, 'fixed.gs')], 'transferOrders', ss);
const fixed = ss.getSheetByName('台帳').getDataRange().getValues();
console.log('fixed ledger:', JSON.stringify(fixed));
if (JSON.stringify(fixed) !== JSON.stringify(expected)) {
  console.error('FAIL: fixed version does not match expected');
  process.exit(1);
}
console.log('fixed: ledger matches expected, blank row skipped');
console.log('ALL CHECKS PASSED');
