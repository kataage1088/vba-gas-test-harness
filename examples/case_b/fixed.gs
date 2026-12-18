function buildLedgerRows(values) {
  var out = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    if (row[0] === '' && row[1] === '') continue;
    // Source order: date, customer, product, qty, unit price.
    // Ledger order: date, product, customer, qty, amount.
    out.push([row[0], row[2], row[1], row[3], row[3] * row[4]]);
  }
  return out;
}

function transferOrders() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getSheetByName('注文');
  var dst = ss.getSheetByName('台帳');
  var values = src.getDataRange().getValues();
  var rows = buildLedgerRows(values);
  dst.getRange(2, 1, rows.length, 5).setValues(rows);
}
