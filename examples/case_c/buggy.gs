function aggregateSales(values) {
  var totals = {};
  for (var i = 1; i < values.length - 1; i++) {
    var row = values[i];
    if (row[3] !== '確定') continue;
    var category = row[1];
    if (!totals[category]) totals[category] = 0;
    totals[category] += row[2];
  }
  return totals;
}

function writeSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getSheetByName('売上');
  var dst = ss.getSheetByName('集計');
  var totals = aggregateSales(src.getDataRange().getValues());
  var rows = Object.keys(totals).map(function (k) { return [k, totals[k]]; });
  dst.getRange(2, 1, rows.length, 2).setValues(rows);
}
