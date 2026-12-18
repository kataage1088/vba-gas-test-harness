# VBA・GAS不具合修正の検証ハーネス｜実行ツールと模擬ケース3件

Excel VBAとGoogle Apps Script（GAS）の不具合を、
「再現 → 原因特定 → 修正 → 回帰確認」の順で直すための
検証ツールと模擬ケースです。

かたあげ（kataage1088）の技術デモとして公開しています。
模擬ケースのデータはすべてダミーです。実案件の事例ではなく、
納品実績を示すものでもありません。
検証は代替環境（LibreOffice／Node上のモック）で行っており、
Excel実機や実Google Sheetsでの動作確認ではありません。

## 模擬ケース3件の前後比較

| ケース | 症状 | 修正前の実測 | 修正後の実測 |
|---|---|---|---|
| A: VBA集計 | キャンセル行でゼロ除算 | エラー11（Division by zero）で停止 | りんご 8個/1,200円/平均150円、みかん 10個/1,000円/平均100円。期待集計と一致 |
| B: GAS転記 | 転記時に顧客名と商品名の列がずれる | 台帳の列が入れ替わって転記される | 3件とも期待台帳と一致。空行はスキップ |
| C: GAS集計 | 最終行が集計から漏れる | 文具の7,200円が合計に入らない | 食品13,000円、日用品4,500円、文具7,200円。期待合計と一致し、仮行は除外 |

期待値はケースごとに事前に定義し、修正前コードが
実際に不具合を再現することと、修正後コードが期待値と
一致することの両方を確認しています。

実行方法:

```bash
python3 scripts/run_mock_cases.py
```

全ケースと数式監査デモ（意図的に置いた #DIV/0! の検出）が
通ると `ALL MOCK CASES PASSED` と表示され、終了コード0になります。
1件でも失敗すると終了コードは非0です。

実測環境: Python 3.12.3、openpyxl 3.1.2、
LibreOffice 24.2.7.2、Node.js v24.22.1。
必要なものは Python 3、openpyxl、LibreOffice、Node.js です。

## 何ができるか

- VBA: LibreOffice headlessのVBA互換モード（部分互換）で
  マクロを実行し、エラー番号と実行後のシート値をJSONで返す。
  エラー番号はこの環境での値です
- GAS: Node上のSpreadsheetAppスタブで入口関数を通して実行し、
  書き込み後のシートを期待値と比較する。
  スタブの実装範囲は getRange、getDataRange、getValues、
  setValues、appendRow、getLastRow、clear、getSheetByName、
  Logger、Utilities.formatDate（基本形）です。
  実環境の完全な再現ではありません
- 数式監査: 数式一覧、再計算後のエラーセル、
  キャッシュ値と再計算値が食い違うセルを報告する。
  食い違いは誤計算の断定ではなく、確認候補です
- ブック検証: LibreOfficeで再計算し、数式セルの計算値と
  エラー値を一覧する。納品前の最終確認用です

## 検証環境の限界（正直な明示）

- LibreOfficeで動いたことは、Excel実機で動いたことではありません。
  COM依存（Scripting.Dictionary、FileSystemObject等）は
  このハーネスの対象外です
- GASスタブは実環境の権限、トリガー、クォータ、
  SpreadsheetApp以外のサービスを再現しません。
  日付セルは、実環境ではDateオブジェクトで返る点に注意が必要です
- 数式監査はLibreOfficeの計算エンジンによる再計算です。
  Excelと結果が変わる関数もあります
- 最終確認は、利用者のExcel／Googleスプレッドシート環境で
  行う前提です

## 実行時の注意

このハーネスはサンドボックスではありません。
渡したマクロやスクリプトは、そのまま実行されます。
信頼できないコードには使わないでください。
同梱の模擬ケースは、専用プロファイルと一時ファイルだけを使い、
元のファイルや通常プロファイルを変更しません。

## 使い方の例

```bash
# VBAマクロを実行して結果をJSONで受け取る
python3 scripts/lo_vba_run.py --data book.xlsx --bas fixed.bas \
  --entry AggregateSales --sheet 集計

# 数式を監査する
python3 scripts/formula_audit.py book.xlsx

# ブックを再計算して数式セルの値を一覧する
python3 scripts/verify_workbook.py book.xlsx
```

## ライセンス

MIT License（LICENSEファイルを参照）。
