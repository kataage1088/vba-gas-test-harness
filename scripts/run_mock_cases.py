#!/usr/bin/env python3
"""Run all three mock cases end to end and print PASS/FAIL per check.

Case A: VBA in LibreOffice headless (buggy must raise error 11, fixed must
        produce りんご 8/1200/150, みかん 10/1000/100, no ぶどう row).
Case B: GAS transfer through SpreadsheetApp stub (entry function).
Case C: GAS aggregation through SpreadsheetApp stub (entry function).
Plus a formula-audit demo (must flag the #DIV/0! cell).

Run after changing any script in this skill. Exit 0 only if all pass.
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
failures = []


def check(name, ok, detail=""):
    print(f"[{'PASS' if ok else 'FAIL'}] {name} {detail}")
    if not ok:
        failures.append(name)


def run(cmd):
    p = subprocess.run(cmd, capture_output=True, text=True)
    return p.returncode, p.stdout, p.stderr


def main():
    with tempfile.TemporaryDirectory() as td:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "売上データ"
        for r in [["注文日", "商品名", "数量", "単価", "区分"],
                  ["2026-11-02", "りんご", 5, 150, "通常"],
                  ["2026-11-03", "みかん", 10, 100, "通常"],
                  ["2026-11-04", "りんご", 3, 150, "通常"],
                  ["2026-11-05", "ぶどう", 0, 800, "キャンセル"],
                  ["2026-11-06", "みかん", 4, 100, "キャンセル"]]:
            ws.append(r)
        wb.create_sheet("集計")
        data = os.path.join(td, "case_a.xlsx")
        wb.save(data)

        for label, bas, want_status, want_err in [
                ("A buggy", "examples/case_a/buggy_lo.bas", "ERROR", "11"),
                ("A fixed", "examples/case_a/fixed_lo.bas", "OK", None)]:
            rc, out, _ = run([sys.executable,
                              os.path.join(HERE, "lo_vba_run.py"),
                              "--data", data, "--bas",
                              os.path.join(SKILL, bas),
                              "--entry", "AggregateSales", "--sheet", "集計"])
            rep = json.loads(out)
            check(f"case {label} status", rep["status"] == want_status,
                  f"(got {rep['status']})")
            if want_err:
                check(f"case {label} error number",
                      rep.get("err_number") == want_err,
                      f"(got {rep.get('err_number')}: "
                      f"{rep.get('err_message')})")
            if label == "A fixed":
                rows = rep["sheets"]["集計"]
                check("case A fixed values",
                      rows[1] == ["りんご", 8, 1200, 150]
                      and rows[2] == ["みかん", 10, 1000, 100]
                      and len(rows) == 3, f"(got {rows})")

    for label, test in [("B", "examples/case_b/test_harness.js"),
                        ("C", "examples/case_c/test_harness.js")]:
        rc, out, err = run(["node", os.path.join(SKILL, test)])
        check(f"case {label} GAS harness", rc == 0
              and "ALL CHECKS PASSED" in out, err.strip()[:200])

    with tempfile.TemporaryDirectory() as td:
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "集計"
        ws.append(["商品", "数量", "金額", "平均"])
        ws.append(["りんご", 8, 1200, "=C2/B2"])
        ws.append(["ぶどう", 0, 0, "=C3/B3"])
        demo = os.path.join(td, "demo.xlsx")
        wb.save(demo)
        rc, out, _ = run([sys.executable,
                          os.path.join(HERE, "formula_audit.py"), demo])
        check("formula audit flags #DIV/0!", rc == 2 and "#DIV/0!" in out,
              f"(rc={rc})")

    print("ALL MOCK CASES PASSED" if not failures
          else f"FAILURES: {failures}")
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
