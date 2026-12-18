#!/usr/bin/env python3
"""Audit spreadsheet formulas: extract with openpyxl, recalculate with
LibreOffice headless, and report formula cells, error values, and cells
whose stored (cached) value disagrees with the recalculated value.

Why: openpyxl reads formulas OR cached values, never computes. A workbook
sent by a client can carry stale cached values that hide a broken formula.
LibreOffice recalculation exposes #DIV/0! / #VALUE! / #REF! etc. Note that
LibreOffice's calculation engine is not Excel's: volatile functions, some
array formulas, and locale-specific functions can differ. Treat a clean
audit as "no error found under LibreOffice recalculation", not as proof
the file is correct in Excel.

Usage: formula_audit.py book.xlsx [--json]
Exit code: 0 = no error cells, 2 = error cells found, 1 = failure.
"""
import argparse
import json
import os
import subprocess
import sys
import tempfile

PROFILE = os.environ.get("LO_VBA_PROFILE", "/tmp/lo_vba_profile")
ERRORS = ("#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
          "#NULL!", "Err:")


def recalculate(path, workdir):
    """Convert xlsx -> xlsx through LibreOffice so formulas are computed
    and cached values written. Returns path of recalculated file."""
    subprocess.run(
        ["soffice", f"-env:UserInstallation=file://{PROFILE}",
         "--headless", "--norestore", "--convert-to", "xlsx", path,
         "--outdir", workdir],
        capture_output=True, timeout=180, check=True)
    base = os.path.splitext(os.path.basename(path))[0] + ".xlsx"
    return os.path.join(workdir, base)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("book")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    import openpyxl

    src = os.path.abspath(args.book)
    wb_f = openpyxl.load_workbook(src, data_only=False)
    wb_cached = openpyxl.load_workbook(src, data_only=True)
    with tempfile.TemporaryDirectory(prefix="formula_audit_") as td:
        # Avoid name collision when converting into the temp dir.
        import shutil
        staged = os.path.join(td, "input.xlsx")
        shutil.copy(src, staged)
        outdir = os.path.join(td, "out")
        os.makedirs(outdir)
        recalc_path = recalculate(staged, outdir)
        wb_r = openpyxl.load_workbook(recalc_path, data_only=True)

        formulas, errors, stale = [], [], []
        for ws in wb_f.worksheets:
            ws_c = wb_cached[ws.title]
            ws_r = wb_r[ws.title] if ws.title in wb_r.sheetnames else None
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type != "f":
                        continue
                    coord = f"{ws.title}!{cell.coordinate}"
                    recalc = ws_r[cell.coordinate].value if ws_r else None
                    cached = ws_c[cell.coordinate].value
                    formulas.append({"cell": coord, "formula": cell.value,
                                     "cached": cached, "recalculated": recalc})
                    if isinstance(recalc, str) and recalc.startswith(ERRORS):
                        errors.append({"cell": coord, "formula": cell.value,
                                       "error": recalc})
                    elif (cached is not None and recalc is not None
                          and cached != recalc
                          and not (isinstance(cached, (int, float))
                                   and isinstance(recalc, (int, float))
                                   and abs(cached - recalc) < 1e-9)):
                        stale.append({"cell": coord, "formula": cell.value,
                                      "cached": cached,
                                      "recalculated": recalc})
    report = {"book": src, "engine": "LibreOffice recalculation "
              "(not Microsoft Excel)", "formula_count": len(formulas),
              "errors": errors, "stale_cached_values": stale,
              "formulas": formulas}
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2, default=str))
    else:
        print(f"formulas: {len(formulas)}  errors: {len(errors)}  "
              f"stale cached: {len(stale)}")
        for e in errors:
            print(f"  ERROR {e['cell']} {e['formula']} -> {e['error']}")
        for s in stale:
            print(f"  STALE {s['cell']} {s['formula']} cached={s['cached']} "
                  f"recalculated={s['recalculated']}")
    return 2 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
