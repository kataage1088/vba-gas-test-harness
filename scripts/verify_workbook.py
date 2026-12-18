#!/usr/bin/env python3
"""Verify an .xlsx workbook by recalculating it in LibreOffice headless.

Usage: verify_workbook.py <file.xlsx> [--cells Sheet!A1,Sheet!B2]

Recalculates all formulas with LibreOffice, then reports the computed
value of every formula cell (or only the cells given with --cells).
Exits non-zero if any formula cell computes to an error value.
This catches broken formulas before a spreadsheet is delivered to a
Fiverr buyer. It does not run Excel VBA macros (LibreOffice Basic is
not VBA); macro logic still needs separate review.
"""
import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

ERROR_VALUES = {
    "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#N/A",
    "#NUM!", "#NULL!", "#GETTING_DATA",
}


def recalculate(src: Path) -> Path:
    tmp = Path(tempfile.mkdtemp(prefix="xlsx-verify-"))
    proc = subprocess.run(
        ["soffice", "--headless", "--calc", "--convert-to", "xlsx",
         "--outdir", str(tmp), str(src)],
        capture_output=True, text=True, timeout=180,
    )
    out = tmp / (src.stem + ".xlsx")
    if proc.returncode != 0 or not out.exists():
        raise RuntimeError(
            f"LibreOffice conversion failed: {proc.stdout} {proc.stderr}")
    return out


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--cells", default="",
                    help="comma-separated Sheet!Cell list to report")
    args = ap.parse_args()

    src = Path(args.file).expanduser().resolve()
    if not src.exists():
        print(f"not found: {src}")
        return 2

    formula_cells = []
    wb_formulas = openpyxl.load_workbook(src, data_only=False)
    for ws in wb_formulas.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formula_cells.append((ws.title, cell.coordinate,
                                          cell.value))

    recalced = recalculate(src)
    wb_values = openpyxl.load_workbook(recalced, data_only=True)

    wanted = None
    if args.cells:
        wanted = set()
        for item in args.cells.split(","):
            sheet, _, coord = item.partition("!")
            wanted.add((sheet.strip(), coord.strip().upper()))

    errors = 0
    checked = 0
    for sheet, coord, formula in formula_cells:
        if wanted and (sheet, coord) not in wanted:
            continue
        value = wb_values[sheet][coord].value
        checked += 1
        flag = ""
        if isinstance(value, str) and value in ERROR_VALUES:
            flag = "  <-- ERROR"
            errors += 1
        print(f"{sheet}!{coord} = {value!r}   [{formula}]{flag}")

    if wanted:
        found = {(s, c) for s, c, _ in formula_cells}
        for sheet, coord in sorted(wanted - found):
            value = wb_values[sheet][coord].value
            print(f"{sheet}!{coord} = {value!r}   [not a formula cell]")

    print(f"checked {checked} formula cells, {errors} errors")
    shutil.rmtree(recalced.parent, ignore_errors=True)
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
