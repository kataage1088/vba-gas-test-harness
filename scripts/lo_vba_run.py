#!/usr/bin/env python3
"""Run a VBA Sub in LibreOffice headless (VBA compatibility mode) and report.

Builds an ODS workbook from an .xlsx/.ods data file, injects the given .bas
code as a Basic module (Option VBASupport 1), runs the entry Sub through a
harness wrapper that captures Err/Error$, saves the document, and dumps the
resulting sheet values as JSON.

This is LibreOffice Basic execution, NOT Microsoft Excel. COM objects such as
Scripting.Dictionary do not exist on Linux LibreOffice (error 323); the
script warns when it sees them. See SKILL.md for the dictionary shim pattern
and for how to describe this verification honestly to clients.

Usage:
  lo_vba_run.py --data book.xlsx --bas code.bas --entry AggregateSales
  lo_vba_run.py --data book.xlsx --bas code.bas --entry Main --sheet 集計

Exit code: 0 = macro completed, 2 = macro raised an error (still a valid
reproduction result), 1 = harness failure (macro never ran / timeout).
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape

PROFILE = os.environ.get("LO_VBA_PROFILE", "/tmp/lo_vba_profile")
COM_PATTERNS = ["Scripting.Dictionary", "Scripting.FileSystemObject",
                "ADODB.", "MSXML2.", "WScript.", "Outlook.Application",
                "Word.Application", "PowerPoint.Application"]


def ensure_profile():
    """Create the isolated LO profile once and set macro security to low.

    Only this throwaway profile is relaxed; the user's default profile and
    macro security settings are never touched.
    """
    marker = os.path.join(PROFILE, ".vba_harness_ready")
    if os.path.exists(marker):
        return
    os.makedirs(PROFILE, exist_ok=True)
    # First run creates the profile skeleton.
    with tempfile.TemporaryDirectory() as td:
        dummy = os.path.join(td, "dummy.csv")
        with open(dummy, "w") as f:
            f.write("a\n1\n")
        subprocess.run(
            ["soffice", f"-env:UserInstallation=file://{PROFILE}",
             "--headless", "--norestore", "--convert-to", "ods", dummy,
             "--outdir", td],
            capture_output=True, timeout=120)
    xcu = os.path.join(PROFILE, "user", "registrymodifications.xcu")
    with open(xcu, encoding="utf-8") as f:
        s = f.read()
    if "MacroSecurityLevel" not in s:
        item = (' <item oor:path="/org.openoffice.Office.Common/Security/'
                'Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse">'
                '<value>0</value></prop></item>\n')
        s = s.replace("</oor:items>", item + "</oor:items>")
        with open(xcu, "w", encoding="utf-8") as f:
            f.write(s)
    with open(marker, "w") as f:
        f.write("ready\n")


def to_ods(data_path, workdir):
    if data_path.lower().endswith(".ods"):
        dst = os.path.join(workdir, "book.ods")
        shutil.copy(data_path, dst)
        return dst
    subprocess.run(
        ["soffice", f"-env:UserInstallation=file://{PROFILE}",
         "--headless", "--norestore", "--convert-to", "ods", data_path,
         "--outdir", workdir],
        capture_output=True, timeout=120, check=True)
    base = os.path.splitext(os.path.basename(data_path))[0] + ".ods"
    return os.path.join(workdir, base)


def inject_macro(src_ods, dst_ods, basic_code):
    module_xba = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD '
        'OfficeDocument 1.0//EN" "module.dtd">\n'
        '<script:module xmlns:script="http://openoffice.org/2000/script" '
        'script:name="Module1" script:language="StarBasic">'
        + escape(basic_code) + "</script:module>")
    script_lb = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD '
        'OfficeDocument 1.0//EN" "library.dtd">\n'
        '<library:library xmlns:library="http://openoffice.org/2000/library" '
        'library:name="Standard" library:readonly="false" '
        'library:passwordprotected="false">\n'
        ' <library:element library:name="Module1"/>\n</library:library>')
    script_lc = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<!DOCTYPE library:libraries PUBLIC "-//OpenOffice.org//DTD '
        'OfficeDocument 1.0//EN" "libraries.dtd">\n'
        '<library:libraries xmlns:library="http://openoffice.org/2000/library" '
        'xmlns:xlink="http://www.w3.org/1999/xlink">\n'
        ' <library:library library:name="Standard" library:link="false"/>\n'
        '</library:libraries>')
    zin = zipfile.ZipFile(src_ods)
    manifest = zin.read("META-INF/manifest.xml").decode("utf-8")
    adds = "".join(
        f' <manifest:file-entry manifest:full-path="{p}" '
        f'manifest:media-type="text/xml"/>\n'
        for p in ["Basic/script-lc.xml", "Basic/Standard/script-lb.xml",
                  "Basic/Standard/Module1.xba"])
    adds += (' <manifest:file-entry manifest:full-path="Basic/" '
             'manifest:media-type="application/binary"/>\n'
             ' <manifest:file-entry manifest:full-path="Basic/Standard/" '
             'manifest:media-type="application/binary"/>\n')
    manifest = manifest.replace("</manifest:manifest>",
                                adds + "</manifest:manifest>")
    with zipfile.ZipFile(dst_ods, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "META-INF/manifest.xml":
                data = manifest.encode("utf-8")
            if item.filename == "mimetype":
                zout.writestr(zipfile.ZipInfo("mimetype"), data,
                              zipfile.ZIP_STORED)
            else:
                zout.writestr(item.filename, data)
        zout.writestr("Basic/script-lc.xml", script_lc)
        zout.writestr("Basic/Standard/script-lb.xml", script_lb)
        zout.writestr("Basic/Standard/Module1.xba", module_xba)
    zin.close()


def build_module(bas_code, entry, result_path):
    lines = [l for l in bas_code.splitlines()
             if not l.startswith("Attribute ")]
    code = "\n".join(lines)
    header = ""
    if "Option VBASupport" not in code:
        header += "Option VBASupport 1\n"
    if "Option Compatible" not in code:
        header += "Option Compatible\n"
    # Save first, then write the result file: the Python side polls for the
    # result file and kills soffice, because StarDesktop.terminate() does
    # not reliably exit a headless process that was given a macro URL.
    wrapper = f'''
Sub __HarnessRun
    On Error GoTo __HarnessErr
    {entry}
    ThisComponent.store()
    Dim __f As Integer
    __f = FreeFile
    Open "{result_path}" For Output As #__f
    Print #__f, "STATUS=OK"
    Close #__f
    StarDesktop.terminate()
    Exit Sub
__HarnessErr:
    Dim __errNo As Long, __errMsg As String
    __errNo = Err
    __errMsg = Error$
    ThisComponent.store()
    Dim __g As Integer
    __g = FreeFile
    Open "{result_path}" For Output As #__g
    Print #__g, "STATUS=ERROR"
    Print #__g, "ERR=" & __errNo
    Print #__g, "MSG=" & __errMsg
    Close #__g
    StarDesktop.terminate()
End Sub
'''
    return header + code + wrapper


def dump_sheets(ods_path, workdir, only_sheet=None):
    subprocess.run(
        ["soffice", f"-env:UserInstallation=file://{PROFILE}",
         "--headless", "--norestore", "--convert-to", "xlsx", ods_path,
         "--outdir", workdir],
        capture_output=True, timeout=120)
    base = os.path.splitext(os.path.basename(ods_path))[0] + ".xlsx"
    xlsx = os.path.join(workdir, base)
    if not os.path.exists(xlsx):
        return {}
    import openpyxl
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    out = {}
    for ws in wb.worksheets:
        if only_sheet and ws.title != only_sheet:
            continue
        rows = []
        for row in ws.iter_rows(values_only=True):
            if all(v is None for v in row):
                continue
            rows.append(list(row))
        out[ws.title] = rows
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", required=True, help="xlsx/ods with input sheets")
    ap.add_argument("--bas", required=True, help=".bas file with the VBA code")
    ap.add_argument("--entry", required=True, help="Sub name to run")
    ap.add_argument("--sheet", help="only dump this sheet")
    ap.add_argument("--timeout", type=int, default=60)
    args = ap.parse_args()

    bas_code = open(args.bas, encoding="utf-8").read()
    code_only = "\n".join(l for l in bas_code.splitlines()
                          if not l.lstrip().startswith("'"))
    warnings = [p for p in COM_PATTERNS if p in code_only]
    ensure_profile()

    with tempfile.TemporaryDirectory(prefix="lo_vba_") as td:
        ods = to_ods(os.path.abspath(args.data), td)
        result_path = os.path.join(td, "result.txt")
        module = build_module(bas_code, args.entry, result_path)
        run_ods = os.path.join(td, "run.ods")
        inject_macro(ods, run_ods, module)
        import time
        proc = subprocess.Popen(
            ["soffice", f"-env:UserInstallation=file://{PROFILE}",
             "--headless", "--norestore", "--nologo", run_ods,
             "macro://./Standard.Module1.__HarnessRun"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
            start_new_session=True)
        timed_out = True
        deadline = time.time() + args.timeout
        while time.time() < deadline:
            if os.path.exists(result_path):
                timed_out = False
                break
            if proc.poll() is not None:
                timed_out = False
                break
            time.sleep(0.25)
        # Result file is written after store(), so the document on disk is
        # final; kill the process group instead of waiting for terminate().
        try:
            os.killpg(proc.pid, 9)
        except (ProcessLookupError, PermissionError):
            pass
        # The soffice launcher script can leave soffice.bin behind; a stale
        # instance on the same profile makes the next run exit instantly.
        subprocess.run(["pkill", "-9", "soffice.bin"], capture_output=True)
        time.sleep(0.5)
        try:
            out, err = proc.communicate(timeout=10)
        except subprocess.TimeoutExpired:
            out, err = "", ""

        class _Proc:
            stdout, stderr = out, err
        proc = _Proc()

        report = {"entry": args.entry, "engine": "LibreOffice Basic "
                  "(Option VBASupport 1) - not Microsoft Excel",
                  "com_warnings": warnings, "timed_out": timed_out}
        if not os.path.exists(result_path):
            report["status"] = "HARNESS_FAILURE"
            report["note"] = ("macro produced no result file: likely a "
                              "compile error in the module (unsupported "
                              "type/API) or macro security. Bisect the code "
                              "or check COM warnings.")
            if proc is not None:
                report["soffice_stdout"] = proc.stdout[-2000:]
                report["soffice_stderr"] = proc.stderr[-2000:]
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 1
        fields = {}
        with open(result_path, encoding="utf-8", errors="replace") as f:
            for line in f:
                if "=" in line:
                    k, v = line.rstrip("\n").split("=", 1)
                    fields[k] = v
        report["status"] = fields.get("STATUS", "UNKNOWN")
        if report["status"] == "ERROR":
            report["err_number"] = fields.get("ERR")
            report["err_message"] = fields.get("MSG")
        report["sheets"] = dump_sheets(run_ods, td, args.sheet)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0 if report["status"] == "OK" else 2


if __name__ == "__main__":
    sys.exit(main())
