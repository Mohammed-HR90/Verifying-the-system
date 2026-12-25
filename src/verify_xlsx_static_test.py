#!/usr/bin/env python3
"""Meta-test: prove verify_xlsx_static catches each planted repair cause.

Five defects are planted, one per scratch copy, and the checker must report the
matching area and exit 1. The untouched copy must exit 0 (negative control).
The workspace file is hashed before and after to prove it was never touched.
"""
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
CHECKER = os.path.join(ROOT, "src", "verify_xlsx_static.py")


def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def run(path, report):
    return subprocess.run([sys.executable, CHECKER, path, report],
                          capture_output=True, text=True)


def plant_leading_equals(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["03_TOGGLES"]
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1="=Y,N", allow_blank=True)
    dv.add("Z50")
    ws.add_data_validation(dv)
    wb.save(path)


def plant_missing_sheet(path):
    wb = openpyxl.load_workbook(path)
    wb["03_TOGGLES"]["Z60"] = "='GHOSTSHEET'!A1"
    wb.save(path)


def plant_unknown_xlfn(path):
    wb = openpyxl.load_workbook(path)
    wb["03_TOGGLES"]["Z61"] = "=_xlfn.GHOSTFUNC(A1)"
    wb.save(path)


def plant_broken_hyperlink(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["03_TOGGLES"]
    ws["Z99"].hyperlink = Hyperlink(ref="Z99", location="GHOSTSHEET!A1")
    wb.save(path)


def plant_overlapping_merge(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["03_TOGGLES"]
    ws.merge_cells("Z90:AA91")
    ws.merge_cells("AA90:AB91")
    wb.save(path)


CASES = [
    ("validation", plant_leading_equals, "validation"),
    ("refs", plant_missing_sheet, "refs"),
    ("xlfn", plant_unknown_xlfn, "xlfn"),
    ("hyperlinks", plant_broken_hyperlink, "hyperlinks"),
    ("merges", plant_overlapping_merge, "merges"),
]


def main():
    before = sha(SRC)
    ok = True
    tmpdir = tempfile.mkdtemp(prefix="static_meta_")

    clean = os.path.join(tmpdir, "clean.xlsx")
    shutil.copy2(SRC, clean)
    clean_report = os.path.join(tmpdir, "clean.json")
    r = run(clean, clean_report)
    clean_ok = r.returncode == 0
    print("negative control (clean copy):", "PASS" if clean_ok else "FAIL")
    ok &= clean_ok
    if not clean_ok:
        print(r.stdout[-300:], r.stderr[-300:])

    for key, plant, area in CASES:
        copy = os.path.join(tmpdir, f"{key}.xlsx")
        report = os.path.join(tmpdir, f"{key}.json")
        shutil.copy2(SRC, copy)
        plant(copy)
        r = run(copy, report)
        hit = False
        if os.path.isfile(report):
            import json
            data = json.load(open(report))
            hit = any(f.get("area") == area for f in data.get("findings", [])
                      if f.get("severity") == "ERROR")
        caught = r.returncode != 0 and hit
        print(f"{key}: {'caught' if caught else 'MISSED'}")
        if not caught:
            print(r.stdout[-400:], r.stderr[-400:])
        ok &= caught

    after = sha(SRC)
    print("workspace file untouched:", before == after)
    ok &= before == after
    print("static-check meta:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
