"""Meta-test: prove audit_empty catches each defect class and never cries wolf.

Four defects are planted, one per scratch copy under /tmp, and the auditor must
report the matching class and exit 1. The untouched copy must exit 0 with all
counts zero (negative control, no false positives). The workspace file is hashed
before and after to prove it was never touched.
"""
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
AUDIT = os.path.join(ROOT, "src", "audit_empty.py")


def sha(path):
    return hashlib.sha256(open(path, "rb").read()).hexdigest()


def run(path):
    return subprocess.run([sys.executable, AUDIT, path], capture_output=True, text=True)


def plant_empty_table(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["09_EMPLOYEES"]
    tbl = next(iter(ws.tables.values()))
    for row in list(ws[tbl.ref])[1:]:
        for cell in (row if isinstance(row, tuple) else (row,)):
            cell.value = None
    wb.save(path)


def plant_header_without_data(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["04_PARAMS"]
    ws.cell(row=4, column=ws.max_column + 1, value="ZZ orphan header for test")
    wb.save(path)


def plant_dead_name(path):
    wb = openpyxl.load_workbook(path)
    wb.defined_names.add(DefinedName("ZZ_DEAD_RANGE", attr_text="'00_READ_ME'!$ZZ$200:$ZZ$201"))
    wb.save(path)


def plant_empty_list(path):
    wb = openpyxl.load_workbook(path)
    ws = wb["03_TOGGLES"]
    dv = DataValidation(type="list", formula1="'00_READ_ME'!$ZY$200:$ZY$201", allow_blank=True)
    dv.add("Z50")
    ws.add_data_validation(dv)
    wb.save(path)


def plant_placeholder(path):
    wb = openpyxl.load_workbook(path)
    wb["04_PARAMS"]["Z60"] = "TODO fill this later"
    wb.save(path)


CASES = [("empty_tables", plant_empty_table), ("header_without_data", plant_header_without_data),
         ("dead_names", plant_dead_name), ("empty_list_sources", plant_empty_list),
         ("placeholder_text", plant_placeholder)]


def main():
    before = sha(SRC)
    ok = True
    tmpdir = tempfile.mkdtemp(prefix="empty_meta_")

    clean = os.path.join(tmpdir, "clean.xlsx")
    shutil.copy2(SRC, clean)
    r = run(clean)
    clean_ok = r.returncode == 0 and "result=PASS" in r.stdout
    print("negative control (clean copy):", "PASS" if clean_ok else "FAIL")
    ok &= clean_ok

    for key, plant in CASES:
        copy = os.path.join(tmpdir, f"{key}.xlsx")
        shutil.copy2(SRC, copy)
        plant(copy)
        r = run(copy)
        hit = r.returncode == 1 and f"{key}=" in r.stdout and f"{key}=0" not in r.stdout
        print(f"{key}: {'caught' if hit else 'MISSED'}")
        if not hit:
            print(r.stdout[-400:], r.stderr[-400:])
        ok &= hit

    after = sha(SRC)
    print("workspace file untouched:", before == after)
    ok &= before == after
    print("empty-audit meta:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
