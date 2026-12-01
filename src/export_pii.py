"""G-13 controls that a .xlsx can actually carry.

Row-level permissions are impossible in a macro-free workbook, so this module
delivers the three controls that are real:

1. `write_pii` — a separate, protected extract holding only the identity and
   contact fields (no formulas, no payroll figures), so the personal data can be
   stored and shared under its own control.
2. `write_protected` — a distribution copy of the workbook in which every sheet
   is protected: formula cells stay locked and every other cell stays editable,
   with row insertion/deletion allowed so data entry still works.
3. `--hide-pii` — optionally hide the employee sheet in that distribution copy.

The working workbook itself is left untouched: protection and hiding belong to
the copy you hand out, not to the file you work in every day.

The password is never stored in the source. It comes from
$EG_HRIS_PROTECT_PASSWORD; with it unset the sheets are still protected but
without a password, which prevents accidental edits, not a determined reader.
Sheet protection is not encryption.
"""
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

import spec

SRC_SHEET = "09_EMPLOYEES"
HEADER_ROW = 4
NAVY = "1F3864"
AMBER = "FFE699"

# Identity and contact fields only. Payroll amounts are deliberately excluded.
PII_HEADERS = [
    "كود الموظف / Emp ID",
    "الاسم عربي / Name AR",
    "Name EN",
    "النوع / Sex",
    "تاريخ الميلاد / DOB",
    "الجنسية / Nationality",
    "الرقم القومي / NID (14)",
    "جواز السفر / Passport",
    "الحالة الاجتماعية / Marital",
    "إعاقة؟ / PWD (Y/N)",
    "عدد المُعالين / Dependents",
    "البريد / Email",
    "الهاتف / Phone",
]

PII_NAME = "EG_HRIS_v2026.1_PII.xlsx"
PROTECTED_NAME = "EG_HRIS_v2026.1_Protected.xlsx"


def pii_rows(book):
    """[(header, cell value)] rows of personal data, selected by header text."""
    ws = book[SRC_SHEET]
    columns = {}
    for c in range(1, ws.max_column + 1):
        header = ws.cell(row=HEADER_ROW, column=c).value
        if header in PII_HEADERS:
            columns[header] = c
    missing = [h for h in PII_HEADERS if h not in columns]
    if missing:
        raise RuntimeError(f"PII export: headers missing from {SRC_SHEET}: {missing}")
    rows = []
    for r in range(HEADER_ROW + 1, ws.max_row + 1):
        key = ws.cell(row=r, column=1).value
        if isinstance(key, str) and key.startswith("EMP-"):
            rows.append([ws.cell(row=r, column=columns[h]).value for h in PII_HEADERS])
    return rows


def write_pii(book, out_dir, password=None):
    """Write the protected personal-data extract; returns its path."""
    rows = pii_rows(book)
    out = openpyxl.Workbook()
    ws = out.active
    ws.title = "PII_REGISTER"

    ws.cell(row=1, column=1, value=
            "سجل البيانات الشخصية الحسّاسة — نسخة منفصلة | Sensitive personal data — separate controlled copy")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(PII_HEADERS))
    c = ws.cell(row=1, column=1)
    c.font = Font(name="Calibri", bold=True, size=13, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.cell(row=2, column=1, value=(
        "بيانات شخصية محمية. تُحفظ في موقع مقيّد ولا تُرسَل بالبريد. مَن يملك كلمة مرور الورقة يرى كل ما فيها — "
        "الحماية تمنع التعديل العابر ولا تُشفّر الملف. | Protected personal data: keep it in a restricted location, "
        "never email it. A sheet password prevents casual edits; it does not encrypt the file."))
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(PII_HEADERS))
    c = ws.cell(row=2, column=1)
    c.font = Font(name="Calibri", size=9, color="7F6000")
    c.fill = PatternFill("solid", fgColor=AMBER)
    c.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    ws.row_dimensions[2].height = 44

    ws.cell(row=3, column=1, value=(
        f"المصدر / Source: EG_HRIS_v2026.1.xlsx · الإصدار / Version: {spec.WB_VERSION}"
        f" · السجلات / Records: {len(rows)} · مستخرج للقراءة فقط بلا معادلات | read-only extract, no formulas"))
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(PII_HEADERS))
    ws.cell(row=3, column=1).font = Font(name="Calibri", size=9, italic=True, color="404040")

    for i, header in enumerate(PII_HEADERS, start=1):
        c = ws.cell(row=5, column=i, value=header)
        c.font = Font(name="Calibri", bold=True, size=9, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = 22 if i > 2 else 26
    ws.row_dimensions[5].height = 34

    for r_off, values in enumerate(rows):
        for c_off, value in enumerate(values, start=1):
            c = ws.cell(row=6 + r_off, column=c_off, value=value)
            c.font = Font(name="Calibri", size=9)
            c.alignment = Alignment(vertical="top", wrap_text=(c_off in (2, 3)))

    last = 5 + len(rows)
    table = Table(displayName="tblPII", ref=f"A5:{get_column_letter(len(PII_HEADERS))}{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True,
                                          showColumnStripes=False, showFirstColumn=False,
                                          showLastColumn=False)
    ws.add_table(table)
    ws.freeze_panes = "A6"

    # a read-only extract: every cell locked, sheet protected
    ws.protection.sheet = True
    if password:
        ws.protection.password = password
    if password:
        out.security.lockStructure = True
        out.security.workbookPassword = password
    out.properties.title = "EG HRIS PII extract"
    out.properties.creator = "Freebuff (Buffy)"
    out.properties.description = "Sensitive personal data extract. No formulas. Protected."

    path = os.path.join(out_dir, PII_NAME)
    out.save(path)
    return path


def write_protected(src_path, out_dir, password=None, hide_pii=False):
    """Write a protected distribution copy; the working file is not modified."""
    book = openpyxl.load_workbook(src_path)
    formula_locked = 0
    editable = 0
    for ws in book.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_locked += 1
                    continue
                cell.protection = Protection(locked=False)
                editable += 1
        p = ws.protection
        p.sheet = True
        p.insertRows = False        # False = allowed, so new records can be added
        p.deleteRows = False
        p.sort = False
        p.autoFilter = False
        p.formatColumns = False
        p.selectLockedCells = False
        p.selectUnlockedCells = False
        if password:
            p.password = password
    if hide_pii and SRC_SHEET in book.sheetnames:
        book[SRC_SHEET].sheet_state = "hidden"
    if password:
        book.security.lockStructure = True
        book.security.workbookPassword = password
    book.properties.description = (
        "Distribution copy: every sheet protected, formulas locked, data cells editable. "
        "The working workbook is a separate file.")
    path = os.path.join(out_dir, PROTECTED_NAME)
    book.save(path)
    return path, {"formulas_locked": formula_locked, "editable_cells": editable}


if __name__ == "__main__":
    import argparse
    import sys

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    out_dir = os.path.join(root, "out")
    main_file = os.path.join(out_dir, "EG_HRIS_v2026.1.xlsx")

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--hide-pii", action="store_true", help="hide 09_EMPLOYEES in the copy")
    args = ap.parse_args()

    secret = os.environ.get("EG_HRIS_PROTECT_PASSWORD") or None
    source = openpyxl.load_workbook(main_file)
    print("PII extract :", write_pii(source, out_dir, secret))
    path, info = write_protected(main_file, out_dir, secret, hide_pii=args.hide_pii)
    print("Protected   :", path, info)
