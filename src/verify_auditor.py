#!/usr/bin/env python3
"""Mutation test for the atomic auditor.

The point of this file is the question "how do we know the audit is right?".
A passing audit proves nothing unless the audit can fail. So this script
deliberately breaks the workbook in ways that are known to be wrong, one at a
time, and requires the auditor to report each break in the right area. If any
mutation slips through, the auditor is blind in that area and its clean result
means nothing.

Mutations are applied to a copy; out/EG_HRIS_v2026.1.xlsx is never touched.
"""
import json
import os
import subprocess
import sys
import datetime as dt

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

BASE = "out/EG_HRIS_v2026.1.xlsx"
MUT = "tmp/_audit_mutation.xlsx"
REP = "tmp/_audit_mutation_report.json"

# ---------- helpers to locate things without hard-coded addresses ----------


def hdr(ws, row=4):
    return {ws.cell(row, c).value: c for c in range(1, ws.max_column + 1)}


def table_rows(ws):
    t = list(ws.tables.items())[0]
    ref = t[1].ref if hasattr(t[1], "ref") else str(t[1])
    import re
    m = re.match(r"\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)", ref)
    return int(m.group(1)) + 1, int(m.group(2))


def param_rows(ws):
    h = hdr(ws)
    lo, hi = table_rows(ws)
    code_c, ver_c = h["كود المعامل / Parameter"], h["الإصدار / Version"]
    from_c, to_c = h["ساري من / From"], h["ساري إلى / To"]
    by_code = {}
    for r in range(lo, hi + 1):
        c = ws.cell(r, code_c).value
        if c:
            by_code.setdefault(c, []).append(r)
    return h, by_code, from_c, to_c, ver_c


# ---------- mutations ----------


def m_param_gap(wb):
    ws = wb["04_PARAMS"]
    h, by_code, from_c, to_c, ver_c = param_rows(ws)
    code = next(c for c, rows in by_code.items() if len(rows) >= 2)
    rows = sorted(by_code[code], key=lambda r: ws.cell(r, from_c).value)
    # start the second version ten days after the first one ended
    ws.cell(rows[1], from_c).value = ws.cell(rows[0], to_c).value + dt.timedelta(days=10)
    return "F-params"


def m_param_version(wb):
    ws = wb["04_PARAMS"]
    h, by_code, from_c, to_c, ver_c = param_rows(ws)
    code = next(c for c, rows in by_code.items() if len(rows) >= 2)
    ws.cell(by_code[code][0], ver_c).value = 9
    return "F-params"


def m_param_no_basis(wb):
    ws = wb["04_PARAMS"]
    h = hdr(ws)
    lo, hi = table_rows(ws)
    ws.cell(lo, h["السند القانوني / Legal basis"]).value = None
    return "F-params"


def m_legal_duplicate(wb):
    ws = wb["18_LEGAL"]
    h = hdr(ws)
    lo, hi = table_rows(ws)
    ws.cell(lo + 1, h["الكود / ID"]).value = ws.cell(lo, h["الكود / ID"]).value
    return "G-legal"


def m_ref_bad_sheet(wb):
    ws = wb["06_REF"]
    ws["Z60"] = "='NO_SUCH_SHEET'!A1"
    return "B-refs"


def m_ref_bad_column(wb):
    ws = wb["06_REF"]
    ws["Z61"] = "=SUM(tblEmployees[NoSuchColumn])"
    return "B-refs"


def m_name_broken(wb):
    wb.defined_names.add(DefinedName("ZZ_MUTANT", attr_text="'NO_SUCH_SHEET'!$A$1"))
    return "A-names"


def m_toggle_cycle(wb):
    ws = wb["03_TOGGLES"]
    h = hdr(ws)
    lo, hi = table_rows(ws)
    code_c, dep_c = h["كود المفتاح / Toggle code"], h["الاعتمادية / Depends on"]
    ws.cell(lo, dep_c).value = ws.cell(lo + 1, code_c).value
    ws.cell(lo + 1, dep_c).value = ws.cell(lo, code_c).value
    return "H-toggles"


def m_toggle_orphan(wb):
    ws = wb["03_TOGGLES"]
    h = hdr(ws)
    lo, hi = table_rows(ws)
    ws.cell(lo, h["كود المفتاح / Toggle code"]).value = "SYS_RENAMED_ORPHAN"
    return "H-toggles"


def m_qa_typed_pass(wb):
    ws = wb["28_QA_AUDIT"]
    h = hdr(ws)
    lo, hi = table_rows(ws)
    ws.cell(lo + 5, h["النتيجة / Result"]).value = "PASS"
    return "K-qa"


def m_missing_citation(wb):
    """A parameter cites an article that the legal library no longer holds."""
    import re as _re
    wp = wb["04_PARAMS"]
    h = hdr(wp)
    lo, hi = table_rows(wp)
    wl = wb["18_LEGAL"]
    hl = hdr(wl)
    llo, lhi = table_rows(wl)
    lib = {}
    for r in range(llo, lhi + 1):
        art = wl.cell(r, hl["المادة / Article"]).value
        if art is not None and str(art).strip().isdigit():
            lib[str(art).strip()] = r
    for r in range(lo, hi + 1):
        basis = wp.cell(r, h["السند القانوني / Legal basis"]).value or ""
        for m in _re.finditer(r"(?<![\u0621-\u064A])م\s?(\d+)", str(basis)):
            if m.group(1) in lib:
                wl.cell(lib[m.group(1)], hl["المادة / Article"]).value = "999"
                return "L-citation"
    raise RuntimeError("no parameter cites a library article — check L is untested")


MUTATIONS = [
    ("param window gap", m_param_gap),
    ("param version numbering", m_param_version),
    ("param loses its legal basis", m_param_no_basis),
    ("duplicate legal id", m_legal_duplicate),
    ("formula points at a missing sheet", m_ref_bad_sheet),
    ("structured ref to a missing column", m_ref_bad_column),
    ("defined name points at a missing sheet", m_name_broken),
    ("toggle dependency cycle", m_toggle_cycle),
    ("toggle without a consumer", m_toggle_orphan),
    ("typed PASS in the QA audit", m_qa_typed_pass),
    ("cited article missing from the library", m_missing_citation),
]


def run_audit(path, report):
    proc = subprocess.run([sys.executable, "src/audit_atomic.py", path, report],
                          capture_output=True, text=True)
    data = json.load(open(report))
    return proc.returncode, data


def main():
    os.makedirs("tmp", exist_ok=True)

    # 1. the clean workbook must come back with zero errors
    rc, base = run_audit(BASE, "tmp/_audit_baseline.json")
    base_errs = base["ERROR"]
    print(f"[baseline] exit={rc} errors={len(base_errs)} warnings={len(base['WARN'])}")
    failures = []
    if base_errs:
        failures.append("baseline is not clean")
        for e in base_errs[:10]:
            print("   base error:", e["area"], e["msg"])

    # 2. every injected defect must be caught in its own area
    for name, fn in MUTATIONS:
        wb = openpyxl.load_workbook(BASE)
        expected_area = fn(wb)
        wb.save(MUT)
        rc, data = run_audit(MUT, REP)
        areas = {e["area"] for e in data["ERROR"]}
        caught = expected_area in areas and rc != 0
        print(f"  {'CAUGHT ' if caught else 'MISSED '} {expected_area:10s} <- {name}")
        if not caught:
            failures.append(f"{name}: expected {expected_area}, audit exit={rc}, areas={sorted(areas)}")

    print()
    if failures:
        print(f"MUTATION TEST FAILED: {len(failures)} blind spot(s)")
        for f in failures:
            print("  -", f)
        return 1
    print(f"MUTATION TEST PASSED: {len(MUTATIONS)}/{len(MUTATIONS)} injected defects caught, baseline clean")
    return 0


if __name__ == "__main__":
    sys.exit(main())
