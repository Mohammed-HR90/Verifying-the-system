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
import re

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
    """A parameter cites an article that the legal library no longer holds.

    The article must live in the instrument the parameter names, not just
    anywhere in the library: an article number alone would match some other
    instrument too. The citation names its own instrument, so that row's
    article is what gets changed. The first citation is skipped when the
    instrument it names has a second version, so the case always targets the
    live row and not a superseded one.
    """
    wp = wb["04_PARAMS"]
    h = hdr(wp)
    lo, hi = table_rows(wp)
    wl = wb["18_LEGAL"]
    hl = hdr(wl)
    llo, lhi = table_rows(wl)
    for r in range(lo, hi + 1):
        cite = str(wp.cell(r, h["الاستشهاد المرتبط / Bound citation"]).value or "")
        for tok in (t.strip() for t in cite.split(",") if t.strip()):
            key, _, art = tok.partition(":")
            if not art or not art.isdigit():
                continue
            for r2 in range(llo, lhi + 1):
                lid = str(wl.cell(r2, hl["الكود / ID"]).value or "")
                if lid != key and not lid.startswith(key + "-"):
                    continue
                if str(wl.cell(r2, hl["المادة / Article"]).value) != art:
                    continue
                wl.cell(r2, hl["المادة / Article"]).value = "999"
                return "L-citation"
    raise RuntimeError("no parameter cites an article in its own instrument — check L is untested")


def m_wrong_law_citation(wb):
    """Same article number, wrong instrument.

    Article 121 exists in both the Labour Law and the Social Insurance Law, so
    the old union-of-all-articles check passed this mutation. The binding is what
    makes it fail: the parameter is bound to the insurance law, not the labour law.
    """
    wp = wb["04_PARAMS"]
    h = hdr(wp)
    lo, hi = table_rows(wp)
    cite = h["الاستشهاد المرتبط / Bound citation"]
    for r in range(lo, hi + 1):
        if wp.cell(r, h["كود المعامل / Parameter"]).value == "NOSI_PAYMENT_GRACE_DAYS":
            if "L148:121" not in str(wp.cell(r, cite).value):
                raise RuntimeError("NOSI_PAYMENT_GRACE_DAYS is not bound to L148:121")
            wp.cell(r, cite).value = "L14:121"
            return "L-citation"
    raise RuntimeError("NOSI_PAYMENT_GRACE_DAYS not found in 04_PARAMS")


def m_number_inside_number(wb):
    """The law number survives only as a fragment of a longer number.

    "279/2025" written inside "1279/2025" used to satisfy the instrument check,
    because the basis was flattened and searched as a substring. A decree is named
    by its number alone (its title's only other word is "قرار"), so once the
    number no longer matches as a whole token nothing identifies the instrument —
    the tightened match must report it.
    """
    wp = wb["04_PARAMS"]
    h = hdr(wp)
    lo, hi = table_rows(wp)
    cite = h["الاستشهاد المرتبط / Bound citation"]
    basis = h["السند القانوني / Legal basis"]
    for r in range(lo, hi + 1):
        text = str(wp.cell(r, basis).value or "")
        if "279/2025" in text and "DEC-279-2025:" in str(wp.cell(r, cite).value or ""):
            wp.cell(r, basis).value = text.replace("279/2025", "1279/2025")
            return "L-citation"
    raise RuntimeError("no decree row with a numbered citation — check the mutation")


def m_merged_in_table(wb):
    """A merged cell range inside an Excel table (invalid OOXML for Excel)."""
    ws = wb["33_PAY_RUNS"]
    ws.merge_cells("A6:B6")
    return "A-tables"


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
    ("article bound to the wrong law", m_wrong_law_citation),
    ("law number hidden inside a longer number", m_number_inside_number),
    ("merged cell inside an Excel table", m_merged_in_table),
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

    # 2. every injected defect must be caught in its own area; an optional third
    #    element pins the message to the injected detail (not just the area)
    for idx, (name, fn, *must) in enumerate(MUTATIONS):
        must_say = must[0] if must else None
        wb = openpyxl.load_workbook(BASE)
        expected_area = fn(wb)
        # Every case gets its OWN mutant and report. Two processes of this gate
        # once shared tmp/_audit_mutation.xlsx and cross-read each other's report,
        # which made four correct detections look blind; unique names remove the
        # shared state, not the check.
        mutant = f"tmp/_audit_mutation_{idx}.xlsx"
        report = f"tmp/_audit_mutation_report_{idx}.json"
        wb.save(mutant)
        rc, data = run_audit(mutant, report)
        for path in (mutant, report):
            try:
                os.remove(path)
            except OSError:
                pass
        hit = [e for e in data["ERROR"] if e["area"] == expected_area]
        precise = must_say is None or any(must_say in str(e["msg"]) for e in hit)
        caught = bool(hit) and rc != 0 and precise
        print(f"  {'CAUGHT ' if caught else 'MISSED '} {expected_area:10s} <- {name}")
        if not caught:
            failures.append(f"{name}: expected {expected_area}"
                            + (f" naming {must_say!r}" if must_say else "")
                            + f", audit exit={rc}, areas={sorted({e['area'] for e in data['ERROR']})}")
            for e in hit:
                print("     got:", e["msg"][:120])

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
