"""Recalculate the workbook with an independent Excel formula engine and verify outputs."""
import calendar
import json
import math
import os
import re
import sys
import time
import warnings
from datetime import date, timedelta

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import openpyxl  # noqa: E402
import formulas  # noqa: E402
import spec  # noqa: E402
import calc  # noqa: E402
import export_pii  # noqa: E402
import sheets_ops  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")


def load_values():
    t0 = time.time()
    xl = formulas.ExcelModel().loads(OUT).finish()
    sol = xl.calculate()
    vals = {}
    for k, v in sol.items():
        m = re.search(r"!([A-Z]+)(\d+)$", k)
        if not m:
            continue
        sheet_m = re.search(r"\]'?([^'\]]+)'?!", k) or re.search(r"'?([A-Z0-9_]+)'?!", k)
        sheet = sheet_m.group(1).upper() if sheet_m else ""
        try:
            raw = v.value
            value = raw[0, 0]
        except Exception:
            value = v
        vals[(sheet, f"{m.group(1)}{m.group(2)}")] = value
    return vals, time.time() - t0, len(sol)


def num(x):
    try:
        return float(x)
    except Exception:
        return None


def table_last_row(ws, table):
    """Last row of a structured table (its ref looks like 'A4:I37')."""
    return int(ws.tables[table].ref.split(":")[1][1:])


def stamped_results(book):
    """QA rows that claim to be formula-driven but hold a typed literal.

    This is the V21 guard. A check that cannot fail proves nothing, so every
    row whose Method cell says "formula (in-sheet)" must still carry a formula
    in its Result cell. It is a function so the negative test can prove it
    catches a stamped "PASS" on a tampered copy.
    """
    ws = book["28_QA_AUDIT"]
    bad = []
    for r in range(5, table_last_row(ws, "tblQA") + 1):
        method = ws[f"G{r}"].value
        result = ws[f"F{r}"].value
        if isinstance(method, str) and method.startswith("formula"):
            if not (isinstance(result, str) and result.startswith("=")):
                bad.append(ws[f"A{r}"].value)
    return bad


def main():
    vals, elapsed, total = load_values()
    print(f"engine calculated {total} nodes in {elapsed:.1f}s; captured {len(vals)} cells")

    def get(sheet, cell):
        return vals.get((sheet.upper(), cell.upper()))

    errors = []
    err_re = re.compile(r"^#(REF|NAME|VALUE|DIV/0|N/A|NUM|NULL)")
    for (sheet, cell), v in vals.items():
        if isinstance(v, str) and err_re.match(v):
            errors.append((sheet, cell, v))

    checks = []

    def check(cid, desc, ok, expected, actual, method):
        checks.append({"id": cid, "desc": desc, "pass": bool(ok),
                       "expected": expected, "actual": actual, "method": method})

    # 1. statutory parameter snapshot
    p_min = num(get("01_CONTROL", "C17"))
    check("V01", "Minimum wage as of 2026-11-29", p_min == 7000, 7000, p_min, "control snapshot")

    # find rows in 01_CONTROL automatically (order of PARAM_SNAPSHOT)
    import sheets_core
    row_of = {code: 17 + i for i, code in enumerate(sheets_core.PARAM_SNAPSHOT)}
    for code, expected in [("NOSI_MIN_WAGE", 2700), ("NOSI_MAX_WAGE", 16700),
                           ("NOSI_EE_RATE", 0.11), ("NOSI_ER_RATE", 0.1875),
                           ("TAX_PERSONAL_EXEMPTION", 20000), ("INJURY_NOTICE_HOURS", 48)]:
        r = row_of.get(code)
        if r:
            actual = num(get("01_CONTROL", f"C{r}"))
            check(f"V02-{code}", f"Parameter {code} resolved", actual is not None and abs(actual - expected) < 1e-6,
                  expected, actual, "control snapshot")

    # 2. tax engine proof block on 05_TAX
    # examples start after brackets; locate by known incomes
    tax_rows = {}
    for r in range(40, 70):
        v = num(get("05_TAX", f"A{r}"))
        if v in (240000, 650000, 1500000):
            tax_rows[v] = r
    for income in (240000, 650000, 1500000):
        r = tax_rows.get(income)
        if not r:
            check(f"V03-{income}", f"Tax for {income}", False, "row found", None, "tax proof")
            continue
        actual = num(get("05_TAX", f"C{r}"))
        expected, tier = calc.tax_annual(income)
        check(f"V03-{income}", f"Tax for net annual {income}", actual is not None and abs(actual - expected) < 0.02,
              expected, actual, "tax brackets (05_TAX)")

    # 3. payroll rows: tax, NOSI, net identity
    tax_ok = 0
    nosi_ok = 0
    net_ok = 0
    rows = []
    for r in range(5, 35):
        emp = get("15_PAYROLL", f"A{r}")
        if not emp:
            continue
        gross = num(get("15_PAYROLL", f"N{r}"))
        base = num(get("15_PAYROLL", f"O{r}"))
        nosi = num(get("15_PAYROLL", f"P{r}"))
        annual = num(get("15_PAYROLL", f"S{r}"))
        tax = num(get("15_PAYROLL", f"W{r}"))
        ded = num(get("15_PAYROLL", f"AB{r}"))
        net = num(get("15_PAYROLL", f"AC{r}"))
        flag = get("15_PAYROLL", f"AF{r}")
        if gross is None:
            continue
        exp_base = min(max(base, 2700), 16700)
        exp_nosi = round(exp_base * 0.11, 2)
        nosi_good = nosi is not None and abs(nosi - exp_nosi) < 0.02
        exp_net_annual = max(0, math.floor(((gross - nosi) * 12 - 20000) / 10) * 10)
        exp_tax_annual, _ = calc.tax_annual(exp_net_annual)
        exp_tax = round(exp_tax_annual / 12, 2)
        tax_good = tax is not None and abs(tax - exp_tax) < 0.02
        net_good = net is not None and ded is not None and abs(net - (gross - ded)) < 0.01
        tax_ok += 1 if tax_good else 0
        nosi_ok += 1 if nosi_good else 0
        net_ok += 1 if net_good else 0
        rows.append({"emp": emp, "gross": gross, "nosi": nosi, "tax": tax, "net": net,
                     "exp_tax": exp_tax, "exp_nosi": exp_nosi, "tax_ok": tax_good,
                     "nosi_ok": nosi_good, "net_ok": net_good, "netcheck": flag})

    n = len(rows)
    check("V04", "Employee social insurance on every payroll row", nosi_ok == n and n >= 30, n, nosi_ok, "11% capped")
    check("V05", "Income tax on every payroll row", tax_ok == n and n >= 30, n, tax_ok, "tier brackets")
    check("V06", "Net = gross − deductions on every row", net_ok == n and n >= 30, n, net_ok, "identity")

    # 4. test sheet results
    test_results = [get("29_TEST_CERT", f"F{r}") for r in range(5, 25)]
    test_results = [t for t in test_results if t is not None]
    passed = sum(1 for t in test_results if t == "PASS")
    check("V07", "Workbook self-tests", passed == len(test_results) and len(test_results) == 20,
          f"20", f"{passed}/{len(test_results)}", "29_TEST_CERT")

    # 5. QA results
    qa_pairs = [(get("28_QA_AUDIT", f"A{r}"), get("28_QA_AUDIT", f"F{r}")) for r in range(5, 60)]
    qa_pairs = [(i, q) for i, q in qa_pairs if q is not None]
    qa_pass = sum(1 for _, q in qa_pairs if q == "PASS")
    qa_fail = [i for i, q in qa_pairs if q != "PASS"]
    check("V08", "QA audit checks", qa_pass == len(qa_pairs) and len(qa_pairs) == 33,
          "33", f"{qa_pass}/{len(qa_pairs)} fail={qa_fail}", "28_QA_AUDIT")

    # 5b. the QA summary must be live, correctly named, and clear of the audit table
    book = openpyxl.load_workbook(OUT)
    qa_sheet = book["28_QA_AUDIT"]
    table_last = table_last_row(qa_sheet, "tblQA")

    def named_target(name):
        dn = book.defined_names.get(name)
        if dn is None or not dn.attr_text:
            return None
        m = re.match(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)", dn.attr_text)
        return (m.group(1).upper(), f"{m.group(2)}{m.group(3)}") if m else None

    rate_at, dq_at = named_target("QA_PassRate"), named_target("DQ_Score")
    qa_rate = num(get(*rate_at)) if rate_at else None
    dq_score = num(get(*dq_at)) if dq_at else None
    outside = bool(rate_at and dq_at) and all(int(c[1:]) > table_last for _, c in (rate_at, dq_at))
    check("V20", "QA pass rate = 100% and quality score = 100, named cells below tblQA",
          outside and qa_rate is not None and abs(qa_rate - 1) < 1e-9 and dq_score == 100,
          "1.0 / 100 below the table", f"{qa_rate} / {dq_score} @ {rate_at} / {dq_at}",
          "named summary")

    # 5c. no placebo rows: a check that claims to be a formula must still hold one
    placebo = stamped_results(book)
    check("V21", "Every in-sheet QA result is a live formula (nothing stamped over it)",
          not placebo, 0, placebo or 0, "static QA audit")

    # 5d. G-13: personal data lives in its own protected file, the copy you hand
    # out is protected, and the working file stays editable as before.
    pii_ws = openpyxl.load_workbook(os.path.join(ROOT, "out", export_pii.PII_NAME)).worksheets[0]
    pii_records = sum(1 for r in range(6, pii_ws.max_row + 1)
                      if str(pii_ws[f"A{r}"].value or "").startswith("EMP-"))
    pii_formulas = sum(1 for row in pii_ws.iter_rows() for c in row
                       if isinstance(c.value, str) and c.value.startswith("="))
    protected = openpyxl.load_workbook(os.path.join(ROOT, "out", export_pii.PROTECTED_NAME))
    prot_open = [ws.title for ws in protected.worksheets if not ws.protection.sheet]
    prot_loose = sum(1 for ws in protected.worksheets for row in ws.iter_rows() for c in row
                     if isinstance(c.value, str) and c.value.startswith("=")
                     and c.protection.locked is not True)
    working_protected = [ws.title for ws in book.worksheets if ws.protection.sheet]
    employees = book["09_EMPLOYEES"]
    emp_rows = sum(1 for r in range(5, employees.max_row + 1)
                   if str(employees[f"A{r}"].value or "").startswith("EMP-"))
    # 5e. G-07: the retro engine must agree with an independent recomputation
    # from the pay versions, done here in Python with real calendar arithmetic.
    pay_ws = book["12_PAY_HISTORY"]
    pay_rows = []
    for r in range(5, pay_ws.max_row + 1):
        emp = pay_ws[f"B{r}"].value
        if not isinstance(emp, str) or not emp.startswith("EMP-"):
            continue
        as_d = lambda v: v.date() if hasattr(v, "date") else v
        pay_rows.append({"emp": emp, "from": as_d(pay_ws[f"D{r}"].value),
                         "to": as_d(pay_ws[f"E{r}"].value),
                         "amounts": [(pay_ws[f"{c}{r}"].value or 0) for c in "FGHIJ"]})
    expected_retro = 0.0
    for _rid, emp, due, paid, _reason in sheets_ops.RETRO_ROWS:
        new = next((v for v in pay_rows if v["emp"] == emp and v["from"] == paid), None)
        prior = next((v for v in pay_rows if v["emp"] == emp
                      and v["to"] == paid - timedelta(days=1)), None)
        if not new or not prior:
            continue
        months = max(0, (paid.year - due.year) * 12 + paid.month - due.month) if paid > due else 0
        # a due date on the 15th is only m months old once the 15th has passed
        if paid.day < min(due.day, calendar.monthrange(paid.year, paid.month)[1]):
            months = max(0, months - 1)
        y, m = divmod((due.year * 12 + due.month - 1) + months, 12)
        m += 1
        anchor = date(y, m, min(due.day, calendar.monthrange(y, m)[1]))
        days_in_month = calendar.monthrange(anchor.year, anchor.month)[1]
        rest = max(0, (paid - anchor).days)
        delta = sum(new["amounts"]) - sum(prior["amounts"])
        expected_retro += round(delta * (months + rest / days_in_month), 2)
    retro_rows = len(sheets_ops.RETRO_ROWS)
    actual_retro = sum(num(get("32_RETRO_PAY", f"Q{r}")) or 0 for r in range(6, 6 + retro_rows))
    check("V23", "G-07: retro settlements = independent recomputation from the pay versions",
          abs(actual_retro - expected_retro) < 0.01 and actual_retro > 0,
          f"{expected_retro:,.2f} (python, calendar arithmetic)",
          f"{actual_retro:,.2f} in 32_RETRO_PAY", "version differences")

    check("V22", "G-13: PII extract + protected copy hold the controls, working file stays open",
          (not working_protected and not prot_open and prot_loose == 0
           and pii_ws.protection.sheet and pii_formulas == 0
           and pii_records == emp_rows and emp_rows >= 30),
          f"working open, PII {emp_rows} rows / 0 formulas, copy fully protected",
          f"working protected={len(working_protected)}, PII {pii_records} rows / {pii_formulas} formulas, "
          f"copy unprotected={len(prot_open)}, loose formulas={prot_loose}", "G-13 files")

    # 6. compliance statuses exist and are valid
    statuses = [get("17_COMPLIANCE", f"F{r}") for r in range(5, 22)]
    statuses = [s for s in statuses if s]
    valid_status = {"COMPLIANT", "BREACH", "N/A", "NOT APPLICABLE", "UNDER REVIEW"}
    check("V09", "Compliance register resolves", all(s in valid_status for s in statuses) and len(statuses) >= 14,
          ">=14 valid", f"{len(statuses)} rows", "17_COMPLIANCE")

    # 7. no error cells
    check("V10", "No Excel error values anywhere", len(errors) == 0, 0, len(errors), "full recalc")

    # 8. ISO metrics computed count
    iso_status = [get("20_ISO30414", f"H{r}") for r in range(5, 60)]
    iso_computed = sum(1 for s in iso_status if s == "COMPUTED")
    check("V11", "ISO 30414 metrics computed", iso_computed >= 25, ">=25", iso_computed, "20_ISO30414")

    # 9. leave entitlements
    entitlements = {}
    for r in range(5, 35):
        emp = get("14_LEAVE", f"A{r}")
        if emp:
            entitlements[emp] = num(get("14_LEAVE", f"K{r}"))
    check("V12", "Leave entitlement for PWD = 45", entitlements.get("EMP-006") == 45, 45,
          entitlements.get("EMP-006"), "Art. 124")
    check("V13", "Leave entitlement 10+ years = 30", entitlements.get("EMP-001") == 30, 30,
          entitlements.get("EMP-001"), "Art. 124")

    # 10. EOSB row
    eosb_row = None
    for r in range(5, 13):
        if get("25_OFFBOARDING", f"A{r}") == "SEP-007":
            eosb_row = r
    eosb_actual = num(get("25_OFFBOARDING", f"I{eosb_row}")) if eosb_row else None
    check("V14", "EOSB 6 years × 40,000 = 240,000", eosb_actual == 240000, 240000, eosb_actual, "Art. 154")

    # 11. expat quota engine: 2 expats among 30 staff, 10% cap → max 3, compliant
    expats = num(get("26_EXPATS", "B12"))
    cap = num(get("26_EXPATS", "B15"))
    quota_status = get("26_EXPATS", "B17")
    check("V15", "Expat quota engine (2 expats / 30 staff, 10% cap = 3)",
          expats == 2 and cap == 3 and isinstance(quota_status, str) and quota_status.startswith("COMPLIANT"),
          "2 / 3 / COMPLIANT", f"{expats} / {cap} / {quota_status}", "10% quota")

    # 12. feature-flag integrity: no orphan toggle, no ungated module formula
    def qa_row(num):
        for r in range(5, 60):
            if get("28_QA_AUDIT", f"A{r}") == num:
                return r
        return None
    qa31 = qa_row("QA-31")
    qa33 = qa_row("QA-33")
    qa34 = qa_row("QA-34")
    orphans = num(get("28_QA_AUDIT", f"D{qa31}")) if qa31 else None
    title_miss = num(get("28_QA_AUDIT", f"D{qa33}")) if qa33 else None
    gate_miss = num(get("28_QA_AUDIT", f"D{qa34}")) if qa34 else None
    check("V16", "Every feature flag is consumed by a formula", orphans == 0, 0, orphans, "03_TOGGLES consumption")
    check("V17", "Every sheet title follows the display mode", title_miss == 0, 0, title_miss, "i18n layer")
    check("V18", "Every module calculation honours its flag", gate_miss == 0, 0, gate_miss, "gate wiring")

    # 13. static reference integrity: no formula may reference an undefined name
    import integrity  # noqa: E402
    missing_refs = integrity.undefined_names(openpyxl.load_workbook(OUT))
    check("V19", "Every name used in a formula is defined", not missing_refs, 0,
          len(missing_refs), "static name audit")

    summary = {
        "engine": f"formulas {formulas.__version__}",
        "calculation_seconds": round(elapsed, 1),
        "nodes": total,
        "cells_captured": len(vals),
        "error_cells": len(errors),
        "errors_sample": errors[:10],
        "checks": checks,
        "checks_passed": sum(1 for c in checks if c["pass"]),
        "checks_total": len(checks),
        "payroll_rows": n,
        "payroll_sample": rows[:3],
    }
    with open(os.path.join(ROOT, "out", "verification_report.json"), "w", encoding="utf-8") as fh:
        json.dump(summary, fh, ensure_ascii=False, indent=2)

    print(json.dumps({k: v for k, v in summary.items() if k not in ("checks", "payroll_sample")}, ensure_ascii=False, indent=2))
    for c in checks:
        print(("PASS " if c["pass"] else "FAIL "), c["id"], c["desc"], "| expected:", c["expected"], "| actual:", c["actual"])
    if errors:
        print("ERROR CELLS:", errors[:10])
    return 0 if summary["checks_passed"] == summary["checks_total"] else 1


if __name__ == "__main__":
    sys.exit(main())
