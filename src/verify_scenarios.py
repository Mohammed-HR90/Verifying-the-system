"""Effective-dating and retro-pay scenarios, each written as a workbook and recalculated.

A (time travel ON, AS_OF=2024-06-30): the old minimum wage 6,000 and the old
insurable cap 12,600 must drive the payroll, so employee 1 NOSI = 11% x 12,600
= 1,386.
B (time travel OFF, same AS_OF): the workbook must fall back to the newest
defined version (8,500 / 19,300), so NOSI = 11% x 19,300 = 2,123.
C (retro, rise due on the 1st): due 2025-11-01, paid 2026-01-01 settles exactly
two whole months of the version difference, with no partial-month remainder.
D (retro, rise due mid-month): due 2025-10-15, paid 2026-01-01 settles two whole
months plus the 17 real days from 15 December, i.e. 2 + 17/31 — three whole
months would be overpaying thirteen days.
E (retro gate MOD_RETRO_PAY off): every settlement is zero, the gate reports
"DEFINED, OUT", and the payroll gross it is measured against is untouched.
"""
import calendar
import json
import os
import re
import sys
import time
import warnings
from datetime import date, timedelta

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import formulas  # noqa: E402
import openpyxl  # noqa: E402

import sheets_core  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
OLD = date(2024, 6, 30)
RETRO_EMP = "EMP-001"
FIRST_OF_MONTH = (date(2025, 11, 1), date(2026, 1, 1))
MID_MONTH = (date(2025, 10, 15), date(2026, 1, 1))


def calculate(path):
    t0 = time.time()
    sol = formulas.ExcelModel().loads(path).finish().calculate()
    vals = {}
    for k, v in sol.items():
        m = re.search(r"!([A-Z]+)(\d+)$", k)
        if not m:
            continue
        sm = re.search(r"\]'?([^'\]]+)'?!", k) or re.search(r"'?([A-Z0-9_]+)'?!", k)
        sheet = sm.group(1).upper() if sm else ""
        try:
            value = v.value[0, 0]
        except Exception:
            value = v
        vals[(sheet, m.group(1) + m.group(2))] = value
    return vals, time.time() - t0


def num(x):
    try:
        return float(x)
    except Exception:
        return None


def make(path, time_travel):
    wb = openpyxl.load_workbook(SRC)
    wb["01_CONTROL"]["C4"] = OLD
    # SYS_TIME_TRAVEL is a core toggle; toggle rows are consecutive in 03_TOGGLES
    ws = wb["03_TOGGLES"]
    codes = {ws[f"A{r}"].value: r for r in range(5, ws.max_row + 1)}
    ws[f"E{codes['SYS_TIME_TRAVEL']}"] = "Y" if time_travel else "N"
    wb.save(path)
    return path


def make_retro(path, due, paid, gate_on=True):
    """Write one retro settlement into the register and optionally gate it off."""
    wb = openpyxl.load_workbook(SRC)
    ws = wb["32_RETRO_PAY"]
    ws["A6"] = "TST-001"
    ws["B6"] = RETRO_EMP
    ws["D6"] = due
    ws["E6"] = paid
    if not gate_on:
        tg = wb["03_TOGGLES"]
        codes = {tg[f"A{r}"].value: r for r in range(5, tg.max_row + 1)}
        tg[f"E{codes['MOD_RETRO_PAY']}"] = "N"
    wb.save(path)
    return path


def pay_versions():
    """Read the pay history straight from the workbook: the engine's only input."""
    ws = openpyxl.load_workbook(SRC)["12_PAY_HISTORY"]
    conv = lambda v: v.date() if hasattr(v, "date") else v  # noqa: E731
    rows = []
    for r in range(5, ws.max_row + 1):
        emp = ws[f"B{r}"].value
        if not isinstance(emp, str) or not emp.startswith("EMP-"):
            continue
        rows.append({"emp": emp, "from": conv(ws[f"D{r}"].value),
                     "to": conv(ws[f"E{r}"].value),
                     "total": sum(ws[f"{c}{r}"].value or 0 for c in "FGHIJ")})
    return rows


def settlement(emp, due, paid, versions):
    """Independent settlement: whole elapsed months plus the real remaining days."""
    new = sum(v["total"] for v in versions if v["emp"] == emp and v["from"] == paid)
    prior = sum(v["total"] for v in versions if v["emp"] == emp
                and v["to"] == paid - timedelta(days=1))
    months = max(0, (paid.year - due.year) * 12 + paid.month - due.month) if paid > due else 0
    if paid.day < min(due.day, calendar.monthrange(paid.year, paid.month)[1]):
        months = max(0, months - 1)
    y, m = divmod((due.year * 12 + due.month - 1) + months, 12)
    m += 1
    anchor = date(y, m, min(due.day, calendar.monthrange(y, m)[1]))
    days = calendar.monthrange(anchor.year, anchor.month)[1]
    rest = max(0, (paid - anchor).days)
    return round((new - prior) * (months + rest / days), 2), months, rest, days


def summary_row(vals, needle):
    for (sheet, cell), v in vals.items():
        if sheet == "32_RETRO_PAY" and cell.startswith("A") and isinstance(v, str) and needle in v:
            return cell[1:]
    return None


def main():
    row_of = {code: 17 + i for i, code in enumerate(sheets_core.PARAM_SNAPSHOT)}
    checks = []

    def check(cid, desc, ok, expected, actual):
        checks.append({"id": cid, "desc": desc, "pass": bool(ok),
                       "expected": expected, "actual": actual})

    a_path = os.path.join(ROOT, "out", "_scn_time_travel.xlsx")
    b_path = os.path.join(ROOT, "out", "_scn_latest.xlsx")
    make(a_path, True)
    make(b_path, False)

    a, sec_a = calculate(a_path)
    check("S01", "Time travel 2024-06-30: minimum wage = 6,000",
          num(a.get(("01_CONTROL", "C17"))) == 6000, 6000, a.get(("01_CONTROL", "C17")))
    check("S02", "Time travel 2024-06-30: insurable cap = 12,600",
          num(a.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}"))) == 12600,
          12600, a.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}")))
    check("S03", "Time travel 2024-06-30: employee NOSI = 11% x 12,600 = 1,386",
          num(a.get(("15_PAYROLL", "P5"))) == 1386, 1386, a.get(("15_PAYROLL", "P5")))

    b, sec_b = calculate(b_path)
    check("S04", "Fallback OFF: minimum wage = newest defined version 8,500",
          num(b.get(("01_CONTROL", "C17"))) == 8500, 8500, b.get(("01_CONTROL", "C17")))
    check("S05", "Fallback OFF: insurable cap = newest defined version 19,300",
          num(b.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}"))) == 19300,
          19300, b.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}")))
    check("S06", "Fallback OFF: employee NOSI = 11% x 19,300 = 2,123",
          num(b.get(("15_PAYROLL", "P5"))) == 2123, 2123, b.get(("15_PAYROLL", "P5")))

    # ---- retro settle scenarios -------------------------------------------------
    versions = pay_versions()
    first_due, first_paid = FIRST_OF_MONTH
    mid_due, mid_paid = MID_MONTH
    exp_first, m_first, r_first, d_first = settlement(RETRO_EMP, first_due, first_paid, versions)
    exp_mid, m_mid, r_mid, d_mid = settlement(RETRO_EMP, mid_due, mid_paid, versions)
    exp_three = round(exp_first * 1.5, 2)  # what a flat 3-month count would pay

    c_path = os.path.join(ROOT, "out", "_scn_retro_first.xlsx")
    d_path = os.path.join(ROOT, "out", "_scn_retro_mid.xlsx")
    e_path = os.path.join(ROOT, "out", "_scn_retro_off.xlsx")
    make_retro(c_path, first_due, first_paid)
    make_retro(d_path, mid_due, mid_paid)
    make_retro(e_path, mid_due, mid_paid, gate_on=False)

    c, sec_c = calculate(c_path)
    first_q = num(c.get(("32_RETRO_PAY", "Q6")))
    check("S07", "Retro, rise due on the 1st (2025-11-01 to 2026-01-01): two whole months, no remainder",
          first_q is not None and abs(first_q - exp_first) < 0.01
          and num(c.get(("32_RETRO_PAY", "N6"))) == m_first and m_first == 2
          and num(c.get(("32_RETRO_PAY", "O6"))) == r_first and r_first == 0,
          f"{exp_first:,.2f} = 2 x monthly delta, remainder 0/{d_first}",
          f"{first_q} months={c.get(('32_RETRO_PAY', 'N6'))} "
          f"rest={c.get(('32_RETRO_PAY', 'O6'))}/{c.get(('32_RETRO_PAY', 'P6'))}")

    d, sec_d = calculate(d_path)
    mid_q = num(d.get(("32_RETRO_PAY", "Q6")))
    check("S08", "Retro, rise due mid-month (2025-10-15 to 2026-01-01): 2 months + 17/31 days",
          mid_q is not None and abs(mid_q - exp_mid) < 0.01
          and num(d.get(("32_RETRO_PAY", "N6"))) == m_mid and m_mid == 2
          and num(d.get(("32_RETRO_PAY", "O6"))) == r_mid and r_mid == 17
          and num(d.get(("32_RETRO_PAY", "P6"))) == d_mid and d_mid == 31
          and abs(mid_q - exp_three) > 1,
          f"{exp_mid:,.2f} = delta x (2 + 17/31), not {exp_three:,.2f}",
          f"{mid_q} months={d.get(('32_RETRO_PAY', 'N6'))} "
          f"rest={d.get(('32_RETRO_PAY', 'O6'))}/{d.get(('32_RETRO_PAY', 'P6'))}")

    e, sec_e = calculate(e_path)
    off_amounts = [num(e.get(("32_RETRO_PAY", f"Q{r}"))) for r in range(6, 10)]
    check("S09", "Retro gate MOD_RETRO_PAY off: every settlement drops to zero",
          all(v == 0 for v in off_amounts), "Q6:Q9 = 0", off_amounts)
    gate_r = summary_row(e, "بوابة التسويات")
    gate_text = e.get(("32_RETRO_PAY", f"D{gate_r}")) if gate_r else None
    check("S10", "Retro gate off: the summary reports DEFINED, OUT",
          isinstance(gate_text, str) and gate_text.startswith("DEFINED, OUT"),
          "DEFINED, OUT / معرّف خارج الدورة", gate_text)
    gross_r_e = summary_row(e, "إجمالي الأجر الإجمالي الشهري")
    gross_r_c = summary_row(c, "إجمالي الأجر الإجمالي الشهري")
    gross_e = num(e.get(("32_RETRO_PAY", f"D{gross_r_e}"))) if gross_r_e else None
    gross_c = num(c.get(("32_RETRO_PAY", f"D{gross_r_c}"))) if gross_r_c else None
    check("S11", "Retro gate off does not change the payroll gross it is measured against",
          gross_e is not None and gross_c is not None and abs(gross_e - gross_c) < 0.01,
          gross_c, gross_e)

    summary = {"engine": f"formulas {formulas.__version__}", "as_of": str(OLD),
               "seconds": [round(s, 1) for s in (sec_a, sec_b, sec_c, sec_d, sec_e)],
               "checks": checks, "passed": sum(1 for c in checks if c["pass"]),
               "total": len(checks)}
    with open(os.path.join(ROOT, "out", "scenario_report.json"), "w", encoding="utf-8") as fh:
        json.dump(summary, fh, ensure_ascii=False, indent=2)
    print(json.dumps({k: v for k, v in summary.items() if k != "checks"}, ensure_ascii=False))
    for c in checks:
        print(("PASS " if c["pass"] else "FAIL "), c["id"], c["desc"],
              "| expected:", c["expected"], "| actual:", c["actual"])
    return 0 if summary["passed"] == summary["total"] else 1


if __name__ == "__main__":
    sys.exit(main())
