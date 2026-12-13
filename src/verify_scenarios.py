"""Effective-dating and retro-pay scenarios, recalculated by a real spreadsheet engine.

Each scenario is a throw-away copy of the workbook with a few input cells
changed; the copy is recalculated by LibreOffice (3 s) or, when that runtime is
unavailable, by the `formulas` engine, and the result is compared with Python
arithmetic written independently of the sheet formulas (`src/retro.py` steps
month anchors one at a time; the sheet tests YEAR/MONTH/DAY).

A (time travel ON, AS_OF=2024-06-30): the old minimum wage 6,000 and the old
insurable cap 12,600 must drive the payroll, so employee 1 NOSI = 11% x 12,600
= 1,386.
B (time travel OFF, same AS_OF): the workbook must fall back to the newest
defined version (8,500 / 19,300), so NOSI = 11% x 19,300 = 2,123.
C (rises due on the 1st): 2025-11-01 and 2025-12-01, both paid 2026-01-01,
must settle two and one whole months with no remainder; a due date equal to the
paid date must settle nothing.
D (rises due mid-month and at month end): 2025-10-15 settles 2 + 17/31;
2025-10-31 settles 2 + 1/31; a leap-day start settles 22 + 3/31; 2025-12-31
settles 1/31 only. This is the family that used to be overpaid by a whole month.
E (retro gate MOD_RETRO_PAY off): every settlement is zero, the gate reports
"DEFINED, OUT", and the payroll gross it is measured against is untouched.
"""
import json
import os
import sys
import warnings
from datetime import date

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import openpyxl  # noqa: E402
import formulas  # noqa: E402

import retro  # noqa: E402
import sheets_core  # noqa: E402
import spec  # noqa: E402
import xlsxcalc  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
OLD = date(2024, 6, 30)
RETRO_EMP = "EMP-001"
FIRST_DATA_ROW = 6

# (case, due, paid) — written into consecutive register rows of one workbook
FIRST_OF_MONTH = [
    ("two-months", date(2025, 11, 1), date(2026, 1, 1)),
    ("one-month", date(2025, 12, 1), date(2026, 1, 1)),
    ("same-day", date(2026, 1, 1), date(2026, 1, 1)),  # version starts that day
]
MID_MONTH = [
    ("mid-15", date(2025, 10, 15), date(2026, 1, 1)),
    ("month-end-31", date(2025, 10, 31), date(2026, 1, 1)),
    ("leap-day", date(2024, 2, 29), date(2026, 1, 1)),
    ("last-day", date(2025, 12, 31), date(2026, 1, 1)),
]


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


def make_retro(path, cases, gate_on=True):
    """Write the cases into consecutive retro register rows and gate the register."""
    wb = openpyxl.load_workbook(SRC)
    ws = wb["32_RETRO_PAY"]
    for offset, (_name, due, paid) in enumerate(cases):
        r = FIRST_DATA_ROW + offset
        ws[f"A{r}"] = f"TST-{offset + 1:03d}"
        ws[f"B{r}"] = RETRO_EMP
        ws[f"D{r}"] = due
        ws[f"E{r}"] = paid
    if not gate_on:
        tg = wb["03_TOGGLES"]
        codes = {tg[f"A{r}"].value: r for r in range(5, tg.max_row + 1)}
        tg[f"E{codes['MOD_RETRO_PAY']}"] = "N"
    wb.save(path)
    return path


def latest(code):
    """The newest defined version of a parameter, as the fallback path must read it."""
    return max((p for p in spec.P if p[0] == code), key=lambda p: p[9])[3]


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

    engines, seconds = [], []

    def run(path):
        vals, taken, engine = xlsxcalc.values(path)
        engines.append(engine)
        seconds.append(round(taken, 1))
        return vals

    # Per-process scratch names: two concurrent check_all runs must not share them.
    tag = os.getpid()

    # ---- effective dating -------------------------------------------------------
    a = run(make(os.path.join(ROOT, "out", f"_scn_time_travel_{tag}.xlsx"), True))
    check("S01", "Time travel 2024-06-30: minimum wage = 6,000",
          num(a.get(("01_CONTROL", "C17"))) == 6000, 6000, a.get(("01_CONTROL", "C17")))
    check("S02", "Time travel 2024-06-30: insurable cap = 12,600",
          num(a.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}"))) == 12600,
          12600, a.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}")))
    check("S03", "Time travel 2024-06-30: employee NOSI = 11% x 12,600 = 1,386",
          num(a.get(("15_PAYROLL", "P5"))) == 1386, 1386, a.get(("15_PAYROLL", "P5")))

    # With time travel off every parameter falls back to its own newest version,
    # so the expectation is computed from the register instead of typed in: when
    # a new version lands (e.g. the 2027 rate) this check follows it.
    newest_wage = latest("MIN_WAGE")
    newest_cap = latest("NOSI_MAX_WAGE")
    newest_rate = latest("NOSI_EE_RATE")
    newest_nosi = round(newest_cap * newest_rate, 2)

    b = run(make(os.path.join(ROOT, "out", f"_scn_latest_{tag}.xlsx"), False))
    check("S04", f"Fallback OFF: minimum wage = newest defined version {newest_wage:,.0f}",
          num(b.get(("01_CONTROL", "C17"))) == newest_wage, newest_wage,
          b.get(("01_CONTROL", "C17")))
    check("S05", f"Fallback OFF: insurable cap = newest defined version {newest_cap:,.0f}",
          num(b.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}"))) == newest_cap,
          newest_cap, b.get(("01_CONTROL", f"C{row_of['NOSI_MAX_WAGE']}")))
    check("S06", f"Fallback OFF: employee NOSI = {newest_rate:.1%} x {newest_cap:,.0f} = {newest_nosi:,.2f}",
          num(b.get(("15_PAYROLL", "P5"))) == newest_nosi, newest_nosi,
          b.get(("15_PAYROLL", "P5")))

    # ---- retro settlements -----------------------------------------------------
    versions = retro.pay_versions(openpyxl.load_workbook(SRC))

    def settle(emp, due, paid):
        """Python settlement, plus what a flat calendar-month count would have paid."""
        expected = retro.settlement(versions, emp, due, paid)
        flat = retro.whole_months(due, paid)
        return expected, flat

    def check_row(cid, title, vals, offset, case):
        _name, due, paid = case
        r = FIRST_DATA_ROW + offset
        # 32_RETRO_PAY layout: Q months, R remaining days, S days in month, T gross settlement.
        amount_cell = num(vals.get(("32_RETRO_PAY", f"T{r}")))
        months_cell = num(vals.get(("32_RETRO_PAY", f"Q{r}")))
        rest_cell = num(vals.get(("32_RETRO_PAY", f"R{r}")))
        days_cell = num(vals.get(("32_RETRO_PAY", f"S{r}")))
        expected, _ = settle(RETRO_EMP, due, paid)
        actual = f"{amount_cell} months={months_cell} rest={rest_cell}/{days_cell}"
        if expected is None:  # no version pair: nothing may be owed
            check(cid, f"{title}: {due} to {paid} has no version pair, so nothing is owed",
                  amount_cell == 0 and months_cell == 0, "0", actual)
            return
        amount, months, rest, days = expected
        check(cid, f"{title}: {due} to {paid} settles {months} months + {rest}/{days} days",
              amount_cell is not None and abs(amount_cell - amount) < 0.01
              and months_cell == months and rest_cell == rest and days_cell == days,
              f"{amount:,.2f} = delta x ({months} + {rest}/{days})", actual)

    c = run(make_retro(os.path.join(ROOT, "out", f"_scn_retro_first_{tag}.xlsx"), FIRST_OF_MONTH))
    check_row("S07", "Rise due on the 1st, paid two months later", c, 0, FIRST_OF_MONTH[0])
    check_row("S08", "Rise due on the 1st, paid one month later", c, 1, FIRST_OF_MONTH[1])
    check_row("S09", "Due date equal to paid date", c, 2, FIRST_OF_MONTH[2])

    d = run(make_retro(os.path.join(ROOT, "out", f"_scn_retro_mid_{tag}.xlsx"), MID_MONTH))
    check_row("S10", "Rise due mid-month", d, 0, MID_MONTH[0])
    check_row("S11", "Rise due on the 31st of a 31-day month", d, 1, MID_MONTH[1])
    check_row("S12", "Rise due on a leap day", d, 2, MID_MONTH[2])
    check_row("S13", "Rise due on the last day, paid the next day", d, 3, MID_MONTH[3])

    # The settlement must also satisfy the workbook's own contract, row by row:
    # amount = ROUND(delta_monthly x (months + remaining days / days in month), 2).
    breaks = []
    for offset in range(len(MID_MONTH)):
        r = FIRST_DATA_ROW + offset
        cells = {k: num(d.get(("32_RETRO_PAY", f"{k}{r}"))) for k in "MQRST"}
        # M = monthly delta, Q = whole months, R = remaining days, S = days in month, T = amount.
        monthly, months, rest, days, amount = (cells[k] for k in "MQRST")
        if None in (monthly, months, rest, days, amount):
            breaks.append(f"row {r}: missing {cells}")
            continue
        implied = round(monthly * (months + rest / days), 2)
        if abs(implied - amount) > 0.01:
            breaks.append(f"row {r}: {amount} != {monthly} x ({months} + {rest}/{days})")
    check("S14", "Every settlement row satisfies amount = monthly delta x (months + rest/days)",
          not breaks, "0 rows breaking the contract", breaks or 0)

    # ---- the retro gate --------------------------------------------------------
    e = run(make_retro(os.path.join(ROOT, "out", f"_scn_retro_off_{tag}.xlsx"), MID_MONTH,
                       gate_on=False))
    off = [num(e.get(("32_RETRO_PAY", f"T{FIRST_DATA_ROW + i}"))) for i in range(len(MID_MONTH))]
    check("S15", "Retro gate MOD_RETRO_PAY off: every settlement drops to zero",
          all(v == 0 for v in off), "every settlement 0", off)

    gate_r = summary_row(e, "بوابة التسويات")
    gate_text = e.get(("32_RETRO_PAY", f"D{gate_r}")) if gate_r else None
    check("S16", "Retro gate off: the summary reports DEFINED, OUT",
          isinstance(gate_text, str) and gate_text.startswith("DEFINED, OUT"),
          "DEFINED, OUT / معرّف خارج الدورة", gate_text)

    gross = {}
    for name, vals in (("on", d), ("off", e)):
        row = summary_row(vals, "إجمالي الأجر الإجمالي الشهري")
        gross[name] = num(vals.get(("32_RETRO_PAY", f"D{row}"))) if row else None
    check("S17", "Retro gate off does not change the payroll gross it is measured against",
          gross["off"] is not None and gross["on"] is not None
          and abs(gross["off"] - gross["on"]) < 0.01,
          gross["on"], gross["off"])

    summary = {"engines": engines, "as_of": str(OLD), "seconds": seconds,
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
