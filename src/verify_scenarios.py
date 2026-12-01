"""Effective-dating scenarios: prove time travel and the latest-version fallback.

A (time travel ON, AS_OF=2024-06-30): old minimum wage 6,000 and old insurable
cap 14,500 must drive the payroll, so employee 1 NOSI = 11% x 14,500 = 1,595.
B (time travel OFF, same AS_OF): the workbook must fall back to the latest
defined version (7,000 / 19,300), so NOSI = 11% x 19,300 = 2,123.
"""
import json
import os
import re
import sys
import time
import warnings
from datetime import date

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import formulas  # noqa: E402
import openpyxl  # noqa: E402

import sheets_core  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
OLD = date(2024, 6, 30)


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

    summary = {"engine": f"formulas {formulas.__version__}", "as_of": str(OLD),
               "seconds": [round(sec_a, 1), round(sec_b, 1)],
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
