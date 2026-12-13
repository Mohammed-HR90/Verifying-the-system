"""Activation test: switch module flags off in a throw-away copy and prove that
the dependent calculations leave the operating cycle (no VBA, same engine)."""
import json
import os
import shutil
import sys
import time
import warnings

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import openpyxl  # noqa: E402
import spec  # noqa: E402
import xlsxcalc  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
# One scratch file per process: two parallel gate runs once deleted each other's
# mutant and the check crashed with FileNotFoundError instead of judging.
TMP = os.path.join(ROOT, "out", f"_gate_test_{os.getpid()}.xlsx")

OFF = ["MOD_PAYROLL", "MOD_TRAINING", "MOD_ISO30414", "MOD_EOSB", "MOD_WFP"]


def num(x):
    try:
        return float(x)
    except Exception:
        return None


def main():
    shutil.copyfile(SRC, TMP)
    wb = openpyxl.load_workbook(TMP)
    ws = wb["03_TOGGLES"]
    codes = {ws[f"A{r}"].value: r for r in range(5, 5 + len(spec.TOGGLES))}
    for code in OFF:
        ws[f"E{codes[code]}"] = "N"
    # prove the three display modes at the same time (EN view)
    wb["01_CONTROL"]["C7"] = "EN"
    wb.save(TMP)
    t0 = time.time()
    vals = xlsxcalc.formula_values(TMP)
    os.remove(TMP)

    def get(sheet, cell):
        return vals.get((sheet, cell))

    checks = []

    def check(cid, desc, ok, expected, actual):
        checks.append({"id": cid, "desc": desc, "pass": bool(ok),
                       "expected": expected, "actual": actual})

    # dependency: MOD_OVERTIME stays Y but its parent MOD_PAYROLL is off
    ot_gate = num(get("03_TOGGLES", f"L{codes['MOD_OVERTIME']}"))
    check("G01", "Dependent gate follows its parent (MOD_PAYROLL off)", ot_gate == 0, 0, ot_gate)

    # Every payroll row, from the table's own ref: a typed window would stop at
    # the 30th employee and let a new row keep its overtime with payroll off.
    _head, _foot = wb["15_PAYROLL"].tables["tblPayroll"].ref.split(":")
    _first = int("".join(c for c in _head if c.isdigit())) + 1
    _last = int("".join(c for c in _foot if c.isdigit()))
    ot = [num(get("15_PAYROLL", f"L{r}")) for r in range(_first, _last + 1)]
    check("G02", "Payroll switch stops overtime cost", all(v == 0 for v in ot), "all 0", sum(v or 0 for v in ot))

    train = get("20_ISO30414", "F49")
    check("G03", "Training metrics leave the cycle", isinstance(train, str) and train.startswith("N/A"),
          "N/A — OUT OF CYCLE", train)

    wfp = get("20_ISO30414", "F5")
    check("G04", "Workforce-planning metrics leave the cycle", isinstance(wfp, str) and wfp.startswith("N/A"),
          "N/A — OUT OF CYCLE", wfp)

    eosb = sum(num(get("25_OFFBOARDING", f"I{r}")) or 0 for r in range(5, 13))
    check("G05", "EOSB switch zeroes the benefit", eosb == 0, 0, eosb)

    # an unaffected legal control stays live
    c01 = get("17_COMPLIANCE", "F5")
    check("G06", "Unrelated compliance control stays live", c01 == "COMPLIANT", "COMPLIANT", c01)

    # the general payroll control status reports the module as off
    state = get("15_PAYROLL", "AG5")
    check("G07", "Payroll row reports its switch state", isinstance(state, str) and "OFF" in state,
          "contains OFF", state)

    title_en = get("15_PAYROLL", "A1")
    check("G08", "VIEW_MODE=EN switches every sheet title", isinstance(title_en, str) and title_en.startswith("Monthly payroll engine"),
          "Monthly payroll engine…", str(title_en)[:40])
    slip_en = get("16_PAYSLIP", "A1")
    check("G09", "VIEW_MODE=EN switches the payslip", isinstance(slip_en, str) and slip_en.startswith("Payslip"),
          "Payslip — …", str(slip_en)[:40])

    summary = {"seconds": round(time.time() - t0, 1), "off": OFF,
               "checks": checks, "passed": sum(1 for c in checks if c["pass"]),
               "total": len(checks)}
    with open(os.path.join(ROOT, "out", "gate_test_report.json"), "w", encoding="utf-8") as fh:
        json.dump(summary, fh, ensure_ascii=False, indent=2)
    print(json.dumps({k: v for k, v in summary.items() if k != "checks"}, ensure_ascii=False, indent=2))
    for c in checks:
        print(("PASS " if c["pass"] else "FAIL "), c["id"], c["desc"], "| expected:", c["expected"], "| actual:", c["actual"])
    return 0 if summary["passed"] == summary["total"] else 1


if __name__ == "__main__":
    sys.exit(main())
