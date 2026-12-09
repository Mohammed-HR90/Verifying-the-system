"""Sensitivity test: prove the compliance controls and V47 can actually fail.

A control that reads zero on every file proves nothing. This stage injects one
known lifecycle defect at a time into a throw-away copy, recalculates the copy in
LibreOffice, and requires the matching control to report the defect — and the
other controls to stay clean. It then calls the same `verify.lifecycle_counts`
function that V47 uses, so the guard's own recomputation is proved sensitive,
not just the cell it reads.

Cases:
  S0  intact workbook            C-20 = 0, C-21 = 0, C-11 = 0, all COMPLIANT
  S1  fixed-term end put in the past on an active employee
                                 C-20 = 1, BREACH, V47 count names EMP-013
  S2  separation record made effective (past last day + signed clearance)
                                 C-21 = 1, BREACH, V47 count names SEP-001
  S3  a live contract marked not registered
                                 C-11 = 1, BREACH
  S4  MOD_OFFBOARDING switched off
                                 C-20 and C-21 report N/A (the atom leaves the cycle)

    python3 src/verify_sensitivity.py
"""
import datetime
import json
import os
import sys
import warnings

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402

import spec  # noqa: E402
import verify  # noqa: E402
import xlsxcalc  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = verify.OUT
REPORT = os.path.join(ROOT, "out", "sensitivity_report.json")


def as_day(value):
    return verify.as_day(value)


def row_of(ws, first, prefix, column=1):
    """The row whose key cell equals `prefix`, read from the sheet, not typed."""
    for r in range(first, ws.max_row + 1):
        key = ws.cell(row=r, column=column).value
        if key == prefix:
            return r
    raise SystemExit(f"{ws.title}: no row named {prefix}")


def engine_values(path):
    """Cell values after a real recalculation, plus the engine name."""
    cells = xlsxcalc.office_values(path, 0)
    if cells is not None:
        return cells, "libreoffice"
    return xlsxcalc.formula_values(path), "formulas"


def read(cells, sheet, cell):
    return cells.get((sheet.upper(), cell.upper()))


def num(value):
    try:
        return float(value)
    except Exception:
        return None


def baseline_expectations(cells):
    """The three controls must be clean on the untouched file."""
    return [
        ("C-20 clean", num(read(cells, "17_COMPLIANCE", "D24")) == 0,
         "0", read(cells, "17_COMPLIANCE", "D24")),
        ("C-20 status", read(cells, "17_COMPLIANCE", "F24") == "COMPLIANT",
         "COMPLIANT", read(cells, "17_COMPLIANCE", "F24")),
        ("C-21 clean", num(read(cells, "17_COMPLIANCE", "D25")) == 0,
         "0", read(cells, "17_COMPLIANCE", "D25")),
        ("C-21 status", read(cells, "17_COMPLIANCE", "F25") == "COMPLIANT",
         "COMPLIANT", read(cells, "17_COMPLIANCE", "F25")),
        ("C-11 clean", num(read(cells, "17_COMPLIANCE", "D15")) == 0,
         "0", read(cells, "17_COMPLIANCE", "D15")),
        ("C-11 status", read(cells, "17_COMPLIANCE", "F15") == "COMPLIANT",
         "COMPLIANT", read(cells, "17_COMPLIANCE", "F15")),
    ]


def run_case(path, name, mutate, expectations, guard=None):
    """Apply one mutation to a copy, recalculate it, and judge the expectations."""
    wb = openpyxl.load_workbook(SRC)
    detail = mutate(wb)
    wb.save(path)
    book = openpyxl.load_workbook(path)
    cells, engine = engine_values(path)
    os.remove(path)

    rows = []
    for label, ok, expected, actual in expectations(cells, book):
        rows.append({"case": name, "check": label, "pass": bool(ok),
                     "expected": expected, "actual": actual})
    if guard is not None:
        # The guard's own recomputation, on the same mutated copy.
        as_of = as_day(book["01_CONTROL"]["C4"].value)
        found = verify.lifecycle_counts(book, as_of)
        rows.append(guard(found))
    return engine, detail, rows


def main():
    if not os.path.exists(SRC):
        raise SystemExit(f"missing {SRC} — run src/build.py first")

    results = []
    engines = set()

    # S0 — the untouched workbook. A control that is already broken proves nothing.
    cells, engine = engine_values(SRC)
    engines.add(engine)
    for label, ok, expected, actual in baseline_expectations(cells):
        results.append({"case": "S0 intact", "check": label, "pass": bool(ok),
                        "expected": expected, "actual": actual})

    tmp = os.path.join(ROOT, "out", "_sensitivity_case.xlsx")

    # S1 — an expired fixed-term contract on an active employee.
    def mutate_end(wb):
        ws = wb["10_CONTRACTS"]
        r = row_of(ws, 5, "CT-103")
        before = ws[f"F{r}"].value
        ws[f"F{r}"] = datetime.date(2020, 1, 1)
        return f"CT-103 end {before} -> 2020-01-01"

    def expect_c20(cells, book):
        return [
            ("C-20 counts it", num(read(cells, "17_COMPLIANCE", "D24")) == 1,
             "1", read(cells, "17_COMPLIANCE", "D24")),
            ("C-20 status", read(cells, "17_COMPLIANCE", "F24") == "BREACH",
             "BREACH", read(cells, "17_COMPLIANCE", "F24")),
            ("C-21 did not move", num(read(cells, "17_COMPLIANCE", "D25")) == 0,
             "0", read(cells, "17_COMPLIANCE", "D25")),
        ]

    def guard_expired(found):
        ok = found["expired"] == ["EMP-013"]
        return {"case": "S1 expired contract", "check": "V47 guard names the employee",
                "pass": ok, "expected": ["EMP-013"], "actual": found["expired"]}

    engine, detail, rows = run_case(tmp, "S1 expired contract", mutate_end,
                                    expect_c20, guard_expired)
    engines.add(engine)
    results.extend(rows)
    results.append({"case": "S1 expired contract", "check": "injected", "pass": True,
                    "expected": detail, "actual": detail})

    # S2 — a signed, past-dated separation on an employee who is still active.
    def mutate_sep(wb):
        ws = wb["25_OFFBOARDING"]
        r = row_of(ws, 5, "SEP-001")
        ws[f"D{r}"] = datetime.date(2026, 6, 30)
        ws[f"O{r}"] = "Y"
        return "SEP-001 last day 2026-06-30, clearance Y"

    def expect_c21(cells, book):
        return [
            ("C-21 counts it", num(read(cells, "17_COMPLIANCE", "D25")) == 1,
             "1", read(cells, "17_COMPLIANCE", "D25")),
            ("C-21 status", read(cells, "17_COMPLIANCE", "F25") == "BREACH",
             "BREACH", read(cells, "17_COMPLIANCE", "F25")),
            ("C-20 did not move", num(read(cells, "17_COMPLIANCE", "D24")) == 0,
             "0", read(cells, "17_COMPLIANCE", "D24")),
            ("lifecycle column reads EFFECTIVE",
             isinstance(read(cells, "25_OFFBOARDING", "U5"), str)
             and read(cells, "25_OFFBOARDING", "U5").startswith("EFFECTIVE"),
             "EFFECTIVE / نافذ", read(cells, "25_OFFBOARDING", "U5")),
        ]

    def guard_sep(found):
        ok = found["sepbad"] == ["SEP-001/EMP-013"]
        return {"case": "S2 effective separation", "check": "V47 guard names the record",
                "pass": ok, "expected": ["SEP-001/EMP-013"], "actual": found["sepbad"]}

    engine, detail, rows = run_case(tmp, "S2 effective separation", mutate_sep,
                                    expect_c21, guard_sep)
    engines.add(engine)
    results.extend(rows)
    results.append({"case": "S2 effective separation", "check": "injected", "pass": True,
                    "expected": detail, "actual": detail})

    # S3 — a live contract that is not registered with the Ministry of Labour.
    def mutate_reg(wb):
        ws = wb["10_CONTRACTS"]
        r = row_of(ws, 5, "CT-001")
        ws[f"J{r}"] = "N"
        return "CT-001 registration Y -> N"

    def expect_c11(cells, book):
        return [
            ("C-11 counts it", num(read(cells, "17_COMPLIANCE", "D15")) == 1,
             "1", read(cells, "17_COMPLIANCE", "D15")),
            ("C-11 status", read(cells, "17_COMPLIANCE", "F15") == "BREACH",
             "BREACH", read(cells, "17_COMPLIANCE", "F15")),
        ]

    engine, detail, rows = run_case(tmp, "S3 unregistered contract", mutate_reg, expect_c11)
    engines.add(engine)
    results.extend(rows)
    results.append({"case": "S3 unregistered contract", "check": "injected", "pass": True,
                    "expected": detail, "actual": detail})

    # S4 — the whole offboarding module leaves the cycle through its own switch.
    def mutate_toggle(wb):
        ws = wb["03_TOGGLES"]
        rows = {ws[f"A{r}"].value: r for r in range(5, 5 + len(spec.TOGGLES))}
        ws[f"E{rows['MOD_OFFBOARDING']}"] = "N"
        return "MOD_OFFBOARDING -> N"

    def expect_off(cells, book):
        s20 = read(cells, "17_COMPLIANCE", "F24")
        s21 = read(cells, "17_COMPLIANCE", "F25")
        return [
            ("C-20 leaves the cycle", isinstance(s20, str) and s20.startswith("N/A"),
             "N/A — OUT OF CYCLE", s20),
            ("C-21 leaves the cycle", isinstance(s21, str) and s21.startswith("N/A"),
             "N/A — OUT OF CYCLE", s21),
        ]

    engine, detail, rows = run_case(tmp, "S4 toggle off", mutate_toggle, expect_off)
    engines.add(engine)
    results.extend(rows)
    results.append({"case": "S4 toggle off", "check": "injected", "pass": True,
                    "expected": detail, "actual": detail})

    passed = sum(1 for r in results if r["pass"])
    summary = {"engines": sorted(engines), "checks": results, "passed": passed,
               "total": len(results), "result": "PASS" if passed == len(results) else "FAIL"}
    with open(REPORT, "w", encoding="utf-8") as fh:
        json.dump(summary, fh, ensure_ascii=False, indent=2)

    print(json.dumps({k: v for k, v in summary.items() if k != "checks"},
                     ensure_ascii=False, indent=2))
    for r in results:
        print(("PASS " if r["pass"] else "FAIL "), r["case"], "|", r["check"],
              "| expected:", r["expected"], "| actual:", r["actual"])
    print(f"report: {os.path.relpath(REPORT, ROOT)}")
    return 0 if summary["result"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
