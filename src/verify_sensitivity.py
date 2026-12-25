"""Sensitivity test: prove the compliance controls and V47 can actually fail.

A control that reads zero on every file proves nothing. This stage injects one
known defect at a time into a throw-away copy, recalculates the copy in
LibreOffice, and requires the matching control to report the defect — and the
other controls to stay clean. It then calls the same `verify.lifecycle_counts`
function that V47 uses, so the guard's own recomputation is proved sensitive,
not just the cell it reads.

Cases:
  S0  intact workbook            every tested control clean, all COMPLIANT
  S1  fixed-term end put in the past on an active employee
                                 C-20 = 1, BREACH, V47 count names EMP-013
  S2  separation record made effective (past last day + signed clearance)
                                 C-21 = 1, BREACH, V47 count names SEP-001
  S3  a live contract marked not registered
                                 C-11 = 1, BREACH
  S4  MOD_OFFBOARDING switched off
                                 C-20 and C-21 report N/A (the atom leaves the cycle)
  S5  work-regulations policy lapsed           C-02 BREACH
  S6  a person with a disability removed from the quota count
                                               C-03 BREACH
  S7  two Egyptians recorded as expatriates     C-08 BREACH
  S8  an active pay version below the minimum wage
                                               C-09 BREACH
  S9  one dossier document set to N            C-13 BREACH (weakest file, not mean)
  S10 privacy policy lapsed                    C-14 BREACH
  S11 anti-harassment policy lapsed            C-15 BREACH
  S12 sick days taken beyond the statutory entitlement
                                               C-16 BREACH
  S13 part-time basic pay below the hourly floor
                                               C-19 BREACH
  S14 every employee inactivated             C-01 N/A (no population)
  S15 training-fund switch off               C-04 BREACH
  S16 emergency-fund switch off              C-05 BREACH
  S17 both fund thresholds above headcount   C-04 and C-05 N/A
  S18 nursery threshold lowered onto 14 women C-06 BREACH
  S19 nursery recorded, same threshold       C-06 COMPLIANT
  S20 union threshold lowered onto 31 staff  C-07 BREACH
  S21 committee recorded, same threshold     C-07 COMPLIANT
  S22 a version-2 pay row closes            C-10 BREACH (25 of 26)
  S23 one injury is reported late           C-12 BREACH (5 of 6)
  S24 evaluation date past both deadlines   C-17 and C-18 DUE
  S25 presence above 12 hours                C-22 BREACH
  S26 C-23..C-27 at exact limits             all COMPLIANT (boundary)
  S27 C-23..C-27 one step above limits       all BREACH (negative)
  S28 C-23..C-27 module gates off            all N/A (out of cycle)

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

# Row of each control in 17_COMPLIANCE (header row 4, C-01 on row 5).
CONTROL_ROW = {
    "C-01": 5, "C-02": 6, "C-03": 7, "C-04": 8, "C-05": 9, "C-06": 10,
    "C-07": 11, "C-08": 12, "C-09": 13, "C-10": 14, "C-11": 15, "C-12": 16,
    "C-13": 17, "C-14": 18, "C-15": 19, "C-16": 20, "C-17": 21, "C-18": 22,
    "C-19": 23, "C-20": 24, "C-21": 25, "C-22": 26,
    "C-23": 27, "C-24": 28, "C-25": 29, "C-26": 30, "C-27": 31,
}

# The status the untouched file must show for each control, read off the sheet
# and then held here: a baseline that is already wrong proves nothing.
BASELINE_STATUS = {
    "C-01": "COMPLIANT", "C-02": "COMPLIANT", "C-03": "COMPLIANT",
    "C-04": "COMPLIANT", "C-05": "COMPLIANT", "C-06": "N/A", "C-07": "N/A",
    "C-08": "COMPLIANT", "C-09": "COMPLIANT", "C-10": "COMPLIANT",
    "C-11": "COMPLIANT", "C-12": "COMPLIANT", "C-13": "COMPLIANT",
    "C-14": "COMPLIANT", "C-15": "COMPLIANT", "C-16": "COMPLIANT",
    "C-17": "SCHEDULED", "C-18": "SCHEDULED", "C-19": "COMPLIANT",
    "C-20": "COMPLIANT", "C-21": "COMPLIANT", "C-22": "COMPLIANT",
    "C-23": "COMPLIANT", "C-24": "COMPLIANT", "C-25": "COMPLIANT",
    "C-26": "COMPLIANT", "C-27": "COMPLIANT",
}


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
    """The tested controls must be clean on the untouched file.

    Each control's actual column is held to the shape it has by design: a
    defect count reads zero, a population reads a positive number, a quota or a
    deadline reads at least its requirement. Where the actual is a population
    or a threshold (C-02/C-03/C-08/C-14/C-18), the status is the clean signal.
    """
    zero_based = {"C-09", "C-11", "C-16", "C-19", "C-20", "C-21", "C-22",
                  "C-23", "C-24", "C-25", "C-26"}
    population = {"C-01", "C-02", "C-04", "C-05", "C-06", "C-07", "C-08"}
    met = {"C-03", "C-10", "C-12", "C-27"}
    checks = []
    for code, row in sorted(CONTROL_ROW.items(), key=lambda item: item[1]):
        actual = num(read(cells, "17_COMPLIANCE", f"D{row}"))
        required = num(read(cells, "17_COMPLIANCE", f"E{row}"))
        if code in zero_based:
            checks.append((f"{code} clean", actual == 0, 0, actual))
        elif code in population:
            checks.append((f"{code} population", actual is not None and actual > 0, "> 0", actual))
        elif code in met:
            checks.append((f"{code} meets requirement",
                           actual is not None and required is not None and actual >= required,
                           f">= {required}", actual))
        elif code == "C-13":
            # C-13 counts missing or unfilled mandatory items; the clean file has 0.
            checks.append(("C-13 clean (no missing item)", actual == 0, 0, actual))
        checks.append((f"{code} status",
                       read(cells, "17_COMPLIANCE", f"F{row}") == BASELINE_STATUS[code],
                       BASELINE_STATUS[code], read(cells, "17_COMPLIANCE", f"F{row}")))
    return checks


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


def toggle_row(wb, code):
    """The 03_TOGGLES row of one flag, found by its code, not by a typed row."""
    ws = wb["03_TOGGLES"]
    for r in range(5, 5 + len(spec.TOGGLES)):
        if ws[f"A{r}"].value == code:
            return ws, r
    raise SystemExit(f"03_TOGGLES: no toggle named {code}")


def param_row(wb, code):
    """The newest version row of a parameter, read from 04_PARAMS itself."""
    ws = wb["04_PARAMS"]
    best = None
    for r in range(5, ws.max_row + 1):
        if ws[f"A{r}"].value == code:
            version = ws[f"J{r}"].value or 1
            if best is None or version > best[1]:
                best = (r, version)
    if best is None:
        raise SystemExit(f"04_PARAMS: no parameter named {code}")
    return ws, best[0]


def profile_row(wb, label):
    """The 07_COMPANY profile row whose field name contains `label`."""
    ws = wb["07_COMPANY"]
    for r in range(6, 40):
        value = ws[f"A{r}"].value
        if isinstance(value, str) and label in value:
            return ws, r
    raise SystemExit(f"07_COMPANY: no profile field containing {label}")


def pattern_row(wb, code):
    """The 06_REF work-pattern row whose code is `code` and hours are numeric."""
    ws = wb["06_REF"]
    for r in range(5, ws.max_row + 1):
        if ws[f"A{r}"].value == code and isinstance(ws[f"D{r}"].value, (int, float)):
            return ws, r
    raise SystemExit(f"06_REF: no work pattern named {code}")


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

    # A per-process name keeps two concurrent check_all runs from deleting each
    # other's scratch copy (learned when an overlapping run hit FileNotFoundError).
    tmp = os.path.join(ROOT, "out", f"_sensitivity_case_{os.getpid()}.xlsx")

    def add(name, engine, detail, rows):
        engines.add(engine)
        results.extend(rows)
        results.append({"case": name, "check": "injected", "pass": True,
                        "expected": detail, "actual": detail})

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
    add("S1 expired contract", engine, detail, rows)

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
    add("S2 effective separation", engine, detail, rows)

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
    add("S3 unregistered contract", engine, detail, rows)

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
    add("S4 toggle off", engine, detail, rows)

    # ---- One defect per remaining control that can fail on the demo data. ----

    def policy_lapsed(wb, code):
        ws = wb["07_COMPANY"]
        r = row_of(ws, 42, code)
        ws[f"F{r}"] = datetime.date(2020, 1, 1)  # end of validity in the past
        return f"{code} policy end -> 2020-01-01"

    def employees_row(wb, emp):
        return row_of(wb["09_EMPLOYEES"], 5, emp)

    # S5 — the work-regulations policy lapses while headcount is over the threshold.
    def mutate_c02(wb):
        return policy_lapsed(wb, "POL-012")

    # S6 — one person with a disability leaves the quota count.
    def mutate_c03(wb):
        ws = wb["09_EMPLOYEES"]
        for r in range(5, ws.max_row + 1):
            if ws[f"A{r}"].value and ws[f"J{r}"].value == "Y" and ws[f"AD{r}"].value == "Active":
                ws[f"J{r}"] = "N"
                return f"PWD {ws[f'A{r}'].value} Y -> N"
        raise SystemExit("no active employee with PWD = Y")

    # S7 — two Egyptians are recorded as expatriates, above the 10% cap.
    def mutate_c08(wb):
        ws = wb["09_EMPLOYEES"]
        changed = []
        for r in range(5, ws.max_row + 1):
            if len(changed) == 2:
                break
            if (ws[f"A{r}"].value and ws[f"F{r}"].value == "EG"
                    and ws[f"AD{r}"].value == "Active"):
                ws[f"F{r}"] = "SD"
                changed.append(ws[f"A{r}"].value)
        return f"nationality EG -> SD: {changed}"

    # S8 — an active pay version pays less than the statutory minimum.
    def mutate_c09(wb):
        ws = wb["12_PAY_HISTORY"]
        as_of = as_day(wb["01_CONTROL"]["C4"].value)
        for r in range(5, ws.max_row + 1):
            if ws[f"B{r}"].value == "EMP-005":
                start, end = as_day(ws[f"D{r}"].value), as_day(ws[f"E{r}"].value)
                if start and end and start <= as_of <= end:
                    for col in ("F", "G", "H", "I", "J"):
                        ws[f"{col}{r}"] = 1000 if col == "F" else 0
                    return f"EMP-005 active pay row {r}: gross -> 1000"
        raise SystemExit("EMP-005 has no active pay version")

    # S9 — one document of one dossier is missing.
    def mutate_c13(wb):
        ws = wb["27_DOCS"]
        r = row_of(ws, 5, "EMP-001")
        ws[f"C{r}"] = "N"
        return "EMP-001 document D01 -> N (one required document missing)"

    # S10 and S11 — the retention and anti-harassment policies lapse.
    def mutate_c14(wb):
        return policy_lapsed(wb, "POL-007")

    def mutate_c15(wb):
        return policy_lapsed(wb, "POL-011")

    # S12 — sick days taken beyond the 12-month statutory entitlement.
    def mutate_c16(wb):
        ws = wb["14_LEAVE"]
        r = row_of(ws, 5, "EMP-001")
        ws[f"M{r}"] = 400
        return "EMP-001 sick days taken -> 400 (entitlement 360)"

    # S13 — part-time basic pay below the hourly floor for its pattern.
    def mutate_c19(wb):
        ws = wb["09_EMPLOYEES"]
        r = row_of(ws, 5, "EMP-031")
        ws[f"V{r}"] = 1000
        return "EMP-031 part-time basic 8000 -> 1000"

    def expect_control(row, code, want="skip", low=None, status="BREACH", guard=True,
                       require=None):
        def check(cells, book):
            actual = num(read(cells, "17_COMPLIANCE", f"D{row}"))
            needed = num(read(cells, "17_COMPLIANCE", f"E{row}"))
            seen = read(cells, "17_COMPLIANCE", f"F{row}")
            rows = []
            if low is not None:
                rows.append((f"{code} counts it", actual is not None and actual < low,
                             f"< {low}", actual))
            elif want != "skip":
                rows.append((f"{code} counts it", actual == want, want, actual))
            if require is not None:
                rows.append((f"{code} requirement", needed == require, require, needed))
            rows.append((f"{code} status", seen == status, status, seen))
            if guard:
                # A shared block must not pass for a working check.
                rows.extend([
                    ("C-20 stayed clean", num(read(cells, "17_COMPLIANCE", "D24")) == 0,
                     0, read(cells, "17_COMPLIANCE", "D24")),
                    ("C-21 stayed clean", num(read(cells, "17_COMPLIANCE", "D25")) == 0,
                     0, read(cells, "17_COMPLIANCE", "D25")),
                ])
            return rows
        return check

    def expect_statuses(pairs):
        """Several control statuses at once, with no lifecycle assertion."""
        def check(cells, book):
            return [(f"{code} status",
                     read(cells, "17_COMPLIANCE", f"F{CONTROL_ROW[code]}") == want,
                     want, read(cells, "17_COMPLIANCE", f"F{CONTROL_ROW[code]}"))
                    for code, want in pairs]
        return check

    # The control's actual column is a population or a threshold for C-02, C-03,
    # C-08, C-14 and C-15, so only the status must flip there.
    extra = [
        ("S5 work-regulations policy lapsed", "C-02", mutate_c02, "skip"),
        ("S6 disability quota shortfall", "C-03", mutate_c03, 1),
        ("S7 expat quota exceeded", "C-08", mutate_c08, 4),
        ("S8 below minimum wage", "C-09", mutate_c09, 1),
        ("S9 weakened dossier", "C-13", mutate_c13, None),
        ("S10 retention policy lapsed", "C-14", mutate_c14, "skip"),
        ("S11 harassment policy lapsed", "C-15", mutate_c15, 0),
        ("S12 sick entitlement exceeded", "C-16", mutate_c16, 1),
        ("S13 part-time hourly floor", "C-19", mutate_c19, 1),
    ]

    def expect_c13(cells, book):
        # AK is the Status column of the dossier matrix: 29 catalogue documents
        # in C..AE, then Required/Done/Missing/Blank/Completeness/Status.
        seen = read(cells, "27_DOCS", "AK5")
        return expect_control(CONTROL_ROW["C-13"], "C-13", want=1)(cells, book) + [
            ("EMP-001 dossier status",
             isinstance(seen, str) and not seen.startswith("COMPLETE"),
             "anything but COMPLETE", seen),
        ]

    for name, code, mutate, want in extra:
        row = CONTROL_ROW[code]
        expect = expect_c13 if code == "C-13" else expect_control(row, code, want=want)
        engine, detail, rows = run_case(tmp, name, mutate, expect)
        add(name, engine, detail, rows)

    # ---- The controls that had no negative proof before this round. ----

    def toggle_off(code):
        def mutate(wb):
            ws, r = toggle_row(wb, code)
            ws[f"E{r}"] = "N"
            return f"{code} -> N"
        return mutate

    def set_param(code, value):
        def mutate(wb):
            ws, r = param_row(wb, code)
            before = ws[f"D{r}"].value
            ws[f"D{r}"] = value
            return f"{code} {before} -> {value}"
        return mutate

    def set_profile(label, value):
        def mutate(wb):
            ws, r = profile_row(wb, label)
            before = ws[f"B{r}"].value
            ws[f"B{r}"] = value
            return f"{label} {before} -> {value}"
        return mutate

    def both_fund_thresholds(wb):
        out = []
        for code in ("TRAINING_FUND_THRESHOLD", "EMERGENCY_FUND_THRESHOLD"):
            ws, r = param_row(wb, code)
            out.append(f"{code} {ws[f'D{r}'].value} -> 40")
            ws[f"D{r}"] = 40
        return "; ".join(out)

    def nursery_recorded(wb):
        first = set_param("NURSERY_THRESHOLD_FEMALES", 10)(wb)
        second = set_profile("دار الحضانة", "عقد ساري مع دار حضانة — 2026-01-01")(wb)
        return f"{first}; {second}"

    def committee_recorded(wb):
        first = set_param("UNION_THRESHOLD", 20)(wb)
        second = set_profile("اللجنة النقابية", "قائمة — محضر تشكيل 2026-02-01")(wb)
        return f"{first}; {second}"

    def mutate_no_staff(wb):
        ws = wb["09_EMPLOYEES"]
        n = 0
        for r in range(5, ws.max_row + 1):
            if ws[f"A{r}"].value and ws[f"AD{r}"].value == "Active":
                ws[f"AD{r}"] = "Inactive"
                n += 1
        return f"{n} employees Active -> Inactive"

    def mutate_pay_version(wb):
        ws = wb["12_PAY_HISTORY"]
        for r in range(5, ws.max_row + 1):
            if ws[f"C{r}"].value == 2:
                ws[f"E{r}"] = datetime.date(2020, 1, 1)
                return f"pay row {r} ({ws[f'B{r}'].value} v2) closed at 2020-01-01"
        raise SystemExit("no version-2 pay row")

    def mutate_late_injury(wb):
        ws = wb["24_RELATIONS"]
        r = row_of(ws, 5, "INC-001")
        ws[f"G{r}"] = "N"
        return "INC-001 reported within 48h Y -> N"

    def mutate_as_of(wb):
        ws = wb["01_CONTROL"]
        before = ws["C4"].value
        ws["C4"] = datetime.date(2027, 1, 31)
        return f"AS_OF {before} -> 2027-01-31"

    def mutate_presence(wb):
        ws = wb["13_TIMESHEET"]
        before = ws["E5"].value
        ws["E5"] = 13.0
        return f"13_TIMESHEET E5 worked {before} -> 13.0 (presence above 12 h)"

    def mutate_c23_c27_boundary(wb):
        as_of = as_day(wb["01_CONTROL"]["C4"].value)
        ts = wb["13_TIMESHEET"]
        r = row_of(ts, 5, "EMP-001")
        ts[f"E{r}"] = 8
        ts[f"F{r}"] = 2
        ref, pr = pattern_row(wb, "REM")
        before = ref[f"D{pr}"].value
        ref[f"D{pr}"] = 9.6
        ct = wb["10_CONTRACTS"]
        rc = row_of(ct, 5, "CT-001")
        ct[f"J{rc}"] = "N"
        ct[f"F{rc}"] = as_of + datetime.timedelta(days=16)
        par, rp = param_row(wb, "OT_DIRECTORATE_NOTICE_DAYS")
        par[f"I{rp}"] = as_of
        return (f"EMP-001 worked=8, OT=2; REM hours {before}->9.6 (48/week); "
                f"CT-001 end AS_OF+16, registered N; OT_DIRECTORATE_NOTICE_DAYS To=AS_OF")

    def mutate_c23_c27_breach(wb):
        as_of = as_day(wb["01_CONTROL"]["C4"].value)
        ts = wb["13_TIMESHEET"]
        r = row_of(ts, 5, "EMP-001")
        ts[f"E{r}"] = 8.1
        ts[f"F{r}"] = 2.1
        ref, pr = pattern_row(wb, "REM")
        before = ref[f"D{pr}"].value
        ref[f"D{pr}"] = 9.7
        ct = wb["10_CONTRACTS"]
        rc = row_of(ct, 5, "CT-001")
        ct[f"J{rc}"] = "N"
        ct[f"F{rc}"] = as_of + datetime.timedelta(days=15)
        par, rp = param_row(wb, "OT_DIRECTORATE_NOTICE_DAYS")
        par[f"I{rp}"] = as_of - datetime.timedelta(days=1)
        return (f"EMP-001 worked=8.1, OT=2.1; REM hours {before}->9.7 (48.5/week); "
                f"CT-001 end AS_OF+15, registered N; OT_DIRECTORATE_NOTICE_DAYS To=AS_OF-1")

    def expect_c23_c27_boundary(cells, book):
        rows = []
        for code, row, want in (("C-23", 27, 0), ("C-24", 28, 0),
                                ("C-25", 29, 0), ("C-26", 30, 0)):
            actual = num(read(cells, "17_COMPLIANCE", f"D{row}"))
            seen = read(cells, "17_COMPLIANCE", f"F{row}")
            rows.append((f"{code} boundary count", actual == want, want, actual))
            rows.append((f"{code} boundary status", seen == "COMPLIANT", "COMPLIANT", seen))
        actual = num(read(cells, "17_COMPLIANCE", "D31"))
        seen = read(cells, "17_COMPLIANCE", "F31")
        rows.append(("C-27 boundary count", actual == 16, 16, actual))
        rows.append(("C-27 boundary status", seen == "COMPLIANT", "COMPLIANT", seen))
        return rows

    def expect_c23_c27_breach(cells, book):
        rows = []
        for code, row, want in (("C-23", 27, 1), ("C-24", 28, 1),
                                ("C-25", 29, 2), ("C-26", 30, 1)):
            actual = num(read(cells, "17_COMPLIANCE", f"D{row}"))
            seen = read(cells, "17_COMPLIANCE", f"F{row}")
            rows.append((f"{code} breach count", actual == want, want, actual))
            rows.append((f"{code} breach status", seen == "BREACH", "BREACH", seen))
        actual = num(read(cells, "17_COMPLIANCE", "D31"))
        seen = read(cells, "17_COMPLIANCE", "F31")
        rows.append(("C-27 breach count", actual == 15, 15, actual))
        rows.append(("C-27 breach status", seen == "BREACH", "BREACH", seen))
        rows.extend([
            ("C-22 stayed clean", num(read(cells, "17_COMPLIANCE", "D26")) == 0,
             0, read(cells, "17_COMPLIANCE", "D26")),
            ("C-20 stayed clean", num(read(cells, "17_COMPLIANCE", "D24")) == 0,
             0, read(cells, "17_COMPLIANCE", "D24")),
            ("C-21 stayed clean", num(read(cells, "17_COMPLIANCE", "D25")) == 0,
             0, read(cells, "17_COMPLIANCE", "D25")),
        ])
        return rows

    def mutate_c23_c27_gates_off(wb):
        out = []
        for code in ("MOD_SHIFTS", "MOD_ONBOARDING", "MOD_COMPLIANCE"):
            ws, r = toggle_row(wb, code)
            ws[f"E{r}"] = "N"
            out.append(f"{code} -> N")
        return "; ".join(out)

    def expect_c23_c27_gates_off(cells, book):
        rows = []
        for i, row in enumerate(range(27, 32), start=23):
            seen = read(cells, "17_COMPLIANCE", f"F{row}")
            rows.append((f"C-{i} gated off",
                         isinstance(seen, str) and seen.startswith("N/A"),
                         "N/A — OUT OF CYCLE", seen))
        return rows

    later = [
        ("S14 no staff", mutate_no_staff,
         expect_control(CONTROL_ROW["C-01"], "C-01", want=0, status="N/A", guard=False)),
        ("S15 training fund switched off", toggle_off("MOD_TRAINING_FUND"),
         expect_control(CONTROL_ROW["C-04"], "C-04")),
        ("S16 emergency fund switched off", toggle_off("MOD_EMERGENCY_FUND"),
         expect_control(CONTROL_ROW["C-05"], "C-05")),
        ("S17 fund thresholds above headcount", both_fund_thresholds,
         expect_statuses([("C-04", "N/A"), ("C-05", "N/A")])),
        ("S18 nursery threshold reached", set_param("NURSERY_THRESHOLD_FEMALES", 10),
         expect_control(CONTROL_ROW["C-06"], "C-06", status="BREACH")),
        ("S19 nursery recorded", nursery_recorded,
         expect_control(CONTROL_ROW["C-06"], "C-06", status="COMPLIANT")),
        ("S20 union threshold reached", set_param("UNION_THRESHOLD", 20),
         expect_control(CONTROL_ROW["C-07"], "C-07", status="BREACH")),
        ("S21 committee recorded", committee_recorded,
         expect_control(CONTROL_ROW["C-07"], "C-07", status="COMPLIANT")),
        # The employees who completed a year stay 26; the live version-2 pay rows
        # fall to 25, which is the requirement column, so the control must breach.
        ("S22 increment pay version closed", mutate_pay_version,
         expect_control(CONTROL_ROW["C-10"], "C-10", require=25)),
        ("S23 injury reported late", mutate_late_injury,
         expect_control(CONTROL_ROW["C-12"], "C-12", want=5)),
        ("S24 date past both deadlines", mutate_as_of,
         expect_statuses([("C-17", "DUE — verify payment"), ("C-18", "DUE — verify payment")])),
        ("S25 presence above 12 hours", mutate_presence,
         expect_control(CONTROL_ROW["C-22"], "C-22", want=1)),
        ("S26 C-23..C-27 boundary at exact limits", mutate_c23_c27_boundary,
         expect_c23_c27_boundary),
        ("S27 C-23..C-27 one step above limits", mutate_c23_c27_breach,
         expect_c23_c27_breach),
        ("S28 C-23..C-27 gates off", mutate_c23_c27_gates_off,
         expect_c23_c27_gates_off),
    ]

    for name, mutate, expect in later:
        engine, detail, rows = run_case(tmp, name, mutate, expect)
        add(name, engine, detail, rows)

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
