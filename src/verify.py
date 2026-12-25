"""Recalculate the workbook with an independent Excel formula engine and verify outputs."""
import json
import math
import os
import re
import sys
import time
import warnings
from datetime import date, datetime, timedelta

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import openpyxl  # noqa: E402
from openpyxl.utils import get_column_letter, range_boundaries  # noqa: E402
import formulas  # noqa: E402
import spec  # noqa: E402
import calc  # noqa: E402
import export_pii  # noqa: E402
import retro  # noqa: E402
import sheets_ops  # noqa: E402
import xlsxcalc  # noqa: E402
import lambda_guard  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")


def load_values():
    t0 = time.time()
    xl = formulas.ExcelModel().loads(xlsxcalc.engine_safe(OUT)).finish()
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


_TABLE_BOOK = None


def saved_book():
    """The saved workbook, loaded once and shared (formulas, not values)."""
    global _TABLE_BOOK
    if _TABLE_BOOK is None:
        _TABLE_BOOK = openpyxl.load_workbook(OUT)
    return _TABLE_BOOK


def table_rows(sheet, table):
    """The data rows of a table, read from the saved file's own ref.

    A fixed window such as range(5, 35) stops checking the moment a register
    grows an employee; that is how V40 compared 30 of 31 payroll rows and
    called a correct fund figure wrong. The table knows its own extent.
    """
    global _TABLE_BOOK
    if _TABLE_BOOK is None:
        _TABLE_BOOK = openpyxl.load_workbook(OUT)
    head, foot = _TABLE_BOOK[sheet].tables[table].ref.split(":")
    first = int("".join(ch for ch in head if ch.isdigit())) + 1
    last = int("".join(ch for ch in foot if ch.isdigit()))
    return range(first, last + 1)


def as_day(value):
    """A date, or the date part of a datetime; any other value passes through."""
    return value.date() if hasattr(value, "date") else value


def lifecycle_counts(book, as_of):
    """Recompute the contract/separation lifecycle from the sheets themselves.

    V47 and the sensitivity test use this one function, so a mutation that the
    test shows the guard catching is the same code that judges the real file.
    Returns the live contracts and every record that breaks the lifecycle:
    an expired fixed-term contract, an effective separation on an active
    employee, a leaver with no separation record, and a master contract end that
    disagrees with the live contract row.
    """
    stat, cend, sepemp = {}, {}, set()
    for row in book["09_EMPLOYEES"].iter_rows(min_row=5, values_only=True):
        if row and isinstance(row[0], str) and row[0].startswith("EMP-"):
            stat[row[0]] = row[29]
            cend[row[0]] = as_day(row[13])
    live, badend = [], []
    ws = book["10_CONTRACTS"]
    for r in range(5, ws.max_row + 1):
        cid, emp = ws[f"A{r}"].value, ws[f"B{r}"].value
        if not (isinstance(cid, str) and cid.startswith("CT-")):
            continue
        vf, vt = as_day(ws[f"L{r}"].value), as_day(ws[f"M{r}"].value)
        ctype, cendate = ws[f"D{r}"].value, as_day(ws[f"F{r}"].value)
        if vf and vt and vf <= as_of <= vt:
            live.append((emp, ctype, cendate))
            if stat.get(emp) == "Active" and cendate and cendate != cend.get(emp):
                badend.append(f"{cid}/{emp}")
    expired = [e for e, t, c in live if t != "UNL" and c and c < as_of]
    sepbad = []
    ws = book["25_OFFBOARDING"]
    for r in range(5, ws.max_row + 1):
        sid = ws[f"A{r}"].value
        if not (isinstance(sid, str) and sid.startswith("SEP-")):
            continue
        emp, clo = ws[f"B{r}"].value, ws[f"O{r}"].value
        last = as_day(ws[f"D{r}"].value)
        sepemp.add(emp)
        if clo == "Y" and last and last <= as_of and stat.get(emp) == "Active":
            sepbad.append(f"{sid}/{emp}")
    norec = [e for e, s in stat.items() if s != "Active" and e not in sepemp]
    return {"stat": stat, "live": live, "expired": expired, "sepbad": sepbad,
            "norec": norec, "badend": badend}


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
                           ("TAX_PERSONAL_EXEMPTION", 20000), ("INJURY_NOTICE_HOURS", 24)]:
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
    for r in table_rows("15_PAYROLL", "tblPayroll"):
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
    check("V08", "QA audit checks", qa_pass == len(qa_pairs) and len(qa_pairs) == 37,
          "37", f"{qa_pass}/{len(qa_pairs)} fail={qa_fail}", "28_QA_AUDIT")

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
    versions = retro.pay_versions(book)
    expected_retro = 0.0
    for _rid, emp, due, paid, _reason in sheets_ops.RETRO_ROWS:
        settled = retro.settlement(versions, emp, due, paid)
        if settled is None:  # no version pair: the register owes nothing
            continue
        expected_retro += settled[0]
    retro_rows = len(sheets_ops.RETRO_ROWS)
    actual_retro = sum(num(get("32_RETRO_PAY", f"T{r}")) or 0 for r in range(6, 6 + retro_rows))
    # 5f. the tax and social-insurance legs of the same settlement, recomputed
    # here from the versions and the bracket table rather than read back.
    exempt = num(get("01_CONTROL", f"C{row_of.get('TAX_PERSONAL_EXEMPTION', 0)}")) or 20000
    nosi_min = num(get("01_CONTROL", f"C{row_of.get('NOSI_MIN_WAGE', 0)}")) or 2700
    nosi_max = num(get("01_CONTROL", f"C{row_of.get('NOSI_MAX_WAGE', 0)}")) or 16700
    nosi_ee = num(get("01_CONTROL", f"C{row_of.get('NOSI_EE_RATE', 0)}")) or 0.11

    def tax_month(total):
        net = max(0, int((total * 12 - exempt) // 10) * 10)  # ROUNDDOWN(x,-1)
        return round(calc.tax_annual(net)[0] / 12, 2)

    def flag(name):
        ref = book.defined_names[name].attr_text  # e.g. '03_TOGGLES'!$L$29
        sheet_ref, cell_ref = ref.split("!")
        # L holds =IF(E="Y",1,0); read the typed switch in E, not the formula text.
        row_ref = re.sub(r"[A-Z$]", "", cell_ref)
        value = book[sheet_ref.strip("'")][f"E{row_ref}"].value
        return 1 if str(value).strip().upper() in ("Y", "YES", "1", "TRUE") else 0

    # Retro insurable base mirrors the sheet's documented stored-component scope:
    # pay versions (F..J) store no historical overtime, so OT cannot be reconstructed;
    # stored components are weighted by the live Insurable flags in 06_REF, fringe
    # gates Other, and the excluded (House/Trans) share above the 30% cap re-enters.
    fringe = flag("T_MOD_FRINGE_BENEFIT")
    nosi_cap = num(get("01_CONTROL", f"C{row_of.get('NOSI_ALLOW_EXCL_CAP', 0)}")) or 0.30
    _ref = book["06_REF"]
    _ins_flags = {}
    for _rr in range(1, _ref.max_row + 1):
        _code = _ref[f"A{_rr}"].value
        if isinstance(_code, str) and _code.strip() in ("BASIC", "HOUSE", "TRANS", "OTH", "VAR", "OT"):
            _v = _ref[f"E{_rr}"].value
            _ins_flags[_code.strip()] = 1 if str(_v).strip().upper() in ("1", "TRUE", "Y", "YES") else 0
    for _c in ("BASIC", "HOUSE", "TRANS", "OTH", "VAR", "OT"):
        _ins_flags.setdefault(_c, 1)

    def insurable(version):
        P = version["parts"]
        core = (_ins_flags["BASIC"] * P["F"] + _ins_flags["HOUSE"] * P["G"]
                + _ins_flags["TRANS"] * P["H"] + _ins_flags["OTH"] * fringe * P["I"]
                + _ins_flags["VAR"] * P["J"])
        excl = (1 - _ins_flags["HOUSE"]) * P["G"] + (1 - _ins_flags["TRANS"]) * P["H"]
        total = P["F"] + P["G"] + P["H"] + fringe * P["I"] + P["J"]
        base = core + max(0.0, excl - nosi_cap * total)
        return min(max(base, nosi_min), nosi_max)

    tax_bad, nosi_bad, checked = [], [], 0
    for i, (_rid, emp, due, paid, _reason) in enumerate(sheets_ops.RETRO_ROWS):
        r = 6 + i
        new_v = [v for v in versions if v["emp"] == emp and v["from"] == paid]
        old_v = [v for v in versions if v["emp"] == emp and v["to"] == paid - timedelta(days=1)]
        if not new_v or not old_v:
            checked += 1
            if abs(num(get("32_RETRO_PAY", f"N{r}")) or 0) > 0.005:
                tax_bad.append(_rid)
            if abs(num(get("32_RETRO_PAY", f"O{r}")) or 0) > 0.005:
                nosi_bad.append(_rid)
            continue
        exp_tax = round(tax_month(sum(v["total"] for v in new_v))
                        - tax_month(sum(v["total"] for v in old_v)), 2)
        exp_nosi = round((insurable(new_v[0]) - insurable(old_v[0])) * nosi_ee, 2)
        got_tax = num(get("32_RETRO_PAY", f"N{r}"))
        got_nosi = num(get("32_RETRO_PAY", f"O{r}"))
        if got_tax is None or abs(got_tax - exp_tax) > 0.02:
            tax_bad.append(f"{_rid}:{got_tax}!={exp_tax}")
        if got_nosi is None or abs(got_nosi - exp_nosi) > 0.02:
            nosi_bad.append(f"{_rid}:{got_nosi}!={exp_nosi}")
        checked += 1
    check("V24", "G-07: retro Delta tax and Delta NOSI = independent recomputation per version",
          checked == len(sheets_ops.RETRO_ROWS) and not tax_bad and not nosi_bad
          and any((num(get("32_RETRO_PAY", f"N{6 + i}")) or 0) > 0 for i in range(len(sheets_ops.RETRO_ROWS))),
          f"{len(sheets_ops.RETRO_ROWS)} rows, tax and NOSI differ by 0",
          f"tax problems={tax_bad[:3] or 0}, NOSI problems={nosi_bad[:3] or 0}",
          "brackets (05_TAX) + insurable base")

    # 5g. G-08: the shift catalogue arithmetic, the roster and the ledger binding
    def named_number(name):
        ref = book.defined_names[name].attr_text
        sheet_ref, cell_ref = ref.split("!")
        return num(get(sheet_ref.strip("'"), cell_ref.replace("$", "")))

    night_from = named_number("Shift_NightFrom") or 22
    night_to = named_number("Shift_NightTo") or 6

    def clock_night(start, end):
        """Hours of [start, end) that fall inside the night window, wrapping 24:00."""
        s0, e0 = start / 24, end / 24
        hours = (max(0, min(e0, 1) - max(s0, night_from / 24))
                 + max(0, min(e0, 1 + night_to / 24) - max(s0, 1))
                 + (max(0, min(e0, night_to / 24) - s0) if s0 < night_to / 24 else 0))
        return round(hours * 24, 2)

    shift_ws = book["36_SHIFTS"]
    codes, shift_bad = set(), []
    for r in range(5, 5 + len(sheets_ops.SHIFT_DEFS)):
        code = get("36_SHIFTS", f"A{r}")
        if not code:
            shift_bad.append(f"row {r}: no code")
            continue
        codes.add(code)
        start = num(get("36_SHIFTS", f"D{r}"))
        end = num(get("36_SHIFTS", f"E{r}"))
        brk = num(get("36_SHIFTS", f"F{r}")) or 0
        exp_sched = round(((end - start) % 24) - brk / 60, 2)
        exp_night = clock_night(start, end)
        got_sched = num(get("36_SHIFTS", f"G{r}"))
        got_night = num(get("36_SHIFTS", f"H{r}"))
        if got_sched is None or abs(got_sched - exp_sched) > 0.02:
            shift_bad.append(f"{code} sched {got_sched}!={exp_sched}")
        if got_night is None or abs(got_night - exp_night) > 0.02:
            shift_bad.append(f"{code} night {got_night}!={exp_night}")

    def named_value(name):
        ref = book.defined_names[name].attr_text
        sheet_ref, cell_ref = ref.split("!")
        return book[sheet_ref.strip("'")][cell_ref.replace("$", "")].value

    as_of = named_value("AS_OF")
    if hasattr(as_of, "date"):
        as_of = as_of.date()
    ref = shift_ws.tables["tblRoster"].ref.split(":")
    roster_first = int(re.sub(r"[A-Z]", "", ref[0]))
    roster_last = int(re.sub(r"[A-Z]", "", ref[1]))
    roster = []
    for r in range(roster_first + 1, roster_last + 1):
        emp = get("36_SHIFTS", f"A{r}")
        if not emp:
            continue
        # dates come from the stored cells: the evaluated solution may hand back
        # serial numbers for date-formatted cells.
        roster.append((emp, shift_ws[f"B{r}"].value,
                       shift_ws[f"C{r}"].value, shift_ws[f"D{r}"].value))

    def covers(row, day):
        try:
            return as_day(row[2]) <= as_day(day) <= as_day(row[3])
        except TypeError:
            return False

    employees_ws = book["09_EMPLOYEES"]
    active = [employees_ws[f"A{r}"].value for r in range(5, employees_ws.max_row + 1)
              if str(employees_ws[f"A{r}"].value or "").startswith("EMP-")]
    coverage_bad = [e for e in active
                    if sum(1 for row in roster if row[0] == e and covers(row, as_of)) != 1]
    overlap_bad = 0
    for i, a in enumerate(roster):
        for b in roster[i + 1:]:
            if a[0] == b[0] and as_day(a[2]) <= as_day(b[3]) and as_day(b[2]) <= as_day(a[3]):
                overlap_bad += 1

    ts_last = table_last_row(book["13_TIMESHEET"], "tblTimesheet")
    bound, unbound, mismatch = 0, 0, 0
    for r in range(5, ts_last + 1):
        code = get("13_TIMESHEET", f"O{r}")
        if code:
            bound += 1
            if code not in codes:
                unbound += 1
            sched = num(get("13_TIMESHEET", f"D{r}"))
            rostered = num(get("13_TIMESHEET", f"Q{r}"))
            if get("13_TIMESHEET", f"C{r}") == "Rest":
                # A rest day has no scheduled hours; the roster still supplies
                # the employee's shift, but the day itself is not rostered work.
                if sched is None or abs(sched) > 0.02:
                    mismatch += 1
            elif sched is None or rostered is None or abs(sched - rostered) > 0.02:
                mismatch += 1
        else:
            unbound += 1

    check("V35", "G-08: shift hours derived, roster covers every employee once, ledger bound to it",
          not shift_bad and not coverage_bad and overlap_bad == 0 and unbound == 0 and mismatch == 0
          and len(codes) == len(sheets_ops.SHIFT_DEFS) and bound == ts_last - 4,
          f"{len(codes)} shifts, {len(active)} employees covered once, {ts_last - 4} rows bound, 0 mismatch",
          f"shift={shift_bad[:2] or 0}, uncovered={coverage_bad[:2] or 0}, overlaps={overlap_bad}, "
          f"unbound={unbound}, sched mismatch={mismatch}",
          "clock arithmetic + roster coverage")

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
    # Read the register's own extent: a control appended below row 23 was
    # silently outside the old typed window.
    statuses = [get("17_COMPLIANCE", f"F{r}") for r in table_rows("17_COMPLIANCE", "tblCompliance")]
    statuses = [s for s in statuses if s]
    valid_status = {"COMPLIANT", "BREACH", "N/A", "NOT APPLICABLE", "UNDER REVIEW",
                    "SCHEDULED", "DUE — verify payment"}
    check("V09", "Compliance register resolves", all(s in valid_status for s in statuses) and len(statuses) >= 16,
          ">=16 valid", f"{len(statuses)} rows", "17_COMPLIANCE")

    # 7. no error cells
    check("V10", "No Excel error values anywhere", len(errors) == 0, 0, len(errors), "full recalc")

    # 8. ISO metrics computed count
    iso_status = [get("20_ISO30414", f"H{r}") for r in table_rows("20_ISO30414", "tblISO")]
    iso_computed = sum(1 for s in iso_status if s == "COMPUTED")
    check("V11", "ISO 30414 metrics computed", iso_computed >= 25, ">=25", iso_computed, "20_ISO30414")

    # 9. leave entitlements
    entitlements = {}
    for r in table_rows("14_LEAVE", "tblLeave"):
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

    # 11. expat quota engine: the expat count against the 10% cap for the live
    # headcount. The numbers come from the sheet, not from the sentence.
    expats = num(get("26_EXPATS", "B12"))
    cap = num(get("26_EXPATS", "B15"))
    quota_status = get("26_EXPATS", "B17")
    check("V15", f"Expat quota engine ({expats or 0:.0f} expats, 10% cap -> max {cap or 0:.0f})",
          expats == 2 and cap == 3 and isinstance(quota_status, str) and quota_status.startswith("COMPLIANT"),
          "2 / 3 / COMPLIANT", f"{expats} / {cap} / {quota_status}", "10% quota")

    # 11b. the permit fee is looked up in the Decree 279/2025 ladder
    import spec2
    fee_hdr = None
    for r in range(1, 140):
        if get("26_EXPATS", f"A{r}") == "سنة التصريح / Permit year":
            fee_hdr = r
            break
    ladder = {}
    if fee_hdr:
        for r in range(fee_hdr + 1, fee_hdr + 200):
            y = num(get("26_EXPATS", f"A{r}"))
            if y is None:
                break
            ladder[int(y)] = num(get("26_EXPATS", f"B{r}"))
    ladder_ok = (len(ladder) >= 11
                 and all(ladder.get(y) == spec2.permit_fee(y) for y in range(1, len(ladder) + 1))
                 and ladder.get(1) == 6000 and ladder.get(3) == 9000
                 and ladder.get(10) == 20000 and ladder.get(11) == 23000
                 and max(ladder.values()) == 100000)
    check("V25", "Permit-fee ladder published in the sheet equals Decree 279/2025 art. 18",
          ladder_ok, "6,000/9,000/20,000/23,000 → cap 100,000",
          f"{len(ladder)} years, max {max(ladder.values()) if ladder else None}", "26_EXPATS")

    fee_ok, year_ok = True, True
    checked_fees = 0
    for r in range(5, 12):
        eid = get("26_EXPATS", f"A{r}")
        if not eid:
            break
        yr, fee = num(get("26_EXPATS", f"L{r}")), num(get("26_EXPATS", f"H{r}"))
        want = spec2.permit_fee(int(yr)) if yr else None
        fee_ok = fee_ok and want is not None and fee == want
        year_ok = year_ok and yr is not None and yr >= 1
        checked_fees += 1
    check("V26", "Every expat fee equals the ladder value for that permit year",
          checked_fees > 0 and fee_ok, "ladder value", "match" if fee_ok else "mismatch", "26_EXPATS H")
    check("V27", "Permit year is derived, never typed", checked_fees > 0 and year_ok,
          ">=1", "derived" if year_ok else "invalid", "26_EXPATS L")

    # 11c. the in-sheet tax proof must be a real cross-check
    tax_proof = []
    for r in range(40, 70):
        v = get("05_TAX", f"F{r}")
        if v in ("OK", "FAIL"):
            tax_proof.append(v)
    check("V28", "Independent tax recomputation agrees on every worked example",
          bool(tax_proof) and all(v == "OK" for v in tax_proof),
          "all OK", f"{tax_proof.count('OK')}/{len(tax_proof)} OK", "05_TAX proof block")

    # 11d. the renewal lead time is a dated parameter, not text
    # Resolve the snapshot cell through the workbook's own defined name. The
    # old scan of rows 15..95 stopped finding the parameter the moment two
    # parameters were appended above it, and reported the correct value as None.
    lead = None
    _dn29 = saved_book().defined_names.get("P_EXPAT_RENEWAL_LEAD_DAYS")
    if _dn29 is not None:
        _m29 = re.search(r"!\$?([A-Z]+)\$?(\d+)$", _dn29.attr_text or "")
        if _m29:
            lead = num(get("01_CONTROL", f"{_m29.group(1)}{_m29.group(2)}"))
    check("V29", "Permit renewal lead time resolves to at least 60 days (art. 24)", lead is not None and lead >= 60, ">=60", lead,
          "01_CONTROL snapshot (company policy may extend)")

    # 11e. G-23: every party must tie on its own basis, inside the dated tolerance.
    # Recomputed here from the raw system and external amounts, so the sheet's own
    # verdict is never the only witness.
    tol = num(get("01_CONTROL", f"C{row_of['RECON_TOLERANCE_EGP']}"))
    recon_rows, recon_bad = 0, []

    def tbl_bounds(sheet, table):
        """First and last data row of an Excel table, from its own ref.

        Fixed row windows silently stop checking the moment a register grows a
        row past the window; the table knows its own extent.
        """
        head, foot = book[sheet].tables[table].ref.split(":")
        return int(re.sub(r"\D", "", head)) + 1, int(re.sub(r"\D", "", foot))

    r0, r1 = tbl_bounds("34_PAY_RECON", "tblRecon")
    for r in range(r0, r1 + 1):
        party = get("34_PAY_RECON", f"B{r}")
        if not party:
            continue
        recon_rows += 1
        sys_amt = num(get("34_PAY_RECON", f"D{r}"))
        ext_amt = num(get("34_PAY_RECON", f"E{r}"))
        var = num(get("34_PAY_RECON", f"F{r}"))
        status = get("34_PAY_RECON", f"I{r}")
        if None in (sys_amt, ext_amt, var) or tol is None:
            recon_bad.append(f"row {r}: missing amount")
            continue
        if abs(var - (ext_amt - sys_amt)) > 0.005:
            recon_bad.append(f"row {r}: variance {var} != {ext_amt} - {sys_amt}")
        if abs(ext_amt - sys_amt) > tol:
            recon_bad.append(f"row {r}: {party} outside tolerance {tol}")
        if not (isinstance(status, str) and status.startswith("RECONCILED")):
            recon_bad.append(f"row {r}: {party} status {status}")
    check("V30", "G-23: five-party reconciliation ties every period inside the dated tolerance",
          recon_rows >= 15 and not recon_bad and tol is not None,
          "15 legs, 0 outside tolerance",
          f"{recon_rows} legs, tol={tol}, problems={recon_bad[:3] or 0}", "34_PAY_RECON")

    # 11f. G-24: the statutory privacy deadlines must be met and the state COMPLIANT.
    pdpl_bad, breaches_seen = [], 0
    b0, b1 = tbl_bounds("35_PDPL", "tblBreach")
    for r in range(b0, b1 + 1):
        bid = get("35_PDPL", f"A{r}")
        if not (isinstance(bid, str) and bid.startswith("BR-")):
            continue
        breaches_seen += 1
        hours = num(get("35_PDPL", f"F{r}"))
        deadline = num(get("35_PDPL", f"G{r}"))
        if hours is None or deadline is None or hours > deadline:
            pdpl_bad.append(f"{bid}: {hours}h vs {deadline}h")
        for col, label in (("H", "centre"), ("K", "subject")):
            st = get("35_PDPL", f"{col}{r}")
            if not (isinstance(st, str) and (st.startswith("WITHIN SLA") or st.startswith("ON TIME"))):
                pdpl_bad.append(f"{bid} {label}: {st}")
    requests_seen = 0
    d0, d1 = tbl_bounds("35_PDPL", "tblDSR")
    for r in range(d0, d1 + 1):
        rid = get("35_PDPL", f"A{r}")
        if not (isinstance(rid, str) and rid.startswith("DSR-")):
            continue
        requests_seen += 1
        st = get("35_PDPL", f"H{r}")
        if not (isinstance(st, str) and st.startswith("ON TIME")):
            pdpl_bad.append(f"{rid}: {st}")
    pdpl_at = named_target("PDPL_Status")
    pdpl_state = get(*pdpl_at) if pdpl_at else None
    check("V31", "G-24: breach (72h / 3 working days) and request (6 working days) deadlines met",
          breaches_seen >= 3 and requests_seen >= 4 and not pdpl_bad
          and isinstance(pdpl_state, str) and pdpl_state.startswith("COMPLIANT"),
          "3+ breaches, 4+ requests, COMPLIANT",
          f"{breaches_seen} breaches, {requests_seen} requests, {pdpl_state}, {pdpl_bad[:3] or 0}",
          "35_PDPL")

    # 11g. named-decision index: every decision the library holds is indexed, and
    # every instrument any parameter cites resolves to a library id. The second
    # half is the one that matters: a citation pointing outside the library would
    # otherwise read as a satisfied basis.
    import spec2
    dec_bad, dec_seen = [], 0
    k0, k1 = tbl_bounds("18_LEGAL", "tblDecisions")
    indexed = {}
    for r in range(k0, k1 + 1):
        key = get("18_LEGAL", f"A{r}")
        if not key:
            continue
        dec_seen += 1
        indexed[key] = (num(get("18_LEGAL", f"G{r}")), num(get("18_LEGAL", f"H{r}")),
                        get("18_LEGAL", f"I{r}"))
    expected = [row[0] for row in spec2.LEGAL
                if row[0].startswith("NWC-") or re.fullmatch(r"DEC-\d+-\d{4}", row[0])]
    for key in expected:
        if key not in indexed:
            dec_bad.append(f"{key} not indexed")
        else:
            arts, cites, status = indexed[key]
            if arts is None or arts < 1:
                dec_bad.append(f"{key}: article rows {arts}")
            if not (isinstance(status, str) and status.startswith("INDEXED")):
                dec_bad.append(f"{key}: status {status}")
    lt0, lt1 = tbl_bounds("18_LEGAL", "tblLegal")
    lib_ids = {get("18_LEGAL", f"A{r}") for r in range(lt0, lt1 + 1)}
    p0, p1 = tbl_bounds("04_PARAMS", "tblParams")
    orphan_cites = 0
    for r in range(p0, p1 + 1):
        citation = get("04_PARAMS", f"P{r}")
        if not isinstance(citation, str) or not citation:
            continue
        for token in re.split(r"\s*,\s*", citation):
            if not token:
                continue
            instrument = token.split(":")[0]
            if not any(i == instrument or (isinstance(i, str) and i.startswith(instrument + "-"))
                       for i in lib_ids):
                orphan_cites += 1
    check("V32", "Named decisions are indexed and every bound citation resolves inside the library",
          dec_seen == len(expected) and not dec_bad and orphan_cites == 0,
          f"{len(expected)} decisions indexed, 0 citations outside the library",
          f"{dec_seen} indexed, problems={dec_bad[:3] or 0}, orphan citations={orphan_cites}",
          "18_LEGAL index")

    # 11g2. legal coverage: the annexed Labour Law has 298 articles, each one must
    # have a coverage row, the five Books must partition 1..298 without a gap, and
    # the converted count must equal the library's own L14 rows. Every value here
    # is produced by the workbook's formulas, so this checks the derivation too.
    c0, c1 = tbl_bounds("18_LEGAL", "tblArticleCoverage")
    l0, l1 = tbl_bounds("18_LEGAL", "tblLegal")
    articles = [num(get("18_LEGAL", f"A{r}")) for r in range(c0, c1 + 1)]
    statuses = [get("18_LEGAL", f"F{r}") for r in range(c0, c1 + 1)]
    books = [get("18_LEGAL", f"B{r}") for r in range(c0, c1 + 1)]
    converted = sum(1 for s in statuses if isinstance(s, str) and s.startswith("CONVERTED"))
    library_l14 = sum(1 for r in range(l0, l1 + 1)
                      if str(get("18_LEGAL", f"A{r}") or "").startswith("L14-"))
    book_edges = {1: "Book One", 16: "Book Two", 86: "Book Three", 242: "Book Four", 275: "Book Five"}
    book_bad = [n for n, prefix in book_edges.items()
                if n - 1 >= len(books) or not str(books[n - 1] or "").startswith(prefix)]
    cov_bad = []
    if len(articles) != 298 or articles != list(range(1, 299)):
        cov_bad.append(f"rows={len(articles)} expected 298 numbered 1..298")
    if any(not (isinstance(s, str) and (s.startswith("CONVERTED") or s.startswith("NOT CONVERTED")))
           for s in statuses):
        cov_bad.append("a status is neither CONVERTED nor NOT CONVERTED")
    if converted != library_l14:
        cov_bad.append(f"converted={converted} but library holds {library_l14} L14 rows")
    if book_bad:
        cov_bad.append(f"book mapping wrong at articles {book_bad}")

    # The map must now carry the article itself, not only its number: a verbatim
    # excerpt, the Bab/Fasl path, a domain, and whether the text carries a statutory
    # figure. Those four columns are what turns "241 articles are not converted"
    # into a corpus counsel can read article by article.
    import law14
    allowed_domains = set(law14.DOMAIN_NAMES)
    texts, domains, figures, sources = [], [], [], []
    for r in range(c0, c1 + 1):
        texts.append(get("18_LEGAL", f"L{r}"))
        domains.append(get("18_LEGAL", f"J{r}"))
        figures.append(get("18_LEGAL", f"K{r}"))
        sources.append(get("18_LEGAL", f"M{r}"))
    text_bad = [n for n, t in zip(articles, texts) if not isinstance(t, str) or len(t.strip()) < 40]
    domain_bad = [n for n, d in zip(articles, domains) if d not in allowed_domains]
    figure_bad = [n for n, f in zip(articles, figures) if f not in ("Yes", "No")]
    source_bad = [n for n, s in zip(articles, sources)
                  if not (isinstance(s, str) and re.search(r"\((?:1|2|3)/3\)$", s))]
    if text_bad:
        cov_bad.append(f"{len(text_bad)} articles carry no text (first: {text_bad[:3]})")
    if domain_bad:
        cov_bad.append(f"{len(domain_bad)} articles have a domain outside the triage list")
    if figure_bad:
        cov_bad.append(f"{len(figure_bad)} articles have no Yes/No figure flag")
    if source_bad:
        cov_bad.append(f"{len(source_bad)} articles have no source/corroboration stamp")
    text_count = num(get("18_LEGAL", f"D{c1 + 6}"))
    corroborated = num(get("18_LEGAL", f"D{c1 + 7}"))
    figures_count = num(get("18_LEGAL", f"D{c1 + 8}"))
    if text_count != 298:
        cov_bad.append(f"text counter reads {text_count}, expected 298")
    if not corroborated or corroborated < 100:
        cov_bad.append(f"only {corroborated} articles are corroborated by two or more sources")
    if not figures_count or figures_count < 100:
        cov_bad.append(f"only {figures_count} articles flagged as carrying a statutory figure")

    check("V36", "G-01: all 298 annexed-law articles carry their text, path, domain and source stamp",
          not cov_bad and converted > 0,
          f"298 rows with text, {library_l14} cited, {int(corroborated or 0)} corroborated 2+/3, "
          f"{int(figures_count or 0)} with a statutory figure",
          f"{len(articles)} rows, {converted} cited of {library_l14} in library, "
          f"text={text_count}, corroborated={corroborated}, figures={figures_count}, problems={cov_bad[:2] or 0}",
          "18_LEGAL tblArticleCoverage")

    # 11g3. G-17: custody and loans are lifecycles. Every asset status must follow
    # from its own two dates and AS_OF, and the loan register must tie to the payroll
    # deduction for the same month — a register that says one thing and a payslip
    # that says another is exactly the defect this module exists to remove.
    a0, a1 = tbl_bounds("37_CUSTODY_LOANS", "tblAssets")
    as_of = get("01_CONTROL", "C4")  # AS_OF_DATE, the first control on 01_CONTROL
    asset_bad, in_custody = [], 0
    for r in range(a0, a1 + 1):
        aid = get("37_CUSTODY_LOANS", f"A{r}")
        issued = get("37_CUSTODY_LOANS", f"F{r}")
        returned = get("37_CUSTODY_LOANS", f"I{r}")
        due = get("37_CUSTODY_LOANS", f"H{r}")
        days = num(get("37_CUSTODY_LOANS", f"J{r}"))
        status = get("37_CUSTODY_LOANS", f"K{r}")
        holder = get("37_CUSTODY_LOANS", f"D{r}")
        if not aid or not holder:
            asset_bad.append(f"row {r}: asset or holder missing")
        if days is None or days < 0:
            asset_bad.append(f"{aid}: days held {days}")
        if isinstance(status, str) and status.startswith("IN CUSTODY"):
            in_custody += 1
            if not (due and as_of and due >= as_of):
                asset_bad.append(f"{aid}: in custody but past its return date")
        elif isinstance(status, str) and status.startswith("OVERDUE"):
            in_custody += 1
            if not (due and as_of and due < as_of):
                asset_bad.append(f"{aid}: marked overdue but not past its return date")
        elif isinstance(status, str) and status.startswith("RETURNED"):
            if not returned or (issued and returned < issued):
                asset_bad.append(f"{aid}: returned without a valid return date")
        else:
            asset_bad.append(f"{aid}: status {status!r} is not a custody state")
    l0, l1 = tbl_bounds("37_CUSTODY_LOANS", "tblLoans")
    loan_bad, monthly, outstanding, active = [], 0.0, 0.0, 0
    for r in range(l0, l1 + 1):
        lid = get("37_CUSTODY_LOANS", f"A{r}")
        principal = num(get("37_CUSTODY_LOANS", f"E{r}"))
        inst = num(get("37_CUSTODY_LOANS", f"F{r}"))
        count = num(get("37_CUSTODY_LOANS", f"G{r}"))
        paid = num(get("37_CUSTODY_LOANS", f"I{r}"))
        out = num(get("37_CUSTODY_LOANS", f"J{r}"))
        remaining = num(get("37_CUSTODY_LOANS", f"K{r}"))
        status = get("37_CUSTODY_LOANS", f"M{r}")
        if None in (principal, inst, count, paid, out, remaining):
            loan_bad.append(f"row {r}: a loan figure is missing")
            continue
        if abs(out - max(0.0, principal - paid * inst)) > 0.005:
            loan_bad.append(f"{lid}: outstanding {out} != principal - paid x instalment")
        if abs(remaining - max(0.0, count - paid)) > 0.005:
            loan_bad.append(f"{lid}: remaining {remaining} != count - paid")
        if out > principal + 0.005 or out < -0.005:
            loan_bad.append(f"{lid}: outstanding {out} outside 0..principal")
        if isinstance(status, str) and status.startswith("ACTIVE"):
            active += 1
            monthly += inst
            outstanding += out
            if out <= 0:
                loan_bad.append(f"{lid}: active with nothing outstanding")
        elif isinstance(status, str) and status.startswith("CLOSED"):
            if out > 0.005:
                loan_bad.append(f"{lid}: closed with {out} outstanding")
        else:
            loan_bad.append(f"{lid}: status {status!r} is not a loan state")
    pay_loans = sum(num(get("15_PAYROLL", f"Y{r}")) or 0
                    for r in table_rows("15_PAYROLL", "tblPayroll"))
    if abs(pay_loans - monthly) > 0.01:
        loan_bad.append(f"payroll loan deductions {pay_loans} != instalments due {monthly}")
    tie = None
    for r in range(l1 + 1, l1 + 20):
        label = get("37_CUSTODY_LOANS", f"A{r}")
        if isinstance(label, str) and "Tie-out variance" in label:
            tie = r
            break
    if tie is None:
        loan_bad.append("tie-out row not found")
    taper = num(get("37_CUSTODY_LOANS", f"D{tie}")) if tie else None
    tstate = get("37_CUSTODY_LOANS", f"D{tie + 1}") if tie else None
    if taper is None or abs(taper) > 0.01:
        loan_bad.append(f"tie-out variance {taper}")
    if not (isinstance(tstate, str) and tstate.startswith("RECONCILED")):
        loan_bad.append(f"tie-out state {tstate!r}")
    check("V37", "G-17: custody status derives from dates and loans tie to the payroll deduction",
          not asset_bad and not loan_bad and in_custody > 0 and active > 0,
          f"{a1 - a0 + 1} assets ({in_custody} held), {active} active loans, "
          f"instalments {monthly:,.0f} = payroll, variance 0",
          f"{a1 - a0 + 1} assets ({in_custody} held), {active} active loans, "
          f"instalments {monthly:,.0f}, payroll {pay_loans:,.0f}, outstanding {outstanding:,.0f}, "
          f"problems={(asset_bad + loan_bad)[:3] or 0}",
          "37_CUSTODY_LOANS")

    # 11g4. G-18/G-19: two dated cycles per employee with a calibration adjustment,
    # and a succession matrix whose coverage ratio is derived from its own rows.
    p0, p1 = tbl_bounds("22_PERFORMANCE", "tblPerfScores")
    cycle_bad, finals, cycles_seen, band_of = [], [], set(), {}
    for r in range(p0, p1 + 1):
        cycle = get("22_PERFORMANCE", f"B{r}")
        goals = num(get("22_PERFORMANCE", f"C{r}"))
        comp = num(get("22_PERFORMANCE", f"D{r}"))
        weighted = num(get("22_PERFORMANCE", f"E{r}"))
        adj = num(get("22_PERFORMANCE", f"F{r}"))
        final = num(get("22_PERFORMANCE", f"G{r}"))
        band = get("22_PERFORMANCE", f"H{r}")
        if None in (goals, comp, weighted, adj, final):
            cycle_bad.append(f"row {r}: a cycle figure is missing")
            continue
        cycles_seen.add(cycle)
        if abs(final - round(weighted + adj, 1)) > 0.05:
            cycle_bad.append(f"row {r}: final {final} != weighted + calibration")
        if weighted < 0 or weighted > 100:
            cycle_bad.append(f"row {r}: weighted {weighted} outside 0..100")
        # The thresholds themselves live in 04_PARAMS; what must hold here is that the
        # band is monotone in the final score: the same score never lands in two
        # bands, and a lower score never earns a higher band.
        if band not in ("A", "B", "C", "D"):
            cycle_bad.append(f"row {r}: band {band!r} is not A-D")
        if final in band_of and band_of[final] != band:
            cycle_bad.append(f"final {final} maps to both {band_of[final]} and {band}")
        band_of[final] = band
        finals.append(final)
    rank = {"A": 3, "B": 2, "C": 1, "D": 0}
    for lo, hi in ((min(finals), max(finals)),):
        for f1, b1 in band_of.items():
            for f2, b2 in band_of.items():
                if f1 < f2 and rank[b1] > rank[b2]:
                    cycle_bad.append(f"band not monotone: {f1}->{b1} but {f2}->{b2}")
    if len(cycles_seen) < 2 or (p1 - p0 + 1) < 60:
        cycle_bad.append(f"only {len(cycles_seen)} cycles and {p1 - p0 + 1} cycle rows")
    s0, s1 = tbl_bounds("22_PERFORMANCE", "tblSuccession")
    succ_bad, ready, roles = [], 0, 0
    for r in range(s0, s1 + 1):
        role = get("22_PERFORMANCE", f"A{r}")
        inc = get("22_PERFORMANCE", f"B{r}")
        s1c = get("22_PERFORMANCE", f"C{r}")
        r1c = get("22_PERFORMANCE", f"D{r}")
        status = get("22_PERFORMANCE", f"I{r}")
        if not role or not inc:
            succ_bad.append(f"row {r}: role or incumbent missing")
            continue
        roles += 1
        if not s1c or s1c == "—":
            succ_bad.append(f"{role}: no first successor")
        if isinstance(status, str) and status.startswith("READY NOW"):
            ready += 1
        elif not (isinstance(status, str) and status.startswith("DEVELOPING")):
            succ_bad.append(f"{role}: coverage state {status!r}")
        if isinstance(status, str) and status.startswith("READY NOW") and r1c != "Ready now":
            succ_bad.append(f"{role}: ready-now label with readiness {r1c!r}")
    coverage_cell = None
    for r in range(s1 + 1, s1 + 12):
        label = get("22_PERFORMANCE", f"A{r}")
        if isinstance(label, str) and "Coverage" in label:
            coverage_cell = num(get("22_PERFORMANCE", f"B{r}"))
            break
    want_cov = (ready / roles) if roles else 0
    if coverage_cell is None or abs(coverage_cell - want_cov) > 0.005:
        succ_bad.append(f"coverage {coverage_cell} != {want_cov:.3f}")
    check("V38", "G-18/G-19: two calibrated cycles per employee and a derived succession coverage",
          not cycle_bad and not succ_bad and roles >= 6 and want_cov >= 0.25,
          f"{p1 - p0 + 1} cycle rows over 2 cycles, {roles} critical roles, coverage {want_cov:.0%}",
          f"{p1 - p0 + 1} rows, cycles={sorted(cycles_seen)}, roles={roles}, ready={ready}, "
          f"coverage={want_cov:.3f}, problems={(cycle_bad + succ_bad)[:3] or 0}",
          "22_PERFORMANCE")

    # 11h. leave liability: the ledger must roll forward month by month and close at
    # the same statutory balance the leave engine computes, with the liability valued
    # at the daily wage. Both sides are recomputed here from the sheet's own inputs.
    lv0, lv1 = tbl_bounds("14_LEAVE", "tblLeave")
    balance = {get("14_LEAVE", f"A{r}"): num(get("14_LEAVE", f"O{r}")) for r in range(lv0, lv1 + 1)}
    day_tol = num(get("01_CONTROL", f"C{row_of['LEAVE_LIABILITY_TOLERANCE_DAYS']}"))
    liab_bad, liab_rows, liab_total = [], 0, 0.0
    q0, q1 = tbl_bounds("14_LEAVE", "tblLeaveLiability")
    for r in range(q0, q1 + 1):
        emp = get("14_LEAVE", f"A{r}")
        if not emp:
            continue
        liab_rows += 1
        accrual = num(get("14_LEAVE", f"C{r}"))
        prev = 0.0
        for m in range(12):
            taken = num(get("14_LEAVE", f"{get_column_letter(4 + 2*m)}{r}"))
            closing = num(get("14_LEAVE", f"{get_column_letter(5 + 2*m)}{r}"))
            if None in (accrual, taken, closing):
                liab_bad.append(f"row {r}: missing figure")
                break
            if abs(closing - (prev + accrual - taken)) > 0.005:
                liab_bad.append(f"row {r} month {m+1}: {closing} != {prev}+{accrual}-{taken}")
                break
            # A month may close negative: taking leave before it is accrued is
            # advance leave, which the statute allows. Only the closing balance is
            # held to the engine's figure.
            prev = closing
        want = balance.get(emp)
        if want is None or day_tol is None or abs(prev - want) > day_tol:
            liab_bad.append(f"{emp}: ledger {prev} vs engine {want}")
        daily = num(get("14_LEAVE", f"AB{r}"))
        value = num(get("14_LEAVE", f"AC{r}"))
        if daily is None or value is None or abs(value - round(prev * daily, 2)) > 0.02:
            liab_bad.append(f"{emp}: liability {value} != {prev}x{daily}")
        else:
            liab_total += value
        status = get("14_LEAVE", f"AD{r}")
        if not (isinstance(status, str) and status.startswith("RECONCILED")):
            liab_bad.append(f"{emp}: status {status}")
    liab_at = named_target("LeaveLiab_State")
    liab_state = get(*liab_at) if liab_at else None
    gl_at = named_target("LeaveLiab_GL")
    gl_total = num(get(*gl_at)) if gl_at else None
    egp_tol = num(get("01_CONTROL", f"C{row_of['LEAVE_LIABILITY_TOLERANCE_EGP']}"))
    check("V33", "Leave-liability ledger rolls forward and closes at the statutory balance",
          liab_rows >= 30 and not liab_bad and day_tol is not None and egp_tol is not None
          and gl_total is not None and abs(gl_total - liab_total) <= egp_tol
          and isinstance(liab_state, str) and liab_state.startswith("RECONCILED"),
          f"{len(balance)} employees, daily tolerance {day_tol}",
          f"{liab_rows} rows, value {round(liab_total, 2)}, GL {gl_total}, state {liab_state}, "
          f"problems={liab_bad[:3] or 0}", "14_LEAVE ledger")

    # 11i. G-25: every sampled document line must carry one reference and agree across
    # the voucher, the bank statement and the ledger inside the dated tolerance.
    ln0, ln1 = tbl_bounds("34_PAY_RECON", "tblLineMatch")
    refs, line_bad, line_rows = set(), [], 0
    for r in range(ln0, ln1 + 1):
        line_id = get("34_PAY_RECON", f"A{r}")
        if not line_id:
            continue
        line_rows += 1
        ref = get("34_PAY_RECON", f"D{r}")
        reg_amt = num(get("34_PAY_RECON", f"E{r}"))
        bank = num(get("34_PAY_RECON", f"F{r}"))
        gl = num(get("34_PAY_RECON", f"G{r}"))
        status = get("34_PAY_RECON", f"J{r}")
        if ref in refs:
            line_bad.append(f"{line_id}: duplicate reference {ref}")
        refs.add(ref)
        if None in (reg_amt, bank, gl) or tol is None:
            line_bad.append(f"{line_id}: missing amount")
        elif abs(bank - reg_amt) > tol or abs(gl - reg_amt) > tol:
            line_bad.append(f"{line_id}: bank {bank} / GL {gl} vs register {reg_amt}")
        if not (isinstance(status, str) and (status.startswith("MATCHED") or status.startswith("ROUNDING"))):
            line_bad.append(f"{line_id}: status {status}")
    recon_at = named_target("Recon_State")
    recon_state = get(*recon_at) if recon_at else None
    check("V34", "G-25: document lines match by reference across voucher, bank and ledger",
          line_rows >= 12 and not line_bad
          and isinstance(recon_state, str) and recon_state.startswith("ALL PARTIES"),
          "12 lines, all matched, state ALL PARTIES RECONCILED",
          f"{line_rows} lines, state {recon_state}, problems={line_bad[:3] or 0}", "34_PAY_RECON lines")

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

    # V39: permanent guard for the engine gap. `formulas` 1.3.4 cannot parse
    # LAMBDA definitions, so the engine-safe copy strips them; that is only
    # value-identical while no worksheet formula calls a LAMBDA name. If one
    # ever does, this check fails loudly instead of the pipeline breaking.
    guard_book = openpyxl.load_workbook(OUT)
    lam_names = lambda_guard.names(guard_book)
    lam_calls = lambda_guard.usage(guard_book, lam_names)
    check("V39", "LAMBDA name(s) %s are defined and never called from a worksheet formula "
          "(the engine-safe copy stays value-identical)" % (", ".join(lam_names) or "(none)"),
          not lam_calls, 0, len(lam_calls), "static LAMBDA guard")

    # V40: G-11 — the emergency fund is 1% of BASIC wages (Law 156/2002 Art. 3,
    # Regulation 1395/2002 Art. 8), never of gross pay. Recompute the base here
    # so a future edit back to gross fails this check.
    rate = num(get("01_CONTROL", f"C{row_of['EMERGENCY_FUND_RATE']}"))
    thr = num(get("01_CONTROL", f"C{row_of['EMERGENCY_FUND_THRESHOLD']}"))
    active_n = num(get("17_COMPLIANCE", "D9"))
    obligation = num(get("17_COMPLIANCE", "E9"))
    basic_sum = sum(num(get("15_PAYROLL", f"G{r}")) or 0
                    for r in table_rows("15_PAYROLL", "tblPayroll")
                    if get("15_PAYROLL", f"A{r}"))
    expected_fund = basic_sum * rate if (active_n is not None and thr is not None
                                         and rate is not None and active_n >= thr) else 0
    check("V40", "G-11: emergency fund = 1% of basic wages, not of gross pay",
          rate == 0.01 and thr == 30 and obligation is not None
          and abs(obligation - expected_fund) < 0.05,
          f"{expected_fund:,.2f} (1% x basic {basic_sum:,.2f})",
          f"{obligation} in 17_COMPLIANCE!E9, rate={rate}, threshold={thr}",
          "17_COMPLIANCE C-05 + 04_PARAMS")

    # V41: G-08 — every imported punch resolves to one dated roster shift, ties
    # to the time ledger on the same employee/date, and leaves no variance.
    a0, a1 = tbl_bounds("38_ATTENDANCE", "tblAttendance")
    att_rows, att_bad, att_worked, att_ledger = 0, [], 0.0, 0.0
    for r in range(a0, a1 + 1):
        if not get("38_ATTENDANCE", f"A{r}"):
            continue
        att_rows += 1
        shift = get("38_ATTENDANCE", f"G{r}")
        status = get("38_ATTENDANCE", f"O{r}")
        worked = num(get("38_ATTENDANCE", f"J{r}"))
        ledger = num(get("38_ATTENDANCE", f"P{r}"))
        if not shift:
            att_bad.append(f"{get('38_ATTENDANCE', f'A{r}')}: no roster shift")
        if not (isinstance(status, str) and status.split(" / ")[0] in
                {"MATCH", "LATE", "EARLY", "LATE+EARLY"}):
            att_bad.append(f"{get('38_ATTENDANCE', f'A{r}')}: status {status}")
        if None in (worked, ledger) or abs(worked - ledger) > 0.02:
            att_bad.append(f"{get('38_ATTENDANCE', f'A{r}')}: {worked} vs ledger {ledger}")
            continue
        att_worked += worked
        att_ledger += ledger
    att_state = named_target("Attendance_State")
    att_var = num(get(*att_state)) if att_state else None
    check("V41", "G-08: imported punches resolve to a roster shift and tie to the time ledger",
          att_rows >= 30 and not att_bad and att_var is not None and abs(att_var) < 0.02
          and abs(att_worked - att_ledger) < 0.02,
          "30+ punches, 0 unmatched, 0 variance",
          f"{att_rows} punches, variance {att_var}, problems={att_bad[:3] or 0}",
          "38_ATTENDANCE + 36_SHIFTS + 13_TIMESHEET")

    # V42: G-06 — the two language views must cover every table column exactly
    # once, rebuilt here from the workbook's own tables rather than trusted.
    view_tables = {"tblViewARLabels", "tblViewARMap", "tblViewENLabels", "tblViewENMap"}
    expected_cols = {}
    for w in book.worksheets:
        for tname in w.tables:
            if tname in view_tables:
                continue
            min_col, min_row, max_col, _max = range_boundaries(w.tables[tname].ref)
            for ci in range(min_col, max_col + 1):
                head = w.cell(row=min_row, column=ci).value
                if head is None or str(head).strip() == "":
                    continue
                if w.title in spec.VIEW_EXEMPT_SHEETS:
                    continue
                expected_cols[(w.title, tname, get_column_letter(ci))] = str(head).strip()

    def _one_language(text, lang):
        text = " ".join(str(text).split())
        if " / " in text:
            ar, en = text.split(" / ", 1)
            if ar.strip() and en.strip():
                return ar.strip() if lang == "AR" else en.strip()
        return text

    def _read_map(sheet, table):
        w = book[sheet]
        min_col, min_row, max_col, max_row = range_boundaries(w.tables[table].ref)
        out = {}
        for r in range(min_row + 1, max_row + 1):
            key = (w.cell(row=r, column=1).value, w.cell(row=r, column=2).value,
                   w.cell(row=r, column=3).value)
            out[key] = w.cell(row=r, column=4).value
        return out

    ar_map = _read_map("02A_VIEW_AR", "tblViewARMap")
    en_map = _read_map("02B_VIEW_EN", "tblViewENMap")
    view_bad = []
    for w in book.worksheets:
        if w.title not in spec.VIEW_EXEMPT_SHEETS:
            continue
        for tname in w.tables:
            if tname in view_tables:
                continue
            _minc, _minr, _maxc, _ = range_boundaries(w.tables[tname].ref)
            for _ci in range(_minc, _maxc + 1):
                _head = w.cell(row=_minr, column=_ci).value
                if _head is None or str(_head).strip() == "":
                    continue
                if not (re.search(r"[\u0600-\u06FF]", str(_head))
                        and re.search(r"[A-Za-z]{3,}", str(_head))):
                    view_bad.append(f"exempt header not bilingual {w.title}/{tname}/{get_column_letter(_ci)}")
    for key, head in expected_cols.items():
        if key not in ar_map or key not in en_map:
            view_bad.append(f"missing {key}")
            continue
        if ar_map[key] != _one_language(head, "AR"):
            view_bad.append(f"AR {key}: {ar_map[key]!r} != {_one_language(head, 'AR')!r}")
        if en_map[key] != _one_language(head, "EN"):
            view_bad.append(f"EN {key}: {en_map[key]!r} != {_one_language(head, 'EN')!r}")
    ar_labels = (book["02A_VIEW_AR"].tables["tblViewARLabels"]
                 if "tblViewARLabels" in book["02A_VIEW_AR"].tables else None)
    en_labels = (book["02B_VIEW_EN"].tables["tblViewENLabels"]
                 if "tblViewENLabels" in book["02B_VIEW_EN"].tables else None)
    label_rows = 0
    if ar_labels and en_labels:
        label_rows = min(int(ar_labels.ref.split(":")[1][1:]), int(en_labels.ref.split(":")[1][1:])) - 5
    check("V42", "G-06: both language views cover every label and every table column",
          not view_bad and len(ar_map) == len(expected_cols) == len(en_map)
          and label_rows == len(spec.LABELS),
          f"{len(spec.LABELS)} labels, {len(expected_cols)} table columns",
          f"AR {len(ar_map)} / EN {len(en_map)} columns, {label_rows} labels, problems={view_bad[:3] or 0}",
          "02A_VIEW_AR + 02B_VIEW_EN vs every table")

    # V43: SCD2 completeness. Each parameter code must have dated windows that
    # neither overlap nor leave a gap inside its own span, and exactly one row
    # live at AS_OF. This is the guard the effective-dating claim rests on.
    as_of = get("01_CONTROL", "C4")
    by_code = {}
    for r in range(5, 5 + len(spec.P) + 10):
        code = get("04_PARAMS", f"A{r}")
        if not code:
            break
        by_code.setdefault(code, []).append(
            (as_day(get("04_PARAMS", f"H{r}")), as_day(get("04_PARAMS", f"I{r}")),
             num(get("04_PARAMS", f"J{r}"))))
    scd_bad = []
    for code, windows in by_code.items():
        windows.sort()
        for (f1, t1, v1), (f2, t2, v2) in zip(windows, windows[1:]):
            if f2 <= t1:
                scd_bad.append(f"{code} v{v1}/v{v2} overlap")
            elif (f2 - t1) > 1:
                scd_bad.append(f"{code} gap {t1}->{f2}")
        live = sum(1 for f, t, _ in windows if f <= as_day(as_of) <= t)
        if live != 1:
            scd_bad.append(f"{code} live={live} at AS_OF")
    check("V43", "SCD2: every parameter code has non-overlapping, gapless windows and one live row at AS_OF",
          not scd_bad and len(by_code) == len({p[0] for p in spec.P}),
          f"{len(spec.P)} rows / {len({p[0] for p in spec.P})} codes, 0 overlap, 0 gap, 1 live each",
          f"{len(by_code)} codes, problems={scd_bad[:5] or 0}",
          "04_PARAMS H/I/J vs AS_OF")

    # V44: no new dead parameter. Every code in 04_PARAMS must be reachable from
    # at least one formula through a P_/C_ name (or its own name). The allowlist
    # freezes the codes that are knowingly still unwired; they are recorded in
    # G-29, and adding a new orphan without touching this list fails the build.
    _wb = openpyxl.load_workbook(OUT)
    _names = list(_wb.defined_names)
    _formula_text = " ".join(
        c.value for sh in _wb.worksheets for row in sh.iter_rows() for c in row
        if isinstance(c.value, str) and c.value.startswith("="))
    _consumed = {n for n in _names if re.search(r"(?<![\w])" + re.escape(n) + r"(?![\w])", _formula_text)}
    _codes = []
    for _r in _wb["04_PARAMS"].iter_rows(min_row=5, values_only=True):
        _a = _r[0]
        if _a and isinstance(_a, str) and " " not in _a and len(_a) < 40:
            _codes.append(_a)
    # No allowlist: every parameter now has a consumer, so an orphan is a defect.
    _allow = set()
    _orphans = []
    for _c in dict.fromkeys(_codes):
        _cand = {n for n in _names if n == _c or n.endswith("_" + _c)}
        if not (_cand & _consumed):
            _orphans.append(_c)
    _new_orphans = [c for c in _orphans if c not in _allow]
    check("V44", "Every parameter code is consumed by a formula, or on the frozen G-29 allowlist",
          not _new_orphans,
          f"{len(set(_codes))} codes, 0 orphan outside the {len(_allow)}-code allowlist",
          f"{len(_orphans)} known orphan, new={_new_orphans[:5] or 0}",
          "04_PARAMS vs all formulas + defined names")

    # V45: company-reset map. Every Excel table in the saved file must appear in
    # 40_COMPANY_RESET exactly once with the same clear/formula split, and no
    # column may mix typed values with formulas: a wipe would destroy that data.
    from openpyxl.utils import range_boundaries as _rb45, get_column_letter as _cl45
    _t45 = {}
    for _sh in _wb.worksheets:
        if _sh.title in ("40_COMPANY_RESET", "99_INDEX"):
            continue
        for _tn, _tb in list(_sh.tables.items()):
            _tref = _tb.ref if hasattr(_tb, "ref") else str(_tb)
            _a, _b, _c, _d = _rb45(_tref)
            _clear, _calc, _mix = [], [], 0
            for _col in range(_a, _c + 1):
                _hf = _hv = False
                for _row in range(_b + 1, _d + 1):
                    _v = _sh.cell(row=_row, column=_col).value
                    if isinstance(_v, str) and _v.startswith("="):
                        _hf = True
                    elif _v not in (None, ""):
                        _hv = True
                if _hf and _hv:
                    _mix += 1
                (_calc if _hf else _clear).append(_cl45(_col))
            _t45[_tn] = (_sh.title, tuple(_clear), tuple(_calc), _mix)
    _decl45, _dup45, _bad45 = {}, [], []
    if "40_COMPANY_RESET" in _wb.sheetnames:
        for _row in _wb["40_COMPANY_RESET"].iter_rows(values_only=True):
            _nm = _row[0] if _row else None
            if _nm in _t45:
                if _nm in _decl45:
                    _dup45.append(_nm)
                _decl45[_nm] = _row
    _missing45 = sorted(set(_t45) - set(_decl45))
    _extra45 = sorted(set(_decl45) - set(_t45))
    for _nm, _row in _decl45.items():
        _title45, _clear, _calc, _mix = _t45[_nm]
        _dc = {x.strip() for x in str(_row[3] or "").replace("—", "").split(",") if x.strip()}
        _dk = {x.strip() for x in str(_row[4] or "").replace("—", "").split(",") if x.strip()}
        try:
            _dm = int(_row[5] or 0)
        except (TypeError, ValueError):
            _dm = -1
        _mix_exp = 0 if _t45[_nm][0] in spec.RESET_KEEP else _mix
        if _dc != set(_clear) or _dk != set(_calc) or _dm != _mix_exp:
            _bad45.append(_nm)
    _mixed45 = [n for n, v in _t45.items()
                if v[3] and v[0] not in spec.RESET_KEEP]
    check("V45", "40_COMPANY_RESET covers every table once with the same clear/formula split; no mixed column",
          not (_missing45 or _extra45 or _dup45 or _bad45 or _mixed45),
          f"{len(_t45)} tables, clear/formula split matches, 0 mixed column",
          f"missing={_missing45[:3] or 0} extra={_extra45[:3] or 0} dup={_dup45[:3] or 0} "
          f"mismatch={_bad45[:3] or 0} mixed={_mixed45[:3] or 0}",
          "40_COMPANY_RESET vs every Excel table in the saved file")

    # V46: every editable cell in the workbook must be reachable from the reset
    # map -- inside a table column it names, or inside a free-input range it
    # lists. This is what stops a company-identity block from surviving a wipe.
    _cov46 = set()
    for _tn, (_shname, _clear, _calc, _mix) in _t45.items():
        _sh = _wb[_shname]
        _t46 = _sh.tables[_tn]
        _ref46 = _t46.ref if hasattr(_t46, "ref") else str(_t46)
        _a, _b, _c, _d = _rb45(_ref46)
        for _col in range(_a, _c + 1):
            _letter = _cl45(_col)
            if _letter in _clear or _letter in _calc:
                for _row in range(_b + 1, _d + 1):
                    _cov46.add((_shname, _letter, _row))
    _declfree, _free_bad = set(), []
    if "40_COMPANY_RESET" in _wb.sheetnames:
        for _row in _wb["40_COMPANY_RESET"].iter_rows(values_only=True):
            if not _row or not isinstance(_row[0], str) or _row[0] not in _wb.sheetnames:
                continue
            _rng, _cnt = _row[1], _row[2]
            if not isinstance(_rng, str) or not isinstance(_cnt, int):
                continue
            _a, _b, _c, _d = _rb45(_rng if ":" in _rng else f"{_rng}:{_rng}")
            _cells = {(_row[0], _cl45(_x), _y) for _x in range(_a, _c + 1) for _y in range(_b, _d + 1)}
            if len(_cells) != _cnt:
                _free_bad.append(f"{_row[0]}/{_rng} count {_cnt}!={len(_cells)}")
            _declfree |= _cells
    _inputs46 = set()
    for _sh in _wb.worksheets:
        if _sh.title in ("40_COMPANY_RESET", "99_INDEX"):
            continue
        for _row in _sh.iter_rows():
            for _c in _row:
                _f = _c.fill
                if (_f and _f.patternType and _f.fgColor
                        and _f.fgColor.rgb in ("00FFF2CC", "FFFFF2CC", "FFF2CC", "00F2CC")):
                    _inputs46.add((_sh.title, _c.column_letter, _c.row))
    _uncov46 = sorted(_inputs46 - _cov46 - _declfree)
    _notin46 = sorted(_declfree - _inputs46)
    check("V46", "every editable cell is covered by the reset map: a named table column or a free-input range",
          not (_uncov46 or _notin46 or _free_bad),
          f"{len(_inputs46)} input cells: {len(_inputs46 & _cov46)} in tables, "
          f"{len(_inputs46 & _declfree)} listed outside tables, 0 uncovered",
          f"uncovered={_uncov46[:4] or 0} declared-but-not-input={_notin46[:4] or 0} "
          f"count_bad={_free_bad[:3] or 0}",
          "40_COMPANY_RESET tblResetFreeInputs vs every input-filled cell")

    # V47: the offboarding lifecycle. Two defects were live in the demo data and
    # no check saw them: an active employee whose fixed-term contract had already
    # expired, and completed separations sitting next to employees who were still
    # working and paid. The guard recomputes both from the sheets themselves and
    # then compares the two new controls (C-20, C-21) to that independent count.
    # The engine hands AS_OF back as a serial number while openpyxl returns dates;
    # read the control cell from the file so both sides of the comparison are dates.
    _asof47 = as_day(_wb["01_CONTROL"]["C4"].value)
    if not hasattr(_asof47, "toordinal"):
        _asof47 = datetime(1899, 12, 30) + timedelta(days=int(_asof47))
    _lc47 = lifecycle_counts(_wb, _asof47)
    _live47, _badend47 = _lc47["live"], _lc47["badend"]
    _exp47, _sepbad47, _norec47 = _lc47["expired"], _lc47["sepbad"], _lc47["norec"]
    _c20 = num(get("17_COMPLIANCE", "D24")) or 0
    _c21 = num(get("17_COMPLIANCE", "D25")) or 0
    _c20s, _c21s = get("17_COMPLIANCE", "F24"), get("17_COMPLIANCE", "F25")
    _life47 = []
    if _exp47:
        _life47.append(f"expired={_exp47[:3]}")
    if _sepbad47:
        _life47.append(f"effective separation on active={_sepbad47[:3]}")
    if _norec47:
        _life47.append(f"leaver without record={_norec47[:3]}")
    if _badend47:
        _life47.append(f"master end != live contract={_badend47[:3]}")
    if _c20 != len(_exp47):
        _life47.append(f"C-20 reports {_c20}, independent count {len(_exp47)}")
    if _c21 != len(_sepbad47) + len(_norec47):
        _life47.append(f"C-21 reports {_c21}, independent count {len(_sepbad47) + len(_norec47)}")
    if _c20s not in ("COMPLIANT", "N/A", "N/A — OUT OF CYCLE / خارج الدورة"):
        _life47.append(f"C-20 status {_c20s!r}")
    if _c21s not in ("COMPLIANT", "N/A", "N/A — OUT OF CYCLE / خارج الدورة"):
        _life47.append(f"C-21 status {_c21s!r}")
    check("V47", "Offboarding lifecycle: no expired fixed-term contract on active staff, no effective "
                 "separation on an active employee, no leaver without a record; C-20/C-21 match the count",
          not _life47,
          f"{len(_live47)} live contracts, 0 expired, 0 conflicting separation, 0 unrecorded leaver",
          f"{len(_live47)} live, expired={len(_exp47)}, conflicting={len(_sepbad47)}, "
          f"unrecorded={len(_norec47)}, problems={_life47[:4] or 0}",
          "10_CONTRACTS + 25_OFFBOARDING + 09_EMPLOYEES vs 17_COMPLIANCE C-20/C-21")

    # V48: the grade matrix must hold a real average. Its column read a name that
    # was never defined (Pay_Grade), so IFERROR returned 0 for every grade: a
    # plausible number, no error cell, no failing check. Recompute the average and
    # the headcount from the pay rows and compare both.
    _gradeof48 = {}
    for _row in _wb["09_EMPLOYEES"].iter_rows(min_row=5, values_only=True):
        if _row and isinstance(_row[0], str) and _row[0].startswith("EMP-"):
            _gradeof48[_row[0]] = _row[17]
    _pay48 = {}
    for _r in table_rows("12_PAY_HISTORY", "tblPayHistory"):
        _emp = get("12_PAY_HISTORY", f"B{_r}")
        if _emp and num(get("12_PAY_HISTORY", f"AA{_r}")) == 1:
            _pay48[_emp] = num(get("12_PAY_HISTORY", f"X{_r}")) or 0
    _grow48, _gbad48 = 0, []
    for _r in range(5, _wb["08_ORG"].max_row + 1):
        _g = _wb["08_ORG"][f"A{_r}"].value
        if not (isinstance(_g, str) and _g.startswith("G") and _g[1:].isdigit()):
            continue
        _grow48 += 1
        _vals = [_pay48[e] for e, gg in _gradeof48.items() if gg == _g]
        _exp = sum(_vals) / len(_vals) if _vals else 0
        _act = num(get("08_ORG", f"J{_r}"))
        _cnt = num(get("08_ORG", f"I{_r}"))
        if _act is None or abs(_act - _exp) > 0.05 or (_cnt or 0) != len(_vals):
            _gbad48.append(f"{_g}: avg {_act} vs {round(_exp, 2)}, count {_cnt} vs {len(_vals)}")
    check("V48", "Grade matrix: average pay and headcount per grade are recomputed from the live pay rows",
          not _gbad48 and _grow48 >= 5,
          f"{_grow48} grades, average and headcount match the live pay rows",
          f"{_grow48} grades, problems={_gbad48[:3] or 0}",
          "08_ORG grade matrix vs 12_PAY_HISTORY Pay_Total/Pay_Active + 09_EMPLOYEES")

    # V49: Art. 54's reduced daily hour must reach the daily ledger. The leave
    # sheet holds the dated window; this guard rebuilds every window in Python
    # from the input dates and the snapshot parameters (not from the derived
    # EDATE columns), then compares the cut and the payable hours on every
    # ledger row, and counts a woman with no pregnancy row as a negative control.
    import calendar as _cal49
    _lr49 = book["14_LEAVE"]
    _head49 = None
    for _r in range(1, _lr49.max_row + 1):
        if str(_lr49[f"C{_r}"].value or "").startswith("بدء الحمل"):
            _head49 = _r
            break
    _cutp49 = num(get("01_CONTROL", f"C{row_of.get('MATERNITY_REDUCE_HOURS', 0)}"))
    _postp49 = num(get("01_CONTROL", f"C{row_of.get('MATERNITY_REDUCE_POST_MONTHS', 0)}"))
    _on49 = flag("T_MOD_MATERNITY")

    def _month_add(d, n):
        m = d.month - 1 + n
        y = d.year + m // 12
        m = m % 12 + 1
        return date(y, m, min(d.day, _cal49.monthrange(y, m)[1]))

    def _day49(v):
        if v is None:
            return None
        if isinstance(v, (int, float)):
            return date(1899, 12, 30) + timedelta(days=int(v))
        d = as_day(v)
        return d if hasattr(d, "toordinal") else None

    _win49 = {}
    if _head49:
        _r = _head49 + 1
        while _r <= _lr49.max_row and str(_lr49[f"A{_r}"].value or "").startswith("EMP-"):
            _preg = _day49(_lr49[f"C{_r}"].value)
            _del = _day49(_lr49[f"D{_r}"].value)
            if _preg:
                _win49[str(_lr49[f"A{_r}"].value)] = (
                    _month_add(_preg, 5),
                    _month_add(_del, int(_postp49 or 0)) if _del else None)
            _r += 1
    _bad49, _cutrows49 = [], 0
    for _r in table_rows("13_TIMESHEET", "tblTimesheet"):
        _emp = get("13_TIMESHEET", f"A{_r}")
        _d = _day49(get("13_TIMESHEET", f"B{_r}"))
        if not _emp or _d is None:
            continue
        _cut = num(get("13_TIMESHEET", f"S{_r}"))
        _pay = num(get("13_TIMESHEET", f"T{_r}"))
        _sched = num(get("13_TIMESHEET", f"D{_r}"))
        _exp = 0.0
        if _on49 and _emp in _win49:
            _from, _to = _win49[_emp]
            if _from <= _d and (_to is None or _d <= _to):
                _exp = _cutp49 or 0.0
        if _exp > 0:
            _cutrows49 += 1
        _want = 0.0 if str(get("13_TIMESHEET", f"C{_r}") or "") == "Rest" else max(0.0, (_sched or 0) - _exp)
        if _cut is None or abs(_cut - _exp) > 0.001 or _pay is None or abs(_pay - _want) > 0.001:
            _bad49.append(f"{_emp}@{_d}: cut {_cut} vs {_exp}, payable {_pay} vs {_want:.2f}")
    check("V49", "Art. 54: the reduced daily hour reaches the daily ledger inside the dated window only",
          _head49 is not None and _cutrows49 > 0 and not _bad49,
          f"{len(_win49)} dated pregnancies, {_cutrows49} reduced ledger rows, 0 mismatch",
          f"windows={len(_win49)}, reduced={_cutrows49}, problems={_bad49[:3] or 0}",
          "14_LEAVE pregnancy/delivery inputs + 04_PARAMS snapshot vs 13_TIMESHEET S:T")

    # V50: the company policy layer must feed the calculation, not sit beside
    # it. Rebuild every policy row's state, effective value and the resolved
    # parameter from the two tables and the dated statutory rows, then compare
    # with the values the recalculated workbook shows.
    _pc = book["07_COMPANY"]
    _h50 = None
    _hp50 = None
    for _r in range(1, _pc.max_row + 1):
        if (str(_pc[f"A{_r}"].value or "").startswith("كود السياسة")
                and str(_pc[f"B{_r}"].value or "").startswith("العربية")):
            _hp50 = _r
        if str(_pc[f"B{_r}"].value or "").startswith("كود المعامل"):
            _h50 = _r
    def _day50(v):
        if v is None:
            return None
        if isinstance(v, (int, float)):
            return date(1899, 12, 30) + timedelta(days=int(v))
        d = as_day(v)
        return d if hasattr(d, "toordinal") else None

    _asof50 = _day50(get("01_CONTROL", "C4"))
    _pr = book["04_PARAMS"]
    _stat50 = {}
    for _r in range(1, _pr.max_row + 1):
        _c = _pr[f"A{_r}"].value
        if not isinstance(_c, str) or _pr[f"A{_r}"].row is None:
            continue
        _f0 = _pr[f"H{_r}"].value
        _t0 = _pr[f"I{_r}"].value
        _v0 = _pr[f"D{_r}"].value
        if _f0 is None or _t0 is None or not isinstance(_v0, (int, float)):
            continue
        try:
            _d0, _d1 = _day50(_f0), _day50(_t0)
        except Exception:
            continue
        if _d0 and _d1 and _d0 <= _asof50 <= _d1:
            _stat50[_c] = _v0
    _pol50 = {}
    if _hp50:
        _r = _hp50 + 1
        while _r <= _pc.max_row and str(_pc[f"A{_r}"].value or "").startswith("POL-"):
            _code = str(_pc[f"A{_r}"].value)
            _e0, _e1 = _pc[f"E{_r}"].value, _pc[f"F{_r}"].value
            if _e0 is not None and _e1 is not None:
                _pol50[_code] = _day50(_e0) <= _asof50 <= _day50(_e1)
            _r += 1
    _bad50 = []
    _accepted50 = {}
    _seen50 = 0
    _rejected50 = 0
    _changed50 = []
    if _h50:
        _r = _h50 + 1
        while _r <= _pc.max_row and str(_pc[f"A{_r}"].value or "").startswith("POL-"):
            _seen50 += 1
            _pcode = str(_pc[f"A{_r}"].value)
            _code = str(_pc[f"B{_r}"].value)
            _val = _pc[f"C{_r}"].value
            _dir = str(_pc[f"D{_r}"].value or "")
            _st = _stat50.get(_code)
            if _st is None or not isinstance(_val, (int, float)):
                _bad50.append(f"row {_r} {_code}: no statute or non-numeric value")
                _r += 1
                continue
            _fav = (_val >= _st) if _dir == "MAX" else (_val <= _st)
            _inwin = _day50(_pc[f"E{_r}"].value) <= _asof50 <= _day50(_pc[f"F{_r}"].value) \
                if _pc[f"E{_r}"].value is not None and _pc[f"F{_r}"].value is not None else False
            if not _pol50.get(_pcode, False):
                _exp_state, _exp_eff = "POLICY INACTIVE", _st
            elif not _inwin:
                _exp_state, _exp_eff = "INACTIVE", _st
            elif not _fav:
                _exp_state, _exp_eff = "REJECTED", _st
                _rejected50 += 1
            else:
                _exp_state, _exp_eff = "ACCEPTED", _val
                _accepted50.setdefault(_code, []).append((_r, _val))
                if _val != _st:
                    _changed50.append(f"{_code}:{_st}->{_val}")
            _act_state = str(get("07_COMPANY", f"J{_r}") or "")
            _act_eff = get("07_COMPANY", f"K{_r}")
            if not _act_state.startswith(_exp_state):
                _bad50.append(f"row {_r} {_code}: state {_act_state!r} expected {_exp_state}")
            if not isinstance(_act_eff, (int, float)) or abs(_act_eff - _exp_eff) > 1e-9:
                _bad50.append(f"row {_r} {_code}: effective {_act_eff!r} expected {_exp_eff}")
            _r += 1
    _dup50 = [c for c, lst in _accepted50.items() if len(lst) > 1]
    for _code, _lst in _accepted50.items():
        _expect = sum(v for _r0, v in _lst)
        _rowp = row_of.get(_code)
        _act = get("01_CONTROL", f"C{_rowp}") if _rowp else None
        if _rowp is None or not isinstance(_act, (int, float)) or abs(_act - _expect) > 1e-9:
            _bad50.append(f"{_code}: 01_CONTROL shows {_act!r} expected policy value {_expect}")
    check("V50", "Company policy layer feeds the calculation: every dated policy value is accepted only when not below the statute and reaches 01_CONTROL",
          _seen50 > 0 and not _bad50 and not _dup50,
          f"{_seen50} policy rows rebuilt; {len(_changed50)} accepted value(s) replace the statute ({', '.join(_changed50) or 'none'}); {_rejected50} rejected below statute; 0 mismatch",
          f"rows={_seen50}, changed={_changed50 or 0}, rejected={_rejected50}, problems={_bad50[:3] or 0}, duplicate accepted={_dup50 or 0}",
          "07_COMPANY tblPolicies + tblPolicyParams + 04_PARAMS dated rows vs 01_CONTROL snapshot")

    # V51: the annual periodic increment (Art. 12) must be calculated for
    # every employee from live inputs: insurable wage, hire date, the policy
    # rate and the statutory cash floor.
    _inc_bad = []
    _inc_n = 0
    _inc_rate = get("01_CONTROL", f"C{row_of.get('ANNUAL_INCREMENT_RATE', 0)}")
    _inc_min = get("01_CONTROL", f"C{row_of.get('ANNUAL_INCREMENT_MIN', 0)}")
    _emp_ids = {str(get("09_EMPLOYEES", f"A{_r}")) for _r in range(5, 200)
                if str(get("09_EMPLOYEES", f"A{_r}") or "").startswith("EMP-")}
    _emp_status = {}
    for _r in range(5, 200):
        _e0 = str(get("09_EMPLOYEES", f"A{_r}") or "")
        if _e0.startswith("EMP-"):
            _emp_status[_e0] = str(get("09_EMPLOYEES", f"AD{_r}") or "")
    _inc_seen = set()
    for _r in range(90, 160):
        _eid = str(get("12_PAY_HISTORY", f"A{_r}") or "")
        if not _eid.startswith("EMP-"):
            continue
        _inc_seen.add(_eid)
        _hire = _day50(get("12_PAY_HISTORY", f"B{_r}"))
        _yrs = get("12_PAY_HISTORY", f"C{_r}")
        _ins = get("12_PAY_HISTORY", f"F{_r}")
        _amt = get("12_PAY_HISTORY", f"G{_r}")
        _nxt = _day50(get("12_PAY_HISTORY", f"E{_r}"))
        _last = _day50(get("12_PAY_HISTORY", f"D{_r}"))
        _pfrom = _day50(get("12_PAY_HISTORY", f"K{_r}"))
        _stat = str(get("12_PAY_HISTORY", f"I{_r}") or "")
        if not _hire or not isinstance(_yrs, (int, float)) or not isinstance(_ins, (int, float)) \
                or not isinstance(_amt, (int, float)):
            _inc_bad.append(f"{_eid}: incomplete row")
            continue
        _exp_yrs = _asof50.year - _hire.year - ((_asof50.month, _asof50.day) < (_hire.month, _hire.day))
        if int(_yrs) != _exp_yrs:
            _inc_bad.append(f"{_eid}: years {_yrs} expected {_exp_yrs}")
        from decimal import Decimal, ROUND_HALF_UP as _HU
        _raw = Decimal(str(_ins)) * Decimal(str(_inc_rate or 0))
        _exp_amt = float(max(Decimal(str(_inc_min or 0)), _raw).quantize(Decimal('0.01'), rounding=_HU))
        _amt_act = Decimal(str(_amt)); _exp_dec = Decimal(str(_exp_amt))
        _exp_amt = _exp_amt
        if abs(_amt_act - _exp_dec) > Decimal('0.001'):
            _inc_bad.append(f"{_eid}: amount {_amt} expected {_exp_amt}")
        _exp_next = date(_hire.year + _exp_yrs + 1, _hire.month, _hire.day) \
            if not (_hire.month == 2 and _hire.day == 29) else date(_hire.year + _exp_yrs + 1, 2, 28)
        if _nxt != _exp_next:
            _inc_bad.append(f"{_eid}: next due {_nxt} expected {_exp_next}")
        _exp_last = date(_hire.year + _exp_yrs, _hire.month, _hire.day) \
            if not (_hire.month == 2 and _hire.day == 29) else date(_hire.year + _exp_yrs, 2, 28)
        if _last != _exp_last:
            _inc_bad.append(f"{_eid}: last anniversary {_last} expected {_exp_last}")
        _emp_stat = str(_emp_status.get(_eid) or "")
        if _emp_stat != "Active":
            _exp_stat = "INACTIVE"
        elif _pfrom is None:
            _inc_bad.append(f"{_eid}: current pay effective date missing")
            _exp_stat = None
        elif _exp_last > _pfrom:
            _exp_stat = "OVERDUE"
        elif _exp_next and (_exp_next - _asof50).days <= 30:
            _exp_stat = "DUE"
        else:
            _exp_stat = "CURRENT"
        if _exp_stat and not _stat.startswith(_exp_stat):
            _inc_bad.append(f"{_eid}: status {_stat!r} expected {_exp_stat}")
        _inc_n += 1
    _inc_missing = sorted(_emp_ids - _inc_seen)
    if _inc_missing:
        _inc_bad.append(f"missing employees: {_inc_missing[:5]}")
    check("V51", "Art. 12 annual increment is calculated for every employee from the live insurable wage and the policy rate",
          _inc_n == len(_emp_ids) and _inc_n > 0 and not _inc_bad,
          f"{_inc_n} employees rebuilt from 01_CONTROL rate/min and 15_PAYROLL insurable wage; 0 mismatch; {len(_inc_missing)} missing",
          f"rows={_inc_n}, rate={_inc_rate}, min={_inc_min}, problems={_inc_bad[:3] or 0}, missing={_inc_missing[:3] or 0}",
          "12_PAY_HISTORY tblIncrement vs 09_EMPLOYEES, 15_PAYROLL and 01_CONTROL (POL-001 rate)")

    # V52: golden payslip regression — freeze the EMP-001 payslip byte-for-byte.
    import hashlib
    slip = {}
    for rr in range(1, 49):
        for cc in ("A", "B", "C", "D"):
            v = get("16_PAYSLIP", f"{cc}{rr}")
            if v is None:
                continue
            if hasattr(v, "date"):
                v = v.date().isoformat()
            elif isinstance(v, float):
                v = round(v, 4)
            elif not isinstance(v, int):
                v = str(v)
            slip[f"{cc}{rr}"] = v
    slip_bytes = json.dumps(slip, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    gold_path = os.path.join(ROOT, "tests", "golden_payslip.json")
    if os.path.exists(gold_path):
        gold = open(gold_path, "rb").read()
        ok = slip_bytes == gold
        exp = f"byte-for-byte match with {os.path.basename(gold_path)} ({len(gold)} bytes)"
        act = "match" if ok else f"differs ({len(slip_bytes)} bytes); sha256 {hashlib.sha256(slip_bytes).hexdigest()[:16]}"
    else:
        with open(gold_path, "wb") as fh:
            fh.write(slip_bytes)
        ok = True
        exp = "golden file created on first run"
        act = f"created {len(slip_bytes)} bytes"
    check("V52", "Golden payslip for EMP-001 is unchanged byte-for-byte",
          ok, exp, act, "16_PAYSLIP golden snapshot (tests/golden_payslip.json)")

    summary = {        "engine": f"formulas {formulas.__version__}",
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
