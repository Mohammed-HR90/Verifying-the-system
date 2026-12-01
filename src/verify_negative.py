"""Negative test: prove that the V21 guard really fails.

A check that can never fail proves nothing. This script copies the workbook that
`src/build.py` produced, writes a literal `PASS` over result cells that declare
themselves formula-driven, and asserts that `verify.stamped_results()` names
exactly those checks — i.e. that V21 reports FAIL on that copy.

Which rows to stamp is decided by the workbook, not by this file: the script
reads `28_QA_AUDIT`, keeps every row whose Method says "formula..." and whose
Result still holds one, and then stamps (a) the first, the middle and the last
of them, and (b) all of them. Structural rows are never touched: they are
supposed to hold build-time literals, so V21 must stay silent about them.

The untouched workbook is tested in the opposite direction, so the guard is
shown to be silent when the file is honest.

    .venv/bin/python src/verify_negative.py
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402

import verify  # noqa: E402


def formula_checks(book):
    """[(cell, check id)] for every row that claims to be a live formula."""
    ws = book["28_QA_AUDIT"]
    rows = []
    for r in range(5, verify.table_last_row(ws, "tblQA") + 1):
        method, result = ws[f"G{r}"].value, ws[f"F{r}"].value
        if isinstance(method, str) and method.startswith("formula"):
            if isinstance(result, str) and result.startswith("="):
                rows.append((f"F{r}", ws[f"A{r}"].value))
    return rows


def tamper(src, dst, checks):
    """Stamp a literal PASS over the given result cells; return their IDs.

    No re-validation here: `formula_checks` already selected exactly the rows
    that claim a formula. A wrong selection would still be caught, because V21
    ignores structural rows, so the expectation comparison below would fail.
    """
    wb = openpyxl.load_workbook(src)
    ws = wb["28_QA_AUDIT"]
    for cell, _ in checks:
        ws[cell] = "PASS"
    wb.save(dst)
    return [check for _, check in checks]


def scan(path):
    return verify.stamped_results(openpyxl.load_workbook(path))


def cell_text(path, cell):
    return openpyxl.load_workbook(path, data_only=False)["28_QA_AUDIT"][cell].value


def show(items):
    """Compact rendering of a check-ID list for the log line."""
    return f"{len(items)} checks" if len(items) > 6 else (items or "nothing")


def main():
    src = verify.OUT
    if not os.path.exists(src):
        raise SystemExit(f"missing {src} — run src/build.py first")

    rows = formula_checks(openpyxl.load_workbook(src))
    if len(rows) < 3:
        raise SystemExit(f"expected at least 3 formula-driven checks, found {len(rows)}")
    # With at least three rows these three indices are always distinct.
    sample = [rows[0], rows[len(rows) // 2], rows[-1]]

    cases = [("intact workbook", scan(src), [])]
    with tempfile.TemporaryDirectory() as tmp:
        one = os.path.join(tmp, "sample.xlsx")
        first = tamper(src, one, rows[:1])
        cases.append((f"literal PASS over {first[0]} only", scan(one), first))

        some = os.path.join(tmp, "sample3.xlsx")
        picked = tamper(src, some, sample)
        cases.append(("literal PASS over " + "/".join(picked), scan(some), picked))

        every = os.path.join(tmp, "all.xlsx")
        stamped = tamper(src, every, rows)
        cases.append((f"literal PASS over all {len(stamped)} formula rows", scan(every), stamped))
        reads = cell_text(every, rows[0][0])

    ok = True
    print(f"workbook: {os.path.relpath(src)}")
    print(f"formula-driven checks found by scanning the sheet: {len(rows)}")
    for name, found, expected in cases:
        good = found == expected
        ok = ok and good
        print(f"{'PASS' if good else 'FAIL'}  {name}: V21 reports {show(found)}"
              f" (expected {show(expected)})")
    print(f"       {rows[0][0]} now holds {reads!r} — a value that reads PASS and V21 still rejects it")
    print(f"       V21 verdict on the fully stamped copy: {'FAIL' if cases[-1][1] else 'PASS'}"
          f" (must be FAIL)")
    ok = ok and reads == "PASS"
    print("negative test:", "PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
