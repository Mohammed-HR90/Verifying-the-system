"""Do two unrelated engines agree, cell by cell, on the whole workbook?

`verify.py` trusts the Python `formulas` engine and compares it with Python
arithmetic. `verify_libreoffice.py` opens the same file in a real spreadsheet
application but only audits error cells and the QA table. Neither one asks the
obvious question: if both engines computed every cell, would they produce the
same numbers?

This stage recalculates the workbook twice — LibreOffice first, then `formulas`
— and compares every cell that both produced. A wrong answer would have to be
wrong in exactly the same way in two independent implementations to pass.
Differences are reported with the cell, both values and the sheet, so each one
can be judged instead of averaged away.

Exit status is non-zero when any comparable cell disagrees. Cells produced by
only one engine are counted, not failed: the Python engine skips some text and
empty results, which is a coverage fact worth seeing, not a contradiction.
"""
import hashlib
import json
import numbers
import time
import os
import sys
import warnings
from datetime import date, datetime, time as clock

warnings.filterwarnings("ignore")
sys.path.insert(0, os.path.dirname(__file__))

import xlsxcalc  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
EPOCH = datetime(1899, 12, 30)


def number(value):
    """A comparable number, or None when the value is not numeric."""
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, datetime):
        return (value - EPOCH).total_seconds() / 86400.0
    if isinstance(value, date):
        return (datetime(value.year, value.month, value.day) - EPOCH).days
    if isinstance(value, clock):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 86400.0
    # numbers.Real also covers the numpy scalars the `formulas` engine returns
    # for NETWORKDAYS.INTL and friends; without this they fell through to a
    # string comparison against LibreOffice's number and looked like a
    # disagreement when both engines had computed the same value.
    if isinstance(value, numbers.Real) and not isinstance(value, bool):
        try:
            return float(value)
        except (TypeError, ValueError):
            return None
    return None


BLANK = {"", "empty"}


def blank(value):
    """The `formulas` engine reports an evaluated-empty cell as the text "empty"."""
    return value is None or (isinstance(value, str) and value.strip().lower() in BLANK)


def same(one, other):
    if blank(one) or blank(other):
        return blank(one) and blank(other)
    a, b = number(one), number(other)
    if a is not None and b is not None:
        return abs(a - b) <= max(1e-6, 1e-9 * max(abs(a), abs(b)))
    if a is None and b is None:
        return str(one).strip() == str(other).strip()
    return False


def describe(value):
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return repr(value)[:60]


def main():
    if not os.path.exists(SRC):
        raise SystemExit(f"missing {SRC} — run src/build.py first")

    office, office_seconds, _ = xlsxcalc.values(SRC)          # LibreOffice
    python_engine = xlsxcalc.formula_values(SRC)              # formulas 1.3.4

    shared = set(office) & set(python_engine)
    only_office = set(office) - set(python_engine)
    only_python = set(python_engine) - set(office)

    mismatches = []
    for key in sorted(shared):
        a, b = office[key], python_engine[key]
        if a is None and b is None:
            continue
        if not same(a, b):
            mismatches.append({"sheet": key[0], "cell": key[1],
                               "libreoffice": describe(a), "formulas": describe(b)})

    empty_office = sum(1 for k in shared if office[k] is None)
    by_sheet = {}
    for miss in mismatches:
        by_sheet[miss["sheet"]] = by_sheet.get(miss["sheet"], 0) + 1

    report = {
        "workbook": os.path.basename(SRC),
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "workbook_sha256": hashlib.sha256(open(str(SRC), "rb").read()).hexdigest(),
        "libreoffice_seconds": round(office_seconds, 1),
        "libreoffice_cells": len(office),
        "formulas_cells": len(python_engine),
        "compared_cells": len(shared),
        "cells_only_one_engine": {"libreoffice": len(only_office), "formulas": len(only_python)},
        "cells_both_empty": empty_office,
        "mismatches": len(mismatches),
        "mismatch_by_sheet": by_sheet,
        "sample": mismatches[:25],
        "result": "PASS" if not mismatches else "FAIL",
    }
    path = os.path.join(ROOT, "out", "engine_agreement_report.json")
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)

    print(json.dumps({k: v for k, v in report.items() if k != "sample"}, ensure_ascii=False))
    for miss in mismatches[:25]:
        print("DIFF", miss["sheet"], miss["cell"], "| libreoffice:", miss["libreoffice"],
              "| formulas:", miss["formulas"])
    return 0 if not mismatches else 1


if __name__ == "__main__":
    sys.exit(main())
