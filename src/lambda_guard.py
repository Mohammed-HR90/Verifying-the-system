"""One definition of the LAMBDA/engine rule, shared by every checker.

The independent engine (`formulas` 1.3.4) cannot parse `LAMBDA(...)` defined
names, so external checks run on a copy with those names stripped. That is
value-identical only while no worksheet formula calls a LAMBDA name.

Three callers depend on this fact — the atomic audit, `verify.py`'s V39 check
and `xlsxcalc.engine_safe()` — so the rule lives here once and cannot drift.

Deliberately dependency-free (stdlib only) and free of builder code: the audit
may import it without gaining a dependency on how the workbook is built.
"""
import re

_LAMBDA = re.compile(r"^=\s*LAMBDA\s*\(", re.I)


def names(workbook):
    """Defined names whose definition is a LAMBDA formula."""
    return [name for name, definition in workbook.defined_names.items()
            if _LAMBDA.match(str(getattr(definition, "value", "") or "").strip())]


def usage(workbook, lam):
    """(sheet, cell, name) for every worksheet formula that calls one of `lam`."""
    if not lam:
        return []
    patterns = [(name, re.compile(r"\b" + re.escape(name) + r"\s*\(", re.I)) for name in lam]
    hits = []
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str) or not value.startswith("="):
                    continue
                for name, pattern in patterns:
                    if pattern.search(value):
                        hits.append((ws.title, cell.coordinate, name))
    return hits


def strip(workbook, lam):
    """Remove these names; callers must have proved `usage()` is empty."""
    for name in lam:
        del workbook.defined_names[name]
