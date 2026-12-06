"""Retroactive-pay arithmetic, derived from the pay versions without the workbook.

The workbook derives a settlement from two versions of pay: the one that starts
on the day the change was actually paid, and the one that ended the day before.
Neither side is a copy of the other's arithmetic: the sheet works with
YEAR/MONTH/DAY date tests, this module steps month anchors one at a time and
counts the days the stepped period does not cover.

Month counting rule (the part that used to be wrong): a due date on the 15th is
not a whole month old on the 1st of the next month. Only anchors that have not
passed the paid date count, so the remaining days are always fewer than the
length of the anchor month.
"""
import calendar
from datetime import date, timedelta

COMPONENTS = "FGHIJ"  # basic, housing, transport, other, variable
FIRST_DATA_ROW = 5


def as_date(value):
    return value.date() if hasattr(value, "date") else value


def pay_versions(book):
    """Every pay version in the workbook: employee, effective window, monthly total."""
    ws = book["12_PAY_HISTORY"]
    rows = []
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        emp = ws[f"B{r}"].value
        if not isinstance(emp, str) or not emp.startswith("EMP-"):
            continue
        parts = {c: (ws[f"{c}{r}"].value or 0) for c in COMPONENTS}
        rows.append({"emp": emp,
                     "from": as_date(ws[f"D{r}"].value),
                     "to": as_date(ws[f"E{r}"].value),
                     "total": sum(parts.values()),
                     "parts": parts})
    return rows


def anchor(due, months):
    """`due` shifted by whole months, clamped to the end of the target month."""
    y, m = divmod(due.year * 12 + due.month - 1 + months, 12)
    m += 1
    return date(y, m, min(due.day, calendar.monthrange(y, m)[1]))


def whole_months(due, paid):
    """Largest number of whole months that still ends on or before `paid`.

    Stepped rather than computed in one expression, so it is an independent
    derivation of the same contract the sheet's MIN/DAY test implements.
    """
    if paid <= due:
        return 0
    months = 0
    while anchor(due, months + 1) <= paid:
        months += 1
    return months


def settlement(versions, emp, due, paid):
    """(amount, months, remaining days, days in the anchor month) or None.

    None means the workbook has no version pair around the paid date, which is
    the guard case: nothing is owed and nothing may be invented.
    """
    new = [v for v in versions if v["emp"] == emp and v["from"] == paid]
    prior = [v for v in versions if v["emp"] == emp
             and v["to"] == paid - timedelta(days=1)]
    if not new or not prior:
        return None
    delta = sum(v["total"] for v in new) - sum(v["total"] for v in prior)
    months = whole_months(due, paid)
    start = anchor(due, months)
    days = calendar.monthrange(start.year, start.month)[1]
    rest = (paid - start).days
    return round(delta * (months + rest / days), 2), months, rest, days
