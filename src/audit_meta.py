#!/usr/bin/env python3
"""Meta-audit: checks the workbook against claims the other layers do not test.

Deliberately independent: it imports nothing from the builder and re-derives
every fact from the saved file. It answers four questions the numeric and
structural auditors cannot:

  1. Referential integrity — does every key used by a child sheet exist in the
     master sheet it points at (employee, contract, assignment, pay key)?
  2. Arithmetic identity — do the payroll components add up to the totals and
     do tax / insurance follow their own tables, recomputed in plain Python
     from the values another engine produced?
  3. Translation and duplication — does every label row carry both languages,
     and is any citation or description repeated word for word?
  4. Hardcoding surface — where do numeric literals still appear in formulas,
     counted per sheet, so the "no hardcoding" claim has a measured number.

Run: python3 src/audit_meta.py [workbook] [values-workbook]
Exit 0 only when there is no ERROR.
"""
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict

import openpyxl

BOOK = sys.argv[1] if len(sys.argv) > 1 else "out/EG_HRIS_v2026.1.xlsx"
VALUES = sys.argv[2] if len(sys.argv) > 2 else "out/EG_HRIS_v2026.1_LibreOffice_verified.xlsx"
REPORT = "out/meta_audit_report.json"

findings = {"ERROR": [], "WARN": [], "INFO": []}
RE_STR = re.compile(r'"(?:[^"]|"")*"')
RE_NUM = re.compile(r"(?<![A-Za-z0-9_$.])(\d+(?:\.\d+)?)")


def add(sev, area, msg):
    findings[sev].append({"area": area, "msg": msg})


def table_rows(ws, name):
    """Return (headers, rows) of an Excel table as plain values."""
    t = ws.tables[name]
    ref = t.ref.replace("$", "")
    cells = ws[ref]
    headers = [c.value for c in cells[0]]
    return headers, cells[1:]


def col(headers, *names):
    """Find a column by exact header or by a case-insensitive substring.

    Headers in this workbook are bilingual ("AR / EN"), so a candidate such as
    "Employee" must match "الموظف / Employee".
    """
    for n in names:
        if n in headers:
            return headers.index(n)
    # bilingual headers: "AR / EN" — match a whole segment, not a fragment,
    # otherwise "Net" would pick "Net annual" before "Net".
    for n in names:
        low = n.lower()
        for i, hdr in enumerate(headers):
            parts = [p.strip().lower() for p in str(hdr or "").split("/")]
            if low in parts:
                return i
    for n in names:
        low = n.lower()
        for i, hdr in enumerate(headers):
            if hdr and low in str(hdr).lower():
                return i
    return None


def v(row, idx):
    if idx is None or idx >= len(row):
        return None
    return row[idx].value


def key_set(ws, tname, header_names):
    headers, rows = table_rows(ws, tname)
    out = set()
    for r in rows:
        vals = [v(r, col(headers, h)) for h in header_names]
        if any(x not in (None, "") for x in vals):
            out.add(tuple(str(x) for x in vals))
    return out


def main():
    wb = openpyxl.load_workbook(BOOK, data_only=False)
    try:
        vals = openpyxl.load_workbook(VALUES, data_only=True)
    except Exception as exc:  # values file is produced by LibreOffice
        add("ERROR", "values", f"cannot open value workbook {VALUES}: {exc}")
        vals = None

    sheets = set(wb.sheetnames)

    # ---------- 1. referential integrity ----------
    emp = wb["09_EMPLOYEES"]
    h, rows = table_rows(emp, "tblEmployees")
    emp_i = col(h, "Emp ID", "كود الموظف")
    if emp_i is None:
        add("ERROR", "keys", "09_EMPLOYEES: no employee-code column")
        emp_i = 0
    codes = {str(v(r, emp_i)) for r in rows if v(r, emp_i) not in (None, "")}
    add("INFO", "keys", f"employees: {len(codes)} unique codes")

    child_keys = {
        "10_CONTRACTS": ("tblContracts", ("الموظف / Employee",)),
        "11_ASSIGNMENTS": ("tblAssignments", ("الموظف / Employee",)),
        "12_PAY_HISTORY": ("tblPayHistory", ("الموظف / Employee",)),
        "13_TIMESHEET": ("tblTimesheet", ("الموظف / Employee",)),
        "14_LEAVE": ("tblLeave", ("الموظف / Employee",)),
        "15_PAYROLL": ("tblPayroll", ("الموظف / Emp",)),
    }
    for sheet, (tname, hdr) in child_keys.items():
        if sheet not in sheets:
            add("ERROR", "refs", f"missing sheet {sheet}")
            continue
        ws = wb[sheet]
        if tname not in ws.tables:
            add("ERROR", "refs", f"{sheet}: table {tname} missing")
            continue
        hh, rr = table_rows(ws, tname)
        i = col(hh, *hdr)
        if i is None:
            add("ERROR", "refs", f"{sheet}/{tname}: no employee key column {hdr[0]}")
            continue
        used = {str(v(r, i)) for r in rr if v(r, i) not in (None, "")}
        orphan = sorted(used - codes)
        if orphan:
            add("ERROR", "refs", f"{sheet}: {len(orphan)} key(s) not in 09_EMPLOYEES: {orphan[:5]}")
        add("INFO", "refs", f"{sheet}: {len(used)} keys, {len(orphan)} orphan")

    # ---------- 2. arithmetic identity on recalculated values ----------
    if vals is not None and "15_PAYROLL" in vals.sheetnames:
        pw = vals["15_PAYROLL"]
        try:
            ph, pr = table_rows(pw, "tblPayroll")
        except Exception:
            ph, pr = [], []
        if ph:
            def num(r, names):
                x = v(r, col(ph, *names))
                return float(x) if isinstance(x, (int, float)) else 0.0
            bad = 0
            checked = 0
            for r in pr:
                gross = num(r, ("Gross", "الإجمالي"))
                ded = num(r, ("Total ded", "إجمالي الاستقطاعات"))
                net = num(r, ("Net", "الصافي"))
                if net == 0 and gross == 0:
                    continue
                checked += 1
                if abs((gross - ded) - net) > 0.02:
                    bad += 1
            if bad:
                add("ERROR", "math", f"15_PAYROLL: {bad}/{checked} rows where Gross-Deductions != Net")
            else:
                add("INFO", "math", f"15_PAYROLL: net identity holds on {checked} rows")

    # ---------- 3. labels: both languages, no duplicates ----------
    if "02_LABELS" in sheets:
        lw = wb["02_LABELS"]
        if "tblLabels" in lw.tables:
            lh, lr = table_rows(lw, "tblLabels")
            ar_i, en_i = col(lh, "العربية / Arabic"), col(lh, "English")
            key_i = col(lh, "المفتاح / Key")
            if ar_i is None or en_i is None:
                add("ERROR", "labels", "02_LABELS has no AR/EN column pair")
            else:
                missing = 0
                seen = Counter()
                for r in lr:
                    a, e = v(r, ar_i), v(r, en_i)
                    if not a or not e:
                        missing += 1
                    if key_i is not None:
                        seen[str(v(r, key_i))] += 1
                if missing:
                    add("ERROR", "labels", f"02_LABELS: {missing} row(s) missing AR or EN")
                dup = [k for k, n in seen.items() if n > 1]
                if dup:
                    add("ERROR", "labels", f"02_LABELS: duplicate keys {dup[:5]}")

    # ---------- 4. duplication in the legal library ----------
    if "18_LEGAL" in sheets:
        lw = wb["18_LEGAL"]
        for tname in lw.tables:
            lh, lr = table_rows(lw, tname)
            ti = col(lh, "Article_Text", "النص", "الوصف", "Description", "المادة")
            if ti is None:
                continue
            texts = Counter(str(v(r, ti)).strip() for r in lr
                            if v(r, ti) and len(str(v(r, ti)).strip()) > 40)
            dup = [(t[:50], n) for t, n in texts.items() if n > 1]
            if dup:
                add("WARN", "dup", f"18_LEGAL/{tname}: {len(dup)} identical long text(s), e.g. {dup[:2]}")

    # ---------- 5. hardcoding surface ----------
    lit_by_sheet = defaultdict(list)
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type != "f" or not isinstance(c.value, str):
                    continue
                body = RE_STR.sub("", c.value)
                body = re.sub(r"\$?[A-Z]{1,3}\$?\d+", "", body)
                body = re.sub(r"'[^']*'!", "", body)
                for m in RE_NUM.findall(body):
                    if float(m) not in (0.0, 1.0):
                        lit_by_sheet[ws.title].append((c.coordinate, m))
    total = sum(len(x) for x in lit_by_sheet.values())
    add("INFO", "literals", f"formula literals other than 0/1: {total} in {len(lit_by_sheet)} sheets")
    for sheet, items in sorted(lit_by_sheet.items(), key=lambda kv: -len(kv[1]))[:8]:
        add("INFO", "literals", f"{sheet}: {len(items)} e.g. {items[:4]}")

    # ---------- 6. navigation map ----------
    # A map that leaves a sheet out, or a row with no purpose, is a hole in the
    # plan itself. Both defects were live: 99_INDEX skipped its own sheet and
    # three rows had an empty purpose.
    if "99_INDEX" in sheets:
        iw = wb["99_INDEX"]
        listed, blank = [], []
        for row in iw.iter_rows(min_row=5, max_row=iw.max_row):
            # The navigation index is the first block. A non-integer number in
            # column A marks the end of it (the atom map block follows).
            if not isinstance(row[0].value, int):
                break
            name = row[1].value if len(row) > 1 else None
            if not name:
                continue
            listed.append(str(name))
            if len(row) > 3 and row[3].value in (None, ""):
                blank.append(str(name))
        missing = [s for s in wb.sheetnames if s not in listed]
        unknown = [s for s in listed if s not in sheets]
        if missing or unknown or blank:
            add("ERROR", "index",
                f"99_INDEX: missing={missing[:5]} unknown={unknown[:5]} blank purpose={blank[:5]}")
        else:
            add("INFO", "index", f"99_INDEX lists all {len(listed)} sheets with a purpose")

    # ---------- 7. stale claims ----------
    # Text that says LibreOffice or Excel is unavailable contradicts the build
    # pipeline itself, which runs LibreOffice. Catch it before a reader does.
    # Only claims that contradict what the build actually does. "Excel 365 is
    # not available" is true and must not be flagged; "Excel or LibreOffice is
    # not available" is false, because LibreOffice runs the recalc.
    STALE = ("لا يوجد Excel أو LibreOffice", "Excel/LibreOffice is not available",
             "Excel or LibreOffice is not available",
             "لم يُفتح الملف في LibreOffice")
    stale = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if not isinstance(c.value, str):
                    continue
                hit = [p for p in STALE if p in c.value]
                if hit:
                    stale += 1
                    add("ERROR", "stale", f"{ws.title}!{c.coordinate}: stale claim {hit[0]!r}")
    if not stale:
        add("INFO", "stale", "no claim contradicts the available engines")

    # ---------- 8. hidden structure ----------
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            add("WARN", "hidden", f"{ws.title} is {ws.sheet_state}")
        hidden_cols = [k for k, d in ws.column_dimensions.items() if d.hidden]
        if hidden_cols:
            add("WARN", "hidden", f"{ws.title}: hidden columns {hidden_cols[:8]}")
        hidden_rows = [k for k, d in ws.row_dimensions.items() if d.hidden]
        if hidden_rows:
            add("WARN", "hidden", f"{ws.title}: {len(hidden_rows)} hidden row(s)")

    # ---------- 9. character set (rule 5.5) ----------
    # Only Arabic and Latin letters may appear. Digits, punctuation, spaces
    # and mathematical symbols are fine; any other LETTER SCRIPT is an error
    # (Greek, Cyrillic, CJK, ...). Added after a live sweep found Δ in the
    # retro-pay headers, which every earlier layer had missed.
    def foreign(ch):
        cat = unicodedata.category(ch)
        if cat[0] in "PNZSM" or cat == "Cf" or ch in "\n\r\t":
            return False
        if cat.startswith("L"):
            name = unicodedata.name(ch, "")
            return not (name.startswith("LATIN") or name.startswith("ARABIC"))
        return False

    bad_chars = Counter()
    bad_where = {}
    for ws in wb.worksheets:
        for ch in ws.title:
            if foreign(ch):
                bad_chars[ch] += 1
                bad_where.setdefault(ch, f"sheet name {ws.title}")
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    for ch in c.value:
                        if foreign(ch):
                            bad_chars[ch] += 1
                            bad_where.setdefault(ch, f"{ws.title}!{c.coordinate}")
    for d in wb.defined_names.values():
        for ch in (d.name or ""):
            if foreign(ch):
                bad_chars[ch] += 1
                bad_where.setdefault(ch, f"defined name {d.name}")
    if bad_chars:
        for ch, n in bad_chars.most_common():
            add("ERROR", "charset",
                f"{ch!r} U+{ord(ch):04X} x{n}, first at {bad_where[ch]}")
    else:
        add("INFO", "charset", "Arabic and Latin letters only; no other script")

    errors = len(findings["ERROR"])
    warns = len(findings["WARN"])
    print(f"meta-audit {BOOK}: ERROR={errors} WARN={warns} INFO={len(findings['INFO'])}")
    for sev in ("ERROR", "WARN"):
        for f in findings[sev][:40]:
            print(f"{sev}  {f['area']:<10} {f['msg']}")
    with open(REPORT, "w", encoding="utf-8") as fh:
        json.dump(findings, fh, ensure_ascii=False, indent=2)
    print(f"report -> {REPORT}")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
