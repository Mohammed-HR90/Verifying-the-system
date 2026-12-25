#!/usr/bin/env python3
"""Independent atomic auditor of the built workbook.

Deliberately does NOT import the builder. It reads out/EG_HRIS_v2026.1.xlsx as
bytes and re-derives every invariant from the artifact itself, so a bug in the
build's own bookkeeping cannot make this pass.

Checks
  A  structure      : sheets/tables/defined names resolve to real ranges
  B  references     : every Sheet!Cell and Table[Column] / [@Column] resolves
  C  formulas       : no #REF!/#NAME? literals, no unknown bare names,
                      column-consistency inside each table
  D  validations    : data validation ranges/lists resolve, no duplicate items
  E  formatting     : conditional formats have resolvable ranges
  F  parameters     : per code: versions 1..n, no overlap, no gap, one active row,
                      AR/EN names agree on dates and 3+ digit numbers
  G  legal library  : unique ids, AR+EN present, module/status/verification enums,
                      no generic ILO title or 1 January date on ratified ILO rows,
                      AR/EN instrument names and summaries (shared with the
                      consistency check), and no section-heading leak in a summary
  N  traceability   : linked evidence rows and out/TRACEABILITY_MATRIX.csv match
  H  toggles        : every flag consumed, dependencies exist, no cycles,
                      effective-gate ranges cover every toggle row
  I  literals       : numeric literals in formulas outside the whitelist
  J  language       : every sheet title carries both AR and EN, labels complete
"""
import json
import os
import re
import sys
sys.path.insert(0, os.path.dirname(__file__))
try:
    from arabic import normalize as _norm_ar
except Exception:
    def _norm_ar(x):
        return str(x or "")
import sys
import unicodedata
from collections import defaultdict

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lambda_guard  # noqa: E402
from check_ar_en_consistency import pair_findings, summary_findings  # noqa: E402

PATH = sys.argv[1] if len(sys.argv) > 1 else "out/EG_HRIS_v2026.1.xlsx"
REPORT = sys.argv[2] if len(sys.argv) > 2 else "out/audit_atomic_report.json"

RE_SHEETREF = re.compile(
    r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u0600-\u06FF.]+))!\$?([A-Z]{1,3})\$?(\d+)")
RE_SHEETRANGE = re.compile(
    r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u0600-\u06FF.]+))!\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)")
RE_STRUCT = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_]+))\[([^\]]+)\]")
RE_STR = re.compile(r'"(?:[^"]|"")*"')
RE_NUM = re.compile(r"(?<![A-Za-z0-9_$.])(\d+(?:\.\d+)?)")
RE_BARE = re.compile(r"(?<![A-Za-z0-9_$.])([A-Z][A-Z0-9_]{2,})(?![A-Za-z0-9_])")

KNOWN_FUNCS = {
    "TRUE", "FALSE", "NULL", "AND", "OR", "NOT", "IF", "IFS", "IFERROR", "SUM",
    "SUMPRODUCT", "SUMIFS", "COUNTIFS", "COUNT", "COUNTA", "COUNTBLANK", "INDEX",
    "MATCH", "XLOOKUP", "LOOKUP", "VLOOKUP", "HLOOKUP", "TEXT", "DATE", "YEAR",
    "MONTH", "DAY", "EDATE", "EOMONTH", "TODAY", "MAX", "MIN", "ROUND", "ROUNDUP",
    "ROUNDDOWN", "ABS", "INT", "MOD", "LEN", "LEFT", "RIGHT", "MID", "TRIM",
    "UPPER", "LOWER", "CONCAT", "CONCATENATE", "TEXTJOIN", "SUBSTITUTE", "REPT",
    "ISNUMBER", "ISTEXT", "ISBLANK", "ISERROR", "NA", "AVERAGE", "MEDIAN",
    "STDEV", "RANK", "SQRT", "POWER", "CEILING", "FLOOR", "TRUNC", "CHOOSE",
    "ROW", "COLUMN", "ROWS", "COLUMNS", "INDIRECT", "OFFSET", "FILTER", "SORT",
    "UNIQUE", "SEQUENCE", "LET", "LAMBDA", "ISOMITTED", "MAP", "REDUCE",
    "SWITCH", "TAX", "NOSI", "EOS_LOOKUP", "MAXIFS", "MINIFS", "AVERAGEIFS", "NETWORKDAYS", "WORKDAY",
    "DATEDIF", "WEEKDAY", "WEEKNUM", "DAYS", "DATEVALUE", "VALUE", "FIND",
    "SEARCH", "EXACT", "PROPER", "CHAR", "CODE", "T",
}
LITERAL_WHITELIST = {0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 15, 16, 20, 24,
                     30, 31, 40, 45, 48, 60, 90, 100, 365, 360, 1000, 0.5}

findings = {"ERROR": [], "WARN": [], "INFO": []}


def add(sev, area, msg):
    findings[sev].append({"area": area, "msg": msg})


def norm_sheet(name):
    return name.replace("''", "'")


def main():
    wb = openpyxl.load_workbook(PATH, data_only=False)
    sheets = set(wb.sheetnames)

    # ---------- A. tables ----------
    tables = {}          # name -> {"sheet", "cols", "min_row", "max_row", "min_col"}
    note_cells = 0
    for ws in wb.worksheets:
        for tname, t in ws.tables.items():
            # openpyxl exposes either a Table object or its ref string depending on version
            rng = t.ref if hasattr(t, "ref") else str(t)
            m = re.match(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)", rng.replace(" ", ""))
            if not m:
                add("ERROR", "A-tables", f"{ws.title}/{tname}: unparsable ref {rng!r}")
                continue
            hdr = ws[f"{m.group(1)}{m.group(2)}"]
            hdr_cells = ws[f"{m.group(1)}{m.group(2)}:{m.group(3)}{m.group(2)}"][0]
            cols = [c.value for c in hdr_cells]
            cols = [str(c).strip() if c is not None else "" for c in cols]
            # O. self-description: every table header must carry a note that
            # names the column's role and the defined names that read it.
            no_note = [str(hc.value).strip() for hc in hdr_cells if hc.comment is None]
            if no_note:
                add("ERROR", "O-notes",
                    f"{ws.title}/{tname}: {len(no_note)} header column(s) carry no explanatory note: {no_note[:6]}")
            else:
                note_cells += len(list(hdr_cells))
            if hasattr(t, "column_names") and t.column_names and \
                    [str(c).strip() for c in t.column_names] != cols:
                add("ERROR", "A-tables",
                    f"{ws.title}/{tname}: declared columns {t.column_names} != header row {cols}")
            if len(set(cols)) != len(cols):
                dup = [c for c in cols if cols.count(c) > 1]
                add("ERROR", "A-tables", f"{ws.title}/{tname}: duplicate headers {sorted(set(dup))}")
            if any(c == "" for c in cols):
                add("ERROR", "A-tables", f"{ws.title}/{tname}: blank header cell")
            tables[tname] = {"sheet": ws.title, "cols": cols,
                             "r0": int(m.group(2)), "r1": int(m.group(4))}
            if hdr.value is None:
                add("ERROR", "A-tables", f"{ws.title}/{tname}: header anchor empty")
            # merged cells are not allowed inside an Excel table
            for mr in ws.merged_cells.ranges:
                if mr.min_row >= int(m.group(2)) and mr.max_row <= int(m.group(4)):
                    add("ERROR", "A-tables", f"{ws.title}/{tname}: merged cell inside table {mr}")

    # ---------- B/C. references in every formula ----------
    defined = {}
    for name, dn in wb.defined_names.items():
        txt = getattr(dn, "attr_text", "") or ""
        defined[name] = txt
        if "#REF" in txt:
            add("ERROR", "A-names", f"defined name {name} -> {txt}")
            continue
        body = txt.lstrip("=").strip()
        # a name must resolve to a real sheet; a stale name is a silent #REF
        # waiting for the first cell that reads it
        for q, bare, _col, _row in RE_SHEETREF.findall(body):
            sname = norm_sheet(q) if q else bare
            if sname not in sheets:
                add("ERROR", "A-names", f"defined name {name} points at missing sheet {sname!r} ({txt})")
        if not body:
            add("ERROR", "A-names", f"defined name {name} has an empty target")

    unknown_struct = defaultdict(int)
    unknown_names = defaultdict(int)
    bad_sheet = set()
    hard_ranges = set()
    missing_cols = set()
    formula_cells = 0
    per_table_patterns = defaultdict(lambda: defaultdict(list))
    sheet_tables = defaultdict(list)
    for tname, meta in tables.items():
        sheet_tables[meta["sheet"]].append((tname, meta["r0"], meta["r1"]))
    all_formulas = []

    for ws in wb.worksheets:
        for c in ws._cells.values():
            v = c.value
            if not isinstance(v, str) or not v.startswith("="):
                continue
            formula_cells += 1
            f = v
            all_formulas.append((ws.title, c.coordinate, f))
            if "#REF!" in f or "#NAME?" in f:
                add("ERROR", "C-formula", f"{ws.title}!{c.coordinate}: error token in {f[:90]}")
            body = RE_STR.sub('""', f)

            # No atom may pin a fixed cross-sheet range: a range written as
            # 'SHEET'!$A$5:$A$34 ties the logic to one demo row count and
            # breaks silently when the table grows. Cross-sheet ranges must
            # be defined names. 99_INDEX is exempt: its COUNTA ranges are
            # navigation counters generated from the real sheet extent.
            for q, bare, c1, r1_, c2, r2_ in RE_SHEETRANGE.findall(body):
                sname = norm_sheet(q) if q else bare
                if sname != ws.title and ws.title != "99_INDEX":
                    hard_ranges.add(f"{ws.title}!{c.coordinate} -> {sname}!{c1}{r1_}:{c2}{r2_}")

            for q, bare, col, rnum in RE_SHEETREF.findall(body):
                sname = norm_sheet(q) if q else bare
                if sname not in sheets:
                    bad_sheet.add(f"{ws.title}!{c.coordinate} -> {sname}")
            for q, bare, inner in RE_STRUCT.findall(body):
                tname = q or bare
                if tname not in tables:
                    unknown_struct[tname] += 1
                    continue
                parts = re.findall(r"\[([^\]]*)\]", "[" + inner + "]")
                for p in parts:
                    colname = p.strip("[]").lstrip("@").strip()
                    if not colname or colname.startswith("#"):
                        continue
                    if colname not in tables[tname]["cols"]:
                        missing_cols.add(f"{ws.title}!{c.coordinate}: {tname}[{colname}]")
            for m in RE_BARE.finditer(body):
                bare = m.group(1)
                # a token immediately followed by "(" is a function call
                if body[m.end():m.end() + 12].lstrip().startswith("("):
                    continue
                if re.fullmatch(r"[A-Z]{1,3}\d+", bare):   # local cell address
                    continue
                if bare in KNOWN_FUNCS or bare in defined or bare in tables:
                    continue
                unknown_names[bare] += 1

            # column consistency inside tables
            for tname, r0, r1 in sheet_tables.get(ws.title, ()):
                if r0 < c.row <= r1:
                    # normalise the row part of local refs (B11 -> BR), so a
                    # correctly filled column collapses to one signature; only
                    # the row part is normalised, not bare numbers such as
                    # MID(G6,6,2), which would invent false outliers.
                    sig = re.sub(r"(?<=[A-Z])\$?\d+", "R", f)
                    per_table_patterns[tname][c.column_letter].append((c.row, sig))
                    break

    for s in bad_sheet:
        add("ERROR", "B-refs", f"formula points at a non-existent sheet: {s}")
    for h in sorted(hard_ranges):
        add("ERROR", "B-ranges",
            f"formula uses a hard-coded cross-sheet range instead of a defined name: {h}")
    for t, n in unknown_struct.items():
        add("ERROR", "B-refs", f"structured reference to unknown table {t!r} ({n}x)")
    for m in sorted(missing_cols):
        add("ERROR", "B-refs", f"structured reference to unknown column {m}")
    for n, cnt in sorted(unknown_names.items(), key=lambda kv: -kv[1]):
        add("WARN", "C-names", f"bare token {n} used {cnt}x and is not a defined name/table/function")

    outliers = 0
    for tname, cols in per_table_patterns.items():
        for col, items in cols.items():
            sigs = defaultdict(list)
            for r, s in items:
                sigs[s].append(r)
            # a PASS/FAIL column legitimately mixes comparison forms (equality for
            # counts, ABS threshold for money); that is not a fill defect.
            if items and all("PASS" in s and "FAIL" in s for _, s in items):
                continue
            if len(sigs) > 1:
                main = max(sigs.items(), key=lambda kv: len(kv[1]))
                if len(main[1]) * 2 < len(items):
                    continue   # heterogeneous by design (per-row text), not a fill defect
                for s, rows in sigs.items():
                    if s is not main[0] and len(rows) < 3:
                        outliers += 1
                        add("WARN", "C-fill",
                            f"{tname}[{col}] rows {rows} differ from the column's dominant formula")
    findings["INFO"].append({"area": "C-fill", "msg":
                             f"{formula_cells} formula cells, {outliers} column-consistency outliers"})

    # ---------- D. data validation ----------
    dv_count = 0
    for ws in wb.worksheets:
        dvs = getattr(ws.data_validations, "dataValidation", []) or []
        for dv in dvs:
            dv_count += 1
            sq = str(dv.sqref)
            if "#REF" in sq:
                add("ERROR", "D-dv", f"{ws.title}: validation range {sq}")
            for expr in (dv.formula1, dv.formula2):
                if not expr or not isinstance(expr, str):
                    continue
                # OOXML validation formulas carry no leading '='; Excel treats
                # one as a malformed rule and drops it during repair.
                if expr.startswith("="):
                    add("ERROR", "D-dv",
                        f"{ws.title}: validation formula starts with '=' ({expr[:40]!r})")
                e = expr.lstrip("=")
                for q, bare, col, rnum in RE_SHEETREF.findall(e):
                    if (norm_sheet(q) if q else bare) not in sheets:
                        add("ERROR", "D-dv", f"{ws.title}: validation list -> missing sheet {q or bare}")
                if dv.type == "list" and not e.startswith('"') and "!" not in e:
                    if e not in defined and e not in tables:
                        add("WARN", "D-dv", f"{ws.title}: validation list source {e!r} is not a name/table")
                if dv.type == "list" and e.startswith('"'):
                    items = [x.strip() for x in e.strip('"').split(",")]
                    if len(set(items)) != len(items):
                        add("ERROR", "D-dv", f"{ws.title}: duplicate list items {items}")
                    if len(e) > 255:
                        add("ERROR", "D-dv", f"{ws.title}: inline list is {len(e)} chars (> 255)")

    # ---------- E. conditional formatting ----------
    cf_count = 0
    for ws in wb.worksheets:
        for cf in ws.conditional_formatting:
            cf_count += 1
            rng = str(cf.sqref)
            if "#REF" in rng:
                add("ERROR", "E-cf", f"{ws.title}: conditional range {rng}")
            for rule in cf.rules:
                for f in getattr(rule, "formula", []) or []:
                    if isinstance(f, str) and ("#REF" in f or "#NAME?" in f):
                        add("ERROR", "E-cf", f"{ws.title}: rule formula {f}")

    # every data read below is bounded by the sheet's own table, never by max_row,
    # so legend/note rows cannot masquerade as records
    def bounds(sheet_title, table=None):
        """Data rows of the table being audited.

        Without a name it guesses the lowest table on the sheet. That guess is
        wrong the moment a sheet gains a second, lower table: the legal library
        was audited as if it were the decision index below it, and every bound
        citation suddenly pointed at an instrument that "did not exist". Callers
        that know the table must name it, and a missing name is an error, not a
        silent fallback to the whole sheet.
        """
        if table:
            meta = tables.get(table)
            if meta is None or meta["sheet"] != sheet_title:
                add("ERROR", "A-tables", f"audit expected table {table} on {sheet_title}")
                return 5, wb[sheet_title].max_row
            return meta["r0"] + 1, meta["r1"]
        best = None
        for name, meta in tables.items():
            if meta["sheet"] == sheet_title and (best is None or meta["r1"] > tables[best]["r1"]):
                best = name
        if best:
            return tables[best]["r0"] + 1, tables[best]["r1"]
        return 5, wb[sheet_title].max_row

    # ---------- F. parameters ----------
    ws = wb["04_PARAMS"]
    hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
    col = lambda k: hdr.get(k)
    c_code, c_val, c_from, c_to, c_ver = col("كود المعامل / Parameter"), col("القيمة / Value"), \
        col("ساري من / From"), col("ساري إلى / To"), col("الإصدار / Version")
    params = defaultdict(list)
    p_lo, p_hi = bounds("04_PARAMS")
    for r in range(p_lo, p_hi + 1):
        code = ws.cell(r, c_code).value
        if not code or str(code).startswith("="):
            continue
        params[str(code).strip()].append({
            "row": r, "val": ws.cell(r, c_val).value,
            "from": ws.cell(r, c_from).value, "to": ws.cell(r, c_to).value,
            "ver": ws.cell(r, c_ver).value, "unit": ws.cell(r, col("الوحدة / Unit")).value,
            "src": ws.cell(r, col("المصدر / Source URL")).value,
            "basis": ws.cell(r, col("السند القانوني / Legal basis")).value,
            "cite": ws.cell(r, col("الاستشهاد المرتبط / Bound citation")).value,
        })
        ar_name = ws.cell(r, col("العربية")).value if col("العربية") else None
        en_name = ws.cell(r, col("English")).value if col("English") else None
        for problem in pair_findings(ar_name, en_name):
            add("ERROR", "F-consistency",
                f"{str(code).strip()} v{ws.cell(r, c_ver).value}: {problem}")

    import datetime as dt
    for code, rows in params.items():
        rows.sort(key=lambda x: (x["from"] or dt.date.min))
        vers = [x["ver"] for x in rows]
        if vers != list(range(1, len(rows) + 1)):
            add("ERROR", "F-params", f"{code}: versions {vers} are not 1..{len(rows)}")
        for i, x in enumerate(rows):
            if not isinstance(x["from"], (dt.date, dt.datetime)):
                add("ERROR", "F-params", f"{code} v{x['ver']}: From is not a date ({x['from']!r})")
            if x["val"] is None or x["val"] == "":
                add("ERROR", "F-params", f"{code} v{x['ver']}: empty value")
            if not x["basis"]:
                add("ERROR", "F-params", f"{code} v{x['ver']}: no legal basis")
            if not x["src"]:
                add("WARN", "F-params", f"{code} v{x['ver']}: no source URL")
            if i:
                prev = rows[i - 1]
                if prev["to"] is None:
                    add("ERROR", "F-params", f"{code}: v{prev['ver']} has no end but v{x['ver']} starts later")
                elif isinstance(prev["to"], (dt.date, dt.datetime)) and isinstance(x["from"], (dt.date, dt.datetime)):
                    gap = (x["from"] - prev["to"]).days
                    if gap != 1:
                        add("ERROR", "F-params",
                            f"{code}: {gap - 1} day(s) uncovered between v{prev['ver']} and v{x['ver']}")
        last = rows[-1]["to"]
        if isinstance(last, dt.datetime):
            last = last.date()
        if isinstance(last, dt.date) and last < dt.date(2030, 1, 1):
            add("WARN", "F-params", f"{code}: newest version ends {last} — future lookup will be blank")

    # active-row uniqueness evaluated at AS_OF
    ctrl = wb["01_CONTROL"]
    as_of = None
    for r in range(1, 40):
        for c in range(1, 8):
            v = ctrl.cell(r, c).value
            if isinstance(v, str) and "AS_OF" in v.upper():
                nxt = ctrl.cell(r, c + 1).value or ctrl.cell(r, c + 2).value
                if isinstance(nxt, (dt.date, dt.datetime)):
                    as_of = nxt
    if as_of:
        for code, rows in params.items():
            live = [x for x in rows
                    if isinstance(x["from"], (dt.date, dt.datetime))
                    and x["from"] <= as_of
                    and (x["to"] is None or (isinstance(x["to"], (dt.date, dt.datetime)) and x["to"] >= as_of))]
            if len(live) != 1:
                add("ERROR", "F-params", f"{code}: {len(live)} rows valid on {as_of.date()} (expected exactly 1)")

    # ---------- G. legal library ----------
    wl = wb["18_LEGAL"]
    h = {wl.cell(4, c).value: c for c in range(1, wl.max_column + 1)}
    ids, seen = [], {}
    seen_pair = {}
    l_lo, l_hi = bounds("18_LEGAL", "tblLegal")
    for r in range(l_lo, l_hi + 1):
        lid = wl.cell(r, h["الكود / ID"]).value
        if not lid or str(lid).startswith("="):
            continue
        ids.append(lid)
        if lid in seen:
            add("ERROR", "G-legal", f"duplicate legal id {lid} (rows {seen[lid]} and {r})")
        seen[lid] = r
        for k in ("Topic AR", "Topic EN", "Summary AR", "Summary EN"):
            key = [x for x in h if x.endswith(k)]
            if key and not wl.cell(r, h[key[0]]).value:
                add("ERROR", "G-legal", f"{lid}: empty {k}")
        # English abstract quality: no placeholder, no over-long text.
        en_key = [x for x in h if x.endswith("Summary EN")]
        if en_key:
            en_val = str(wl.cell(r, h[en_key[0]]).value or "").strip()
            placeholders = {"", "—", "todo", "tbd", "n/a", "pending", "placeholder",
                           "to be done", "xxx"}
            if en_val.lower() in placeholders or "placeholder" in en_val.lower():
                add("ERROR", "G-legal", f"{lid}: placeholder English abstract")
            import re as _re
            if _re.match(r"^(L148R|L91|L91R)-", str(lid)):
                limit = 120
            else:
                limit = 1100
            if len(en_val) > limit and en_val != "Repealed.":
                add("ERROR", "G-legal", f"{lid}: English abstract too long ({len(en_val)} > {limit})")
        # Summary quality: shared with check_ar_en_consistency.py so both
        # commands apply one set of rules. Empty summaries are already
        # reported by G-legal above.
        ar_sum_key = [x for x in h if x and str(x).endswith("Summary AR")]
        en_sum_key = [x for x in h if x and str(x).endswith("Summary EN")]
        if ar_sum_key and en_sum_key:
            for problem in summary_findings(
                    wl.cell(r, h[ar_sum_key[0]]).value,
                    wl.cell(r, h[en_sum_key[0]]).value):
                if problem != "empty summary":
                    add("ERROR", "G-summary", f"{lid}: {problem}")
        ar_instr = wl.cell(r, h["التشريع عربي / Instrument AR"]).value
        en_instr = wl.cell(r, h["Instrument EN"]).value
        if isinstance(ar_instr, str) and re.search(r"[\u0600-\u06FF]", ar_instr):
            for problem in pair_findings(ar_instr, en_instr):
                add("ERROR", "G-consistency", f"{lid}: {problem}")
        stat = wl.cell(r, h["الحالة / Status"]).value
        if stat not in ("In force", "Repealed", "Amended", "Draft",
                        "Ratified by Egypt", "Not ratified", "Current", "Superseded"):
            add("WARN", "G-legal", f"{lid}: status {stat!r} outside enum")
        # A ratified ILO convention must carry the NORMLEX title and the real
        # ratification date. The short "ILO Convention C###" title and a 1 January
        # date are placeholders that must not reach release.
        if str(lid).startswith("ILO-") and stat in ("In force", "Ratified by Egypt"):
            en_instr = str(wl.cell(r, h["Instrument EN"]).value or "").strip()
            ar_instr = str(wl.cell(r, h["التشريع عربي / Instrument AR"]).value or "").strip()
            if (re.match(r"^ILO Convention C\d+$", en_instr)
                    or re.match(r"^اتفاقية منظمة العمل الدولية\s*\d+$", ar_instr)):
                add("ERROR", "G-ilo-placeholder",
                    f"{lid}: generic ILO title {en_instr!r}")
            frm = wl.cell(r, h["ساري من / From"]).value
            if isinstance(frm, dt.datetime):
                frm = frm.date()
            if isinstance(frm, dt.date) and (frm.month, frm.day) == (1, 1):
                add("ERROR", "G-ilo-placeholder",
                    f"{lid}: 1 January placeholder date {frm.isoformat()}")
        ver = wl.cell(r, h["حالة التحقق / Verification"]).value
        if not ver:
            add("ERROR", "G-legal", f"{lid}: no verification status")
        pair = (str(wl.cell(r, h["التشريع عربي / Instrument AR"]).value or "").strip(),
                str(wl.cell(r, h["المادة / Article"]).value or "").strip())
        if pair in seen_pair:
            add("ERROR", "G-legal",
                f"{lid}: duplicate instrument/article {pair} (rows {seen_pair[pair]} and {r})")
        else:
            seen_pair[pair] = r

    # ---------- G2. legal ID contiguity and article match ----------
    # Article-level IDs are <instrument>-<article>. When a law is added article
    # by article, one missing row leaves a gap; one mistyped suffix no longer
    # points at the article it describes. Rows that are not article-level (the
    # instrument summary row, conventions with no article number, standards)
    # have a non-numeric Article and are not part of this check.
    id_groups = defaultdict(list)
    for lid in ids:
        m = re.match(r"^(?P<prefix>.+)-(?P<num>\d+)$", str(lid))
        if m:
            id_groups[m.group("prefix")].append((str(lid), int(m.group("num"))))
    for prefix, rows in sorted(id_groups.items()):
        arts = []
        for lid, n in rows:
            art = str(wl.cell(seen[lid], h["المادة / Article"]).value or "").strip()
            arts.append((lid, n, art))
        matched = [(lid, n) for lid, n, art in arts if art.isdigit() and int(art) == n]
        if len(matched) < 2:
            continue
        nums = [n for _, n in matched]
        for lid, n, art in arts:
            if not (art.isdigit() and int(art) == n):
                add("ERROR", "G-id-contiguity",
                    f"{lid}: ID ends with {n} but Article is {art!r}")
        missing = [x for x in range(1, max(nums) + 1) if x not in set(nums)]
        if missing:
            spans, start, prev = [], missing[0], missing[0]
            for x in missing[1:]:
                if x == prev + 1:
                    prev = x
                else:
                    spans.append(f"{start}" if start == prev else f"{start}-{prev}")
                    start = prev = x
            spans.append(f"{start}" if start == prev else f"{start}-{prev}")
            add("ERROR", "G-id-contiguity",
                f"{prefix}: article IDs are not contiguous; missing {', '.join(spans)}")

    # ---------- G3. source-text hashes ----------
    # Each legal row has a frozen SHA-256 hash of its citation fields and
    # Arabic source text. A text edit changes the hash; the audit fails until
    # the edit is reviewed and the manifest is refreshed on purpose.
    try:
        import source_hash
    except Exception as exc:
        add("ERROR", "G-source-hash", f"source hash module unavailable: {exc}")
    else:
        stored = source_hash.load()
        if not stored:
            add("ERROR", "G-source-hash",
                "no stored source hashes; run python3 src/source_hash.py --update")
        else:
            for lid in ids:
                lid_s = str(lid)
                row = seen[lid]
                cur = source_hash.digest(
                    lid_s,
                    wl.cell(row, h["التشريع عربي / Instrument AR"]).value,
                    wl.cell(row, h["المادة / Article"]).value,
                    wl.cell(row, h["الملخص عربي / Summary AR"]).value,
                    wl.cell(row, h["المصدر / Source URL"]).value)
                want = stored.get(lid_s)
                if want is None:
                    add("ERROR", "G-source-hash",
                        f"{lid_s}: no stored source hash; run python3 src/source_hash.py --update")
                elif cur != want:
                    add("ERROR", "G-source-hash",
                        f"{lid_s}: source text changed (hash {cur[:12]} != stored {want[:12]})")
            stale = sorted(set(stored) - {str(x) for x in ids})
            if stale:
                add("ERROR", "G-source-hash",
                    f"hash manifest lists rows not in 18_LEGAL: {stale[:5]} ({len(stale)})")

    # ---------- L. every citation is bound to its instrument and article ----------
    # The old check pooled every article number in the library, so "م121" was
    # satisfied by the Labour Law and the Social Insurance Law alike. A parameter
    # row now carries the ids it relies on as INSTRUMENT:ARTICLE, and an instrument
    # owns the ids equal to its key or starting with "key-". Three things must
    # hold: the instrument exists, it really has that article, and the basis text
    # names it. The articles in the text and in the binding must also be the same
    # set, so neither side can drift without the audit noticing.
    art_of, title_of, number_of, summary_of = {}, {}, {}, {}
    _en_col = None
    for _k in h:
        if str(_k).endswith("Summary EN"):
            _en_col = h[_k]
            break
    for r in range(l_lo, l_hi + 1):
        lid = wl.cell(r, h["الكود / ID"]).value
        if not lid:
            continue
        lid = str(lid).strip()
        art = wl.cell(r, h["المادة / Article"]).value
        art_of[lid] = {p.strip() for p in re.split(r"[,،/و]", str(art or "")) if p.strip().isdigit()}
        ttl = _norm_ar(wl.cell(r, h["التشريع عربي / Instrument AR"]).value or "")
        title_of[lid] = ttl
        if _en_col:
            summary_of[lid] = str(wl.cell(r, _en_col).value or "").strip()
        m = re.search(r"\d+\s*/\s*\d{4}", ttl)
        if m:
            number_of[lid] = m.group(0).replace(" ", "")

    owned_cache = {}

    def owned(key):
        if key not in owned_cache:
            owned_cache[key] = [i for i in art_of if i == key or i.startswith(key + "-")]
        return owned_cache[key]

    inst_name = {}
    for i in art_of:
        name = re.sub(r"\s+", " ", re.split(r"\d|—|–", title_of.get(i, ""))[0]).strip(" -،,:")
        if len(name) > 6 and len(name.split()) >= 2:
            inst_name[i] = _norm_ar(name)

    named_cache = {}

    def named_in(basis, key):
        """Is the instrument identified in the basis, by number/year or by name?

        Both matches are whole-token, not substring: "14/2025" must not be found
        inside "114/2025", and "قانون العمل" must not be found inside a longer
        word or inside another instrument's name. The name path needs at least
        two words, so a one-word title ("قرار") cannot stand in for an instrument
        whose number is not in the basis.
        """
        cache_key = (basis, key)
        if cache_key in named_cache:
            return named_cache[cache_key]
        inst = owned(key)
        nb = _norm_ar(basis)
        ok = False
        for i in inst:
            num = number_of.get(i)
            if num and re.search(r"(?<![\d/])" + re.escape(num) + r"(?![\d/])", nb):
                ok = True
                break
        if not ok:
            for i in inst:
                name = inst_name.get(i)
                if name and re.search(r"(?<![\u0621-\u064A])" + re.escape(name) + r"(?![\u0621-\u064A])", nb):
                    ok = True
                    break
        named_cache[cache_key] = ok
        return ok

    def cited_articles(text):
        found = set()
        pats = (r"(?<![ء-ي])[وف]?\s?م\s?(\d+)", r"الماد[ةه]\s*(?:رقم\s*)?(\d+)")
        # "م121", "وم121", "فم121" and "المادة 121" — the waw/fa forms were
        # invisible to the old pattern, so those citations were never checked.
        for t in (text, _norm_ar(text)):
            for pat in pats:
                found |= set(re.findall(pat, t))
        # "م7" alone carries no number, and a bare "م" before a word is a
        # common abbreviation for "article" with the number in another sentence.
        # Only a mashed number counts; the word-only form never sets an article.
        return found

    c_cite = col("الاستشهاد المرتبط / Bound citation")
    for code, rows in params.items():
        for x in rows:
            basis = str(x["basis"] or "")
            text_arts = cited_articles(basis)
            raw = ws.cell(x["row"], c_cite).value if c_cite else None
            tokens = [t.strip() for t in str(raw or "").split(",") if t.strip()]
            where = f"{code} v{x['ver']}"
            if text_arts and not tokens:
                add("ERROR", "L-citation",
                    f"{where}: cites article(s) {sorted(text_arts, key=int)} but binds no instrument id")
            bound = set()
            for tok in tokens:
                key, _, art = tok.partition(":")
                inst = owned(key)
                if not inst:
                    add("ERROR", "L-citation", f"{where}: instrument {key!r} owns no id in 18_LEGAL")
                    continue
                if not named_in(basis, key):
                    add("ERROR", "L-citation",
                        f"{where}: bound instrument {key} is not named in the legal basis")
                if not art:
                    continue
                have = {a for i in inst for a in art_of[i]}
                if art not in have:
                    add("ERROR", "L-citation",
                        f"{where}: {key} has no article {art}; its ids carry {sorted(have, key=int)}")
                    continue
                bound.add(art)
            for n in sorted(text_arts - bound, key=int):
                add("ERROR", "L-citation", f"{where}: article {n} is in the basis but not bound")
            for n in sorted(bound - text_arts, key=int):
                add("ERROR", "L-citation", f"{where}: article {n} is bound but not in the basis")

    # ---------- L2. citation coverage: cited vs uncited articles ----------
    # The citations come from the workbook itself (04_PARAMS column P), not from
    # the registry that filled it, so removing a bound citation in the artifact
    # is visible here. Coverage summary per cited instrument is INFO; the
    # completeness check below is error-level.
    wb_cites = []
    cited_keys = set()
    cited_id_articles = {}       # legal row -> set of cited article numbers
    for code, rows in params.items():
        for x in rows:
            tokens = [t.strip() for t in str(x.get("cite") or "").split(",") if t.strip()]
            wb_cites.append((code, x.get("ver"), x, tokens))
            for tok in tokens:
                key, _, art = tok.partition(":")
                cited_keys.add(key)
                if art:
                    for lid in owned(key):
                        if art in art_of.get(lid, set()):
                            cited_id_articles.setdefault(lid, set()).add(art)
                else:
                    # instrument-level citation: the whole instrument is cited,
                    # so its own summary row is not an "uncited article".
                    if key in art_of:
                        cited_id_articles.setdefault(key, set())
    inst_articles = {}
    for lid in art_of:
        inst_articles.setdefault(lid.split("-")[0], []).append(lid)
    # coverage summary per cited instrument
    for key in sorted(inst_articles):
        if key not in cited_keys:
            continue
        ids_k = inst_articles[key]
        cited_n = sum(1 for i in ids_k if i in cited_id_articles)
        add("INFO", "L2-coverage", f"{key}: {cited_n}/{len(ids_k)} legal rows cited")
    inst_level = sorted(k for k in cited_keys
                        if k in inst_articles and not any(i in cited_id_articles for i in inst_articles[k]))
    if inst_level:
        add("INFO", "L2-coverage",
            "instrument-level only (no article): " + ", ".join(inst_level))

    # Citation completeness (error): for each parameter version, an uncited
    # article in an instrument that parameter cites must not contain a
    # distinctive value of that parameter (non-integer or >= 1000). Numbers are
    # read the way the source writes them: "20,000" is one number, not 20 and
    # 000, and Arabic-Indic digits are normalised first. When a row binds no
    # instrument at all, the instruments named in its legal basis are checked.
    c_ar = h.get("الملخص عربي / Summary AR")
    c_en = h.get("Summary EN")
    c_id = h.get("الكود / ID")
    if c_ar and c_en and c_id:
        num_re = re.compile(
            r"(?<![\d.,])(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?![\d,])")
        digit_map = str.maketrans("٠١٢٣٤٥٦٧٨٩٬", "0123456789,")
        art_nums = {}
        for r in range(l_lo, l_hi + 1):
            lid = wl.cell(r, c_id).value
            if not lid or str(lid).startswith("="):
                continue
            txt = " ".join(str(wl.cell(r, c).value or "") for c in (c_ar, c_en))
            art_nums[str(lid).strip()] = {
                float(m.group(1).replace(",", ""))
                for m in num_re.finditer(txt.translate(digit_map))}
        legal_keys = {lid.rsplit("-", 1)[0] for lid in art_of}
        for code, ver, x, tokens in wb_cites:
            val = x.get("val")
            if not isinstance(val, (int, float)) or isinstance(val, bool):
                continue
            val_f = float(val)
            if not (val_f != int(val_f) or val_f >= 1000):
                continue
            keys = {tok.partition(":")[0] for tok in tokens}
            if not keys:
                basis = str(x.get("basis") or "")
                keys = {k for k in legal_keys if named_in(basis, k)}
            # Articles bound for THIS parameter (definitional citations).
            bound = {tok.partition(":")[2] for tok in tokens if tok.partition(":")[2]}
            instrument_level_this = {tok.partition(":")[0] for tok in tokens
                                    if not tok.partition(":")[2]}
            for lid, nums in art_nums.items():
                if lid in cited_id_articles:
                    continue
                if not any(lid == k or lid.startswith(k + "-") for k in keys):
                    continue
                if val_f not in nums:
                    continue
                # Duplicate-value suppression: a distinctive value that also
                # appears in a DEFINITIONAL cited article of the same instrument
                # (bound to this parameter, or an instrument-level citation)
                # is already proof-cited; this mention is a duplicate. A cited
                # article that merely mentions the value (cited for another
                # parameter) does not justify hiding a real missing citation.
                inst = lid.rsplit("-", 1)[0]
                definitional_cited = {
                    lid2 for lid2 in cited_id_articles
                    if lid2.rsplit("-", 1)[0] == inst
                    and (bool(art_of.get(lid2, set()) & bound)
                         or lid2 in instrument_level_this)
                }
                dup = any(lid2 in definitional_cited and val_f in nums2
                          for lid2, nums2 in art_nums.items())
                if dup:
                    continue
                add("ERROR", "L2-citation-completeness",
                    f"{lid}: contains value {val} of {code} v{ver} but is not cited")

    # ---------- H. toggles ----------
    wt = wb["03_TOGGLES"]
    ht = {wt.cell(4, c).value: c for c in range(1, wt.max_column + 1)}
    tc, dep, cons, gate = (ht["كود المفتاح / Toggle code"], ht["الاعتمادية / Depends on"],
                           ht["أين يُقرأ / Consumed by"], ht["البوابة الفعلية / Effective gate"])
    toggle_rows = []
    t_lo, t_hi = bounds("03_TOGGLES")
    for r in range(t_lo, t_hi + 1):
        code = wt.cell(r, tc).value
        if not code or str(code).startswith("="):
            continue
        toggle_rows.append((r, code, wt.cell(r, dep).value, wt.cell(r, gate).value))
    tcodes = {c for _, c, _, _ in toggle_rows}
    # one code, one row: the effective gate is INDEX/MATCH, so a duplicate code
    # silently resolves to its first row and its dependency is never read.
    # MOD_LOANS shipped twice, the first copy without MOD_PAYROLL.
    seen_code = {}
    for r, code, _, _ in toggle_rows:
        if code in seen_code:
            add("ERROR", "H-toggles",
                f"{code}: duplicate toggle row (rows {seen_code[code]} and {r}); "
                "the gate would read the first copy only")
        else:
            seen_code[code] = r
    for r, code, depv, g in toggle_rows:
        if depv and depv not in tcodes:
            add("ERROR", "H-toggles", f"{code}: depends on unknown flag {depv!r}")
        if not isinstance(g, str) or not g.startswith("="):
            add("ERROR", "H-toggles", f"{code}: effective gate is not a formula")
            continue
        m = re.search(r"\$[A-Z]+\$(\d+):\$[A-Z]+\$(\d+)", g)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if b < toggle_rows[-1][0]:
                add("ERROR", "H-toggles",
                    f"gate range ends at row {b} but toggles run to {toggle_rows[-1][0]} — "
                    "a new flag would silently read 0")

    # dependency cycles
    graph = {c: (d if d else None) for _, c, d, _ in toggle_rows}
    for start in graph:
        seen_c, cur = set(), start
        while cur and cur in graph:
            if cur in seen_c:
                add("ERROR", "H-toggles", f"dependency cycle through {cur}")
                break
            seen_c.add(cur)
            cur = graph[cur]

    # consumers: every toggle code must appear in a formula outside 03_TOGGLES
    blob = [x for x in all_formulas if x[0] != "03_TOGGLES"]
    joined = "\n".join(f for _, _, f in blob)
    for _, code, _, _ in toggle_rows:
        if code not in joined:
            add("ERROR", "H-toggles", f"{code}: no formula outside 03_TOGGLES references it")

    # ---------- I. literals ----------
    lit = defaultdict(set)
    for s, coord, f in blob:
        body = RE_STR.sub('""', f)
        for num in RE_NUM.findall(body):
            v = float(num)
            if v in LITERAL_WHITELIST or v >= 10000:
                continue
            lit[s].add(num)
    findings["INFO"].append({"area": "I-literals", "msg":
                             "; ".join(f"{k}: {sorted(v)}" for k, v in sorted(lit.items()))})

    # ---------- J. language ----------
    for ws in wb.worksheets:
        t = ws.cell(1, 1).value
        if isinstance(t, str) and t.startswith("="):
            if "VIEW_MODE" not in t:
                add("WARN", "J-lang", f"{ws.title}: title does not branch on VIEW_MODE")
            if '"' in t:
                ar = re.search(r"[\u0600-\u06FF]", t)
                en = re.search(r"[A-Za-z]{4,}", RE_STR.sub("", t))
                if not ar:
                    add("ERROR", "J-lang", f"{ws.title}: title has no Arabic")
                if not en:
                    add("WARN", "J-lang", f"{ws.title}: title has no English")
        elif t:
            add("INFO", "J-lang", f"{ws.title}: static title")

    # ---------- K. QA verdicts must be derived, not typed ----------
    wq = wb["28_QA_AUDIT"]
    q_lo, q_hi = bounds("28_QA_AUDIT")
    qh = {wq.cell(4, c).value: c for c in range(1, wq.max_column + 1)}
    res_col = qh.get("النتيجة / Result")
    val_col = qh.get("القيمة / Value")
    if res_col:
        for r in range(q_lo, q_hi + 1):
            v = wq.cell(r, res_col).value
            check_id = wq.cell(r, 1).value
            if isinstance(v, str) and not v.startswith("="):
                add("ERROR", "K-qa",
                    f"{check_id}: result {v!r} is typed, so the check can never fail")
            if isinstance(v, str) and v.startswith("="):
                d = wq.cell(r, val_col).value if val_col else None
                if d in (None, ""):
                    add("ERROR", "K-qa", f"{check_id}: no measured value behind the verdict")

    # ---------- L. employee timeline continuity (SCD2) ----------
    # A versioned record is only trustworthy if the versions tile the timeline:
    # each employee's first version starts on the hire date, every next version
    # starts the day after the previous one closes, and exactly one version is
    # live on AS_OF. A gap is a day the person was employed with no contract; an
    # overlap is two contracts governing the same day.
    ew = wb["09_EMPLOYEES"]
    eh2 = {ew.cell(4, c).value: c for c in range(1, ew.max_column + 1)}
    c_eid, c_hire, c_stat = (eh2.get("كود الموظف / Emp ID"),
                             eh2.get("تاريخ التعيين / Hire date"),
                             eh2.get("الحالة / Status"))
    hire, stat = {}, {}
    if c_eid and c_hire and c_stat:
        lo_e, hi_e = bounds("09_EMPLOYEES")
        for r in range(lo_e, hi_e + 1):
            eid = ew.cell(r, c_eid).value
            if not eid or str(eid).startswith("="):
                continue
            hire[str(eid)] = ew.cell(r, c_hire).value
            stat[str(eid)] = str(ew.cell(r, c_stat).value or "")
    else:
        add("ERROR", "L-timeline", "09_EMPLOYEES: identity/hire/status columns not found")

    def _d(v):
        if isinstance(v, dt.datetime):
            return v.date()
        if isinstance(v, dt.date):
            return v
        return None

    as_of_d = _d(as_of) if as_of else None
    for sheet, keys in (
        ("10_CONTRACTS", ("كود العقد / Contract", "الموظف / Employee",
                          "ساري من / Valid from", "ساري إلى / Valid to")),
        ("11_ASSIGNMENTS", ("كود التكليف / Assignment", "الموظف / Employee",
                            "من / From", "إلى / To")),
    ):
        sw = wb[sheet]
        sh = {sw.cell(4, c).value: c for c in range(1, sw.max_column + 1)}
        ci, ce, cf, ct = (sh.get(k) for k in keys)
        if None in (ci, ce, cf, ct):
            add("ERROR", "L-timeline", f"{sheet}: timeline columns missing")
            continue
        by_emp = defaultdict(list)
        lo_s, hi_s = bounds(sheet)
        for r in range(lo_s, hi_s + 1):
            eid = sw.cell(r, ce).value
            if not eid or str(eid).startswith("="):
                continue
            by_emp[str(eid)].append((_d(sw.cell(r, cf).value), _d(sw.cell(r, ct).value),
                                     sw.cell(r, ci).value))
        for eid in hire:
            windows = by_emp.get(eid, [])
            if not windows:
                add("ERROR", "L-timeline", f"{eid}: no version on {sheet}")
                continue
            if any(w[0] is None or w[1] is None for w in windows):
                add("ERROR", "L-timeline", f"{eid}/{sheet}: a version has no parseable window")
                continue
            windows.sort()
            h = _d(hire[eid])
            if h and windows[0][0] != h:
                add("ERROR", "L-timeline",
                    f"{eid}/{sheet}: first version starts {windows[0][0]}, hire date is {h}")
            for prev, cur in zip(windows, windows[1:]):
                if cur[0] <= prev[1]:
                    add("ERROR", "L-timeline",
                        f"{eid}/{sheet}: {prev[2]} ends {prev[1]} but {cur[2]} starts {cur[0]} — overlap")
                elif (cur[0] - prev[1]).days != 1:
                    add("ERROR", "L-timeline",
                        f"{eid}/{sheet}: {(cur[0] - prev[1]).days - 1} uncovered day(s) "
                        f"between {prev[2]} and {cur[2]}")
            if as_of_d and h and h <= as_of_d:
                live = [w for w in windows if w[0] <= as_of_d <= w[1]]
                if len(live) != 1:
                    add("ERROR", "L-timeline",
                        f"{eid}/{sheet}: {len(live)} versions valid on {as_of_d} (expected 1)")
                if stat.get(eid, "").startswith("Active") and windows[-1][1] < as_of_d:
                    add("ERROR", "L-timeline",
                        f"{eid}/{sheet}: active employee's last version ends {windows[-1][1]}, "
                        f"before {as_of_d}")

    # ---------- K. engine guard: LAMBDA names ----------
    # The independent verification engine (`formulas` 1.3.4) cannot parse
    # LAMBDA(...) definitions. Stripping them for that engine is value-safe
    # only while no worksheet formula calls one; otherwise those formulas
    # would silently drop out of every external check. Guard it permanently.
    lam_names = lambda_guard.names(wb)
    lam_calls = lambda_guard.usage(wb, lam_names)
    if lam_calls:
        add("ERROR", "K-engine",
            "worksheet formulas call LAMBDA name(s), which the independent engine cannot "
            f"evaluate: {[f'{s}!{c}->{n}' for s, c, n in lam_calls][:5]}")
    else:
        findings["INFO"].append({"area": "K-engine",
                                 "msg": f"{len(lam_names)} LAMBDA name(s) defined "
                                        f"({', '.join(lam_names)}) and never called from a worksheet formula"})

    # ---------- M. character set: no foreign-script letters anywhere ----------
    foreign = []
    for ws in wb.worksheets:
        for c in ws._cells.values():
            if not isinstance(c.value, str):
                continue
            for ch in c.value:
                cp = ord(ch)
                if (unicodedata.category(ch).startswith("L")
                        and cp >= 128
                        and not (0x0600 <= cp <= 0x06FF or 0x0750 <= cp <= 0x077F
                                 or 0x08A0 <= cp <= 0x08FF or 0xFB50 <= cp <= 0xFDFF
                                 or 0xFE70 <= cp <= 0xFEFF)):
                    foreign.append((ws.title, c.coordinate, ch,
                                    unicodedata.name(ch, "?")))
                    break
    if foreign:
        add("ERROR", "M-charset", f"foreign-script letters: {foreign[:5]}")
    else:
        add("INFO", "M-charset", "0 foreign-script letters; only Arabic and Latin letters are used")

    # ---------- N. traceability: one linked row for every law and every standard ----------
    if "tblTraceability" not in tables:
        add("ERROR", "N-trace", "tblTraceability is missing")
    else:
        ws = wb["19_STANDARDS"]
        l0, l1 = bounds("18_LEGAL", "tblLegal")
        s0, s1 = bounds("19_STANDARDS", "tblStandards")
        t0, t1 = bounds("19_STANDARDS", "tblTraceability")
        n_law, n_std = l1 - l0 + 1, s1 - s0 + 1
        if t1 - t0 + 1 != n_law + n_std:
            add("ERROR", "N-trace", f"trace rows {t1 - t0 + 1} != laws {n_law} + standards {n_std}")
        for i in range(t1 - t0 + 1):
            vals = [ws.cell(t0 + i, c).value for c in range(1, 7)]
            if any(v is None or str(v).strip() == "" for v in vals):
                add("ERROR", "N-trace", f"blank traceability cell in row {t0 + i}")
            if i < n_law:
                lr = l0 + i
                if vals[1] != f"='18_LEGAL'!A{lr}" or vals[5] != f'="18_LEGAL!A{lr}:Q{lr}"':
                    add("ERROR", "N-trace", f"law row {lr} is not linked correctly in trace row {t0 + i}")
            else:
                sr = s0 + i - n_law
                if vals[1] != f"='19_STANDARDS'!A{sr}":
                    add("ERROR", "N-trace", f"standard row {sr} is not linked correctly in trace row {t0 + i}")
        add("INFO", "N-trace", f"{n_law} laws + {n_std} standards = {n_law + n_std} linked evidence rows")
        # N2. out/TRACEABILITY_MATRIX.csv must match the legal rows in this
        # workbook. The build regenerates it; this check proves it is not stale.
        import csv
        csv_path = os.path.join(os.path.dirname(PATH) or ".", "TRACEABILITY_MATRIX.csv")
        if not os.path.exists(csv_path):
            add("ERROR", "N2-trace-csv", f"missing {csv_path}; the build regenerates it")
        else:
            with open(csv_path, newline="", encoding="utf-8") as fh:
                rows = list(csv.reader(fh))
            want_hdr = ["article_id", "instrument", "article", "domain",
                        "drives_formulas", "applicability_formula", "english_summary"]
            if not rows or rows[0] != want_hdr:
                add("ERROR", "N2-trace-csv",
                    f"header {rows[0] if rows else None!r} != {want_hdr}")
            body = rows[1:]
            if len(body) != n_law:
                add("ERROR", "N2-trace-csv",
                    f"{len(body)} csv rows != {n_law} legal rows")
            lh = {wl.cell(4, c).value: c for c in range(1, wl.max_column + 1)}
            en_sum_col = next(c for k, c in lh.items()
                              if k and str(k).endswith("Summary EN"))
            drift = []
            for i, lr in enumerate(range(l0, l1 + 1)):
                if i >= len(body):
                    break
                crow = body[i]
                lid = str(wl.cell(lr, lh["الكود / ID"]).value or "")
                expect = [lid,
                          str(wl.cell(lr, lh["التشريع عربي / Instrument AR"]).value or ""),
                          f"Article {wl.cell(lr, lh['المادة / Article']).value}",
                          str(wl.cell(lr, lh["الوحدة / Module"]).value or ""),
                          None,
                          f"18_LEGAL!D{2117 + i}",
                          str(wl.cell(lr, en_sum_col).value or "")]
                for j in (0, 1, 2, 3, 5, 6):
                    if crow[j] != expect[j]:
                        drift.append(f"{lid} col {j + 1}: {crow[j]!r} != {expect[j]!r}")
                        break
            if drift:
                add("ERROR", "N2-trace-csv", f"{len(drift)} row(s) differ: {drift[:3]}")
            elif len(body) == n_law:
                add("INFO", "N2-trace-csv", f"{len(body)} rows match 18_LEGAL")

    # ---------- P. atom dependency network on 99_INDEX ----------
    # The map claims, for every defined name and table column, how many formula
    # cells read it and in which sheets. Re-derive both sides from the file.
    names_all = {n for n in defined if not n.startswith("_xlnm")}
    idx = wb["99_INDEX"] if "99_INDEX" in sheets else None
    if idx is None:
        add("ERROR", "P-atommap", "99_INDEX is missing")
    else:
        hrow = None
        for rr in range(1, idx.max_row + 1):
            if (idx.cell(rr, 1).value and str(idx.cell(rr, 1).value).startswith("النوع / Kind")
                    and str(idx.cell(rr, 2).value or "").startswith("الذرة / Atom")):
                hrow = rr
                break
        if hrow is None:
            add("ERROR", "P-atommap", "atom map header row not found on 99_INDEX")
        else:
            hdr_missing = [c for c in range(1, 11) if idx.cell(hrow, c).comment is None]
            if hdr_missing:
                add("ERROR", "P-atommap", f"atom map header columns without note: {hdr_missing}")

            def _hdr(v):
                if isinstance(v, str) and v.startswith("="):
                    lits = re.findall(r'"([^"]*)"', v)
                    return next((x for x in lits if " | " in x), lits[0] if lits else "")
                return str(v or "")

            col_header, col_sheet, col_bounds = {}, {}, {}
            for ws_t in wb.worksheets:
                for tn, t in ws_t.tables.items():
                    rng = t.ref if hasattr(t, "ref") else str(t)
                    m = re.match(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$", rng.replace(" ", ""))
                    if not m:
                        continue
                    c0 = openpyxl.utils.column_index_from_string(m.group(1))
                    c1 = openpyxl.utils.column_index_from_string(m.group(3))
                    r0, r1 = int(m.group(2)), int(m.group(4))
                    for ci in range(c0, c1 + 1):
                        col_header[(tn, ci)] = _hdr(ws_t.cell(r0, ci).value)
                        col_sheet[(tn, ci)] = ws_t.title
                        col_bounds[(tn, ci)] = (r0, r1)
            exp_col_keys = set(col_header)
            # re-derive readers from formulas (directory rows are skipped)
            by_name = defaultdict(set)
            by_col = defaultdict(set)
            folder = re.compile(r"^=(ROWS|COUNTA)\(([^()]+)\)$")
            ident = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")
            cols_by_t = defaultdict(list)
            for (tn, ci), h in col_header.items():
                if h:
                    cols_by_t[tn].append((ci, h))
            for w in wb.worksheets:
                if w.title == "99_INDEX":
                    continue
                for c in w._cells.values():
                    v = c.value
                    if not isinstance(v, str) or not v.startswith("="):
                        continue
                    fm = folder.match(v.strip())
                    if fm and fm.group(2).strip() in names_all:
                        continue
                    cell = (w.title, c.coordinate)
                    tokens = set(ident.findall(v))
                    for tok in tokens:
                        if tok in names_all:
                            by_name[tok].add(cell)
                    for tn in tokens:
                        cols = cols_by_t.get(tn)
                        if not cols or tn + "[" not in v:
                            continue
                        for ci, h in cols:
                            if h in v:
                                by_col[(tn, ci)].add(cell)
            # names that point at a table column (structured or absolute range)
            pointing = defaultdict(set)
            absre = re.compile(
                r"^(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$")
            for n in names_all:
                txt = defined.get(n, "").strip()
                m = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\[", txt)
                if m:
                    tn = m.group(1)
                    for (ttn, ci) in col_header:
                        if ttn == tn:
                            pointing[(ttn, ci)].add(n)
                    continue
                m = absre.match(txt)
                if not m:
                    continue
                sh = (m.group(1) or "").replace("''", "'") or m.group(2)
                a0 = openpyxl.utils.column_index_from_string(m.group(3))
                r0_ = int(m.group(4))
                a1 = openpyxl.utils.column_index_from_string(m.group(5)) if m.group(5) else a0
                r1_ = int(m.group(6)) if m.group(6) else r0_
                if a1 < a0:
                    a0, a1 = a1, a0
                for (tn, ci), (tr0, tr1) in col_bounds.items():
                    if col_sheet[(tn, ci)] == sh and r0_ >= tr0 and r1_ <= tr1 and a0 <= ci <= a1:
                        pointing[(tn, ci)].add(n)

            rows_map = []
            rr = hrow + 1
            while rr <= idx.max_row and str(idx.cell(rr, 1).value or "").startswith(
                    ("DEFINED NAME", "TABLE COLUMN")):
                rows_map.append([idx.cell(rr, c).value for c in range(1, 11)])
                rr += 1
            seen_names, seen_cols, bad = [], [], []
            for rowv in rows_map:
                kind, atom, sheet, tn, col, _defn, cnt, shs, status, thru = rowv
                if str(kind).startswith("DEFINED NAME"):
                    name = str(atom)
                    seen_names.append(name)
                    cells = by_name.get(name, set())
                    exp_sh = ", ".join(sorted({s for s, _ in cells})) or "—"
                    if cnt != len(cells) or str(shs) != exp_sh:
                        bad.append(f"{name}: map {cnt}/{shs} vs formulas {len(cells)}/{exp_sh}")
                    if cells and status != "READ / يُقرأ":
                        bad.append(f"{name}: status {status!r} but read")
                    if not cells and status == "READ / يُقرأ":
                        bad.append(f"{name}: status READ but no formula reads it")
                elif str(kind).startswith("TABLE COLUMN"):
                    key = (tn, col) if (tn, col) in col_header else None
                    if key is None:
                        key = next(((ttn, ci) for (ttn, ci), h in col_header.items()
                                    if ttn == tn and h == _hdr(col)), None)
                    if key is None:
                        bad.append(f"unknown table column row {tn}/{col}")
                        continue
                    seen_cols.append(key)
                    cells = set(by_col.get(key, set()))
                    for n in pointing.get(key, set()):
                        cells |= by_name.get(n, set())
                    exp_sh = ", ".join(sorted({s for s, _ in cells})) or "—"
                    if cnt != len(cells) or str(shs) != exp_sh:
                        bad.append(f"{tn}[{col}]: map {cnt}/{shs} vs formulas {len(cells)}/{exp_sh}")
                    if (status == "READ / يُقرأ") != bool(cells):
                        bad.append(f"{tn}[{col}]: status {status!r} vs readers {len(cells)}")
                    exp_thru = ", ".join(sorted(pointing.get(key, set()))) or "—"
                    if str(thru) != exp_thru:
                        bad.append(f"{tn}[{col}]: pointing names mismatch")
                else:
                    bad.append(f"unknown kind {kind!r}")
            dup_n = sorted(n for n in set(seen_names) if seen_names.count(n) > 1)
            dup_c = [k for k in set(seen_cols) if seen_cols.count(k) > 1]
            miss_n = sorted(names_all - set(seen_names))
            extra_n = sorted(set(seen_names) - names_all)
            miss_c = sorted(exp_col_keys - set(seen_cols))
            if dup_n or dup_c or miss_n or extra_n or miss_c or bad:
                add("ERROR", "P-atommap",
                    f"names miss={miss_n[:5]} extra={extra_n[:5]} dup={dup_n[:5]}; "
                    f"cols miss={miss_c[:5]} dup={dup_c[:3]}; bad={bad[:4]}")
            else:
                add("INFO", "P-atommap",
                    f"{len(seen_names)} defined names + {len(seen_cols)} table columns mapped with reader counts and sheets")

    # ---------- Q. company policy layer ----------
    # The policy table must point at a real policy document and a real dated
    # parameter, use a known direction, and every parameter it overrides must
    # be the one 01_CONTROL actually resolves through PolicyParam_Effective.
    if "tblPolicyParams" not in tables or "tblPolicies" not in tables:
        add("ERROR", "Q-policy", "tblPolicyParams or tblPolicies is missing")
    else:
        pw = wb[tables["tblPolicyParams"]["sheet"]]
        p0, p1 = tables["tblPolicyParams"]["r0"] + 1, tables["tblPolicyParams"]["r1"]
        pol_ws = wb[tables["tblPolicies"]["sheet"]]
        pol_codes = {str(pol_ws.cell(r, 1).value) for r in
                     range(tables["tblPolicies"]["r0"] + 1, tables["tblPolicies"]["r1"] + 1)}
        param_codes = set(params)
        qbad = []
        codes_used = set()
        for r in range(p0, p1 + 1):
            pcode = str(pw.cell(r, 1).value or "")
            code = str(pw.cell(r, 2).value or "")
            val = pw.cell(r, 3).value
            direction = str(pw.cell(r, 4).value or "")
            d0, d1 = pw.cell(r, 5).value, pw.cell(r, 6).value
            if pcode not in pol_codes:
                qbad.append(f"row {r}: policy {pcode!r} not in tblPolicies")
            if code not in param_codes:
                qbad.append(f"row {r}: parameter {code!r} not in 04_PARAMS")
            if direction not in ("MAX", "MIN"):
                qbad.append(f"row {r}: direction {direction!r}")
            if not isinstance(val, (int, float)) or val <= 0:
                qbad.append(f"row {r}: value {val!r}")
            if d0 is None or d1 is None or d0 > d1:
                qbad.append(f"row {r}: date window {d0}..{d1}")
            codes_used.add(code)
        # which P_ names on 01_CONTROL are wrapped by the policy layer
        wrapped = set()
        ctrl = wb["01_CONTROL"] if "01_CONTROL" in sheets else None
        if ctrl is not None:
            for nm in defined:
                if not nm.startswith("P_"):
                    continue
                body = defined[nm].lstrip("=")
                m = re.match(r"^'01_CONTROL'!\$?([A-Z]+)\$?(\d+)$", body)
                if not m:
                    continue
                v = ctrl[f"{m.group(1)}{m.group(2)}"].value
                if isinstance(v, str) and "PolicyParam_Effective" in v:
                    wrapped.add(nm[2:])
        if codes_used != wrapped:
            qbad.append(f"params in table but not wrapped: {sorted(codes_used - wrapped)}; "
                        f"wrapped but not in table: {sorted(wrapped - codes_used)}")
        if qbad:
            add("ERROR", "Q-policy", "; ".join(qbad[:6]))
        else:
            add("INFO", "Q-policy",
                f"{p1 - p0 + 1} policy parameter rows over {len(codes_used)} parameter(s); "
                f"01_CONTROL wraps exactly these {len(wrapped)}: {', '.join(sorted(wrapped))}")

    # ---------- report ----------
    ok = not findings["ERROR"]
    print(f"workbook : {PATH}")
    print(f"sheets   : {len(sheets)}   tables: {len(tables)}   defined names: {len(defined)}")
    print(f"formulas : {formula_cells}   validations: {dv_count}   cond-formats: {cf_count}")
    print(f"params   : {len(params)} codes / {sum(len(v) for v in params.values())} dated rows")
    print(f"legal    : {len(ids)} instruments   toggles: {len(toggle_rows)}")
    print(f"ERRORS   : {len(findings['ERROR'])}   WARNINGS: {len(findings['WARN'])}")
    for sev in ("ERROR", "WARN"):
        for f in findings[sev][:200]:
            print(f"  [{sev}] {f['area']}: {f['msg']}")
    for f in findings["INFO"]:
        print(f"  [INFO] {f['area']}: {f['msg'][:3000]}")
    json.dump(findings, open(REPORT, "w"), ensure_ascii=False, indent=1)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
