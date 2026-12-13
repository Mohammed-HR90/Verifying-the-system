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
  F  parameters     : per code: versions 1..n, no overlap, no gap, one active row
  G  legal library  : unique ids, AR+EN present, module/status/verification enums
  H  toggles        : every flag consumed, dependencies exist, no cycles,
                      effective-gate ranges cover every toggle row
  I  literals       : numeric literals in formulas outside the whitelist
  J  language       : every sheet title carries both AR and EN, labels complete
"""
import json
import os
import re
import sys
from collections import defaultdict

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lambda_guard  # noqa: E402

PATH = sys.argv[1] if len(sys.argv) > 1 else "out/EG_HRIS_v2026.1.xlsx"
REPORT = sys.argv[2] if len(sys.argv) > 2 else "out/audit_atomic_report.json"

RE_SHEETREF = re.compile(
    r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u0600-\u06FF.]+))!\$?([A-Z]{1,3})\$?(\d+)")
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
    for ws in wb.worksheets:
        for tname, t in ws.tables.items():
            # openpyxl exposes either a Table object or its ref string depending on version
            rng = t.ref if hasattr(t, "ref") else str(t)
            m = re.match(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)", rng.replace(" ", ""))
            if not m:
                add("ERROR", "A-tables", f"{ws.title}/{tname}: unparsable ref {rng!r}")
                continue
            hdr = ws[f"{m.group(1)}{m.group(2)}"]
            cols = [c.value for c in ws[f"{m.group(1)}{m.group(2)}:{m.group(3)}{m.group(2)}"][0]]
            cols = [str(c).strip() if c is not None else "" for c in cols]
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
    missing_cols = set()
    formula_cells = 0
    per_table_patterns = defaultdict(lambda: defaultdict(list))

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or not v.startswith("="):
                    continue
                formula_cells += 1
                f = v
                if "#REF!" in f or "#NAME?" in f:
                    add("ERROR", "C-formula", f"{ws.title}!{c.coordinate}: error token in {f[:90]}")
                body = RE_STR.sub('""', f)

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
                for tname, meta in tables.items():
                    if meta["sheet"] == ws.title and meta["r0"] < c.row <= meta["r1"]:
                        # normalise both the row part of local refs (B11 -> BR)
                        # and bare numbers equal to the row, so a correctly
                        # filled column collapses to one signature
                        # only the row part of local references is normalised.
                        # Replacing bare numbers equal to the row would also eat
                        # constants such as MID(G6,6,2) and invent false outliers.
                        sig = re.sub(r"(?<=[A-Z])\$?\d+", "R", f)
                        per_table_patterns[tname][c.column_letter].append((c.row, sig))
                        break

    for s in bad_sheet:
        add("ERROR", "B-refs", f"formula points at a non-existent sheet: {s}")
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
        })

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
        stat = wl.cell(r, h["الحالة / Status"]).value
        if stat not in ("In force", "Repealed", "Amended", "Draft",
                        "Ratified by Egypt", "Current", "Superseded"):
            add("WARN", "G-legal", f"{lid}: status {stat!r} outside enum")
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

    # ---------- L. every citation is bound to its instrument and article ----------
    # The old check pooled every article number in the library, so "م121" was
    # satisfied by the Labour Law and the Social Insurance Law alike. A parameter
    # row now carries the ids it relies on as INSTRUMENT:ARTICLE, and an instrument
    # owns the ids equal to its key or starting with "key-". Three things must
    # hold: the instrument exists, it really has that article, and the basis text
    # names it. The articles in the text and in the binding must also be the same
    # set, so neither side can drift without the audit noticing.
    art_of, title_of, number_of = {}, {}, {}
    for r in range(l_lo, l_hi + 1):
        lid = wl.cell(r, h["الكود / ID"]).value
        if not lid:
            continue
        lid = str(lid).strip()
        art = wl.cell(r, h["المادة / Article"]).value
        art_of[lid] = {p.strip() for p in re.split(r"[,،/و]", str(art or "")) if p.strip().isdigit()}
        ttl = str(wl.cell(r, h["التشريع عربي / Instrument AR"]).value or "")
        title_of[lid] = ttl
        m = re.search(r"\d+\s*/\s*\d{4}", ttl)
        if m:
            number_of[lid] = m.group(0).replace(" ", "")

    def owned(key):
        return [i for i in art_of if i == key or i.startswith(key + "-")]

    def named_in(basis, key):
        """Is the instrument identified in the basis, by number/year or by name?

        Both matches are whole-token, not substring: "14/2025" must not be found
        inside "114/2025", and "قانون العمل" must not be found inside a longer
        word or inside another instrument's name. The name path needs at least
        two words, so a one-word title ("قرار") cannot stand in for an instrument
        whose number is not in the basis.
        """
        inst = owned(key)
        if not inst:
            return False
        for i in inst:
            num = number_of.get(i)
            if num and re.search(r"(?<![\d/])" + re.escape(num) + r"(?![\d/])", basis):
                return True
        for i in inst:
            name = re.sub(r"\s+", " ", re.split(r"\d|—|–", title_of.get(i, ""))[0]).strip(" -،,:")
            if len(name) > 6 and len(name.split()) >= 2:
                if re.search(r"(?<![\u0621-\u064A])" + re.escape(name) + r"(?![\u0621-\u064A])", basis):
                    return True
        return False

    def cited_articles(text):
        found = set()
        # "م121", "وم121", "فم121" and "المادة 121" — the waw/fa forms were
        # invisible to the old pattern, so those citations were never checked.
        for pat in (r"(?<![\u0621-\u064A])[وف]?\s?م\s?(\d+)", r"المادة\s*(?:رقم\s*)?(\d+)"):
            found |= set(re.findall(pat, text))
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
    blob = []
    for ws in wb.worksheets:
        if ws.title == "03_TOGGLES":
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    blob.append((ws.title, c.coordinate, c.value))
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
