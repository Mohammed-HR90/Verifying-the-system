"""Presentation / consistency auditor — reads ONLY the saved workbook.

The other auditors measure numbers (verify*), structure (audit_atomic) and
behaviour (scenarios, gates). None of them looks at how the file *looks* and
whether every visual/structural element is complete and consistent. This
module closes that layer and fails on real defects, not on opinion.

Run: python3 src/audit_visual.py [--json out/visual_report.json]
Exit code 0 only when no ERROR finding remains.
"""
import json
import re
import sys
from collections import Counter, defaultdict

from openpyxl import load_workbook

BASE = "out/EG_HRIS_v2026.1.xlsx"

# Design tokens declared in xlsxkit / sheets_* — any other fill is drift.
ALLOWED_FILLS = {
    "1F3864", "2F5597", "D9E2F3", "EEF3FA", "C6EFCE", "FFEB9C", "FFC7CE",
    "F2F2F2", "FFFFFF", "FFE699", "FFF2CC", "DDEBF7", "E2EFDA", "FCE4D6",
    "F8CBAD", "BDD7EE", "D6DCE4", "FFF7E6", "E7E6E6", "D0CECE", "EDEDED",
}
ALLOWED_FONTS = {"Calibri", "Arial", "Segoe UI", "Tahoma"}
PLACEHOLDER_RE = re.compile(
    r"\b(TODO|TBD|FIXME|XXX+|lorem|placeholder|to be defined|to be confirmed)\b"
    r"|قيد الإعداد|لم يكتمل|يُستكمل لاحقاً|نص مؤقت|بيانات وهمية هنا",
    re.IGNORECASE,
)

findings = []  # (sev, code, msg)


def add(sev, code, msg):
    findings.append((sev, code, msg))


def s(v):
    return v if isinstance(v, str) else ""


def main():
    out_path = "out/visual_report.json"
    if "--json" in sys.argv:
        out_path = sys.argv[sys.argv.index("--json") + 1]

    wb = load_workbook(BASE, data_only=False)
    ws_values = load_workbook(BASE, data_only=True)

    sheet_titles = {}
    fill_use = Counter()
    font_use = Counter()
    thin_examples = []

    # ---------------- per-sheet pass ----------------
    for ws in wb.worksheets:
        maxr, maxc = ws.max_row, ws.max_column
        # CellRange.cells yields (row, col) tuples, not coordinates; the span
        # width is what a merged title really has, so measure against that.
        merged, span = set(), {}
        for rng in ws.merged_cells.ranges:
            for cell in rng.cells:
                merged.add(cell)
            span[(rng.min_row, rng.min_col)] = sum(
                (ws.column_dimensions[chr(64 + col)].width or 8.43)
                for col in range(rng.min_col, rng.max_col + 1)
                if col <= 26)
        nonempty = 0
        ghost = 0
        last_content_row = 0
        wrapped_thin = 0
        for row in ws.iter_rows(min_row=1, max_row=maxr, max_col=maxc):
            for c in row:
                has_val = c.value not in (None, "")
                if has_val:
                    nonempty += 1
                    last_content_row = max(last_content_row, c.row)
                fill = c.fill
                if fill is not None and fill.fill_type == "solid":
                    rgb = (fill.start_color.rgb or "")[-6:].upper()
                    fill_use[rgb] += 1
                    if rgb and rgb not in ALLOWED_FILLS:
                        add("WARN", "V-PALETTE", f"{ws.title}!{c.coordinate} fill {rgb}")
                if c.font is not None and c.font.name:
                    font_use[c.font.name] += 1
                    if c.font.name not in ALLOWED_FONTS:
                        add("WARN", "V-FONT", f"{ws.title}!{c.coordinate} font {c.font.name}")
                text = c.value
                if isinstance(text, str) and text.startswith("="):
                    lits = re.findall(r'"([^"]*)"', text)
                    if not lits:
                        text = None
                    else:
                        ranked = sorted(lits, key=len, reverse=True)
                        text = ranked[0] if "CHAR(10)" not in text else "\n".join(ranked[:2])
                if (c.alignment is not None and c.alignment.wrap_text
                        and isinstance(text, str) and text.strip()):
                    width = span.get((c.row, c.column)) or \
                        (ws.column_dimensions[c.column_letter].width or 8.43)
                    size = (c.font.sz if c.font and c.font.sz else 11)
                    ar = any("\u0600" <= ch <= "\u06ff" for ch in text)
                    # Same calibrated model as build.fit_wrapped_rows: the
                    # 0.80 Arabic density passed cells that the PDF sliced.
                    cap = max(8, int(width * (0.58 if ar else 1.05) * 11 / size))
                    est = max(1, -(-len(text) // cap))
                    h = ws.row_dimensions[c.row].height
                    need = est * size * 1.45
                    if h is None and est > 1:
                        wrapped_thin += 1
                        thin_examples.append((ws.title, c.coordinate, len(text), width, None))
                    elif h is not None and h + 0.5 < need:
                        wrapped_thin += 1
                        thin_examples.append((ws.title, c.coordinate, len(text), width, h))
        if nonempty < 5:
            add("ERROR", "V-EMPTY-SHEET", f"{ws.title}: only {nonempty} non-empty cells")
        if wrapped_thin:
            add("ERROR", "V-ROWHEIGHT",
                f"{ws.title}: {wrapped_thin} wrapped cell(s) whose row height cannot show the text")

        # ghost formatting: styled but empty cells well below the content
        if last_content_row:
            for row in ws.iter_rows(min_row=last_content_row + 3, max_row=maxr, max_col=maxc):
                for c in row:
                    styled = (c.fill is not None and c.fill.fill_type == "solid")
                    if styled and c.value in (None, ""):
                        ghost += 1
        if ghost:
            add("ERROR", "V-GHOST", f"{ws.title}: {ghost} styled empty cell(s) below the last content row")

        # title: first three rows must carry real text, both scripts somewhere
        head = [s(c.value) for r in range(1, min(4, maxr + 1))
                for c in ws[r]]
        head = [t for t in head if t.strip()]
        if not head:
            add("ERROR", "V-TITLE", f"{ws.title}: no title text in rows 1-3")
        else:
            joined = " ".join(head)
            ar = bool(re.search(r"[\u0600-\u06FF]", joined))
            en = bool(re.search(r"[A-Za-z]", joined))
            if not ar or not en:
                add("WARN", "V-BILINGUAL",
                    f"{ws.title}: header block lacks {'Arabic' if not ar else 'Latin'} text")
            sheet_titles[ws.title] = head[0][:80]

        # data validations + conditional formats must point at real cells
        for dv in ws.data_validations.dataValidation:
            rng = str(dv.sqref)
            if not rng or rng in ("None", ""):
                add("ERROR", "V-DV-RANGE", f"{ws.title}: data validation with no range")
            src = s(getattr(dv, "formula1", "") or "")
            if dv.type == "list" and src and not re.match(r"^=?[^!]+![$A-Z0-9:$]+$|^=?[A-Za-z_][A-Za-z0-9_.]*$|^\"", src):
                add("WARN", "V-DV-SRC", f"{ws.title}: data validation source {src[:40]!r}")
        for rng, rules in ws.conditional_formatting._cf_rules.items():
            if not str(rng.sqref):
                add("ERROR", "V-CF-RANGE", f"{ws.title}: conditional format with no range")

        # freeze panes on any sheet that owns a long table
        long_tables = []
        for name, tbl in ws.tables.items():
            ref = tbl.ref if hasattr(tbl, "ref") else str(tbl)
            try:
                long_tables.append(ws[ref.replace("$", "")].max_row > 20)
            except Exception:
                pass
        if any(long_tables) and ws.freeze_panes is None:
            add("WARN", "V-FREEZE", f"{ws.title}: long table(s) present but no freeze pane")

    # ---------------- formula syntax: parentheses and quotes ----------------
    # A missing bracket does not stop the build; it stops every engine that
    # recalculates the file (the last one surfaced only inside `formulas`).
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.data_type != "f" or not isinstance(c.value, str):
                    continue
                f, depth, inq, bad = c.value, 0, False, False
                for i, ch in enumerate(f):
                    if ch == '"':
                        if inq and i + 1 < len(f) and f[i + 1] == '"':
                            continue
                        inq = not inq
                    elif not inq:
                        if ch == "(":
                            depth += 1
                        elif ch == ")":
                            depth -= 1
                            if depth < 0:
                                bad = True
                if bad or depth != 0 or inq:
                    add("ERROR", "V-SYNTAX",
                        f"{ws.title}!{c.coordinate}: unbalanced formula {f[:60]!r}")

    # ---------------- placeholder text ----------------

    # 30_CHANGELOG is a history of defects; it quotes their names on purpose, so a
    # word like "placeholder" there is documentation, not an unfinished cell
    for ws in ws_values.worksheets:
        if ws.title == "30_CHANGELOG":
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    m = PLACEHOLDER_RE.search(c.value)
                    if m:
                        add("ERROR", "V-PLACEHOLDER",
                            f"{ws.title}!{c.coordinate}: {m.group(0)!r} in {c.value[:60]!r}")

    # ---------------- tables ----------------
    table_names = Counter()
    for ws in ws_values.worksheets:
        for name, tbl in ws.tables.items():
            table_names[name] += 1
            wsf = wb[ws.title]
            ref = tbl.ref if hasattr(tbl, "ref") else str(tbl)
            rng = ws[ref.replace("$", "")]
            rows = list(rng)
            if len(rows) < 2:
                add("ERROR", "V-TABLE-EMPTY", f"{name} ({ws.title}): header only, no data row")
                continue
            headers = [s(c.value).strip() for c in rows[0]]
            dups = [h for h, n in Counter(h for h in headers if h).items() if n > 1]
            if dups:
                add("ERROR", "V-TABLE-DUP-HEADER", f"{name}: duplicate headers {dups[:3]}")
            body = rows[1:]
            empty_rows = sum(1 for r in body if all(
                c.value in (None, "") and wsf.cell(row=c.row, column=c.column).data_type != "f"
                for c in r))
            if empty_rows:
                add("ERROR", "V-TABLE-GAP", f"{name}: {empty_rows} empty data row(s) inside the table")
            # empty column = declared structure with no content anywhere
            for i, h in enumerate(headers):
                if not h:
                    continue
                vals = [r[i].value for r in body if i < len(r)]
                has_formula = any(
                    wsf.cell(row=r[i].row, column=r[i].column).data_type == "f"
                    for r in body if i < len(r))
                if all(v in (None, "") for v in vals) and not has_formula:
                    add("ERROR", "V-TABLE-EMPTY-COL", f"{name}: column {h!r} has no value in any row")
            # header row must be styled (visible band) — not a bare dump
            if not any(c.fill is not None and c.fill.fill_type == "solid" for c in rows[0]):
                add("WARN", "V-TABLE-HEADER-STYLE", f"{name}: header row has no fill")

    for n, c in table_names.items():
        if c > 1:
            add("ERROR", "V-TABLE-NAME", f"table name {n} used {c} times")

    # ---------------- defined names ----------------
    dn = Counter()
    for name in wb.defined_names:
        dn[name.lower()] += 1
    for n, c in dn.items():
        if c > 1:
            add("ERROR", "V-DN-DUP", f"defined name {n} defined {c} times")

    # ---------------- label dictionary parity ----------------
    if "02_LABELS" in wb.sheetnames:
        ws = ws_values["02_LABELS"]
        keys = Counter()
        body = list(ws["A1:D1"])  # placeholder, replaced below by the table body
        if "tblLabels" in ws.tables:
            tbl = ws.tables["tblLabels"]
            body = list(ws[(tbl.ref if hasattr(tbl, "ref") else str(tbl)).replace("$", "")])[1:]
        for cells in body:
            row = [c.value for c in cells]
            key = row[0] if row else None
            if isinstance(key, str) and key.strip():
                keys[key.strip()] += 1
            if not (isinstance(key, str) and key.strip()):
                continue
            texts = [v for v in row[1:] if isinstance(v, str) and v.strip()]
            if not texts:
                add("WARN", "V-LABEL-EMPTY", f"02_LABELS row {row[0]!r}: no text in any language")
            joined = " ".join(texts)
            if texts and not re.search(r"[\u0600-\u06FF]", joined):
                add("WARN", "V-LABEL-AR", f"02_LABELS {row[0]!r}: no Arabic text")
            if texts and not re.search(r"[A-Za-z]", joined):
                add("WARN", "V-LABEL-EN", f"02_LABELS {row[0]!r}: no English text")
        for k, c in keys.items():
            if c > 1:
                add("ERROR", "V-LABEL-DUP", f"02_LABELS key {k} repeated {c} times")

    # ---------------- summary ----------------
    errs = [f for f in findings if f[0] == "ERROR"]
    warns = [f for f in findings if f[0] == "WARN"]
    groups = defaultdict(list)
    for sev, code, msg in errs:
        groups[code].append(msg)

    print(f"sheets={len(wb.sheetnames)} tables={sum(table_names.values())} "
          f"fills={len(fill_use)} fonts={sorted(font_use)}")
    print(f"ERROR={len(errs)} WARN={len(warns)}")
    for ex in thin_examples[:6]:
        print(f"  [thin-height] {ex[0]}!{ex[1]} len={ex[2]} width={ex[3]} height={ex[4]}")
    for code in sorted(groups):
        msgs = groups[code]
        print(f"  [ERROR] {code}: {len(msgs)} — {msgs[0]}")
        for m in msgs[1:6]:
            print(f"           {m}")
    wg = defaultdict(list)
    for sev, code, msg in warns:
        wg[code].append(msg)
    for code in sorted(wg):
        print(f"  [WARN ] {code}: {len(wg[code])} — {wg[code][0]}")

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump({
            "sheets": len(wb.sheetnames),
            "tables": sum(table_names.values()),
            "errors": len(errs),
            "warnings": len(warns),
            "findings": [{"sev": a, "code": b, "msg": c} for a, b, c in findings],
            "fills": dict(fill_use),
            "fonts": dict(font_use),
        }, f, ensure_ascii=False, indent=2)
    print(f"report -> {out_path}")
    return 1 if errs else 0


if __name__ == "__main__":
    sys.exit(main())
