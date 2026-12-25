#!/usr/bin/env python3
"""Static package check for causes of the Excel repair prompt.

Reads the .xlsx zip parts directly, without openpyxl, so the checks see what
Excel sees on open: raw OOXML. It looks for the defects that make Excel show
"we found a problem with some content" before any formula recalculates.

Checks
  P  package    : zip integrity, duplicate paths, XML well-formedness, content
                  types, relationship targets, workbook sheets and names
  V  validation : data validation ranges and formulas (a leading '=' in
                  <formula1> is a known repair trigger), list sources, length
  F  formulas   : leading '=' inside <f>, #REF!/#NAME? tokens, sheet references
                  to missing sheets, out-of-grid references, _xlfn names,
                  shared formulas without a master, duplicate cell addresses
  C  cells      : inlineStr without <is>, shared-string indexes out of range,
                  typed cells without a value
  T  tables     : table names, column count, duplicate columns, header cells
  M  merges     : malformed, duplicate or overlapping merged ranges
  H  hyperlinks : dangling relationship ids, bad targets, missing locations
"""
import hashlib
import json
import os
import posixpath
import re
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
REPORT = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "out", "xlsx_static_report.json")

MAX_ROW = 1048576
MAX_COL = 16384
RE_CELL = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")
RE_CELL_TOKEN = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")
RE_SHEET_PREFIX = re.compile(
    r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u0600-\u06FF.]+))!")
RE_XLFN = re.compile(r"_xlfn(?:_xlws)?\.([A-Za-z_][A-Za-z0-9_.]*)", re.I)
RE_FUNC = re.compile(r"(?<![A-Za-z0-9_.])([A-Z][A-Z0-9_.]*)\s*\(")

# Functions after Excel 2007 must be stored with the _xlfn. prefix in the file.
XLFN_KNOWN = {
    "XLOOKUP", "XMATCH", "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE",
    "RANDARRAY", "LET", "LAMBDA", "MAKEARRAY", "MAP", "REDUCE", "SCAN",
    "BYROW", "BYCOL", "ISOMITTED", "IFS", "SWITCH", "MAXIFS", "MINIFS",
    "TEXTJOIN", "CONCAT", "TEXTAFTER", "TEXTBEFORE", "TEXTSPLIT", "TOCOL",
    "TOROW", "WRAPROWS", "WRAPCOLS", "TAKE", "DROP", "CHOOSECOLS",
    "CHOOSEROWS", "HSTACK", "VSTACK", "EXPAND", "AGGREGATE", "CEILING.MATH",
    "FLOOR.MATH", "FLOOR.PRECISE", "ISO.CEILING", "MROUND", "PERCENTILE.EXC",
    "PERCENTILE.INC", "QUARTILE.EXC", "QUARTILE.INC", "RANK.EQ", "RANK.AVG",
    "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "MODE.SNGL", "T.DIST", "NORM.DIST",
    "NORM.S.DIST", "BINOM.DIST", "CHISQ.TEST", "COVARIANCE.P", "COVARIANCE.S",
    "UNICHAR", "UNICODE", "WORKDAY.INTL", "NETWORKDAYS.INTL", "ISFORMULA",
    "FORMULATEXT", "SHEET", "SHEETS", "IMPORTXML", "WEBSERVICE",
}
# Modern names written without the prefix are read as names, not functions.
XLFN_BARE_BAD = {
    "XLOOKUP", "XMATCH", "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE",
    "RANDARRAY", "LET", "LAMBDA", "MAKEARRAY", "TEXTSPLIT", "TEXTAFTER",
    "TEXTBEFORE", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "TAKE", "DROP",
    "CHOOSECOLS", "CHOOSEROWS", "HSTACK", "VSTACK", "EXPAND", "ISOMITTED",
}
DV_TYPES = {"none", "whole", "decimal", "list", "date", "time", "textLength", "custom"}
DV_OPS = {"between", "notBetween", "equal", "notEqual", "greaterThan",
          "lessThan", "greaterThanOrEqual", "lessThanOrEqual"}

findings = []


def add(sev, area, msg):
    findings.append({"severity": sev, "area": area, "msg": msg})


def local(tag):
    return tag.rsplit("}", 1)[-1]


def col_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def cell_ref(text, where):
    """Return (col, row) or None after reporting a malformed reference."""
    m = RE_CELL.match(text or "")
    if not m:
        add("ERROR", "range", f"{where}: malformed cell reference {text!r}")
        return None
    c, r = col_num(m.group(1)), int(m.group(2))
    if not (1 <= c <= MAX_COL and 1 <= r <= MAX_ROW):
        add("ERROR", "range", f"{where}: reference {text!r} is outside the worksheet grid")
        return None
    return c, r


def parse_sqref(sqref, where):
    """Validate a space-separated list of A1 or A1:B2 ranges."""
    out = []
    if not sqref or not sqref.strip():
        add("ERROR", "range", f"{where}: empty range")
        return out
    for part in sqref.split():
        if part.count(":") > 1:
            add("ERROR", "range", f"{where}: malformed range {part!r}")
            continue
        cells = part.split(":")
        parsed = [cell_ref(c, where) for c in cells]
        if any(p is None for p in parsed):
            continue
        if len(parsed) == 2 and (parsed[1][0] < parsed[0][0] or parsed[1][1] < parsed[0][1]):
            add("ERROR", "range", f"{where}: reversed range {part!r}")
            continue
        out.append((min(p[0] for p in parsed), min(p[1] for p in parsed),
                    max(p[0] for p in parsed), max(p[1] for p in parsed)))
    return out


def strip_strings(formula):
    """Remove double-quoted string literals, keeping positions approximate."""
    return re.sub(r'\"(?:[^\"]|\"\")*\"', '""', formula)


def check_formula_tokens(text, where, sheet_names):
    """Shared checks for <f> and validation formulas."""
    body = strip_strings(text)
    for bad in ("#REF!", "#NAME?"):
        if bad in body:
            add("ERROR", "formula", f"{where}: formula contains {bad} ({text[:100]})")
    for m in RE_XLFN.finditer(body):
        name = m.group(1).upper()
        if name in XLFN_KNOWN:
            add("WARN", "xlfn", f"{where}: modern function _xlfn.{m.group(1)} needs Excel 2019/365")
        else:
            add("ERROR", "xlfn", f"{where}: unknown _xlfn function _xlfn.{m.group(1)}")
    for m in RE_FUNC.finditer(body):
        name = m.group(1).upper()
        if name in XLFN_BARE_BAD:
            add("ERROR", "xlfn",
                f"{where}: {name}() is stored without the _xlfn prefix; Excel reads it as a name")
    for m in RE_SHEET_PREFIX.finditer(body):
        sheet = m.group(1).replace("''", "'") if m.group(1) else m.group(2)
        if sheet not in sheet_names:
            add("ERROR", "refs", f"{where}: reference to missing sheet {sheet!r}")
    for m in re.finditer(r"!", body):
        rest = body[m.end():]
        rng = re.match(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", rest)
        if not rng:
            continue
        for tok in rng.group(0).split(":"):
            c = RE_CELL_TOKEN.match(tok)
            if c and (col_num(c.group(1)) > MAX_COL or int(c.group(2)) > MAX_ROW
                      or int(c.group(2)) < 1):
                add("ERROR", "refs", f"{where}: reference {tok!r} is outside the grid")


def check_defined_names(wb_root, sheet_names):
    sheets = set(sheet_names)
    names = {}
    dn_parent = None
    for el in wb_root.iter():
        if local(el.tag) == "definedNames":
            dn_parent = el
            break
    seen_scope = {}
    if dn_parent is not None:
        for dn in dn_parent:
            if local(dn.tag) != "definedName":
                continue
            name = dn.get("name") or ""
            scope = dn.get("localSheetId")
            text = (dn.text or "").strip()
            if not name:
                add("ERROR", "names", "defined name with empty name")
                continue
            key = (name.upper(), scope)
            if key in seen_scope:
                add("ERROR", "names", f"duplicate defined name {name!r} (scope {scope!r})")
            seen_scope[key] = text
            if not name.startswith("_xlnm."):
                if len(name) > 255 or not re.match(r"^[A-Za-z_\\\u0600-\u06FF][A-Za-z0-9_.\u0600-\u06FF]*$", name):
                    add("ERROR", "names", f"invalid defined name {name!r}")
                if RE_CELL.match(name) or re.match(r"^[Rr]\d*[Cc]\d*$", name):
                    add("ERROR", "names", f"defined name {name!r} looks like a cell address")
            if not text:
                add("ERROR", "names", f"defined name {name!r} has an empty target")
                continue
            if text.startswith("="):
                add("ERROR", "names", f"defined name {name!r} target starts with '='")
                text = text[1:]
            body = strip_strings(text)
            if "#REF!" in body or "#NAME?" in body:
                add("ERROR", "names", f"defined name {name!r} -> broken target {text[:100]}")
            for m in RE_SHEET_PREFIX.finditer(body):
                sh = m.group(1).replace("''", "'") if m.group(1) else m.group(2)
                if sh not in sheets:
                    add("ERROR", "names", f"defined name {name!r} points at missing sheet {sh!r}")
            for m in re.finditer(r"(?:^|[,(\\s])(\$?[A-Z]{1,3}\$?\d+)(?=$|[,)\\s])", body):
                c = RE_CELL_TOKEN.match(m.group(1))
                if c and (col_num(c.group(1)) > MAX_COL or int(c.group(2)) > MAX_ROW):
                    add("ERROR", "names", f"defined name {name!r}: reference {m.group(1)} is outside the grid")
    return seen_scope


def sheet_names_from_workbook(wb_root, wb_rels):
    sheets = []
    sheet_el = None
    for el in wb_root.iter():
        if local(el.tag) == "sheets":
            sheet_el = el
            break
    if sheet_el is None:
        return sheets
    ids = set()
    seen = set()
    rid_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    for sh in sheet_el:
        if local(sh.tag) != "sheet":
            continue
        name = sh.get("name") or ""
        if not name:
            add("ERROR", "workbook", "sheet with empty name")
        if len(name) > 31:
            add("ERROR", "workbook", f"sheet name {name!r} is longer than 31 characters")
        if re.search(r"[\[\]:*?/\\]", name):
            add("ERROR", "workbook", f"sheet name {name!r} contains a forbidden character")
        if name.startswith("'") or name.endswith("'"):
            add("ERROR", "workbook", f"sheet name {name!r} starts or ends with an apostrophe")
        if name.lower() in seen:
            add("ERROR", "workbook", f"duplicate sheet name {name!r}")
        seen.add(name.lower())
        sid = sh.get("sheetId")
        if sid in ids:
            add("ERROR", "workbook", f"duplicate sheetId {sid!r}")
        ids.add(sid)
        rid = sh.get(rid_attr)
        rel = wb_rels.get(rid)
        part = None
        if rel is None:
            add("ERROR", "workbook", f"sheet {name!r}: relationship {rid!r} not found")
        else:
            part = rel[0]
            if rel[1] == "External":
                add("ERROR", "workbook", f"sheet {name!r}: relationship is external")
        sheets.append({"name": name, "part": part, "rid": rid})
    return sheets


def collective_cells(root, sheet_name, sheet_names, shared):
    """Check cell-level structure and return {row: {col: text}} for header use."""
    rows = defaultdict(dict)
    seen_cells = set()
    shared_masters = {}
    shared_children = []
    for el in root.iter():
        tag = local(el.tag)
        if tag == "c":
            ref = el.get("r")
            if not ref:
                add("ERROR", "cells", f"{sheet_name}: cell without address")
                continue
            pos = cell_ref(ref, f"{sheet_name}!{ref}")
            if pos is None:
                continue
            if ref in seen_cells:
                add("ERROR", "cells", f"{sheet_name}: duplicate cell {ref}")
            seen_cells.add(ref)
            ctype = el.get("t")
            f_el = None
            v_el = None
            is_el = None
            for ch in el:
                t = local(ch.tag)
                if t == "f":
                    f_el = ch
                elif t == "v":
                    v_el = ch
                elif t == "is":
                    is_el = ch
            if ctype == "inlineStr":
                if is_el is None:
                    add("ERROR", "cells", f"{sheet_name}!{ref}: t=inlineStr without <is>")
            elif ctype == "s":
                if v_el is None or (v_el.text or "").strip() == "":
                    add("ERROR", "cells", f"{sheet_name}!{ref}: t=s without an index")
                else:
                    try:
                        idx = int(v_el.text)
                        if not (0 <= idx < len(shared)):
                            add("ERROR", "cells", f"{sheet_name}!{ref}: shared string index {idx} out of range ({len(shared)})")
                    except ValueError:
                        add("ERROR", "cells", f"{sheet_name}!{ref}: non-numeric shared string index {v_el.text!r}")
            elif ctype in ("b", "e", "d"):
                if v_el is None or (v_el.text or "") == "":
                    add("ERROR", "cells", f"{sheet_name}!{ref}: t={ctype} without a value")
            elif ctype == "n" and f_el is None and (v_el is None or (v_el.text or "") == ""):
                add("ERROR", "cells", f"{sheet_name}!{ref}: t=n without a value")
            elif ctype is not None and ctype not in ("n", "s", "str", "b", "e", "inlineStr", "d"):
                add("WARN", "cells", f"{sheet_name}!{ref}: unusual cell type {ctype!r}")
            if f_el is not None:
                check_formula_cell(f_el, ref, sheet_name, sheet_names, shared_masters, shared_children)
            if ctype == "s" and v_el is not None:
                try:
                    txt = shared[int(v_el.text)]
                except Exception:
                    txt = None
            elif ctype == "inlineStr" and is_el is not None:
                txt = "".join(x.text or "" for x in is_el.iter() if local(x.tag) == "t")
            elif v_el is not None:
                txt = v_el.text
            else:
                txt = None
            if txt is not None:
                rows[pos[1]][pos[0]] = txt
    for f_el, ref, sheet in shared_children:
        si = f_el.get("si")
        if si not in shared_masters:
            add("ERROR", "formula", f"{sheet}!{ref}: shared formula si={si!r} has no master cell")
    return rows


def check_formula_cell(f_el, ref, where, sheet_names, shared_masters, shared_children):
    ftype = f_el.get("t")
    text = f_el.text or ""
    if ftype == "shared":
        si = f_el.get("si")
        if si is None:
            add("ERROR", "formula", f"{where}!{ref}: shared formula without si")
            return
        if f_el.get("ref") or text:
            if f_el.get("ref"):
                parse_sqref(f_el.get("ref"), f"{where}!{ref} shared ref")
            shared_masters[si] = ref
        else:
            shared_children.append((f_el, ref, where))
    if ftype == "array" and f_el.get("ref"):
        parse_sqref(f_el.get("ref"), f"{where}!{ref} array ref")
    if text:
        if text.startswith("="):
            add("ERROR", "formula", f"{where}!{ref}: formula text starts with '='")
            text = text[1:]
        check_formula_tokens(text, f"{where}!{ref}", sheet_names)


def check_data_validation(dv, sheet, sheet_names, defined_lookup, table_meta):
    sqref = dv.get("sqref") or ""
    where = f"{sheet} validation"
    if not sqref:
        add("ERROR", "validation", f"{where}: rule without sqref")
    parse_sqref(sqref, where)
    if not dv.get("sqref"):
        return
    dtype = dv.get("type") or "none"
    if dtype not in DV_TYPES:
        add("ERROR", "validation", f"{where} {sqref}: unknown validation type {dtype!r}")
    op = dv.get("operator")
    if op is not None and op not in DV_OPS:
        add("ERROR", "validation", f"{where} {sqref}: unknown operator {op!r}")
    f1 = f2 = None
    for el in dv:
        if local(el.tag) == "formula1":
            f1 = el.text or ""
        elif local(el.tag) == "formula2":
            f2 = el.text or ""
    for label, val in (("formula1", f1), ("formula2", f2)):
        if val is None:
            continue
        if val.startswith("="):
            add("ERROR", "validation",
                f"{where} {sqref}: {label} starts with '=' ({val[:40]!r}); Excel drops the rule on repair")
        check_formula_tokens(val, f"{where} {sqref} {label}", sheet_names)
        body = strip_strings(val)
        if body.count("(") != body.count(")"):
            add("ERROR", "validation", f"{where} {sqref}: {label} has unbalanced parentheses ({val[:60]!r})")
    needs_f1 = dtype in ("list", "whole", "decimal", "date", "time", "textLength", "custom")
    if needs_f1 and (f1 is None or f1 == ""):
        add("ERROR", "validation", f"{where} {sqref}: {dtype} validation without formula1")
    if op in ("between", "notBetween") and dtype not in ("list", "custom"):
        if f2 is None or f2 == "":
            add("ERROR", "validation", f"{where} {sqref}: operator {op} without formula2")
    if dtype == "list" and f1 is not None and f1 != "":
        raw = f1
        if raw.startswith("="):
            raw = raw[1:]
        if raw.startswith('"'):
            if not raw.endswith('"') or len(raw) < 2:
                add("ERROR", "validation", f"{where} {sqref}: unterminated inline list {raw[:60]!r}")
            else:
                inner = raw[1:-1]
                if '"' in inner:
                    add("ERROR", "validation", f"{where} {sqref}: inline list contains an unescaped quote")
                items = [x.strip() for x in inner.split(",")]
                if len(raw) > 255:
                    add("ERROR", "validation", f"{where} {sqref}: inline list is {len(raw)} chars (> 255)")
                if len(set(items)) != len(items):
                    add("WARN", "validation", f"{where} {sqref}: inline list has duplicate items")
                if any(not x for x in items):
                    add("WARN", "validation", f"{where} {sqref}: inline list has an empty item")
        else:
            token = raw.strip()
            if not token:
                add("ERROR", "validation", f"{where} {sqref}: empty list source")
            elif "#REF!" in token or "#NAME?" in token:
                add("ERROR", "validation", f"{where} {sqref}: broken list source {token[:60]!r}")
            elif "(" in token:
                pass
            elif "!" in token:
                pass
            elif "[" in token:
                tname = token.split("[", 1)[0].upper()
                if tname and tname not in {m["name"].upper() for m in table_meta.values()} and tname not in defined_lookup:
                    add("ERROR", "validation", f"{where} {sqref}: list source {token[:60]!r} uses an unknown table")
            elif token.upper() not in defined_lookup and token.upper() not in {
                    m["name"].upper() for m in table_meta.values()}:
                add("ERROR", "validation",
                    f"{where} {sqref}: list source {token!r} is neither a defined name nor a table")


def find_merges_matching_tables(tbl_parts_here, table_meta, merge_ranges, sheet):
    for tp in tbl_parts_here:
        meta = table_meta.get(tp)
        if not meta or not meta["ranges"]:
            continue
        c1, r1, c2, r2 = meta["ranges"][0]
        for mr in merge_ranges:
            if not (mr[0] > r2 or mr[2] < r1 or mr[1] > c2 or mr[3] < c1):
                add("ERROR", "merges", f"{sheet}: merged range {mr[4]!r} lies inside table {meta['name']}")


def check_location(loc, sheet, ref, sheet_names, defined_lookup):
    text = loc.strip()
    if not text:
        add("ERROR", "hyperlinks", f"{sheet}!{ref}: hyperlink with an empty location")
        return
    if text.startswith("#"):
        add("ERROR", "hyperlinks", f"{sheet}!{ref}: location starts with '#' ({text[:60]!r})")
        text = text[1:]
    if "!" in text:
        m = RE_SHEET_PREFIX.match(text)
        if m:
            sh = m.group(1).replace("''", "'") if m.group(1) else m.group(2)
            if sh not in sheet_names:
                add("ERROR", "hyperlinks", f"{sheet}!{ref}: location points at missing sheet {sh!r}")
            rest = text[m.end():]
            if rest:
                cell_ref(rest.split(":")[0].split()[0], f"{sheet}!{ref} location")
        else:
            add("ERROR", "hyperlinks", f"{sheet}!{ref}: malformed location {text!r}")
    elif text.upper() not in defined_lookup:
        cell_ref(text.split(":")[0].split()[0], f"{sheet}!{ref} location")


def main():
    started = time.time()
    if not os.path.isfile(PATH):
        print(f"workbook not found: {PATH}")
        return 2
    with open(PATH, "rb") as fh:
        raw = fh.read()
    sha = hashlib.sha256(raw).hexdigest()
    z = zipfile.ZipFile(PATH)
    names = z.namelist()
    parts = set(names)

    if len(names) != len(parts):
        dup = sorted({n for n in names if names.count(n) > 1})
        add("ERROR", "package", f"duplicate zip entries: {dup[:5]}")
    for n in names:
        if n.startswith("/") or "\\" in n or ".." in n.split("/"):
            add("ERROR", "package", f"unsafe zip path {n!r}")
    bad = z.testzip()
    if bad:
        add("ERROR", "package", f"CRC error in {bad}")
    for req in ("[Content_Types].xml", "_rels/.rels", "xl/workbook.xml"):
        if req not in parts:
            add("ERROR", "package", f"missing required part {req}")

    xl_parts = [n for n in names if not n.endswith("/") and (n.endswith(".xml") or n.endswith(".rels") or n.endswith(".vml"))]
    xml_roots = {}
    for n in xl_parts:
        try:
            data = z.read(n)
            if n.endswith(".vml"):
                ET.fromstring(data)
            else:
                xml_roots[n] = ET.fromstring(data)
        except ET.ParseError as exc:
            add("ERROR", "package", f"{n}: not well-formed XML ({exc})")

    ct_root = xml_roots.get("[Content_Types].xml")
    ct_defaults, ct_overrides = {}, {}
    if ct_root is not None:
        for el in ct_root:
            tag = local(el.tag)
            if tag == "Default":
                ct_defaults[(el.get("Extension") or "").lower()] = el.get("ContentType")
            elif tag == "Override":
                pn = el.get("PartName") or ""
                ct_overrides[pn] = el.get("ContentType")
        for pn in ct_overrides:
            if pn.startswith("/") and pn[1:] not in parts:
                add("ERROR", "package", f"content-type override points at missing part {pn!r}")
        for n in names:
            if n.endswith("/") or n == "[Content_Types].xml":
                continue
            ext = n.rsplit(".", 1)[-1].lower() if "." in n.rsplit("/", 1)[-1] else ""
            if "/" + n not in ct_overrides and ext not in ct_defaults:
                add("ERROR", "package", f"{n}: no content type (neither Override nor Default .{ext})")
    else:
        add("ERROR", "package", "[Content_Types].xml missing or unparsable")

    rels = {}
    for n in names:
        if not n.endswith(".rels"):
            continue
        root = xml_roots.get(n)
        if root is None:
            continue
        if n == "_rels/.rels":
            source = ""
        else:
            folder, fname = posixpath.split(n)
            if posixpath.basename(folder) != "_rels":
                add("ERROR", "package", f"{n}: unexpected relationship path")
                continue
            source = posixpath.join(posixpath.dirname(folder), fname[:-5])
            if source not in parts:
                add("ERROR", "package", f"{n}: relationship file for missing part {source}")
        ids = {}
        for el in root:
            if local(el.tag) != "Relationship":
                continue
            rid = el.get("Id")
            target = el.get("Target") or ""
            mode = el.get("TargetMode") or "Internal"
            if rid in ids:
                add("ERROR", "package", f"{n}: duplicate relationship id {rid!r}")
            if mode == "External":
                ids[rid] = (target, mode)
                continue
            if target.startswith("/"):
                resolved = target[1:]
            else:
                resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source), target))
            if resolved not in parts:
                add("ERROR", "package", f"{n}: relationship {rid!r} target {target!r} is missing")
            ids[rid] = (resolved, mode)
        rels[source] = ids

    wb_root = xml_roots.get("xl/workbook.xml")
    if wb_root is None:
        print("workbook.xml missing; cannot continue")
        return 1
    wb_rels = rels.get("xl/workbook.xml", {})
    sheets = sheet_names_from_workbook(wb_root, wb_rels)

    shared = []
    ss_root = xml_roots.get("xl/sharedStrings.xml")
    if ss_root is not None:
        for si in ss_root:
            if local(si.tag) != "si":
                continue
            shared.append("".join(x.text or "" for x in si.iter() if local(x.tag) == "t"))

    sheet_names = {s["name"] for s in sheets}
    defined = check_defined_names(wb_root, sheet_names)
    defined_lookup = {name.upper() for (name, _scope) in defined}

    table_parts = sorted(n for n in parts if n.startswith("xl/tables/") and n.endswith(".xml"))
    table_names = {}
    table_meta = {}
    for n in table_parts:
        root = xml_roots.get(n)
        if root is None:
            continue
        if local(root.tag) != "table":
            add("ERROR", "tables", f"{n}: root element is not <table>")
            continue
        name = root.get("displayName") or root.get("name") or ""
        tname = root.get("name") or name
        if not name:
            add("ERROR", "tables", f"{n}: table without a name")
        if name != tname:
            add("ERROR", "tables", f"{n}: name {tname!r} != displayName {name!r}")
        if name and (len(name) > 255 or not re.match(r"^[A-Za-z_\\][A-Za-z0-9_.]*$", name)):
            add("ERROR", "tables", f"{n}: invalid table name {name!r}")
        if name.lower() in table_names:
            add("ERROR", "tables", f"{n}: duplicate table name {name!r} (also {table_names[name.lower()]})")
        table_names[name.lower()] = n
        ref = root.get("ref") or ""
        ranges = parse_sqref(ref, f"{n} table ref")
        hdr_count = int(root.get("headerRowCount", "1") or "1")
        cols = []
        cols_el = None
        for el in root:
            if local(el.tag) == "tableColumns":
                cols_el = el
                break
        if cols_el is None:
            add("ERROR", "tables", f"{n}: no tableColumns element")
        else:
            declared = cols_el.get("count")
            children = [c for c in cols_el if local(c.tag) == "tableColumn"]
            if declared is not None and int(declared) != len(children):
                add("ERROR", "tables", f"{n}: tableColumns count={declared} but {len(children)} columns present")
            seen_ids, seen_cols = set(), {}
            for tc in children:
                cid = tc.get("id")
                if cid in seen_ids:
                    add("ERROR", "tables", f"{n}: duplicate tableColumn id {cid!r}")
                seen_ids.add(cid)
                cname = tc.get("name") or ""
                if not cname.strip():
                    add("ERROR", "tables", f"{n}: blank column name")
                if cname.lower() in seen_cols:
                    add("ERROR", "tables", f"{n}: duplicate column name {cname!r}")
                seen_cols[cname.lower()] = True
                cols.append(cname)
            if ranges and hdr_count:
                width = ranges[0][2] - ranges[0][0] + 1
                if len(cols) != width:
                    add("ERROR", "tables", f"{n}: ref {ref} spans {width} columns but tableColumns has {len(cols)}")
        af = None
        for el in root:
            if local(el.tag) == "autoFilter":
                af = el
        if af is not None and ranges:
            afr = parse_sqref(af.get("ref") or "", f"{n} autoFilter")
            for a in afr:
                if not (ranges[0][0] <= a[0] and a[2] <= ranges[0][2] and ranges[0][1] <= a[1] and a[3] <= ranges[0][3]):
                    add("ERROR", "tables", f"{n}: autoFilter {af.get('ref')!r} exceeds table ref {ref!r}")
        table_meta[n] = {"name": name, "ref": ref, "ranges": ranges, "cols": cols,
                         "header_row": hdr_count > 0}
    defined_lookup |= {m["name"].upper() for m in table_meta.values()}

    table_parts_by_sheet = defaultdict(list)
    formula_count = 0
    dv_count = 0
    hyperlink_count = 0
    merge_count = 0
    table_count = 0
    for sh in sheets:
        part = sh["part"]
        if not part or part not in parts:
            continue
        root = xml_roots.get(part)
        if root is None:
            add("ERROR", "package", f"{sh['name']}: worksheet part {part} missing or unreadable")
            continue
        sheet_rels = rels.get(part, {})
        tbl_parts_here = []
        for el in root.iter():
            if local(el.tag) == "tablePart":
                rid = el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
                rel = sheet_rels.get(rid)
                if rel is None:
                    add("ERROR", "tables", f"{sh['name']}: tablePart relationship {rid!r} missing")
                elif rel[0] not in table_meta:
                    add("ERROR", "tables", f"{sh['name']}: tablePart {rel[0]} is not a parsed table")
                else:
                    tbl_parts_here.append(rel[0])
                    table_parts_by_sheet[part].append(rel[0])

        for el in root.iter():
            if local(el.tag) == "dataValidations":
                declared = el.get("count")
                kids = [c for c in el if local(c.tag) == "dataValidation"]
                if declared is not None and int(declared) != len(kids):
                    add("ERROR", "validation", f"{sh['name']}: dataValidations count={declared} but {len(kids)} rules present")
                for dv in kids:
                    dv_count += 1
                    check_data_validation(dv, sh["name"], sheet_names, defined_lookup, table_meta)

        merge_ranges = []
        for el in root.iter():
            if local(el.tag) == "mergeCells":
                declared = el.get("count")
                refs = [c.get("ref") or "" for c in el if local(c.tag) == "mergeCell"]
                if declared is not None and int(declared) != len(refs):
                    add("ERROR", "merges", f"{sh['name']}: mergeCells count={declared} but {len(refs)} ranges present")
                seen_m = set()
                for ref in refs:
                    if ref in seen_m:
                        add("ERROR", "merges", f"{sh['name']}: duplicate merge {ref!r}")
                    seen_m.add(ref)
                    rs = parse_sqref(ref, f"{sh['name']} merge")
                    if rs:
                        c1, r1, c2, r2 = rs[0]
                        if c1 == c2 and r1 == r2:
                            add("ERROR", "merges", f"{sh['name']}: single-cell merge {ref!r}")
                        merge_ranges.append((r1, c1, r2, c2, ref))
        merge_ranges.sort()
        for i in range(len(merge_ranges)):
            r1, c1, r2, c2, ref = merge_ranges[i]
            for j in range(i + 1, len(merge_ranges)):
                s1, d1, s2, d2, sref = merge_ranges[j]
                if s1 > r2:
                    break
                if c1 <= d2 and d1 <= c2:
                    add("ERROR", "merges", f"{sh['name']}: merge {ref!r} overlaps {sref!r}")
        merge_count += len(merge_ranges)
        find_merges_matching_tables(tbl_parts_here, table_meta, merge_ranges, sh["name"])

        for el in root.iter():
            if local(el.tag) != "hyperlink":
                continue
            hyperlink_count += 1
            ref = el.get("ref") or ""
            parse_sqref(ref, f"{sh['name']} hyperlink ref")
            rid = el.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            loc = el.get("location")
            if rid:
                rel = sheet_rels.get(rid)
                if rel is None:
                    add("ERROR", "hyperlinks", f"{sh['name']}!{ref}: relationship {rid!r} missing")
                elif rel[1] == "External":
                    target = rel[0]
                    if any(ch.isspace() for ch in target):
                        add("ERROR", "hyperlinks", f"{sh['name']}!{ref}: target has whitespace ({target[:80]})")
                    if target.startswith("#"):
                        add("ERROR", "hyperlinks", f"{sh['name']}!{ref}: external target is a bare fragment")
                    if "#REF!" in target or "#NAME?" in target:
                        add("ERROR", "hyperlinks", f"{sh['name']}!{ref}: target has an error token")
                else:
                    if rel[0] not in parts:
                        add("ERROR", "hyperlinks", f"{sh['name']}!{ref}: target part missing")
            if loc:
                check_location(loc, sh["name"], ref, sheet_names, defined_lookup)

        rows = collective_cells(root, sh["name"], sheet_names, shared)
        formula_count += sum(1 for _ in root.iter() if local(_.tag) == "f")
        for tp in tbl_parts_here:
            meta = table_meta[tp]
            if meta["header_row"] and meta["ranges"]:
                c1, r1, c2, r2 = meta["ranges"][0]
                hdr_cells = rows.get(r1, {})
                for idx, cname in enumerate(meta["cols"]):
                    col = c1 + idx
                    cell_val = hdr_cells.get(col)
                    if cell_val is not None and str(cell_val).strip() != cname.strip():
                        add("ERROR", "tables",
                            f"{sh['name']} table {meta['name']}: header {cell_val!r} != column {cname!r}")
                    elif cell_val is None:
                        add("WARN", "tables",
                            f"{sh['name']} table {meta['name']}: header cell for {cname!r} has no stored text")
            table_count += 1

    for tp in table_meta:
        if tp not in {p for v in table_parts_by_sheet.values() for p in v}:
            add("WARN", "tables", f"{tp}: table part is not referenced by any worksheet")

    errors = [f for f in findings if f["severity"] == "ERROR"]
    warnings = [f for f in findings if f["severity"] == "WARN"]
    report = {
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "workbook": os.path.relpath(PATH, ROOT),
        "workbook_sha256": sha,
        "seconds": round(time.time() - started, 1),
        "parts": len(names),
        "sheets": len(sheets),
        "formulas": formula_count,
        "data_validations": dv_count,
        "tables": table_count,
        "hyperlinks": hyperlink_count,
        "merged_ranges": merge_count,
        "errors": len(errors),
        "warnings": len(warnings),
        "findings": findings,
        "result": "PASS" if not errors else "FAIL",
    }
    os.makedirs(os.path.dirname(REPORT), exist_ok=True)
    with open(REPORT, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)
    for f in errors[:40]:
        print(f"ERROR [{f['area']}] {f['msg']}")
    for f in warnings[:10]:
        print(f"WARN  [{f['area']}] {f['msg']}")
    print(f"static check: {report['result']} — {len(errors)} error(s), {len(warnings)} warning(s); "
          f"{len(names)} parts, {len(sheets)} sheets, {formula_count} formulas, {dv_count} validations, "
          f"{table_count} tables, {hyperlink_count} hyperlinks in {report['seconds']}s")
    print(f"report: {os.path.relpath(REPORT, ROOT)}")
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
