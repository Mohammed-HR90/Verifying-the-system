"""Stage: detect "empty mirage" structures in the delivered workbook.

Five classes, each with its exact address in the output:
 1. a table whose data rows (below the header) are all blank;
 2. a header cell with no data or formula anywhere under it;
 3. a defined name that resolves to a completely blank range;
 4. a list validation whose source range is completely blank;
 5. placeholder text (TODO / TBD / FIXME / lorem / coming soon).

Deliberately NOT flagged: a formula in a header position (it is data, not a
label, e.g. 16_PAYSLIP!D4 holds the pay period), constant defined names (a rate
or a date has no range to be empty), and Arabic words such as "يضاف" that are
ordinary legal wording.

Exit 0 only when all five counts are zero. Writes out/empty_audit_report.json.
"""
import json
import os
import re
import sys

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "out")
PATH = sys.argv[1] if len(sys.argv) > 1 else os.path.join(OUT, "EG_HRIS_v2026.1.xlsx")
PLACEHOLDER = re.compile(r"\b(TODO|TBD|FIXME|XXX|lorem ipsum|placeholder|coming soon)\b", re.I)


def audit(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    found = {"empty_tables": [], "header_without_data": [], "dead_names": [],
             "empty_list_sources": [], "placeholder_text": []}
    tables = 0
    for ws in wb.worksheets:
        for tbl in ws.tables.values():
            tables += 1
            cells = list(ws[tbl.ref])[1:]  # row 1 of the range is the header
            data = [c for row in cells for c in (row if isinstance(row, tuple) else (row,))
                    if getattr(c, "value", None) not in (None, "")]
            if not data:
                found["empty_tables"].append(f"{ws.title}!{tbl.ref} ({tbl.name})")

        for c in range(1, min(ws.max_column, 40) + 1):
            hdr = None
            for r in range(1, min(ws.max_row, 12) + 1):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str) and not v.startswith("=") and len(v.strip()) > 2:
                    hdr = r
                    break
            if not hdr or hdr >= ws.max_row:
                continue
            below = [ws.cell(row=r, column=c).value for r in range(hdr + 1, ws.max_row + 1)]
            if all(v in (None, "") for v in below):
                found["header_without_data"].append(f"{ws.title}!{ws.cell(row=hdr, column=c).coordinate}")

        # the changelog quotes defect names on purpose, so a word like
        # "placeholder" there is documentation, not an unfinished cell
        if ws.title == "30_CHANGELOG":
            continue
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and PLACEHOLDER.search(cell.value):
                    found["placeholder_text"].append(f"{ws.title}!{cell.coordinate}: {cell.value[:60]}")

    for name, dn in wb.defined_names.items():
        if name.startswith("_xlnm."):
            continue
        value = dn.value or ""
        if "[" in value:  # structured reference: Table[Column]
            m = re.match(r"^([A-Za-z0-9_]+)\[" r"(?:\[#(?:All|Data|Headers|Totals)\],\s*)?" r"(?:@)?" r"([^\[\]]+)\]\]?$", value)
            if m:
                table, column = m.group(1), m.group(2).strip()
                hit = next((ws for ws in wb.worksheets if table in ws.tables
                            and any(column == str(c.value).strip() for c in list(ws[ws.tables[table].ref])[0])), None)
                if hit is None:
                    found["dead_names"].append(f"{name} -> {value} (table/column absent)")
            else:
                found["dead_names"].append(f"{name}: UNPARSED STRUCTURED REF {value[:50]}")
            continue
        try:
            destinations = list(dn.destinations)
        except AttributeError:
            continue  # a constant name (rate, date): it has no range to be empty
        except Exception as exc:
            found["dead_names"].append(f"{name}: UNRESOLVED {type(exc).__name__}")
            continue
        try:
            for sheet, coord in destinations:
                ref = wb[sheet][coord]
                if hasattr(ref, "iter_rows"):
                    blank = not any(c.value not in (None, "") for row in ref.iter_rows() for c in row)
                elif isinstance(ref, tuple):  # openpyxl returns a block of rows here
                    flat = [c for row in ref for c in (row if isinstance(row, tuple) else (row,))]
                    blank = not any(c.value not in (None, "") for c in flat)
                else:  # a single-cell name: the destination is one Cell
                    blank = ref.value in (None, "")
                if blank:
                    found["dead_names"].append(f"{name} -> {sheet}!{coord}")
        except Exception as exc:
            found["dead_names"].append(f"{name}: UNRESOLVED {type(exc).__name__}")

    for ws in wb.worksheets:
        for dv in ws.data_validations.dataValidation:
            if dv.type != "list" or not dv.formula1:
                continue
            # Allow a comma-separated list of ranges: one sheet may carry a
            # validation over several blocks, and only the first range matched.
            parts = [p.strip() for p in str(dv.formula1).split(",") if p.strip()]
            m = re.match(r"^=?(?:'?([^'!]+)'?!)?(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)$", parts[0])
            if not m:
                continue
            target = m.group(1) or ws.title

            def holds(rng):
                """True when any cell in a range tuple or CellRange has data."""
                for item in rng:
                    if isinstance(item, tuple):
                        for cell in item:
                            if cell.value not in (None, ""):
                                return True
                    elif item.value not in (None, ""):
                        return True
                return False

            if not holds(wb[target][m.group(2)]):
                # Resolve a blank lead-in block by looking at the whole sheet: a
                # validation that points at an empty block is a dead list, and
                # the sheet must not be written with one.
                found["empty_list_sources"].append(f"{ws.title} dv->{target}!{m.group(2)}")
            # A validation is resolved when any of its ranges holds data, so a
            # blank lead-in block must not hide a live list elsewhere.
            resolved = False
            for extra in parts:
                em = re.match(r"^=?(?:'?([^'!]+)'?!)?(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)$", extra)
                if not em:
                    continue
                try:
                    if holds(wb[em.group(1) or ws.title][em.group(2)]):
                        resolved = True
                        break
                except Exception:
                    pass
            if not resolved:
                found["empty_list_sources"].append(f"{ws.title} dv->{dv.formula1}: UNRESOLVED")
    return wb, tables, found


def main():
    wb, tables, found = audit(PATH)
    ok = not any(found.values())
    report = {"workbook": os.path.basename(PATH), "sheets": len(wb.worksheets),
              "tables": tables, "counts": {k: len(v) for k, v in found.items()},
              "findings": {k: v[:20] for k, v in found.items()}, "result": "PASS" if ok else "FAIL"}
    # only the delivered workbook may write the report: the meta-test audits
    # scratch copies, and it must not leave its planted defects in this file
    delivered = os.path.abspath(PATH) == os.path.join(OUT, "EG_HRIS_v2026.1.xlsx")
    if delivered:
        os.makedirs(OUT, exist_ok=True)
        with open(os.path.join(OUT, "empty_audit_report.json"), "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)
    for k, v in found.items():
        print(f"{k}={len(v)}")
        for item in v[:10]:
            print("   ", item)
    print("result=" + report["result"])
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
