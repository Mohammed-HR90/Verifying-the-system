#!/usr/bin/env python3
"""Regenerate the stale counts in out/SOURCE_REGISTRY.md.

Reads out/build_stats.json for workbook-level counts and the built workbook
for the 99_INDEX atom-map counts. Updates only the two count lines that drift;
leaves prose untouched.
"""
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATS = os.path.join(ROOT, "out", "build_stats.json")
WB = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
REG = os.path.join(ROOT, "out", "SOURCE_REGISTRY.md")


def atom_counts():
    import openpyxl
    wb = openpyxl.load_workbook(WB, data_only=False)
    n_cols = 0
    for ws in wb.worksheets:
        for tname, t in ws.tables.items():
            rng = t.ref if hasattr(t, "ref") else str(t)
            m = re.match(r"\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)", rng.replace(" ", ""))
            if not m:
                continue
            c0 = openpyxl.utils.column_index_from_string(m.group(1))
            c1 = openpyxl.utils.column_index_from_string(m.group(3))
            n_cols += c1 - c0 + 1
    n_names = len(list(wb.defined_names))
    return n_names, n_cols


def main():
    stats = json.load(open(STATS, encoding="utf-8"))
    n_names, n_cols = atom_counts()
    text = open(REG, encoding="utf-8").read()

    new_ver = ("- Workbook version: {v} ({s} sheets, {t} tables, {n} defined names, "
               "{dv} validations, {cf} conditional formats, {f:,} formulas, "
               "{notes} explanatory notes on table headers, no VBA).".format(
                   v=stats["version"], s=stats["sheets"], t=stats["tables"],
                   n=stats["defined_names"], dv=stats["validations"],
                   cf=stats["conditional_formats"], f=stats["formulas"],
                   notes=n_cols))
    text = re.sub(r"- Workbook version: .*", new_ver, text, count=1)

    new_atom = ("{rows:,} rows — {n} defined names and {c} table columns.".format(
        rows=n_names + n_cols, n=n_names, c=n_cols))
    text = re.sub(r"[\d,]+ rows — \d+ defined names and \d+ table columns\.", new_atom, text, count=1)
    text = re.sub(r"rows 52–\d+", "rows 52–{}".format(51 + n_names + n_cols), text, count=1)

    with open(REG, "w", encoding="utf-8") as fh:
        fh.write(text)
    print("updated", REG)
    print("names", n_names, "cols", n_cols)


if __name__ == "__main__":
    main()
