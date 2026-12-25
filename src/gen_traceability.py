"""Generate out/TRACEABILITY_MATRIX.csv from src/spec2.LEGAL and src/citations.CITES.

Single source of truth: the legal library and the citation registry. Re-run
this script whenever either changes so the matrix never drifts.
"""
import csv
import os
import sys

try:
    from openpyxl import load_workbook
    _HAS_OPENPYXL = True
except Exception:
    _HAS_OPENPYXL = False

sys.path.insert(0, os.path.join(os.path.dirname(__file__)))
import spec2
from citations import CITES

# First legal row sits at row 5 of 18_LEGAL; the applicability table starts
# at row 2117, one row per legal row, in the same order.
LEGAL_FIRST_ROW = 5
APPLICABILITY_FIRST_ROW = 2117


def _reverse_citations():
    rev = {}
    for (code, _ver), tokens in CITES.items():
        for tok in tokens:
            tok = tok.strip()
            if ":" in tok:
                inst, art = tok.split(":", 1)
                aid = f"{inst}-{int(art):03d}" if art.isdigit() else f"{inst}-{art}"
                rev.setdefault(aid, set()).add(code)
    return rev


def main():
    rev = _reverse_citations()
    out_path = os.path.join(os.path.dirname(os.path.dirname(__file__)),
                            "out", "TRACEABILITY_MATRIX.csv")
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["article_id", "instrument", "article", "domain",
                    "drives_formulas", "applicability_formula",
                    "english_summary"])
        for idx, row in enumerate(spec2.LEGAL):
            aid = row[0]
            params = sorted(rev.get(aid, ()))
            drives = ", ".join(params) if params else "—"
            app_row = APPLICABILITY_FIRST_ROW + idx
            w.writerow([
                aid,
                row[1],
                f"Article {row[3]}",
                row[8],
                drives,
                f"18_LEGAL!D{app_row}",
                row[7],
            ])
    print(f"wrote {len(spec2.LEGAL)} rows to {out_path}")

    # Verify against the built workbook so the matrix cannot silently drift.
    wb_path = os.path.join(os.path.dirname(os.path.dirname(__file__)),
                           "out", "EG_HRIS_v2026.1.xlsx")
    if not _HAS_OPENPYXL or not os.path.exists(wb_path):
        print(f"skip workbook check: {wb_path} not available")
        return
    wb = load_workbook(wb_path)
    ws = wb["18_LEGAL"]
    errors = []
    for idx, row in enumerate(spec2.LEGAL):
        aid = row[0]
        legal_row = LEGAL_FIRST_ROW + idx
        app_row = APPLICABILITY_FIRST_ROW + idx
        # legal row carries the id
        if str(ws.cell(row=legal_row, column=1).value or "").strip() != aid:
            errors.append(f"{aid}: legal row {legal_row} holds "
                          f"{ws.cell(row=legal_row, column=1).value!r}")
            continue
        # applicability row references that legal row and carries the State formula
        a_val = str(ws.cell(row=app_row, column=1).value or "")
        if f"'18_LEGAL'!A{legal_row}" not in a_val:
            errors.append(f"{aid}: applicability row {app_row} col A = {a_val!r}")
        d_val = str(ws.cell(row=app_row, column=4).value or "")
        if "IF($B" not in d_val:
            errors.append(f"{aid}: applicability row {app_row} col D is not the State formula")
    if errors:
        print("WORKBOOK DRIFT DETECTED:")
        for e in errors[:20]:
            print("  ", e)
        raise SystemExit(1)
    print(f"workbook check OK: {len(spec2.LEGAL)} applicability rows verified")


if __name__ == "__main__":
    main()
