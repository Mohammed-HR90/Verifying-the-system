"""Draft a changelog entry from current counts, version, and git history.

Prints a template row for src/sheets_qa.py. Does not edit files.
When counts or baselines drift from the last committed state, the script
reports the drift so it can be recorded in the changelog.
"""

import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))

from spec import WB_VERSION


def legal_row_count():
    import openpyxl
    path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(path):
        return 0
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["18_LEGAL"]
    ref = ws.tables["tblLegal"].ref
    m = re.search(r"(\d+)$", ref.split(":")[-1])
    last = int(m.group(1)) if m else 4
    return max(0, last - 4)


def defined_name_count():
    import openpyxl
    path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(path):
        return 0
    wb = openpyxl.load_workbook(path)
    return len(wb.defined_names)


def table_column_count():
    import openpyxl
    path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(path):
        return 0
    wb = openpyxl.load_workbook(path)
    total = 0
    for ws in wb.worksheets:
        for tbl in ws.tables.values():
            ref = tbl.ref
            if ref and ":" in ref:
                from openpyxl.utils import range_boundaries
                min_col, min_row, max_col, max_row = range_boundaries(ref)
                total += (max_col - min_col + 1)
    return total


def formula_count():
    import openpyxl
    path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(path):
        return 0
    wb = openpyxl.load_workbook(path)
    count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    count += 1
    return count


def git_log_since_last_tag():
    """Get git log since the last version tag or commit touching counts."""
    try:
        result = subprocess.run(
            ["git", "log", "--oneline", "-20"],
            capture_output=True, text=True, cwd=ROOT,
        )
        if result.returncode == 0:
            return result.stdout.strip().splitlines()
    except FileNotFoundError:
        pass
    return []


def detect_drift():
    """Compare current counts against the baseline in RELEASE_BASELINE."""
    baseline_path = os.path.join(ROOT, "release_baseline.json")
    if not os.path.exists(baseline_path):
        return None
    try:
        with open(baseline_path, encoding="utf-8") as fh:
            baseline = json.load(fh)
    except (json.JSONDecodeError, OSError):
        return None
    current = {
        "legal_rows": legal_row_count(),
        "defined_names": defined_name_count(),
        "table_columns": table_column_count(),
        "formulas": formula_count(),
    }
    drift = {}
    for key in current:
        old = baseline.get(key)
        if old is not None and old != current[key]:
            drift[key] = (old, current[key])
    return drift


def main():
    lr = legal_row_count()
    dn = defined_name_count()
    tc = table_column_count()
    fc = formula_count()
    drift = detect_drift()

    print(f"WB_VERSION: {WB_VERSION}")
    print(f"Legal rows: {lr}")
    print(f"Defined names: {dn}")
    print(f"Table columns: {tc}")
    print(f"Formulas: {fc}")
    print()

    if drift:
        print("DRIFT DETECTED (counts changed since baseline):")
        for key, (old, new) in drift.items():
            print(f"  {key}: {old} -> {new}")
        print()

    commits = git_log_since_last_tag()
    if commits:
        print("Recent commits:")
        for c in commits[:10]:
            print(f"  {c}")
        print()

    print("Paste into src/sheets_qa.py (top changelog row):")
    print("(")
    print('    "CHANGELOG_ROW",')
    print('    "Short summary of the change.",')
    print('    "EN short summary of the change.",')
    print('    "HR + Legal",')
    print(f'    "18_LEGAL, src/..., out/SOURCE_REGISTRY.md",')
    print(")")


if __name__ == "__main__":
    main()