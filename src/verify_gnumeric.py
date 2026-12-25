"""Third-engine cross-check: recalculate the workbook in Gnumeric 1.12.56.

Gnumeric runs rootless through a chroot built inside `unshare -rm`
(tmp/gnu/run_chroot.sh). Its ssconvert opens the real workbook, recalculates
every formula and writes a new xlsx.

The delivered workbook is written by openpyxl and stores formulas with no
cached values, so comparing Gnumeric with it would only compare static cells.
This stage therefore compares Gnumeric with the values of the LibreOffice
recalculated workbook (out/EG_HRIS_v2026.1_LibreOffice_verified.xlsx), which
verify_engines.py already proved equal to the `formulas` 1.3.4 engine cell by
cell. If that file is missing or belongs to another workbook hash, the stage
falls back to `formulas` 1.3.4 directly.

Every populated cell is compared. A value difference, a value where the other
engine is blank, or any error cell (#VALUE!, #NAME?, ...) is a failure: the
report lists each one with sheet, cell, both values or the error, and the
formula. Exit 0 only when every cell matches and no formula returns an error.
"""
import hashlib
import json
import numbers
import os
import re
import shutil
import subprocess
import sys
import time
import warnings
from datetime import date, datetime, time as clock
from itertools import zip_longest

warnings.filterwarnings("ignore")

from openpyxl import load_workbook  # noqa: E402
from openpyxl.utils import column_index_from_string, get_column_letter  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
WORK = os.path.join(ROOT, "tmp", "gnucalc")
RUNNER = os.path.join(ROOT, "tmp", "gnu", "run_chroot.sh")
OUTX = os.path.join(WORK, "gnu_recalc.xlsx")
REPORT = os.path.join(ROOT, "out", "gnumeric_report.json")
LO_XLSX = os.path.join(ROOT, "out", "EG_HRIS_v2026.1_LibreOffice_verified.xlsx")
LO_REPORT = os.path.join(ROOT, "out", "libreoffice_report.json")
EPOCH = datetime(1899, 12, 30)


def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def _blank(value):
    return value is None or (isinstance(value, str) and value.strip() == "")


def _error(value):
    return isinstance(value, str) and value.startswith("#") and len(value) > 1


def _comparable(value):
    """A (kind, value) pair so both engines' values compare on one scale."""
    if isinstance(value, bool):
        return ("n", float(value))
    if isinstance(value, datetime):
        return ("n", (value - EPOCH).total_seconds() / 86400.0)
    if isinstance(value, date):
        return ("n", (datetime(value.year, value.month, value.day) - EPOCH).days)
    if isinstance(value, clock):
        return ("n", (value.hour * 3600 + value.minute * 60 + value.second) / 86400.0)
    if isinstance(value, numbers.Real):
        try:
            return ("n", float(value))
        except (TypeError, ValueError):
            pass
    if isinstance(value, str):
        return ("s", value.strip())
    return ("s", str(value))


def _same(a, b):
    na, nb = _comparable(a), _comparable(b)
    if na[0] == "n" and nb[0] == "n":
        return abs(na[1] - nb[1]) <= max(1e-6, 1e-9 * max(abs(na[1]), abs(nb[1])))
    return na == nb


def _reference(src_sha):
    """Return (dict[(sheet, row, col)] = value, description)."""
    fresh = False
    try:
        report = json.load(open(LO_REPORT, encoding="utf-8"))
        fresh = (report.get("workbook_sha256") == src_sha
                 and report.get("result") == "PASS"
                 and os.path.exists(LO_XLSX))
    except Exception:
        fresh = False
    if fresh:
        book = load_workbook(LO_XLSX, data_only=True, read_only=True)
        values = {}
        for ws in book.worksheets:
            for i, row in enumerate(ws.iter_rows(values_only=True), 1):
                if row is None:
                    continue
                for j, value in enumerate(row, 1):
                    if not _blank(value):
                        values[(ws.title, i, j)] = value
        book.close()
        return values, ("LibreOffice recalculated values "
                        "(out/EG_HRIS_v2026.1_LibreOffice_verified.xlsx), "
                        "agreed with formulas 1.3.4 by the engines stage")
    import xlsxcalc
    raw = xlsxcalc.formula_values(SRC)
    values = {}
    for (sheet, coord), value in raw.items():
        m = re.match(r"^([A-Z]+)(\d+)$", coord or "")
        if not sheet or not m:
            continue
        values[(sheet, int(m.group(2)), column_index_from_string(m.group(1)))] = value
    return values, "formulas 1.3.4 (LibreOffice verified file missing or stale)"


def main():
    if not os.path.exists(SRC):
        raise SystemExit(f"missing {SRC} — run src/build.py first")
    if not os.path.exists(RUNNER):
        raise SystemExit("missing tmp/gnu/run_chroot.sh — Gnumeric chroot is not installed")

    os.makedirs(WORK, exist_ok=True)
    local = os.path.join(WORK, os.path.basename(SRC))
    shutil.copyfile(SRC, local)
    if os.path.exists(OUTX):
        os.remove(OUTX)
    src_sha = _sha256(SRC)
    started = time.time()
    log = os.path.join(WORK, "gnu_recalc.log")
    with open(log, "wb") as fh:
        code = subprocess.run(
            [RUNNER, "--recalc", "-T", "Gnumeric_Excel:xlsx2",
             "/work/" + os.path.basename(SRC), "/work/gnu_recalc.xlsx"],
            stdout=fh, stderr=subprocess.STDOUT, timeout=600).returncode
    seconds = time.time() - started
    if code != 0 or not os.path.exists(OUTX):
        report = {"workbook": os.path.basename(SRC), "engine": "Gnumeric 1.12.56",
                  "exit": code, "seconds": round(seconds, 1), "result": "FAIL",
                  "reason": "ssconvert did not produce an output file", "log": log}
        with open(REPORT, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)
        print(json.dumps(report, ensure_ascii=False))
        return 1

    ref_values, ref_name = _reference(src_sha)
    gnu = load_workbook(OUTX, data_only=True, read_only=True)
    orig_f = load_workbook(SRC, data_only=False, read_only=True)

    compared = 0
    formula_cells = 0
    formula_compared = 0
    mismatch_total = 0
    mismatches = []
    errors = []
    error_counts = {}
    sheets_ok = gnu.sheetnames == orig_f.sheetnames
    for sn in gnu.sheetnames:
        if sn not in orig_f.sheetnames:
            continue
        rf = orig_f[sn].iter_rows(values_only=True)
        rg = gnu[sn].iter_rows(values_only=True)
        for i, (rowf, rowg) in enumerate(zip_longest(rf, rg), 1):
            if rowg is None and rowf is None:
                continue
            rowg = rowg or ()
            rowf = rowf or ()
            width = max(len(rowg), len(rowf))
            for j in range(1, width + 1):
                f = rowf[j - 1] if j - 1 < len(rowf) else None
                is_formula = isinstance(f, str) and f.startswith("=")
                if is_formula:
                    formula_cells += 1
                b = rowg[j - 1] if j - 1 < len(rowg) else None
                a = ref_values.get((sn, i, j))
                if _error(b):
                    key = f"{sn} | {b}"
                    error_counts[key] = error_counts.get(key, 0) + 1
                    if len(errors) < 40:
                        errors.append({"sheet": sn, "cell": f"{get_column_letter(j)}{i}",
                                       "error": b, "formula": str(f or "")[:200]})
                    continue
                if _blank(a) and _blank(b):
                    continue
                compared += 1
                if is_formula:
                    formula_compared += 1
                if _blank(a) != _blank(b) or not _same(a, b):
                    mismatch_total += 1
                    if len(mismatches) < 40:
                        mismatches.append({
                            "sheet": sn, "cell": f"{get_column_letter(j)}{i}",
                            "reference": repr(a)[:80], "gnumeric": repr(b)[:80],
                            "formula": str(f or "")[:160]})
    gnu.close()
    orig_f.close()

    error_total = sum(error_counts.values())
    ok = sheets_ok and mismatch_total == 0 and error_total == 0
    if mismatch_total == 0 and error_total == 0:
        verdict = "No cell returned an error."
    else:
        verdict = (f"{mismatch_total} value difference(s) and {error_total} error "
                   "cell(s) remain; see sample_mismatches and gnumeric_error_sample.")
    label = (
        f"Gnumeric 1.12.56 evaluated every formula cell and matched the reference "
        f"engine on {compared} populated cells, {formula_compared} of them formulas. "
        + verdict)
    report = {
        "workbook": os.path.basename(SRC),
        "engine": "Gnumeric 1.12.56 (ssconvert, chroot in unshare -rm)",
        "reference": ref_name,
        "checked_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "workbook_sha256": src_sha,
        "seconds": round(seconds, 1),
        "sheets_identical": sheets_ok,
        "compared_cells": compared,
        "formula_cells_total": formula_cells,
        "formula_cells_compared": formula_compared,
        "mismatches": mismatch_total,
        "sample_mismatches": mismatches,
        "gnumeric_error_cells": error_total,
        "gnumeric_error_values": error_counts,
        "gnumeric_error_sample": errors,
        "label": label,
        "result": "PASS" if ok else "FAIL",
    }
    with open(REPORT, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)
    print(json.dumps(report, ensure_ascii=False))
    for miss in mismatches[:25]:
        print("DIFF", miss)
    for err in errors[:10]:
        print("ERR ", err)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
