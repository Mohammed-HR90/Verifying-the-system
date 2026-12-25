#!/usr/bin/env python3
"""Arabic/English consistency check.

The Egypt HRIS library stores both Arabic and English text for every law article
and every statutory parameter.  A mismatched numeral or date between the two
language versions is a silent wrong answer in payroll/tax rows.

This script re-reads the built workbook and checks high-confidence mismatches:
- ISO dates that differ between the two languages, and numbers with three or
  more digits that appear as digits in one language's name but not the other
  (04_PARAMS names and 18_LEGAL instrument names);
- 18_LEGAL summaries: the Arabic summary must be Arabic, the English summary
  must be English, and both must end with punctuation (a cut-off summary is
  flagged as truncated).

Short numbers and phrasing differences (e.g. "5" vs "five") are ignored.
Summaries are paraphrases, so their numbers are not compared.

Usage:
    python3 src/check_ar_en_consistency.py out/EG_HRIS_v2026.1.xlsx

Exits with code 0 if all checks pass, 1 if any mismatch is found.
"""

import os
import re
import sys
from datetime import date as date_type

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))
from arabic import normalize as _norm_ar  # noqa: E402

TERMINAL_PUNCTUATION = (".", "؛", "…", ")", ":", "!", "?")
HEADING_LEAK = re.compile(
    r"(?:^|[.؛…]\s+|\d\s+)(?:الكتاب|الباب|الفصل)\s+"
    r"(?:الأول|الأولى|الثاني|الثانية|الثانى|الثالث|الثالثة|الرابع|الرابعة|"
    r"الخامس|الخامسة|السادس|السادسة|السابع|السابعة|الثامن|الثامنة|"
    r"التاسع|التاسعة|العاشر|العاشرة)(?:\s|$|[(.])"
)


def _extract_dates(text):
    dates = set()
    if not isinstance(text, str):
        return dates
    for m in re.finditer(r"\b(\d{4})-(\d{2})-(\d{2})\b", text):
        try:
            dates.add(date_type(int(m.group(1)), int(m.group(2)), int(m.group(3))))
        except ValueError:
            pass
    return dates


def _extract_multi_digit_numbers(text):
    """Extract numbers with 3+ digits from text (Arabic or English)."""
    if not isinstance(text, str):
        return set()
    norm = re.sub(r"(?<=\d),(?=\d{3}\b)", "", _norm_ar(text))
    return set(int(m.group(0)) for m in re.finditer(r"\d{3,}", norm))


def pair_findings(ar_text, en_text):
    """Return date and 3+ digit number mismatch strings for one AR/EN pair."""
    findings = []
    ar_text = str(ar_text or "")
    en_text = str(en_text or "")

    # Dates
    ar_dates = _extract_dates(ar_text)
    en_dates = _extract_dates(en_text)
    if ar_dates != en_dates:
        parts = []
        if ar_dates - en_dates:
            parts.append(f"Arabic-only dates: {sorted(ar_dates - en_dates)}")
        if en_dates - ar_dates:
            parts.append(f"English-only dates: {sorted(en_dates - ar_dates)}")
        if parts:
            findings.append("; ".join(parts))

    # Multi-digit numbers
    ar_nums = _extract_multi_digit_numbers(ar_text)
    en_nums = _extract_multi_digit_numbers(en_text)
    if ar_nums != en_nums:
        parts = []
        if ar_nums - en_nums:
            parts.append(f"Arabic-only nums: {sorted(ar_nums - en_nums)}")
        if en_nums - ar_nums:
            parts.append(f"English-only nums: {sorted(en_nums - ar_nums)}")
        if parts:
            findings.append("; ".join(parts))

    return findings


def _check_pair(label, ar_text, en_text):
    return [f"{label}: {f}" for f in pair_findings(ar_text, en_text)]


def summary_findings(ar_sum, en_sum):
    """Return problems with one AR/EN summary pair; empty list means good."""
    findings = []
    ar_sum = str(ar_sum or "").strip()
    en_sum = str(en_sum or "").strip()
    if not ar_sum or not en_sum:
        return ["empty summary"]
    if not re.search(r"[\u0600-\u06FF]", ar_sum):
        findings.append("Arabic summary has no Arabic text")
    if not re.search(r"[A-Za-z]", en_sum):
        findings.append("English summary has no English text")
    for lang, text in (("Arabic", ar_sum), ("English", en_sum)):
        if not text.endswith(TERMINAL_PUNCTUATION):
            findings.append(f"{lang} summary ends without punctuation (truncated)")
        elif text.split()[-1].strip(".)،؛") == "ال":
            findings.append(f"{lang} summary ends with a dangling article")
    if HEADING_LEAK.search(ar_sum):
        findings.append("Arabic summary ends with a section heading")
    return findings


def _check_summary(label, ar_sum, en_sum):
    return [f"{label}: {f}" for f in summary_findings(ar_sum, en_sum)]


def _table_bounds(ws, table_name):
    table = ws.tables.get(table_name)
    if table is not None:
        ref = table.ref if hasattr(table, "ref") else str(table)
        m = re.match(r"\$?[A-Z]+\$?(\d+):\$?[A-Z]+\$?(\d+)", ref.replace(" ", ""))
        if m:
            return int(m.group(1)) + 1, int(m.group(2))
    return 5, ws.max_row


def main():
    if len(sys.argv) < 2:
        print("Usage: python3 src/check_ar_en_consistency.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)

    wb_path = sys.argv[1]
    if not os.path.exists(wb_path):
        print(f"Workbook not found: {wb_path}", file=sys.stderr)
        sys.exit(2)

    wb = openpyxl.load_workbook(wb_path, data_only=True)
    findings = []

    # ------ 04_PARAMS: statutory parameters ------
    try:
        params_ws = wb["04_PARAMS"]
    except KeyError:
        print("Warning: 04_PARAMS sheet not found; skipping parameters check.", file=sys.stderr)
        params_ws = None

    if params_ws:
        phdr = {params_ws.cell(4, c).value: c for c in range(1, params_ws.max_column + 1)}
        p_code = phdr.get("كود المعامل / Parameter")
        p_ar_name = phdr.get("العربية")
        p_en_name = phdr.get("English")

        if p_code and p_ar_name and p_en_name:
            for r in range(5, params_ws.max_row + 1):
                pcode = params_ws.cell(r, p_code).value
                if not pcode or str(pcode).startswith("="):
                    continue
                pcode = str(pcode).strip()
                ar_name = params_ws.cell(r, p_ar_name).value
                en_name = params_ws.cell(r, p_en_name).value
                findings.extend(_check_pair(f"P{pcode}", ar_name, en_name))

    # ------ 18_LEGAL: instrument names and summaries ------
    try:
        legal_ws = wb["18_LEGAL"]
    except KeyError:
        legal_ws = None

    if legal_ws:
        hdr = {legal_ws.cell(4, c).value: c for c in range(1, legal_ws.max_column + 1)}
        id_col = hdr.get("الكود / ID")
        ar_instr_col = hdr.get("التشريع عربي / Instrument AR")
        en_instr_col = hdr.get("Instrument EN")
        ar_sum_col = hdr.get("الملخص عربي / Summary AR")
        en_sum_col = hdr.get("Summary EN")
        lo, hi = _table_bounds(legal_ws, "tblLegal")

        if id_col and ar_instr_col and en_instr_col:
            for r in range(lo, hi + 1):
                lid = legal_ws.cell(r, id_col).value
                if not lid or str(lid).startswith("="):
                    continue
                lid = str(lid).strip()
                ar_instr = legal_ws.cell(r, ar_instr_col).value
                en_instr = legal_ws.cell(r, en_instr_col).value
                # Skip applicability-engine rows (no Arabic instrument name).
                if not isinstance(ar_instr, str) or not re.search(r"[\u0600-\u06FF]", ar_instr):
                    continue
                findings.extend(_check_pair(f"L{lid}", ar_instr, en_instr))
                if ar_sum_col and en_sum_col:
                    ar_sum = legal_ws.cell(r, ar_sum_col).value
                    en_sum = legal_ws.cell(r, en_sum_col).value
                    findings.extend(_check_summary(f"S{lid}", ar_sum, en_sum))

    # ------ Report ------
    if findings:
        print(f"Arabic/English consistency check: {len(findings)} mismatch(es) found")
        for f in findings[:30]:
            print(f"  - {f}")
        if len(findings) > 30:
            print(f"  ... and {len(findings) - 30} more")
        sys.exit(1)
    print("Arabic/English consistency check: all fields match.")
    sys.exit(0)


if __name__ == "__main__":
    main()
