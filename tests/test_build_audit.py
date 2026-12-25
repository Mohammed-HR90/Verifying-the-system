#!/usr/bin/env python3
"""Smoke tests for the legal library."""
import json
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "src")
sys.path.insert(0, SRC)


def load_module(name, path):
    import importlib.util
    spec = importlib.util.spec_from_file_location(name, path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def norm(s):
    return re.sub(r"\s+", " ", s).strip()


def test_legal_modules_import():
    for f in ["legal_extra.py", "legal_extra2.py", "legal_extra3.py", "legal_extra4.py",
              "legal_extra5.py", "legal_extra6.py", "legal_extra7.py"]:
        m = load_module(f, os.path.join(SRC, f))
        assert m is not None


def test_ids_unique_across_all_legal():
    allids = []
    for f in ["legal_extra.py", "legal_extra2.py", "legal_extra3.py", "legal_extra4.py",
              "legal_extra5.py", "legal_extra6.py", "legal_extra7.py"]:
        m = load_module(f, os.path.join(SRC, f))
        for attr in dir(m):
            if attr.startswith("LEGAL"):
                v = getattr(m, attr)
                if isinstance(v, list):
                    for r in v:
                        if isinstance(r, tuple):
                            allids.append(r[0])
    assert len(allids) == len(set(allids)), "Duplicate IDs found"


DATA = os.path.join(ROOT, "src", "data")


def _load_source(name):
    path = os.path.join(DATA, name)
    assert os.path.exists(path), (
        f"Missing source fixture {path}; source exactness cannot run")
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def _source_exact(name, modname, attr):
    data = _load_source(name)
    m = load_module(modname, os.path.join(SRC, modname + ".py"))
    rows = getattr(m, attr)
    assert rows, f"{modname}.{attr} has no rows"
    for r in rows:
        key = str(r[3])
        assert key in data, f"Missing article {key} in {name} for {r[0]}"
        full = norm(data[key])
        ar = norm(r[6])
        if ar.endswith("\u2026"):
            ar = ar[:-1].strip()
        assert full.startswith(ar), f"Non-exact opening: {r[0]}"
    return len(rows)


def test_arabic_openings_exact_extra5():
    checked = _source_exact("law-148-2019.json", "legal_extra5", "LEGAL_EXTRA_5")
    print(f"Source exactness extra5: {checked} rows checked.")


def test_arabic_openings_exact_extra3():
    sources = (("L148-", "law-148-2019.json"),
               ("L2-", "law-2-2018.json"),
               ("L10-", "law-10-2018.json"))
    data = {prefix: _load_source(name) for prefix, name in sources}
    m = load_module("legal_extra3", os.path.join(SRC, "legal_extra3.py"))
    rows = m.LEGAL_EXTRA_3
    assert rows, "legal_extra3.LEGAL_EXTRA_3 has no rows"
    for r in rows:
        prefix = next((p for p, _ in sources if r[0].startswith(p)), None)
        assert prefix, f"Unknown source prefix for {r[0]}"
        src = data[prefix]
        key = str(r[3])
        assert key in src, f"Missing article {key} for {r[0]}"
        full = norm(src[key])
        ar = norm(r[6])
        if ar.endswith("\u2026"):
            ar = ar[:-1].strip()
        assert full.startswith(ar), f"Non-exact opening: {r[0]}"
    print(f"Source exactness extra3: {len(rows)} rows checked.")


def _require_workbook():
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    assert os.path.exists(wb_path), (
        "Workbook not built; run python3 src/build.py first")
    return wb_path


def _audit_probe(mutate_wb=None, mutate_dir=None, need_csv=False):
    """Copy the workbook (and CSV), apply one defect, run the audit."""
    wb_path = _require_workbook()
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        if need_csv:
            shutil.copyfile(os.path.join(ROOT, "out", "TRACEABILITY_MATRIX.csv"),
                            os.path.join(td, "TRACEABILITY_MATRIX.csv"))
        if mutate_wb is not None:
            wb = openpyxl.load_workbook(copy)
            mutate_wb(wb)
            wb.save(copy)
        if mutate_dir is not None:
            mutate_dir(td)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        rep = {}
        if os.path.exists(report):
            with open(report, encoding="utf-8") as fh:
                rep = json.load(fh)
        return proc.returncode, rep


def _legal_row(ws, lid):
    hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
    for r in range(5, ws.max_row + 1):
        if ws.cell(r, hdr["الكود / ID"]).value == lid:
            return r, hdr
    raise AssertionError(f"{lid} not found in 18_LEGAL")


def _hits(rep, area, *needles):
    return [e for e in rep.get("ERROR", [])
            if e.get("area") == area
            and all(n in e.get("msg", "") for n in needles)]


def test_summary_detects_arabic_without_arabic_text():
    """Arabic summary with no Arabic letters must trigger G-summary."""
    def mutate(wb):
        ws = wb["18_LEGAL"]
        r, hdr = _legal_row(ws, "L91-013")
        col = next(c for k, c in hdr.items()
                   if k and str(k).endswith("Summary AR"))
        ws.cell(r, col).value = "English only summary."
    rc, rep = _audit_probe(mutate)
    assert rc != 0, "audit passed with an Arabic summary that has no Arabic text"
    assert _hits(rep, "G-summary", "L91-013", "Arabic summary has no Arabic text"), (
        "G-summary did not flag L91-013 for missing Arabic text")


def test_summary_detects_missing_terminal_punctuation():
    """A summary cut off without terminal punctuation must trigger G-summary."""
    def mutate(wb):
        ws = wb["18_LEGAL"]
        r, hdr = _legal_row(ws, "L91-013")
        ws.cell(r, hdr["Summary EN"]).value = "This summary is cut off before the end"
    rc, rep = _audit_probe(mutate)
    assert rc != 0, "audit passed with a summary that has no terminal punctuation"
    assert _hits(rep, "G-summary", "L91-013", "ends without punctuation"), (
        "G-summary did not flag L91-013 for missing punctuation")


def test_ilo_placeholder_detects_generic_title():
    """Generic ILO title and 1 January date must trigger G-ilo-placeholder."""
    def mutate(wb):
        import datetime as dt
        ws = wb["18_LEGAL"]
        hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
        target = None
        for r in range(5, ws.max_row + 1):
            lid = str(ws.cell(r, hdr["الكود / ID"]).value or "")
            status = ws.cell(r, hdr["الحالة / Status"]).value
            if lid.startswith("ILO-") and status in ("In force", "Ratified by Egypt"):
                target = r
                break
        assert target is not None, "no ratified ILO row found in 18_LEGAL"
        ws.cell(target, hdr["Instrument EN"]).value = "ILO Convention C87"
    rc1, rep1 = _audit_probe(mutate)
    assert rc1 != 0, "audit passed with a generic ILO title"
    assert _hits(rep1, "G-ilo-placeholder", "generic ILO title"), (
        "G-ilo-placeholder did not flag the generic ILO title")


def test_ilo_placeholder_detects_1january_date():
    """A ratified ILO row with a 1 January From date must trigger G-ilo-placeholder."""
    def mutate(wb):
        import datetime as dt
        ws = wb["18_LEGAL"]
        hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
        target = None
        for r in range(5, ws.max_row + 1):
            lid = str(ws.cell(r, hdr["الكود / ID"]).value or "")
            status = ws.cell(r, hdr["الحالة / Status"]).value
            if lid.startswith("ILO-") and status in ("In force", "Ratified by Egypt"):
                target = r
                break
        assert target is not None, "no ratified ILO row found in 18_LEGAL"
        ws.cell(target, hdr["ساري من / From"]).value = dt.datetime(2020, 1, 1)
    rc, rep = _audit_probe(mutate)
    assert rc != 0, "audit passed with a 1 January date on a ratified ILO row"
    assert _hits(rep, "G-ilo-placeholder", "1 January placeholder date"), (
        "G-ilo-placeholder did not flag the 1 January date")
    assert _hits(rep, "G-ilo-placeholder", "1 January placeholder date"), (
        "G-ilo-placeholder did not flag the 1 January date")


def test_trace_csv_detects_stale_row():
    """An edited traceability CSV row must trigger N2-trace-csv."""
    def mutate_dir(td):
        import csv
        path = os.path.join(td, "TRACEABILITY_MATRIX.csv")
        with open(path, newline="", encoding="utf-8") as fh:
            rows = list(csv.reader(fh))
        rows[1][6] = rows[1][6] + " STALE"
        with open(path, "w", newline="", encoding="utf-8") as fh:
            csv.writer(fh).writerows(rows)
    rc, rep = _audit_probe(mutate_dir=mutate_dir, need_csv=True)
    assert rc != 0, "audit passed with a stale traceability CSV row"
    assert _hits(rep, "N2-trace-csv", "row(s) differ"), (
        "N2-trace-csv did not flag the edited CSV row")


def test_citation_completeness_detects_removed_citation():
    """Remove one bound citation on a copy and prove audit_atomic.py fails.

    TAX_PERSONAL_EXEMPTION v1 binds L91:13; L91-013 carries 20,000, which is a
    distinctive value. With the citation removed the L2-citation-completeness
    check must report L91-013 as uncited.
    """
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["04_PARAMS"]
        hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
        code_col = hdr["كود المعامل / Parameter"]
        cite_col = hdr["الاستشهاد المرتبط / Bound citation"]
        target = None
        for r in range(5, ws.max_row + 1):
            if ws.cell(r, code_col).value == "TAX_PERSONAL_EXEMPTION":
                target = r
                break
        assert target is not None, "TAX_PERSONAL_EXEMPTION row not found in 04_PARAMS"
        old = str(ws.cell(target, cite_col).value or "")
        assert "L91:13" in old, f"unexpected bound citation: {old!r}"
        ws.cell(target, cite_col).value = None
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after removing a bound citation"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "L2-citation-completeness"
                and "L91-013" in e.get("msg", "")]
        assert hits, "L2-citation-completeness did not flag the uncited article L91-013"


def test_source_hash_detects_text_change():
    """Change a legal row's source text and prove G-source-hash fires."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["18_LEGAL"]
        hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
        id_col = hdr["الكود / ID"]
        ar_col = [v for k, v in hdr.items() if k.endswith("Summary AR")][0]
        target = None
        for r in range(5, ws.max_row + 1):
            if ws.cell(r, id_col).value == "L91-013":
                target = r
                break
        assert target is not None
        ws.cell(target, ar_col).value = str(ws.cell(target, ar_col).value or "") + " X"
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after changing source text"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "G-source-hash" and "L91-013" in e.get("msg", "")]
        assert hits, "G-source-hash did not flag L91-013"


def test_id_contiguity_detects_mismatch():
    """Make an ID suffix disagree with its article number."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["18_LEGAL"]
        hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
        id_col = hdr["الكود / ID"]
        art_col = hdr["المادة / Article"]
        target = None
        for r in range(5, ws.max_row + 1):
            if ws.cell(r, id_col).value == "L91-013":
                target = r
                break
        assert target is not None
        ws.cell(target, art_col).value = 999
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after id/article mismatch"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "G-id-contiguity" and "L91-013" in e.get("msg", "")]
        assert hits, "G-id-contiguity did not flag L91-013"


def test_release_guard_detects_unbumped_sheet():
    """Adding a sheet without a version bump must raise."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import json
    import shutil
    import tempfile
    import openpyxl
    import build

    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        wb.create_sheet("ZZ_PROBE")
        base_path = os.path.join(td, "baseline.json")
        import json as _j
        with open(base_path, "w", encoding="utf-8") as fh:
            _j.dump({"version": build.spec.WB_VERSION,
                     "sheets": [s for s in wb.sheetnames if s != "ZZ_PROBE"]}, fh)
        old = build.RELEASE_BASELINE
        build.RELEASE_BASELINE = base_path
        try:
            try:
                build.release_guard(wb)
            except RuntimeError as e:
                assert "sheets changed" in str(e) or "added sheet" in str(e).lower() or "ZZ_PROBE" in str(e)
                return
            raise AssertionError("release_guard did not raise for added sheet")
        finally:
            build.RELEASE_BASELINE = old


def test_notes_detects_missing_header_note():
    """A table header without a comment must trigger O-notes."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["04_PARAMS"]
        # Find a header cell with a comment and strip it
        target_cell = None
        for c in range(1, ws.max_column + 1):
            if ws.cell(4, c).comment is not None:
                target_cell = ws.cell(4, c)
                break
        assert target_cell is not None, "No header cell with a comment found"
        target_cell.comment = None
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after removing a header note"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "O-notes"]
        assert hits, "O-notes did not fire for a header without a note"


def test_hard_range_detects_cross_sheet_range():
    """A formula with a hard-coded cross-sheet range must trigger B-ranges."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["04_PARAMS"]
        # Inject a formula with a hard-coded cross-sheet range into a free cell
        ws["Z99"] = "='18_LEGAL'!$A$5:$A$10"
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after injecting a hard-coded range"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "B-ranges"]
        assert hits, "B-ranges did not fire for a hard-coded cross-sheet range"


def test_toggle_detects_duplicate_code():
    """A duplicate toggle code must trigger H-toggles."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["03_TOGGLES"]
        # Find the first toggle row and duplicate its code in a new row
        ws.cell(5, 1).value = ws.cell(6, 1).value
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after duplicating a toggle code"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "H-toggles"]
        assert hits, "H-toggles did not fire for a duplicate toggle code"


def test_qa_detects_typed_result():
    """A typed (non-formula) QA result must trigger K-qa."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["28_QA_AUDIT"]
        # Find a row with a formula result and replace with a typed string
        for r in range(5, ws.max_row + 1):
            v = ws.cell(r, 1).value
            if v and not str(v).startswith("="):
                # Find the result column
                hdr = {ws.cell(4, c).value: c for c in range(1, ws.max_column + 1)}
                res_col = hdr.get("النتيجة / Result")
                if res_col:
                    ws.cell(r, res_col).value = "PASS"
                    break
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after typing a QA result"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "K-qa"]
        assert hits, "K-qa did not fire for a typed result"


def test_charset_detects_foreign_letter():
    """A foreign-script letter in a cell must trigger M-charset."""
    wb_path = os.path.join(ROOT, "out", "EG_HRIS_v2026.1.xlsx")
    if not os.path.exists(wb_path):
        raise AssertionError("Workbook not built; run python3 src/build.py first")
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    audit = os.path.join(SRC, "audit_atomic.py")
    with tempfile.TemporaryDirectory() as td:
        copy = os.path.join(td, "probe.xlsx")
        shutil.copyfile(wb_path, copy)
        wb = openpyxl.load_workbook(copy)
        ws = wb["04_PARAMS"]
        ws["Z99"] = "café"
        wb.save(copy)
        report = os.path.join(td, "report.json")
        proc = subprocess.run([sys.executable, audit, copy, report],
                              capture_output=True, text=True)
        assert proc.returncode != 0, "audit passed after injecting a foreign letter"
        rep = json.load(open(report, encoding="utf-8"))
        hits = [e for e in rep.get("ERROR", [])
                if e.get("area") == "M-charset"]
        assert hits, "M-charset did not fire for a foreign-script letter"


if __name__ == "__main__":
    test_legal_modules_import()
    test_ids_unique_across_all_legal()
    test_arabic_openings_exact_extra5()
    test_arabic_openings_exact_extra3()
    test_citation_completeness_detects_removed_citation()
    test_source_hash_detects_text_change()
    test_id_contiguity_detects_mismatch()
    test_release_guard_detects_unbumped_sheet()
    test_notes_detects_missing_header_note()
    test_hard_range_detects_cross_sheet_range()
    test_toggle_detects_duplicate_code()
    test_qa_detects_typed_result()
    test_charset_detects_foreign_letter()
    test_summary_detects_arabic_without_arabic_text()
    test_summary_detects_missing_terminal_punctuation()
    test_ilo_placeholder_detects_generic_title()
    test_trace_csv_detects_stale_row()
    print("All smoke tests passed (source exactness, citation completeness, "
          "and negative audit probes).")
