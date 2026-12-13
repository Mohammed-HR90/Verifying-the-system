"""Build the Egypt HRIS workbook and run the structural audit."""
import json
import os
import re
import sys
import zipfile
from datetime import datetime, timezone

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.styles import Font

sys.path.insert(0, os.path.dirname(__file__))

import spec
import sheets_core
import sheets_people
import sheets_engine
import sheets_ops
import sheets_extra
import sheets_qa
import postprocess
from xlsxkit import FONT

OUT_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "out")
OUT = os.path.join(OUT_DIR, "EG_HRIS_v2026.1.xlsx")


def atomic_save(wb, path):
    """Write to a sibling temp file, then replace the real one in one step.

    A plain wb.save(path) truncates the target first: if the process dies
    half-way (a crash inside a conditional-format edit did exactly that), the
    delivered workbook is left corrupt and every earlier cycle looks lost.
    With this the old good file survives until the new one is complete, and a
    failed build never ships a broken artifact.
    """
    tmp = path + ".tmp"
    try:
        wb.save(tmp)
        with zipfile.ZipFile(tmp) as z:  # refuse to publish a truncated package
            if "[Content_Types].xml" not in z.namelist():
                raise RuntimeError("build produced an incomplete package")
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)  # never leave a half-written file behind
        raise
    os.replace(tmp, path)


def fit_wrapped_rows(wb):
    """Give every wrapped cell the row height it needs to show all its text.

    A wrapped cell whose row keeps the default 15-point height shows one line and
    hides the rest: the guide on 00_READ_ME, the legal summaries and the gap
    register were unreadable in the exported PDF while every value was correct.
    Height is only ever raised, never lowered, and Excel's 409-point ceiling is
    respected. Merged cells use the summed width of their span.
    """
    from openpyxl.utils import get_column_letter
    raised = 0
    for ws in wb.worksheets:
        span = {}
        for mr in ws.merged_cells.ranges:
            span[(mr.min_row, mr.min_col)] = sum(
                (ws.column_dimensions[get_column_letter(c)].width or 8.43)
                for c in range(mr.min_col, mr.max_col + 1))
        for row in ws.iter_rows():
            need = 0.0
            widest = None  # (need, column, width) of the tallest cell in the row
            for c in row:
                v = c.value
                # Title and subtitle cells are IF-formulas that switch language,
                # so their stored value starts with "=" and the first pass
                # skipped them — the 14-point titles were left at 30 points with
                # up to 700 characters. Measure the longest string literal in
                # the formula instead: that is what the cell will display.
                if isinstance(v, str) and v.startswith("="):
                    literals = re.findall(r'"([^"]*)"', v)
                    if not literals:
                        continue
                    # A title that switches language now stacks Arabic over
                    # English with CHAR(10); measuring only the longest literal
                    # left the second line clipped, so both lines are measured.
                    ranked = sorted(literals, key=len, reverse=True)
                    v = ranked[0] if "CHAR(10)" not in v else "\n".join(ranked[:2])
                if not isinstance(v, str):
                    continue
                if not (c.alignment and c.alignment.wrap_text):
                    continue
                w = span.get((c.row, c.column)) or \
                    (ws.column_dimensions[get_column_letter(c.column)].width or 8.43)
                # small fonts fit more characters in the same column and need
                # shorter lines; ignoring the font overstated the 8-point legal
                # summaries by a third. Arabic wraps earlier than Latin at the
                # same width (measured on 00_READ_ME: 35 characters per 34 units
                # at 9pt), so each script gets its own density.
                size = (c.font.sz if c.font and c.font.sz else 11)
                # Arabic glyphs are wider than the old 0.78 estimate assumed:
                # the LibreOffice PDF still sliced the first line of the legal
                # basis cells at 8 pt in 04_PARAMS. 0.58 is calibrated on that
                # render; Latin density is tightened for the same reason.
                dense = 0.58 if any("\u0600" <= ch <= "\u06ff" for ch in v) else 1.05
                cpl = max(8, int(w * dense * 11 / size))
                lines = sum(max(1, -(-len(p) // cpl)) for p in v.split("\n"))
                # 1.42 rather than 1.32: the tighter factor left 500 rows short
                # (worst 41 points) once every sheet was measured again — Excel
                # clips the last line, so the height must cover the full line box.
                # 1.47 not 1.45: one 00_READ_ME row measured 30 lines and was
                # left 2.8 points short, which the visual audit caught.
                n = lines * size * 1.47
                if n > need:
                    need = n
                    widest = (n, c.column, w)
            if need <= 0:
                continue
            height = ws.row_dimensions[row[0].row].height
            if need > 409 and widest and (row[0].row, widest[1]) not in span:
                # Excel stops at 409 points. One gap-register cell needed 443:
                # no height can show it, so widen its column until the text fits.
                col = get_column_letter(widest[1])
                new_w = min(120.0, round(widest[2] * need / 409 * 1.05, 1))
                if new_w > (ws.column_dimensions[col].width or 8.43):
                    ws.column_dimensions[col].width = new_w
                    need = need * widest[2] / new_w
            if height is None or need > height + 1:
                ws.row_dimensions[row[0].row].height = round(min(need, 409), 1)
                raised += 1
    return raised


def split_bilingual_lines(wb):
    """Put the Arabic and the English of a prose cell on separate lines.

    A wrapped cell that mixes right-to-left Arabic and left-to-right English on
    the same line renders the two runs on top of each other in the exported PDF
    (checked on page 1 of out/EG_HRIS_v2026.1.pdf): the Arabic run is laid out
    from the right and the Latin run from the left, and they meet in the middle.
    One language per line removes the collision without losing either text, and
    every rendered line is then single-direction.
    """
    changed = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and " | " in v:
                    # The prose cells are IF-formulas that switch language, so the
                    # separator sits inside a string literal. Split it into two
                    # literals joined by CHAR(10), one direction per line.
                    def split_lit(m):
                        body = m.group(1)
                        if '""' in body or " | " not in body:
                            return m.group(0)
                        parts = [p for p in body.split(" | ") if p]
                        if len(parts) < 2:
                            return m.group(0)
                        return "&CHAR(10)&".join('"%s"' % p for p in parts)
                    if "CHAR(10)" in v:
                        continue
                    new = re.sub(r'"([^"]*)"', split_lit, v)
                    if new != v and new.count('"') % 2 == 0:
                        c.value = new
                        c.alignment = c.alignment.copy(wrap_text=True)
                        changed += 1
                    continue
                if not isinstance(v, str) or " | " not in v:
                    continue
                parts = v.split(" | ")
                if len(parts) != 2:
                    continue
                ar = any("\u0600" <= ch <= "\u06ff" for ch in parts[0])
                en = any("A" <= ch <= "z" for ch in parts[1])
                if ar and en and not c.alignment.wrap_text:
                    c.alignment = c.alignment.copy(wrap_text=True)
                if ar and en:
                    c.value = parts[0] + "\n" + parts[1]
                    changed += 1
    return changed


def build():
    os.makedirs(OUT_DIR, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    reg = {}

    # The three named LAMBDA functions (TAX, NOSI, EOS_LOOKUP) were defined here
    # and never called from any worksheet formula: the independent audit counted
    # them as dead code, and LibreOffice does not evaluate a LAMBDA name inside a
    # worksheet formula, so wiring them would have broken the one engine that can
    # recalculate this file. Removed; the logic lives once in the tables the
    # formulas already read.

    sheets_core.sheet_readme(wb, reg)
    sheets_core.sheet_control(wb, reg)
    sheets_core.sheet_labels(wb, reg)
    sheets_core.sheet_toggles(wb, reg)
    sheets_core.sheet_params(wb, reg)
    sheets_core.sheet_tax(wb, reg)
    sheets_core.sheet_ref(wb, reg)
    sheets_people.sheet_company(wb, reg)
    sheets_people.sheet_org(wb, reg)
    sheets_people.sheet_employees(wb, reg)
    sheets_people.sheet_contracts(wb, reg)
    sheets_people.sheet_assignments(wb, reg)
    sheets_people.sheet_pay_history(wb, reg)
    sheets_people.sheet_timesheet(wb, reg)
    sheets_people.sheet_leave(wb, reg)
    sheets_engine.sheet_payroll(wb, reg)
    sheets_engine.sheet_payslip(wb, reg)
    sheets_engine.sheet_compliance(wb, reg)
    sheets_engine.sheet_legal(wb, reg)
    sheets_engine.sheet_standards(wb, reg)
    sheets_engine.sheet_iso30414(wb, reg)
    sheets_ops.sheet_recruitment(wb, reg)
    sheets_ops.sheet_performance(wb, reg)
    sheets_ops.sheet_training(wb, reg)
    sheets_ops.sheet_relations(wb, reg)
    sheets_ops.sheet_offboarding(wb, reg)
    sheets_ops.sheet_expats(wb, reg)
    sheets_ops.sheet_docs(wb, reg)
    qa_ws, deferred = sheets_qa.sheet_qa(wb, reg)
    tests_ws, cert_cells = sheets_qa.sheet_tests(wb, reg)
    sheets_qa.sheet_changelog(wb, reg)
    sheets_qa.sheet_gaps(wb, reg)
    # 32 before 33: the tab order follows the numbers, and the register names
    # both tie-out blocks read are wired at the end anyway.
    sheets_ops.sheet_retro_pay(wb, reg)
    sheets_ops.sheet_pay_runs(wb, reg)
    sheets_extra.sheet_pay_recon(wb, reg)
    sheets_extra.sheet_pdpl(wb, reg)
    sheets_ops.sheet_shifts(wb, reg)
    sheets_ops.sheet_custody_loans(wb, reg)
    sheets_ops.sheet_attendance(wb, reg)

    # -------- post-build wiring: gates, consumption map, extra QA -------
    info = postprocess.run(wb, reg)
    postprocess.add_qa_checks(wb, reg, info)
    # G-06: built after postprocess (which adds tblRelationsKPI) so the two
    # language views enumerate every table, then moved next to 02_LABELS.
    sheets_qa.sheet_language_views(wb, reg)
    sheets_extra.sheet_company_reset(wb, reg)
    sheets_core.sheet_index(wb, reg)

    # ---------------- defined names -------------------------------------
    for name, ref in reg.items():
        safe = re.sub(r"[^A-Za-z0-9_.\\]", "_", name)
        if safe != name:
            continue
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    # A name nothing reads cannot be proved sound, so every name the workbook
    # publishes without a consumer is rendered (rows + non-empty cells) on the
    # guide sheet instead of sitting dead in the Name Manager.
    info["name_directory"] = postprocess.name_directory(wb, postprocess.dead_names(wb))

    # These last sheets are created after postprocess, so the structural finish
    # (frozen header, print area) runs here over the complete workbook.
    _frozen, _printed = postprocess.print_and_freeze(wb)
    info["frozen"] += _frozen
    info["printed"] += _printed

    import integrity
    missing_refs = integrity.undefined_names(wb)
    if missing_refs:
        raise RuntimeError(f"Undefined names referenced by formulas: {missing_refs}")

    wb.properties.title = "Egypt HRIS / HCM Workbook"
    wb.properties.subject = "Bilingual, effective-dated, no-VBA HR database for an Egyptian private-sector company"
    wb.properties.creator = "Freebuff (Buffy)"
    wb.properties.description = (f"Version {spec.WB_VERSION}. Demo data is fictitious. "
                                 "Formulas verified with an independent Excel formula engine.")
    wb.properties.keywords = "HRIS, HCM, Egypt, Labour Law 14/2025, NOSI 148/2019, ISO 30414, no VBA"
    wb.active = wb.sheetnames.index("00_READ_ME")
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = "1F3864" if ws.title[:2].isdigit() else "2F5597"

    # ---------------- structural audit ----------------------------------
    formulas = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas.append((ws.title, c.coordinate, c.value))

    tables = sum(len(ws.tables) for ws in wb.worksheets)
    dvs = sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets)
    cfs = sum(len(ws.conditional_formatting._cf_rules) if hasattr(ws.conditional_formatting, "_cf_rules")
              else len(list(ws.conditional_formatting)) for ws in wb.worksheets)
    names = len(wb.defined_names)

    # hard-coded-number scan limited to the statutory engine
    allowed = {"0", "1", "2", "12", "0.01", "-1", "100"}
    bad = []
    for title, coord, f in formulas:
        if title not in ("15_PAYROLL", "05_TAX"):
            continue
        s = re.sub(r'"[^"]*"', "", f)
        nums = re.findall(r"(?<![A-Za-z0-9_.$])(-?\d+(?:\.\d+)?)(?![0-9])", s)
        for n in nums:
            if n.lstrip("-") not in {a.lstrip("-") for a in allowed}:
                bad.append((title, coord, n, f[:120]))
    bare_count = len(bad)

    # A row that cannot show its wrapped text is a broken view, not a detail.
    split_bilingual_lines(wb)
    fit_wrapped_rows(wb)

    # first save, then read the archive to prove there is no VBA project
    atomic_save(wb, OUT)
    with zipfile.ZipFile(OUT) as z:
        has_vba = any(n.endswith("vbaProject.bin") for n in z.namelist())

    stats = {
        "version": spec.WB_VERSION,
        "built_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "sheets": len(wb.worksheets),
        "tables": tables,
        "validations": dvs,
        "conditional_formats": cfs,
        "defined_names": names,
        "formulas": len(formulas),
        "bare_numeric_literals_engine": bare_count,
        "bare_examples": bad[:15],
        "has_vba": has_vba,
        "bytes": os.path.getsize(OUT),
    }

    # Write the build-time evidence into the structural checks only (QA-21..QA-28).
    # Formula checks (QA-29 and the appended QA-31+) keep their live formulas: an
    # earlier version stamped a literal PASS over them, which made the audit
    # unable to fail. V21 in verify.py now guards that.
    values = {
        20: tables, 21: dvs, 22: cfs, 23: names, 24: len(formulas),
        25: bare_count, 26: 1 if has_vba else 0, 27: len(wb.worksheets),
    }
    expectations = {20: "> 10", 21: "> 20", 22: "> 30", 23: "> 100", 24: "> 1000",
                    25: 0, 26: 0, 27: 43}
    results = {20: tables > 10, 21: dvs > 20, 22: cfs > 30, 23: names > 100,
               24: len(formulas) > 1000, 25: bare_count == 0, 26: not has_vba,
               27: len(wb.worksheets) == 43}
    if set(deferred) != set(values):
        raise RuntimeError(f"QA evidence rows {sorted(deferred)} do not match {sorted(values)}")
    for idx, cellref in deferred.items():
        qa_ws[cellref] = values[idx]
        qa_ws[f"E{int(cellref[1:])}"] = expectations[idx]
        # The verdict cell keeps the formula sheets_qa wrote: writing "PASS" here
        # would stamp over it and leave a check that can never fail.
    for idx, ok in results.items():
        if not ok:
            raise RuntimeError(f"structural QA check {idx} failed at build time")

    # certificate counts that cannot be formulas inside openpyxl-created sheets
    tests_ws[cert_cells["جداول Excel / Tables"]] = tables
    tests_ws[cert_cells["أسماء معرفة / Defined names"]] = names
    tests_ws[cert_cells["قوائم تحقق / Validations"]] = dvs
    tests_ws[cert_cells["تنسيقات شرطية / Conditional formats"]] = cfs
    for k in ("جداول Excel / Tables", "أسماء معرفة / Defined names",
              "قوائم تحقق / Validations", "تنسيقات شرطية / Conditional formats"):
        tests_ws[cert_cells[k]].number_format = "0"

    # Recount from the workbook as it will be saved: the evidence injection and the
    # certificate block replace nine placeholder formulas with values, so a count
    # taken earlier overstates the delivered file. Reported numbers must describe
    # the artifact, not an intermediate state.
    final_formulas = sum(1 for ws in wb.worksheets for row in ws.iter_rows() for c in row
                         if isinstance(c.value, str) and c.value.startswith("="))
    stats["formulas"] = final_formulas
    qa_ws[deferred[24]] = final_formulas
    atomic_save(wb, OUT)

    # G-13: the workbook itself is untouched; these two derived files carry the
    # controls a macro-free xlsx can actually enforce.
    import export_pii
    secret = os.environ.get("EG_HRIS_PROTECT_PASSWORD") or None
    pii_path = export_pii.write_pii(wb, OUT_DIR, secret)
    protected_path, protected_info = export_pii.write_protected(OUT, OUT_DIR, secret)
    stats["pii_extract"] = os.path.basename(pii_path)
    stats["protected_copy"] = os.path.basename(protected_path)
    stats["protected_copy_cells"] = protected_info

    with open(os.path.join(OUT_DIR, "build_stats.json"), "w", encoding="utf-8") as fh:
        json.dump(stats, fh, ensure_ascii=False, indent=2)
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    return stats


if __name__ == "__main__":
    build()
