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


def build():
    os.makedirs(OUT_DIR, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    reg = {}

    # Named LAMBDA functions (G-05 closure): the repeated tax / NOSI / EOS
    # logic is encapsulated in workbook-scope lambda names (Excel 365, no VBA).
    # TAX: annual tax from a taxable amount, via the tier and bracket tables.
    reg["TAX"] = ("=LAMBDA(Amount) SUMPRODUCT((TaxB_Tier="
                   "SUMPRODUCT((Amount>=TaxTier_From)*(Amount<=TaxTier_To)*TaxTier_Tier))"
                   "*(Amount>TaxB_Lower)*((Amount<TaxB_Upper)*(Amount-TaxB_Lower)"
                   "+(Amount>=TaxB_Upper)*(TaxB_Upper-TaxB_Lower))*TaxB_Rate)")
    # NOSI: insurable base * rate.
    reg["NOSI"] = "=LAMBDA(Base,Rate) Base*Rate"
    # EOS_LOOKUP: end-of-service settlement of an employee id.
    reg["EOS_LOOKUP"] = "=LAMBDA(EmployeeID) XLOOKUP(EmployeeID,Separation_ID,Separation_EOSB,0,0)"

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

    # first save, then read the archive to prove there is no VBA project
    wb.save(OUT)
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
    wb.save(OUT)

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
