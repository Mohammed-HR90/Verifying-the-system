"""Post-build wiring.

Three jobs that cannot be expressed while a sheet is being authored:

1. Gate every module's calculations with its own feature flag (Applicability
   Rules): with the flag off the element stays defined but leaves the cycle.
2. Replace the placeholder "consumed by" text with the sheets that really read
   each toggle, so the registry can never claim a consumer it does not have.
3. Append the integrity checks that audit the two rules above.

No VBA, no hard-coded statutory value: gates are defined names, fallbacks are
0 or an explicit out-of-cycle label.
"""
import re

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.cell_range import MultiCellRange

from xlsxkit import (BOX, CALC_FILL, FONT, AMBER, note, section,
                     header_row, make_table)
import spec

OUT = '"N/A — OUT OF CYCLE / خارج الدورة"'
ZERO = "0"

# How many checks add_qa_checks appends after the authored table. sheets_qa
# reads it so the sheet title can state the real total instead of a typed number.
EXTRA_QA_COUNT = 8

# ---------------------------------------------------------------- gates ------
COMPLIANCE_GATES = {
    5: "MOD_COMPLIANCE", 6: "MOD_WORK_REGS", 7: "MOD_DISABILITY_QUOTA",
    8: "MOD_TRAINING_FUND", 9: "MOD_EMERGENCY_FUND", 10: "MOD_NURSERY",
    11: "MOD_UNION", 12: "MOD_EXPAT_QUOTA", 13: "MOD_MIN_WAGE_CHECK",
    14: "MOD_ANNUAL_INCREMENT", 15: "MOD_COMPLIANCE", 16: "MOD_INCIDENT_48H",
    17: "MOD_DOCUMENTS", 18: "MOD_DATA_PRIVACY",
}

ISO_GATES = {
    5: "MOD_WFP", 6: "MOD_WFP", 7: "MOD_ORG", 10: "MOD_WFP", 11: "MOD_WFP",
    12: "MOD_ORG", 13: "MOD_ORG", 14: "MOD_ORG", 15: "MOD_ORG",
    17: "MOD_PAYROLL", 18: "MOD_TRAINING", 20: "MOD_PAYROLL",
    21: "MOD_PAYROLL", 24: "MOD_WFP", 25: "MOD_WFP", 26: "MOD_WFP",
    28: "MOD_OSH", 29: "MOD_OSH", 30: "MOD_OSH", 32: "MOD_OSH",
    34: "MOD_ORG", 40: "MOD_COMPLIANCE", 41: "MOD_OFFBOARDING",
    42: "MOD_OFFBOARDING", 43: "MOD_RECRUITMENT", 44: "MOD_RECRUITMENT",
    47: "MOD_SUCCESSION", 49: "MOD_TRAINING", 50: "MOD_TRAINING",
    51: "MOD_TRAINING",
}


def _gate(ws, coord, toggle, fallback):
    """Wrap a calculation in its feature gate. Returns True when it is gated."""
    c = ws[coord]
    if not (isinstance(c.value, str) and c.value.startswith("=")):
        return False
    if f"T_{toggle}" in c.value:
        return True
    c.value = f"=IF(T_{toggle}=1,{c.value[1:]},{fallback})"
    return True


def _gate_col(ws, col, first, last, toggle, fallback):
    # Counts formula cells that stayed ungated; input cells are not targets.
    n = 0
    for r in range(first, last + 1):
        cell = ws[f"{col}{r}"]
        is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
        ok = _gate(ws, f"{col}{r}", toggle, fallback)
        if is_formula and not ok:
            n += 1
    return n


def _table_last(ws):
    """Last data row of the sheet's oldest table, read from its own ref.

    Employee registers grow; a typed row window such as 5..34 would silently
    stop gating the newest employee.
    """
    best = 0
    for t in ws.tables.values():
        ref = t.ref if hasattr(t, "ref") else str(t)
        head, foot = ref.split(":")
        if int("".join(ch for ch in head if ch.isdigit())) == 4:
            best = max(best, int("".join(ch for ch in foot if ch.isdigit())))
    return best or ws.max_row


def _table_bounds(ws, name):
    """First and last data row of a named table, read from its own ref."""
    ref = ws.tables[name].ref if hasattr(ws.tables[name], "ref") else str(ws.tables[name])
    head, foot = ref.split(":")
    return (int("".join(ch for ch in head if ch.isdigit())) + 1,
            int("".join(ch for ch in foot if ch.isdigit())))


def apply_gates(wb, reg):
    miss = 0
    # Compliance register: one gate per control (Applicability / Scoping Rules).
    for r, tog in COMPLIANCE_GATES.items():
        miss += 0 if _gate(wb["17_COMPLIANCE"], f"F{r}", tog, OUT) else 1
    # ISO 30414 metrics: module gate, then the reporting-module master gate.
    miss += _gate_col(wb["20_ISO30414"], "F", 5, 51, "MOD_ISO30414", OUT)
    for r, tog in ISO_GATES.items():
        miss += 0 if _gate(wb["20_ISO30414"], f"F{r}", tog, OUT) else 1
    # Recruitment, performance, 9-box, training ROI.
    miss += _gate_col(wb["21_RECRUITMENT"], "M", 5, 18, "MOD_RECRUITMENT", '"OUT OF CYCLE"')
    miss += _gate_col(wb["21_RECRUITMENT"], "J", 23, 37, "MOD_RECRUITMENT", ZERO)
    for col in ("G", "H", "I", "K"):
        miss += _gate_col(wb["22_PERFORMANCE"], col, 5, _table_last(wb["22_PERFORMANCE"]), "MOD_PERFORMANCE",
                          ZERO if col == "G" else '""')
    miss += _gate_col(wb["22_PERFORMANCE"], "J", 5, _table_last(wb["22_PERFORMANCE"]), "MOD_9BOX", '"OUT OF CYCLE"')
    miss += _gate_col(wb["23_TRAINING"], "J", 5, 16, "MOD_TRAINING_ROI", ZERO)
    # Offboarding pay elements.
    miss += _gate_col(wb["25_OFFBOARDING"], "I", 5, 12, "MOD_EOSB", ZERO)
    miss += _gate_col(wb["25_OFFBOARDING"], "K", 5, 12, "MOD_LEAVE_ENCASH", ZERO)
    # Notice pay is an input column, so the gate goes into the total row.
    ws = wb["25_OFFBOARDING"]
    for r in range(5, 13):
        c = ws[f"N{r}"]
        if isinstance(c.value, str) and c.value.startswith("=") and f"L{r}" in c.value and "T_MOD_NOTICE_PAY" not in c.value:
            c.value = c.value.replace(f"L{r}", f"IF(T_MOD_NOTICE_PAY=1,L{r},0)")
        else:
            miss += 1
    # Expat permits and quota.
    miss += _gate_col(wb["26_EXPATS"], "B", 12, 16, "MOD_EXPAT_QUOTA", ZERO)
    miss += _gate_col(wb["26_EXPATS"], "B", 17, 17, "MOD_EXPAT_QUOTA", '"OUT OF CYCLE"')
    miss += _gate_col(wb["26_EXPATS"], "I", 5, 6, "MOD_EXPAT_PERMIT", '"OUT OF CYCLE"')
    # Dossier completeness (onboarding) and document expiry.
    miss += _gate_col(wb["27_DOCS"], "M", 5, _table_last(wb["27_DOCS"]), "MOD_ONBOARDING", ZERO)
    # The expiry table's last row was outside the typed window 39..47, so one
    # document kept its status after MOD_DOCUMENTS was switched off.
    _d0, _d1 = _table_bounds(wb["27_DOCS"], "tblDocExpiry")
    miss += _gate_col(wb["27_DOCS"], "G", _d0, _d1, "MOD_DOCUMENTS", '"OUT OF CYCLE"')
    # Fringe benefits: other allowances stop entering gross when switched off.
    miss += _gate_col(wb["15_PAYROLL"], "J", 5, _table_last(wb["15_PAYROLL"]), "MOD_FRINGE_BENEFIT", ZERO)
    # The audit summary is authored gated by add_qa_checks, so there is nothing
    # to wrap here — the block did not exist yet when this ran before.
    # Loans and alimony are input columns; gate them inside total deductions.
    ws = wb["15_PAYROLL"]
    for r in range(5, _table_last(ws) + 1):
        c = ws[f"AB{r}"]
        if isinstance(c.value, str) and c.value.startswith("=") and "T_MOD_LOANS" not in c.value:
            c.value = re.sub(rf"(?<![A-Z0-9_])Y{r}(?![0-9])", f"IF(T_MOD_LOANS=1,Y{r},0)", c.value)
            c.value = re.sub(rf"(?<![A-Z0-9_])Z{r}(?![0-9])", f"IF(T_MOD_ALIMONY=1,Z{r},0)", c.value)
        else:
            miss += 1
    return miss


def add_blocks(wb, reg):
    """Visible, gated output blocks (relations KPIs, payroll outputs, modes)."""
    # --- 24_RELATIONS: gated case KPIs -----------------------------------
    ws = wb["24_RELATIONS"]
    r = 36
    section(ws, r, "رابعاً: مؤشرات علاقات العمل (كل مؤشر يخضع لمفتاح وحدته) | Relations KPIs, each gated by its module flag", 11)
    r += 1
    header_row(ws, r, ["المؤشر / Indicator", "القيمة / Value", "الوحدة / Module", "المفتاح / Gate", "الحالة / State"],
               [52, 16, 18, 26, 22], 24)
    r += 1
    rows = [
        ("حالات جزاء مغلقة / Closed disciplinary cases", '=COUNTIF($I$5:$I$12,"Closed")', "Relations", "MOD_DISCIPLINE"),
        ("تظلمات مغلقة / Closed grievances", '=COUNTIF($E$17:$E$22,"Closed")', "Relations", "MOD_GRIEVANCE"),
        ("تظلمات مفتوحة / Open grievances", '=COUNTIF($E$17:$E$22,"Open")', "Relations", "MOD_GRIEVANCE"),
        ("حوادث مسجلة / Recorded incidents", '=COUNTA($A$27:$A$32)', "HSE", "MOD_OSH"),
        ("إبلاغ خلال 48 ساعة / Reported within 48h", '=COUNTIF($G$27:$G$32,"Y")', "HSE", "MOD_INCIDENT_48H"),
        ("حالات تحرش مسجلة / Harassment cases recorded", '=COUNTIF($A$5:$A$12,"HR-*")', "Relations", "MOD_HARASSMENT"),
    ]
    first = r
    for label, formula, unit, tog in rows:
        ws.cell(row=r, column=1, value=label)
        inner = formula[1:] if formula.startswith("=") else formula
        c = ws.cell(row=r, column=2, value=f"=IF(T_{tog}=1,{inner},{ZERO})")
        c.fill = CALC_FILL
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=unit)
        ws.cell(row=r, column=4, value=tog)
        ws.cell(row=r, column=5, value=f'=IF(T_{tog}=1,"IN CYCLE / داخل الدورة","OUT / خارج الدورة")')
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).font = Font(name=FONT, size=8)
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    make_table(ws, f"A{first-1}:E{r-1}", "tblRelationsKPI")

    # --- 15_PAYROLL: gated statutory output readiness ---------------------
    ws = wb["15_PAYROLL"]
    r = 39
    section(ws, r, "المخرجات الرسمية (كل مخرج يخضع لمفتاحه) | Statutory outputs, each gated", 33)
    r += 1
    header_row(ws, r, ["المخرج / Output", "الحالة / Status", "المفتاح / Gate", "المسار / Downstream"],
               [34, 58, 26, 34], 24)
    r += 1
    outs = [
        ("ملف تحويل البنوك / Bank transfer file", "MOD_BANK_FILE",
         '=IF(T_MOD_BANK_FILE=1,"READY — "&COUNTIF(Payroll_Net,">0")&" transfers","OUT OF CYCLE / خارج الدورة")', "Bank"),
        ("نموذج الضرائب ETA / ETA payroll return", "MOD_ETA_EXPORT",
         '=IF(T_MOD_ETA_EXPORT=1,"READY — "&COUNTIF(Payroll_Tax,">0")&" taxpayers","OUT OF CYCLE / خارج الدورة")', "ETA"),
        ("نموذج التأمينات / NOSI form 2", "MOD_NOSI_EXPORT",
         '=IF(T_MOD_NOSI_EXPORT=1,"READY — "&COUNTIF(Payroll_NosiEE,">0")&" insured","OUT OF CYCLE / خارج الدورة")', "NOSI"),
        ("الترحيل المحاسبي / GL posting", "MOD_GL_POSTING",
         '=IF(T_MOD_GL_POSTING=1,SUM(Payroll_EmployerCost),"OUT OF CYCLE / خارج الدورة")', "GL / IFRS"),
    ]
    for label, tog, formula, path in outs:
        ws.cell(row=r, column=1, value=label)
        c = ws.cell(row=r, column=2, value=formula)
        c.fill = CALC_FILL
        ws.cell(row=r, column=3, value=tog)
        ws.cell(row=r, column=4, value=path)
        for cc in range(1, 5):
            ws.cell(row=r, column=cc).font = Font(name=FONT, size=8)
            ws.cell(row=r, column=cc).border = BOX
        r += 1

    # --- 07_COMPANY: single-profile lock ---------------------------------
    ws = wb["07_COMPANY"]
    r = ws.max_row + 2
    ws.cell(row=r, column=1, value="وضع الملف / Workbook profile mode").font = Font(name=FONT, bold=True, size=9)
    c = ws.cell(row=r, column=2, value=(
        '=IF(T_SYS_MULTI_COMPANY_PROFILE=1,'
        '"SINGLE-COMPANY MODE — wipe/load enabled / ملف شركة واحدة",'
        '"LOCKED — profile switching disabled / التبديل موقوف")'))
    c.fill = CALC_FILL
    c.font = Font(name=FONT, size=9)

    # --- 18_LEGAL: articles in the cycle ---------------------------------
    # The count must follow the table itself: the range was hard-coded to row 80
    # and silently stopped counting every instrument added after it.
    ws = wb["18_LEGAL"]
    legal_last = int(ws.tables["tblLegal"].ref.split(":")[-1][1:])
    r = ws.max_row + 2
    ws.cell(row=r, column=1, value="المواد داخل الدورة / Articles in cycle").font = Font(name=FONT, bold=True, size=9)
    c = ws.cell(row=r, column=2, value=(
        f'=IF(T_MOD_COMPLIANCE=1,COUNTA($A$5:$A${legal_last}),"OUT OF CYCLE / خارج الدورة")'))
    c.fill = CALC_FILL
    c.font = Font(name=FONT, size=9)


def fill_consumers(wb):
    """Write the real list of sheets that read each toggle into column K."""
    usage = {}
    for ws in wb.worksheets:
        if ws.title == "03_TOGGLES":
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    for m in re.findall(r"\bT_([A-Z0-9_]+)\b", c.value):
                        usage.setdefault(m, set()).add(ws.title)
    ws = wb["03_TOGGLES"]
    for r in range(5, 5 + len(spec.TOGGLES)):
        code = ws[f"A{r}"].value
        sheets = sorted(usage.get(code, set()))
        if sheets:
            shown = " · ".join(sheets[:6])
            if len(sheets) > 6:
                shown += f" (+{len(sheets) - 6})"
            ws[f"K{r}"] = shown
            ws[f"K{r}"].font = Font(name=FONT, size=7)
        else:
            ws[f"K{r}"] = "ORPHAN"
            ws[f"K{r}"].fill = PatternFill("solid", fgColor=AMBER)
            ws[f"K{r}"].font = Font(name=FONT, size=7, bold=True, color="9C0006")
    return usage


def add_qa_checks(wb, reg, info):
    """Append the checks that enforce gating, temporal data and display rules.

    Also owns the 28_QA_AUDIT summary block and the toggle consumption map:
    both must be written after every reading formula exists, otherwise the map
    reports a live flag as an orphan.
    """
    ws = wb["28_QA_AUDIT"]
    tbl = ws.tables["tblQA"]
    last = int(tbl.ref.split(":")[1][1:])
    new = [
        ("QA-31", "مفاتيح تفعيل بلا مستهلك", "Every feature flag is read by at least one formula",
         '=COUNTIF(Toggle_Consumed,"ORPHAN")', 0, "formula", "اربط المفتاح بمعادلة أو احذفه", "Feature flags"),
        ("QA-32", "معاملات بلا إصدار أو نافذة سريان", "Every statutory parameter has a version and effective window",
         '=SUMPRODUCT((Param_Version=0)+(Param_From="")+(Param_To=""))', 0, "formula", "أكمل الإصدار والتواريخ", "Versioning"),
        ("QA-33", "عناوين لا تتبع وضع العرض", "Every sheet title follows VIEW_MODE",
         info.get("title_miss", 0), 0, "structural", "أعد البناء", "Display"),
        ("QA-34", "بنود محسوبة بلا بوابة", "Every module calculation honours its feature flag",
         info.get("gate_miss", 0), 0, "structural", "أضف مفتاح التفعيل للمعادلة", "Feature flags"),
        ("QA-35", "فروق مفتوحة في مطابقة الدفع والتوريد",
         "No open variance or rounding adjustment in 34_PAY_RECON",
         '=IF(T_MOD_PAYROLL=1,COUNTIF(Recon_Status,"OPEN ITEM*")+COUNTIF(ReconAdj_Status,"OPEN*")'
         '+COUNTIF(ReconAdj_Status,"REVIEW*"),0)', 0, "formula",
         "سوّ الفرق أو افتح قيد تسوية", "Reconciliation"),
        ("QA-36", "مهل PDPL غير محققة",
         "Breach, data-subject and RoPA deadlines in 35_PDPL are all met",
         '=IF(T_MOD_DATA_PRIVACY=1,COUNTIF(Breach_Status,"LATE*")'
         '+COUNTIF(Breach_Subject_Status,"LATE*")'
         '+COUNTIF(DSR_Status,"OVERDUE*")+COUNTIF(DSR_Status,"LATE*")'
         '+COUNTIF(RoPA_Status,"INCOMPLETE*")+COUNTIF(RoPA_Status,"REVIEW DUE*"),0)', 0, "formula",
         "أغلق الاختراق/الطلب أو استكمل سجل المعالجة", "Privacy"),
        ("QA-37", "التزام الإجازات غير مطابق",
         "The monthly leave-liability ledger ties to the leave engine and the GL accrual",
         '=IF(T_MOD_LEAVE_LIABILITY=1,COUNTA(LeaveLiab_Emp)-COUNTIF(LeaveLiab_Status,"RECONCILED*")'
         '+IF(ABS(LeaveLiab_Variance)>P_LEAVE_LIABILITY_TOLERANCE_EGP,1,0),0)', 0, "formula",
         "راجع الأيام المأخوذة أو رصيد حساب الالتزام", "Leave"),
        ("QA-38", "أسطر مستندية غير مطابقة",
         "Every document line matches its voucher, bank and GL entry, and every exception is closed",
         '=IF(T_MOD_PAYROLL=1,COUNTA(LineMatch_Status)-COUNTIF(LineMatch_Status,"MATCHED*")'
         '-COUNTIF(LineMatch_Status,"ROUNDING*")'
         '+COUNTIF(LineAdj_Status,"OPEN*")+COUNTIF(LineAdj_Status,"REVIEW*"),0)', 0, "formula",
         "طابق المرجع أو افتح استثناءً وأغلقه", "Reconciliation"),
    ]
    if len(new) != EXTRA_QA_COUNT:
        raise RuntimeError(f"EXTRA_QA_COUNT={EXTRA_QA_COUNT} but {len(new)} checks are appended")
    r = last + 1
    for num, name, desc, value, expected, method, action, area in new:
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=desc)
        c = ws.cell(row=r, column=4, value=value)
        c.fill = CALC_FILL
        ws.cell(row=r, column=5, value=expected)
        ws.cell(row=r, column=6, value=f'=IF(D{r}=E{r},"PASS","FAIL")')
        ws.cell(row=r, column=7, value="formula (in-sheet)" if method == "formula" else "structural (build-time)")
        ws.cell(row=r, column=8, value=action)
        ws.cell(row=r, column=9, value=area)
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 3, 8)))
        r += 1
    new_last = r - 1
    tbl.ref = f"A4:I{new_last}"
    reg["QA_Check"] = f"'28_QA_AUDIT'!$B$5:$B${new_last}"
    reg["QA_Result"] = f"'28_QA_AUDIT'!$F$5:$F${new_last}"
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and f"F5:F{last}" in c.value:
                c.value = c.value.replace(f"F5:F{last}", f"F5:F{new_last}")
    # The conditional formatting was created before the extra checks were
    # appended, so it stopped at the old last row and the eight appended rows
    # never turned green or red. Repaint the whole table.
    cf = ws.conditional_formatting
    moved = []
    for block in list(cf):
        if str(block.sqref) in (f"F5:F{last}", f"F5:F{new_last}"):
            moved.extend(block.rules)
            cf._cf_rules.pop(block, None)  # the key is the range string
    for rule in moved:
        cf.add(f"F5:F{new_last}", rule)

    # The summary block has exactly one author: this function, which knows the
    # final extent of tblQA. It must sit clear of the table, so it starts two
    # rows below the last check.
    srow = new_last + 2
    ws.cell(row=srow, column=2, value="نسبة الفحوص الناجحة / QA pass rate").font = Font(name=FONT, bold=True, size=11)
    c = ws.cell(row=srow, column=4,
                value=f'=IF(T_SYS_QA_AUDIT=1,IFERROR(COUNTIF(F5:F{new_last},"PASS")/COUNTA(F5:F{new_last}),0),"AUDIT DISABLED / التدقيق موقوف")')
    c.number_format = "0.0%"
    c.font = Font(name=FONT, bold=True, size=12, color="1F3864")
    c.fill = CALC_FILL
    reg["QA_PassRate"] = f"'28_QA_AUDIT'!$D${srow}"
    ws.cell(row=srow + 1, column=2, value="درجة جودة البيانات / Data quality score").font = Font(name=FONT, bold=True, size=11)
    c2 = ws.cell(row=srow + 1, column=4,
                 value=f'=IF(T_SYS_QA_AUDIT=1,ROUND(COUNTIF(F5:F{new_last},"PASS")/COUNTA(F5:F{new_last})*100,1),"AUDIT DISABLED / التدقيق موقوف")')
    c2.number_format = '0.0"%"'
    c2.font = Font(name=FONT, bold=True, size=12, color="1F3864")
    c2.fill = CALC_FILL
    reg["DQ_Score"] = f"'28_QA_AUDIT'!$D${srow + 1}"
    note(ws, srow + 3, 9, "الفحوص 21–28 بنيوية تُنفَّذ وقت البناء (عدد الجداول والقوائم والتنسيقات والأسماء والمعادلات، وخلو الملف من VBA، وخلو محرك الرواتب من الثوابت). "
                         "هذه الفحوص لا يمكن التعبير عنها بمعادلة داخل Excel، لذلك تُملأ من أداة البناء ويُحفظ دليلها في 29_TEST_CERT.")
    fill_consumers(wb)
    return new_last


def shrink_long_urls(wb):
    """Show every URL in full instead of clipping it at the cell edge.

    A URL has no space, so wrap does nothing; the print export sliced the
    source column mid-path in 04_PARAMS. Shrink-to-fit scales the text down
    to the column width and leaves the hyperlink target untouched.
    """
    fixed = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if not (isinstance(c.value, str) and c.value.startswith("http")):
                    continue
                width = ws.column_dimensions[c.column_letter].width or 8.43
                if len(c.value) <= width * 1.05:
                    continue
                al = c.alignment.copy() if c.alignment else Alignment()
                al.shrink_to_fit = True
                al.wrap_text = False
                c.alignment = al
                fixed += 1
    return fixed


IDENT = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")


def dead_names(wb):
    """Names that no formula, validation, rule or other name reads.

    48 reference-layer names (Country_AR, Grade_PFrom, Holiday_Date ...) were
    created for blocks whose dropdowns read the *code* column by direct range,
    so nothing ever consumed the label columns: names in the Name Manager that
    look like a working API and are not. They are not deleted — they are made
    live by the directory that renders them (see name_directory).
    """
    names = set(wb.defined_names)
    used = set()

    def take(text, exclude=None):
        if not isinstance(text, str):
            return
        for tok in IDENT.findall(text):
            if tok in names and tok != exclude:
                used.add(tok)

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    take(c.value)
        for dv in ws.data_validations.dataValidation:
            take(dv.formula1)
        for block in ws.conditional_formatting:
            for rule in block.rules:
                for f in (rule.formula or []):
                    take(f)
    for name in names:
        if name.startswith("_xlnm"):
            continue
        for _sheet, ref in wb.defined_names[name].destinations:
            take(ref, exclude=name)

    return sorted(n for n in names if not n.startswith("_xlnm") and n not in used)


def name_directory(wb, names):
    """Render every otherwise-unused name so it can be proved to resolve.

    A defined name that nothing reads cannot be told apart from a broken one.
    The directory prints each name with its row count and its non-empty cell
    count, so a name pointing at a deleted sheet or an empty range shows 0 or
    an error instead of hiding in the Name Manager.
    """
    if not names:
        return 0
    ws = wb["00_READ_ME"]
    r = ws.max_row + 3
    section(ws, r, "دليل الأسماء المعرّفة — كل اسم يقرأ نطاقاً حقيقياً | "
                   "Defined-name directory — every name reads a real range", 9)
    r += 1
    header_row(ws, r, ["الاسم / Name", "الصفوف / Rows", "الخلايا الممتلئة / Non-empty",
                       "الحالة / Status"], [34, 12, 16, 30], 26)
    r += 1
    for name in names:
        ws.cell(row=r, column=1, value=name).font = Font(name=FONT, size=8)
        c = ws.cell(row=r, column=2, value=f"=ROWS({name})")
        c.number_format = "#,##0"
        c.fill = CALC_FILL
        c = ws.cell(row=r, column=3, value=f"=COUNTA({name})")
        c.number_format = "#,##0"
        c.fill = CALC_FILL
        ws.cell(row=r, column=4,
                value=f'=IF(AND(B{r}>0,C{r}>0),"LIVE / حي","EMPTY / فارغ — راجع الاسم")')
        for cc in range(1, 5):
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    return len(names)


def print_and_freeze(wb):
    """Give every sheet a frozen header, a print area and a header row to repeat."""
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.properties import PageSetupProperties

    frozen = printed = 0
    for ws in wb.worksheets:
        header_row_no = None
        for t in ws.tables.values():
            m = re.match(r"[A-Z]+(\d+)", t.ref.replace("$", ""))
            if m and int(m.group(1)) == 4:
                header_row_no = 4
                break
        if ws.freeze_panes is None:
            ws.freeze_panes = "A5" if header_row_no == 4 else "A2"
            frozen += 1
        had_area = bool(ws.print_area)
        last_col = get_column_letter(max(ws.max_column, 1))
        ws.print_area = f"A1:{last_col}{max(ws.max_row, 1)}"
        if not had_area:
            if header_row_no == 4:
                ws.print_title_rows = "4:4"
            ws.page_setup.orientation = "landscape" if ws.max_column > 10 else "portrait"
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
            printed += 1
    return frozen, printed


def run(wb, reg):
    """Gate every module and add the output blocks; returns QA evidence."""
    gate_miss = apply_gates(wb, reg)
    add_blocks(wb, reg)
    frozen, printed = print_and_freeze(wb)
    title_miss = 0
    for ws in wb.worksheets:
        v = ws["A1"].value
        if not (isinstance(v, str) and v.startswith("=") and "VIEW_MODE" in v):
            title_miss += 1
    return {"gate_miss": gate_miss, "title_miss": title_miss,
            "urls_shrunk": shrink_long_urls(wb),
            "frozen": frozen, "printed": printed}
