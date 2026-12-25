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
    27: "MOD_SHIFTS", 28: "MOD_SHIFTS", 29: "MOD_SHIFTS",
    30: "MOD_ONBOARDING", 31: "MOD_COMPLIANCE",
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


LOOKUP_RE = re.compile(r"\b(?:MATCH|VLOOKUP|HLOOKUP|XLOOKUP)\s*\(")


def guard_lookup_errors(wb):
    """Wrap unguarded lookup formulas so an empty/cut roster cannot flood #N/A.

    A cleared roster or a missing employee ID used to leave raw INDEX/MATCH
    formulas exposed. In Excel that produces hundreds of #N/A cells. The guard
    keeps the same result when the key exists and returns a blank or zero when
    it does not. Formulas that already carry IFERROR/IFNA, or that test for
    errors with ISNUMBER/ISNA/ISERROR, are left unchanged.
    """
    changed = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                up = v.upper()
                if not LOOKUP_RE.search(v):
                    continue
                if any(tok in up for tok in ("IFERROR", "IFNA", "ISNUMBER", "ISNA", "ISERROR")):
                    continue
                text_result = ("&" in v or "TEXT(" in up or "EMPLOYEE_NAME" in up
                               or "EMPLOYEE_JOB" in up or "LABEL_" in up)
                fallback = '""' if text_result else "0"
                c.value = f"=IFERROR({v[1:]},{fallback})"
                changed += 1
    return changed


def _table_bounds_map(wb):
    """Return [(sheet, table_name, min_col, max_col, min_row, max_row)] for every table."""
    from openpyxl.utils import range_boundaries
    rows = []
    for ws in wb.worksheets:
        for tname, t in ws.tables.items():
            rng = t.ref if hasattr(t, "ref") else str(t)
            try:
                min_col, min_row, max_col, max_row = range_boundaries(rng.replace("$", ""))
            except Exception:
                continue
            rows.append((ws.title, tname, min_col, max_col, min_row, max_row))
    return rows


def _name_consumers(wb, tables):
    """Map (sheet, table, column_index) -> defined names that read that table column."""
    from collections import defaultdict
    from openpyxl.utils import column_index_from_string
    out = defaultdict(set)
    for name, dn in wb.defined_names.items():
        txt = getattr(dn, "attr_text", "") or ""
        m = re.match(r"^([A-Za-z0-9_]+)\[", txt)
        if m:
            tname = m.group(1)
            for (sheet, tn, c0, c1, _r0, _r1) in tables:
                if tn == tname:
                    for ci in range(c0, c1 + 1):
                        out[(sheet, tn, ci)].add(name)
            continue
        m = re.match(r"^(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u0600-\u06FF.]+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$", txt)
        if not m:
            continue
        sheet = (m.group(1) or "").replace("''", "'") or m.group(2)
        c0 = column_index_from_string(m.group(3))
        r0 = int(m.group(4))
        c1 = column_index_from_string(m.group(5)) if m.group(5) else c0
        r1 = int(m.group(6)) if m.group(6) else r0
        if c1 < c0:
            c0, c1 = c1, c0
        for (s, tn, tc0, tc1, tr0, tr1) in tables:
            if s != sheet:
                continue
            if r0 >= tr0 and r1 <= tr1:
                for ci in range(max(c0, tc0), min(c1, tc1) + 1):
                    out[(s, tn, ci)].add(name)
    return out


def add_atom_notes(wb):
    """Give every table header cell a note that explains the atom it heads.

    The brief asks every column to know itself: its role, whether the user types
    in it or it is a formula, and which defined names read it. An Excel note
    (the no-VBA comment that travels with the saved file) is written on every
    table header from the real table, the real cell fill and the real defined
    names, so the text cannot drift from the workbook. Existing notes are kept.
    """
    from openpyxl.comments import Comment
    tables = _table_bounds_map(wb)
    consumers = _name_consumers(wb, tables)
    added = 0
    for (sheet, tname, c0, c1, r0, r1) in tables:
        ws = wb[sheet]
        for ci in range(c0, c1 + 1):
            c = ws.cell(r0, ci)
            if c.comment is not None:
                continue
            role_ar, role_en = "مرجع/بيان — يُقرأ ولا يُكتب", "Reference/data — read, not typed"
            for r in range(r0 + 1, min(r1, r0 + 4) + 1):
                d = ws.cell(r, ci)
                if isinstance(d.value, str) and d.value.startswith("="):
                    role_ar = "محسوب بمعادلة — لا تكتب فيه"
                    role_en = "Calculated by formula — do not type in it"
                    break
                fill = ""
                try:
                    fill = str(d.fill.fgColor.rgb or "")
                except Exception:
                    pass
                if fill.upper().endswith("FFF2CC"):
                    role_ar = "مدخل — اكتب القيمة في الخلايا الصفراء"
                    role_en = "Input — type the value in the yellow cells"
                    break
            hdr = c.value
            if isinstance(hdr, str) and hdr.startswith("="):
                lits = re.findall(r'"([^"]*)"', hdr)
                hdr = next((s for s in lits if " | " in s), lits[0] if lits else tname)
            who = sorted(consumers.get((sheet, tname, ci), ()))
            read_by = ", ".join(who[:10]) + (" …" if len(who) > 10 else "") if who else "—"
            text = (f"{sheet} · {tname}\n"
                    f"العمود / Column: {hdr}\n"
                    f"الدور / Role: {role_ar}\n"
                    f"{role_en}\n"
                    f"تقرأه الأسماء / Read by names: {read_by}")
            cm = Comment(text, "EG HRIS")
            cm.width = 380
            cm.height = 180
            c.comment = cm
            added += 1
    return added


ATOM_HEADERS = [
    "النوع / Kind", "الذرة / Atom", "الورقة / Sheet", "الجدول / Table",
    "العمود / Column", "التعريف / Definition", "عدد الخلايا القارئة / Reader cells",
    "الأوراق القارئة / Read in sheets", "الحالة / Status",
    "يُقرأ عبر الأسماء / Read through names",
]
ATOM_KIND_NAME = "DEFINED NAME / اسم معرف"
ATOM_KIND_COL = "TABLE COLUMN / عمود جدول"
DIR_ONLY = "NAME DIRECTORY ONLY / دليل الأسماء فقط"


def _clean_header(v):
    if isinstance(v, str) and v.startswith("="):
        lits = re.findall(r'"([^"]*)"', v)
        return next((s for s in lits if " | " in s), lits[0] if lits else "")
    return str(v or "")


def atom_readers(wb):
    """Re-derive, from the formulas, who reads each defined name and table column.

    Used by the builder and by audit_atomic (independently). A directory row
    (=ROWS(name) or =COUNTA(name) alone in a cell) displays a name, it does not
    consume it, so it is skipped.
    """
    from collections import defaultdict
    tables = _table_bounds_map(wb)
    names = {n for n in wb.defined_names if not n.startswith("_xlnm")}
    col_headers = {}
    for (sheet, tn, c0, c1, r0, _r1) in tables:
        ws = wb[sheet]
        for ci in range(c0, c1 + 1):
            col_headers[(tn, ci)] = _clean_header(ws.cell(r0, ci).value)
    by_name = defaultdict(set)
    by_col = defaultdict(set)
    folder = re.compile(r"^=(ROWS|COUNTA)\(([^()]+)\)$")
    ident = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")
    table_cols = defaultdict(list)
    for (tn, ci), h in col_headers.items():
        if h:
            table_cols[tn].append((ci, h))
    for ws in wb.worksheets:
        if ws.title == "99_INDEX":
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or not v.startswith("="):
                    continue
                fm = folder.match(v.strip())
                if fm and fm.group(2).strip() in names:
                    continue
                cell = (ws.title, c.coordinate)
                for tok in set(ident.findall(v)):
                    if tok in names:
                        by_name[tok].add(cell)
                for tn, cols in table_cols.items():
                    if tn + "[" not in v:
                        continue
                    for ci, h in cols:
                        if h in v:
                            by_col[(tn, ci)].add(cell)
    return tables, by_name, by_col, col_headers


def add_atom_map(wb):
    """Append the atom dependency network to 99_INDEX (plain block, no table).

    One row per defined name and one row per table column: what it is, where it
    lives, how many formula cells read it, in which sheets, and whether it is
    read at all. Computed from the finished workbook so it cannot drift, and
    checked cell by cell by audit_atomic (P-atommap).
    """
    from openpyxl.comments import Comment
    tables, by_name, by_col, col_headers = atom_readers(wb)
    consumers = _name_consumers(wb, tables)
    dead = set(dead_names(wb))
    ws = wb["99_INDEX"]
    r = ws.max_row + 3
    section(ws, r, "شبكة ترابط الذرات — كل اسم معرف وكل عمود جدول: من يقرأه وأين | "
                   "Atom dependency network — every defined name and table column: who reads it and where", 10)
    r += 1
    header_row(ws, r, ATOM_HEADERS, [16, 46, 22, 22, 40, 44, 12, 40, 26, 30], 44)
    helps = [
        "نوع الذرة: اسم معرف في Name Manager أو عمود في جدول Excel. | The atom kind: a defined name or a table column.",
        "الذرة نفسها: اسم المعرف، أو اسم الجدول والعمود بين قوسين. | The atom itself.",
        "الورقة التي يقع فيها الهدف. | Sheet where the target lives.",
        "الجدول الذي يقع فيه العمود، أو شرطة. | Table that owns the column, or a dash.",
        "نص رأس العمود. | The column header text.",
        "نطاق الاسم كما هو في Name Manager (مختصر). | The name's target as stored (shortened).",
        "عدد خلايا المعادلات التي تقرأ الذرة فعلاً. | Number of formula cells that really read the atom.",
        "أسماء الأوراق التي تقرأ الذرة. | Names of the sheets that read the atom.",
        "READ / يُقرأ؛ NAME DIRECTORY ONLY / دليل الأسماء فقط؛ UNREAD / لا تقرأه معادلة.",
        "الأسماء المعرفَة التي تشير إلى هذا العمود. | Defined names that point at this column.",
    ]
    for i, h in enumerate(helps, start=1):
        cm = Comment(h, "EG HRIS")
        cm.width = 320
        cm.height = 110
        ws.cell(r, i).comment = cm
    header_row_no = r
    r += 1
    first = r
    for name in sorted(wb.defined_names):
        if name.startswith("_xlnm"):
            continue
        attr = getattr(wb.defined_names[name], "attr_text", "") or ""
        sheet = "—"
        tname = "—"
        colname = "—"
        m = re.match(r"^([A-Za-z_][A-Za-z0-9_]*)\[", attr)
        if m and m.group(1) in {t for _s, t, *_ in tables}:
            tname = m.group(1)
            sheet = next(s for (s, tn, *_r) in tables if tn == tname)
            colname = attr.split("[", 1)[1].rstrip("]") or "—"
        else:
            m = re.match(r"^(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u0600-\u06FF.]+))!\$", attr)
            if m:
                sheet = (m.group(1) or "").replace("''", "'") or m.group(2)
        cells = by_name.get(name, set())
        sheets = ", ".join(sorted({s for s, _ in cells})) or "—"
        status = "READ / يُقرأ" if cells else (DIR_ONLY if name in dead else "UNREAD / لا يُقرأ")
        vals = [ATOM_KIND_NAME, name, sheet, tname, colname, attr[:180], len(cells), sheets, status, "—"]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(r, ci, value=v)
            c.font = Font(name=FONT, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci in (5, 6, 8, 9)))
            if ci == 7:
                c.fill = CALC_FILL
                c.number_format = "#,##0"
        r += 1
    for (sheet, tn, c0, c1, r0, _r1) in tables:
        for ci in range(c0, c1 + 1):
            h = _clean_header(wb[sheet].cell(r0, ci).value)
            cells = set(by_col.get((tn, ci), set()))
            pointing = sorted(consumers.get((sheet, tn, ci), set()))
            for n in pointing:
                cells |= by_name.get(n, set())
            sheets = ", ".join(sorted({s for s, _ in cells})) or "—"
            status = "READ / يُقرأ" if cells else "UNREAD / لا يُقرأ"
            vals = [ATOM_KIND_COL, f"{tn}[{h}]", sheet, tn, h, "—", len(cells), sheets, status,
                    ", ".join(pointing) or "—"]
            for k, v in enumerate(vals, start=1):
                c = ws.cell(r, k, value=v)
                c.font = Font(name=FONT, size=8)
                c.border = BOX
                c.alignment = Alignment(vertical="center", wrap_text=(k in (2, 5, 8, 9, 10)))
                if k == 7:
                    c.fill = CALC_FILL
                    c.number_format = "#,##0"
            r += 1
    last = r - 1
    r += 1
    note(ws, r, 10,
         "هذه الخريطة مشتقة من المصنف بعد اكتماله: تقرأ المعادلات الفعلية وتعدّ الخلايا التي تذكر كل اسم أو كل عمود. "
         "صفوف دليل الأسماء في 00_READ_ME (=ROWS أو =COUNTA للاسم وحده) لا تُحسب قارئة لأنها تعرض الاسم ولا تستخدمه. "
         "الحالة UNREAD صريحة: الذرة موجودة ولا تقرأها أي معادلة. الحارس P-atommap في audit_atomic يعيد الحساب من الملف ويفشل البناء عند أي اختلاف. "
         "| This map is derived from the finished workbook by scanning the real formulas. NAME DIRECTORY ONLY rows display a name without consuming it. "
         "UNREAD is stated plainly. The P-atommap audit re-derives every cell from the saved file and fails the build on any difference.")
    return {"rows": last - first + 1, "first": first, "last": last, "header": header_row_no}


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
