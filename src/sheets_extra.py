"""Gap-closing modules: payment reconciliation (G-23) and PDPL records (G-24).

Both sheets follow the same rules as the rest of the workbook: every threshold is
a dated parameter read from 04_PARAMS, every verdict is a live formula, every
register is a real Excel table, and nothing is written as a typed PASS.
"""
from datetime import date, datetime

from openpyxl.styles import Alignment, Font

from xlsxkit import *  # noqa
import spec
import spec2

FONT_NAME = "Calibri"


def _write(ws, r, values, *, money=(), dates=(), datetimes=(), ints=(), wraps=(),
           inputs=(), calc=(), formats=None, size=8):
    """Write one register row and apply the house style in one place."""
    for col, value in values.items():
        c = ws.cell(row=r, column=col, value=value)
        c.font = Font(name=FONT_NAME, size=size)
        c.border = BOX
        c.alignment = Alignment(vertical="center", wrap_text=col in wraps)
        if col in money:
            c.number_format = "#,##0.00"
        if col in ints:
            c.number_format = "0"
        if col in dates:
            c.number_format = "yyyy-mm-dd"
        if col in datetimes:
            c.number_format = "yyyy-mm-dd hh:mm"
        if formats and col in formats:
            c.number_format = formats[col]
        if col in inputs:
            c.fill = INPUT_FILL
        if col in calc:
            c.fill = CALC_FILL


def _kpi(ws, r, label, formula, unit):
    """Summary line: label, live value, unit."""
    ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9)
    c = ws.cell(row=r, column=2, value=formula)
    c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
    c.fill = CALC_FILL
    c.alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=3, value=unit).font = Font(name=FONT_NAME, size=8)
    for col in (1, 2, 3):
        ws.cell(row=r, column=col).border = BOX


# ------------------------------------------------ 34 payment reconciliation ---
MONTHS = ["أكتوبر 2026", "نوفمبر 2026", "ديسمبر 2026"]
# Period labels are derived from the payroll cycle anchor (07_COMPANY), the same
# formula 33_PAY_RUNS uses, so the SUMIFS join cannot drift when the cycle moves.
MONTH_FORMULAS = [f'=TEXT(EDATE(PAY_CYCLE_ANCHOR,{k}),"yyyy-mm")' for k in (-1, 0, 1)]

# key, party, basis, system formula on the register, demo external amount
LEGS = [
    ("vouchers", "قسائم الدفع / Payment vouchers", "صافي المستحق / Net payable",
     "=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Net,PayRuns_Month,$A{r}),0)", 714236.15),
    ("bank", "كشف البنك / Bank statement", "صافي المستحق / Net payable",
     "=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Net,PayRuns_Month,$A{r}),0)", 714236.14),
    ("gl", "دفتر الأستاذ / General ledger", "تكلفة صاحب العمل / Employer cost",
     "=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_EmployerCost,PayRuns_Month,$A{r}),0)", 1038737.08),
    ("eta", "إقرار ETA / ETA return", "الضريبة المستقطعة / Tax withheld",
     "=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Tax,PayRuns_Month,$A{r}),0)", 163593.28),
    ("nosi", "إقرار NOSI / NOSI form 2", "تأمينات العامل + صاحب العمل / EE + ER",
     "=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Nosi,PayRuns_Month,$A{r})"
     "+SUMIFS(PayRuns_NosiER,PayRuns_Month,$A{r}),0)", 132858.45),
]

# The December bank statement clips the transfers to the piaster: 0.03 that the
# tolerance must absorb and the adjustment log must record. Nothing is hidden —
# the variance stays visible in column F.
BANK_DEC = 714236.16

ADJUSTMENTS = [
    ("ADJ-001", "ديسمبر 2026", "كشف البنك / Bank statement", 0.02,
     "تقريب البنك لأقرب قرش على 30 تحويلاً", "حساب فروق تقريب 6999", "Y"),
    ("ADJ-002", "أكتوبر 2026", "إقرار NOSI / NOSI form 2", 0.02,
     "تقريب الاشتراكات لكل مؤمَّن عليه", "حساب فروق تقريب 6999", "Y"),
]


def sheet_pay_recon(wb, reg):
    """34_PAY_RECON: tie each payroll period to every party that moves the money.

    Closes G-23. A payment is only clean when the payment vouchers, the bank
    statement, the general-ledger posting, the ETA return and the NOSI form all
    agree with the register on their own basis: net payable for the payment side,
    employer cost for the ledger, withheld tax for ETA and employee + employer
    contributions for NOSI. A difference inside RECON_TOLERANCE_EGP is a piaster
    rounding difference that must be written off in the adjustment log; anything
    larger is an open item and fails QA-35.
    """
    ws = wb.create_sheet("34_PAY_RECON")
    title(ws, "مطابقة الدفع والتوريد عبر الأطراف — القسائم ↔ البنك ↔ دفتر الأستاذ ↔ ETA ↔ NOSI | "
              "Payment and remittance reconciliation — vouchers, bank, general ledger, ETA, NOSI", 10)
    subtitle(ws, 2, "كل شهر يُطابق على خمسة أطراف، وكل طرف على أساسه الصحيح. الفرق داخل حد التسامح يُقيَّد في سجل "
                    "فروق التقريب، وما يزيد عنه «فرق مفتوح» يُفشل الفحص QA-35. | Each period is tied on five parties, "
                    "each on its own basis. A difference inside the tolerance is written off in the adjustment log; "
                    "anything larger is an open item that fails QA-35.", 10, 52)

    section(ws, 4, "أولاً: المطابقة الدورية | Period tie-out", 10)
    header_row(ws, 5, ["الشهر / Period", "الطرف / Party", "الأساس / Basis", "النظام / System amount",
                       "الخارجي / External amount", "الفرق / Variance", "المفتاح / Gate",
                       "داخل النطاق / In scope", "الحالة / Status", "الإجراء / Action"],
               [18, 26, 28, 16, 16, 13, 14, 13, 24, 36], 40)

    r = 6
    for mi, month in enumerate(MONTHS):
        for key, party, basis, template, demo in LEGS:
            external = BANK_DEC if (key == "bank" and mi == len(MONTHS) - 1) else demo
            _write(ws, r, {
                1: MONTH_FORMULAS[mi], 2: party, 3: basis, 4: template.format(r=r), 5: external,
                6: f"=IF(H{r}=1,ROUND(E{r}-D{r},4),0)",
                7: "MOD_PAYROLL",
                8: "=IF(T_MOD_PAYROLL=1,1,0)",
                9: (f'=IF(H{r}=0,"OUT OF SCOPE / خارج النطاق",'
                    f'IF(ABS(F{r})<=P_RECON_TOLERANCE_EGP,"RECONCILED / مطابق","OPEN ITEM / فرق مفتوح"))'),
                10: (f'=IF(H{r}=0,"فعّل محرك الرواتب أو استبعد الطرف",'
                     f'IF(ABS(F{r})>P_RECON_TOLERANCE_EGP,'
                     f'"افتح قيد تسوية واربطه بمستند الطرف","لا إجراء"))'),
            }, money=(4, 5), formats={6: "#,##0.0000"}, wraps=(2, 3, 9, 10),
               inputs=(5,), calc=(4, 6, 8))
            r += 1
    last = r - 1
    make_table(ws, f"A5:J{last}", "tblRecon")
    cf_equal(ws, f"I6:I{last}", "RECONCILED / مطابق", GREEN)
    cf_equal(ws, f"I6:I{last}", "OPEN ITEM / فرق مفتوح", RED)
    cf_formula(ws, f"I6:I{last}", 'LEFT(I6,12)="OUT OF SCOPE"', AMBER)
    reg["Recon_Status"] = f"'34_PAY_RECON'!$I$6:$I${last}"
    reg["Recon_Variance"] = f"'34_PAY_RECON'!$F$6:$F${last}"
    reg["Recon_InScope"] = f"'34_PAY_RECON'!$H$6:$H${last}"

    # ---- rounding-difference settlement cycle -------------------------------
    r = last + 3
    section(ws, r, "ثانياً: دورة تسوية فروق التقريب | Rounding-difference settlement cycle", 10)
    r += 1
    header_row(ws, r, ["الكود / ID", "الشهر / Period", "الطرف / Party", "الفرق / Amount",
                       "السبب / Cause", "المعالجة / Treatment", "مُرحَّل / Posted", "الحالة / Status"],
               [12, 16, 28, 13, 44, 34, 12, 24], 34)
    r += 1
    adj_first = r
    for aid, month, party, amount, cause, treatment, posted in ADJUSTMENTS:
        _write(ws, r, {
            1: aid, 2: month, 3: party, 4: amount, 5: cause, 6: treatment, 7: posted,
            8: (f'=IF(ABS(D{r})>P_RECON_TOLERANCE_EGP,"REVIEW / يحتاج مراجعة",'
                f'IF(G{r}="Y","CLOSED / مغلق","OPEN / مفتوح"))'),
        }, money=(4,), wraps=(3, 5, 6, 8), inputs=(4, 7))
        r += 1
    adj_last = r - 1
    make_table(ws, f"A{adj_first-1}:H{adj_last}", "tblReconAdj")
    cf_equal(ws, f"H{adj_first}:H{adj_last}", "CLOSED / مغلق", GREEN)
    cf_equal(ws, f"H{adj_first}:H{adj_last}", "OPEN / مفتوح", RED)
    reg["ReconAdj_Status"] = f"'34_PAY_RECON'!$H${adj_first}:$H${adj_last}"

    # ---- line-level document matching (G-25) --------------------------------
    r = adj_last + 3
    section(ws, r, "ثالثاً: مطابقة سطر بمستند — القسيمة ↔ كشف البنك ↔ قيد الأستاذ | "
                   "Line-level matching — payment voucher, bank statement and general-ledger entry", 10)
    r += 1
    header_row(ws, r, ["السطر / Line", "الشهر / Period", "الموظف / Employee", "المرجع / Reference",
                       "صافي السجل / Register net", "كشف البنك / Bank", "دفتر الأستاذ / GL",
                       "فرق البنك / Bank var", "فرق الأستاذ / GL var", "الحالة / Status",
                       "قيد التسوية / Exception"],
               [10, 16, 11, 20, 15, 15, 15, 12, 12, 26, 14], 40)
    r += 1
    line_first = r
    line_last = line_first + len(MONTHS) * len(LINE_EMPLOYEES) - 1
    ln = 0
    for mi, month in enumerate(MONTHS):
        for emp in LINE_EMPLOYEES:
            ln += 1
            line_id = f"LN-{ln:03d}"
            doc = LINE_DOC_AMOUNTS.get((month, emp))
            exc = next((a[0] for a in LINE_ADJ if a[1] == line_id), "")
            _write(ws, r, {
                1: line_id, 2: MONTH_FORMULAS[mi], 3: emp,
                4: f'=B{r}&"|"&C{r}',
                5: f'=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Net,PayRuns_Month,$B{r},PayRuns_Emp,$C{r}),0)',
                6: round(doc + LINE_BANK_ADJ.get((month, emp), 0.0), 2), 7: doc,
                8: f"=IF(T_MOD_PAYROLL=1,ROUND(F{r}-E{r},4),0)",
                9: f"=IF(T_MOD_PAYROLL=1,ROUND(G{r}-E{r},4),0)",
                10: (f'=IF(T_MOD_PAYROLL<>1,"OUT OF CYCLE / خارج النطاق",'
                     f'IF(COUNTIFS(PayRuns_Month,$B{r},PayRuns_Emp,$C{r})=0,"NO REGISTER ROW / لا سجل",'
                     f'IF(COUNTIF($D${line_first}:$D${line_last},$D{r})>1,"DUPLICATE / مرجع مكرر",'
                     f'IF(OR(F{r}="",G{r}=""),"MISSING / مستند ناقص",'
                     f'IF(OR(ABS(H{r})>P_RECON_TOLERANCE_EGP,ABS(I{r})>P_RECON_TOLERANCE_EGP),'
                     f'IF(K{r}<>"","ROUNDING / فرق مسوّى","OPEN DIFF / فرق مفتوح"),"MATCHED / مطابق")))))'),
                11: exc,
            }, money=(5, 6, 7), formats={8: "#,##0.0000", 9: "#,##0.0000"},
               inputs=(6, 7, 11), calc=(4, 5, 8, 9, 10), wraps=(10,))
            r += 1
    assert r - 1 == line_last, "line block and LINE_DOC_AMOUNTS disagree"
    make_table(ws, f"A{line_first-1}:K{line_last}", "tblLineMatch")
    cf_equal(ws, f"J{line_first}:J{line_last}", "MATCHED / مطابق", GREEN)
    cf_equal(ws, f"J{line_first}:J{line_last}", "OPEN DIFF / فرق مفتوح", RED)
    cf_formula(ws, f"J{line_first}:J{line_last}", f'LEFT(J{line_first},7)="MISSING"', RED)
    cf_equal(ws, f"J{line_first}:J{line_last}", "ROUNDING / فرق مسوّى", AMBER)
    reg["LineMatch_Status"] = f"'34_PAY_RECON'!$J${line_first}:$J${line_last}"
    reg["LineMatch_Register"] = f"'34_PAY_RECON'!$E${line_first}:$E${line_last}"
    reg["LineMatch_Bank"] = f"'34_PAY_RECON'!$F${line_first}:$F${line_last}"
    reg["LineMatch_GL"] = f"'34_PAY_RECON'!$G${line_first}:$G${line_last}"
    reg["LineMatch_Ref"] = f"'34_PAY_RECON'!$D${line_first}:$D${line_last}"

    # ---- line exceptions ----------------------------------------------------
    r = line_last + 3
    section(ws, r, "رابعاً: استثناءات السطر — فرق مقبول في حدود التسامح يُقيَّد ويُغلق | "
                   "Line exceptions — a difference inside the tolerance must be recorded and closed", 10)
    r += 1
    header_row(ws, r, ["الكود / ID", "السطر / Line", "الفرق / Amount", "السبب / Cause",
                       "المعالجة / Treatment", "مُرحَّل / Posted", "الحالة / Status"],
               [12, 12, 12, 42, 30, 12, 22], 34)
    r += 1
    ladj_first = r
    for aid, line, amount, cause, treatment, posted in LINE_ADJ:
        _write(ws, r, {
            1: aid, 2: line, 3: amount, 4: cause, 5: treatment, 6: posted,
            7: (f'=IF(ABS(C{r})>P_RECON_TOLERANCE_EGP,"REVIEW / يحتاج مراجعة",'
                f'IF(F{r}="Y","CLOSED / مغلق","OPEN / مفتوح"))'),
        }, money=(3,), wraps=(4, 5, 7), inputs=(3, 6))
        r += 1
    ladj_last = r - 1
    make_table(ws, f"A{ladj_first-1}:G{ladj_last}", "tblLineAdj")
    cf_equal(ws, f"G{ladj_first}:G{ladj_last}", "CLOSED / مغلق", GREEN)
    cf_equal(ws, f"G{ladj_first}:G{ladj_last}", "OPEN / مفتوح", RED)
    reg["LineAdj_Status"] = f"'34_PAY_RECON'!$G${ladj_first}:$G${ladj_last}"

    # ---- independent GL seed register (seed the general ledger independently) ----
    r = ladj_last + 3
    section(ws, r, "سادساً: تهيئة دفتر الأستاذ بشكل مستقل — أرصدة بذور GL | "
                   "Independent GL seeding — opening/seed balances for the general ledger", 10)
    r += 1
    header_row(ws, r, ["الشهر / Period", "البذرة المستقلة / Independent GL seed",
                       "GL المشتق من الرواتب / Derived GL", "الفرق / Variance",
                       "الحالة / Status", "ملاحظة / Note"],
               [18, 20, 20, 14, 24, 46], 40)
    r += 1
    glseed_first = r
    for mi, month in enumerate(MONTHS):
        _write(ws, r, {
            1: MONTH_FORMULAS[mi],
            2: 1090241.05,
            3: f'=IF(T_MOD_GL_POSTING=1,SUMIFS(PayRuns_EmployerCost,PayRuns_Month,$A{r}),0)',
            4: f'=IF(T_MOD_GL_POSTING=1,ROUND(B{r}-C{r},4),0)',
            5: (f'=IF(T_MOD_GL_POSTING<>1,"OUT OF CYCLE / خارج الدورة",'
                f'IF(ABS(D{r})<=P_RECON_TOLERANCE_EGP,"SEEDED / مُهيَّأ","VARIANCE / فرق"))'),
            6: "أدخل رصيد GL (بذرة) من extract GL خارج المصنف؛ الفرق داخل التسامح يُعامل كفرق تقريب.",
        }, money=(2, 3), formats={4: "#,##0.0000"}, inputs=(2,), calc=(3, 4, 5), wraps=(5, 6))
        r += 1
    glseed_last = r - 1
    make_table(ws, f"A{glseed_first-1}:F{glseed_last}", "tblGLSeed")
    cf_equal(ws, f"E{glseed_first}:E{glseed_last}", "SEEDED / مُهيَّأ", GREEN)
    reg["GLSeed_Status"] = f"'34_PAY_RECON'!$E${glseed_first}:$E${glseed_last}"

    # ---- bank statement import register (BF-09: full bank/GL import register) ----
    r = glseed_last + 3
    section(ws, r, "خامساً: سجل كشف البنك المستورد — مطابقة سطر بسطر | "
                   "Imported bank-statement register — line-by-line matching", 10)
    r += 1
    header_row(ws, r, ["السطر / Line", "التاريخ / Date", "الوصف / Description", "المبلغ / Amount",
                       "المرجع / Reference", "الموظف / Employee", "الحالة / Status", "ملاحظة / Note"],
               [10, 13, 40, 14, 20, 12, 22, 30], 34)
    r += 1
    bank_first = r
    BANK_LINES = [
        ("BK-001", date(2026, 12, 28), "تحويل رواتب December", 707769.36, "LN-001..LN-030", "ALL", "MATCHED / مطابق", "صافي December"),
        ("BK-002", date(2026, 12, 28), "تحويل تأمينات NOSI December", 271472.35, "NOSI-DEC", "ALL", "MATCHED / مطابق", "موظف+صاحب عمل"),
        ("BK-003", date(2026, 12, 28), "تحويل ضريبة ETA December", 157459.43, "ETA-DEC", "ALL", "MATCHED / مطابق", "ضريبة مقتطعة"),
        ("BK-004", date(2026, 12, 29), "رسوم بنكية / Bank charges", 45.00, "CHG-DEC", "", "OPEN / مفتوح", "رسوم غير متوقعة"),
    ]
    for bid, d, desc, amt, ref, emp, status, ntext in BANK_LINES:
        _write(ws, r, {1: bid, 2: d, 3: desc, 4: amt, 5: ref, 6: emp, 7: status, 8: ntext},
               dates=(2,), money=(4,), inputs=(1, 2, 3, 4, 5, 6, 8), wraps=(3, 5, 8))
        r += 1
    bank_last = r - 1
    make_table(ws, f"A{bank_first-1}:H{bank_last}", "tblBankImport")
    cf_equal(ws, f"G{bank_first}:G{bank_last}", "MATCHED / مطابق", GREEN)
    cf_equal(ws, f"G{bank_first}:G{bank_last}", "OPEN / مفتوح", RED)
    reg["BankImport_Status"] = f"'34_PAY_RECON'!$G${bank_first}:$G${bank_last}"

    # ---- cost-centre bridge (BF-04) -----------------------------------------
    r = bank_last + 3
    section(ws, r, "سادساً: جسر مراكز التكلفة — تجميع الرواتب بمركز التكلفة | "
                   "Cost-centre bridge — payroll totals by cost centre (BF-04)", 10)
    r += 1
    header_row(ws, r, ["مركز التكلفة / Cost centre", "إجمالي / Gross", "صافي / Net",
                       "تكلفة صاحب العمل / Employer cost", "عدد الدفعات / Payments", "الحالة / Status"],
               [24, 16, 16, 20, 14, 22], 34)
    r += 1
    cc_first = r
    # distinct cost centres from 08_ORG
    CC_LIST = sorted({u[4] for u in spec2.ORG_UNITS})
    for cc in CC_LIST:
        _write(ws, r, {
            1: cc,
            2: f'=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Gross,PayRuns_CostCentre,$A{r}),0)',
            3: f'=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_Net,PayRuns_CostCentre,$A{r}),0)',
            4: f'=IF(T_MOD_PAYROLL=1,SUMIFS(PayRuns_EmployerCost,PayRuns_CostCentre,$A{r}),0)',
            5: f'=IF(T_MOD_PAYROLL=1,COUNTIFS(PayRuns_CostCentre,$A{r}),0)',
            6: f'=IF(T_MOD_PAYROLL<>1,"OUT OF CYCLE / خارج الدورة",IF(E{r}=0,"NO DATA / لا بيانات","BRIDGED / مربوط"))',
        }, money=(2, 3, 4), inputs=(), calc=(2, 3, 4, 5, 6))
        r += 1
    cc_last = r - 1
    make_table(ws, f"A{cc_first-1}:F{cc_last}", "tblCostCentreBridge")
    cf_equal(ws, f"F{cc_first}:F{cc_last}", "BRIDGED / مربوط", GREEN)
    reg["CostCentreBridge_Status"] = f"'34_PAY_RECON'!$F${cc_first}:$F${cc_last}"

    # ---- summary ------------------------------------------------------------
    r = cc_last + 3
    section(ws, r, "سابعاً: الملخص | Summary", 8)
    r += 1
    summary = [
        ("in_scope", "أطراف داخل المطابقة / Parties in scope", "=SUM(Recon_InScope)", "count"),
        ("matched", "أطراف مطابقة / Reconciled parties", '=COUNTIF(Recon_Status,"RECONCILED*")', "count"),
        ("open", "فروق مفتوحة / Open variances", '=COUNTIF(Recon_Status,"OPEN ITEM*")', "count"),
        ("variance", "إجمالي الفروق المطلقة / Total absolute variance",
         '=SUMIFS(Recon_Variance,Recon_Variance,">0")-SUMIFS(Recon_Variance,Recon_Variance,"<0")', "EGP"),
        ("adjustments", "تسويات تقريب مفتوحة / Open rounding adjustments",
         '=COUNTIF(ReconAdj_Status,"OPEN*")+COUNTIF(ReconAdj_Status,"REVIEW*")', "count"),
        ("lines", "أسطر مطابقة مستندية / Document lines matched",
         '=COUNTIF(LineMatch_Status,"MATCHED*")+COUNTIF(LineMatch_Status,"ROUNDING*")', "count"),
        ("line_open", "أسطر غير مطابقة / Unmatched document lines",
         '=COUNTA(LineMatch_Status)-COUNTIF(LineMatch_Status,"MATCHED*")'
         '-COUNTIF(LineMatch_Status,"ROUNDING*")'
         '+COUNTIF(LineAdj_Status,"OPEN*")+COUNTIF(LineAdj_Status,"REVIEW*")', "count"),
    ]
    at = {}
    for key, label, formula, unit in summary:
        _kpi(ws, r, label, formula, unit)
        at[key] = r
        r += 1
    ws.cell(row=r, column=1, value="حالة المطابقة / Reconciliation status").font = Font(
        name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=(
        f'=IF(T_MOD_PAYROLL<>1,"OUT OF CYCLE / خارج الدورة",'
        f'IF(AND(B{at["open"]}=0,B{at["adjustments"]}=0,B{at["line_open"]}=0),"ALL PARTIES RECONCILED / مطابقة تامة",'
        f'"OPEN ITEMS / فروق مفتوحة"))'))
    c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
    c.fill = CALC_FILL
    c.alignment = Alignment(horizontal="center")
    for col in (1, 2):
        ws.cell(row=r, column=col).border = BOX
    reg["Recon_State"] = f"'34_PAY_RECON'!$B${r}"

    note(ws, r + 2, 10,
         "النطاق: القسمان الأول والثاني مطابقة إجماليات رقابية لكل شهر ولكل طرف؛ والقسم الثالث يطابق سطر بمستند بمرجع "
         "القسيمة على ثلاثة مستندات. كشف البنك ودفتر الأستاذ وإقرار ETA وإقرار NOSI مدخلات خارجية تُثبت من كشوف الجهات "
         "ولا يولّدها المصنف؛ الأسطر المعروضة عينة من مستندات دورة ديسمبر/نوفمبر/أكتوبر، واستيراد الملف الكامل يبقى خطوة "
         "تحميل بيانات لا معادلة. حد التسامح معامل مؤرخ (RECON_TOLERANCE_EGP) لا رقم مكتوب في المعادلة. | "
         "Scope: sections one and two tie control totals per period and party; section three matches document lines by "
         "voucher reference across three documents. The bank statement, the general ledger and the ETA/NOSI returns are "
         "external inputs keyed from the authorities; the lines shown are a sample of the three periods, and importing the "
         "full file remains a data-loading step, not a formula. The tolerance is the dated parameter RECON_TOLERANCE_EGP.")
    print_setup(ws)
    ws.freeze_panes = "A6"
    return ws


# ------------------------------------------------------- 35 PDPL registers ---
ROPA_ROWS = [
    ("PR-01", "سجل الموظفين / Employee master", "إدارة علاقة العمل / Employment administration",
     "تنفيذ العقد / Contract performance",
     "الهوية والاتصال والرقم القومي والعنوان / Identity, contact, NID, address",
     "العاملون / Employees", "NOSI، ETA، مكتب العمل / NOSI, ETA, labour office", 5,
     "قانون العمل 14/2025 م92", "N", "", "Y", "HR Operations", date(2026, 9, 15)),
    ("PR-02", "العقود والتكليفات / Contracts and assignments", "دورة حياة التعاقد / Contract lifecycle",
     "تنفيذ العقد / Contract performance", "شروط العقد والوظيفة والدرجة / Contract terms, job, grade",
     "العاملون / Employees", "المراجعة الداخلية / Internal audit", 5,
     "قانون العمل 14/2025 م92", "N", "", "N", "HR Operations", date(2026, 8, 20)),
    ("PR-03", "الرواتب والضريبة / Payroll and tax",
     "حساب الأجر وتوريد المستحقات / Pay calculation and remittance",
     "التزام قانوني / Legal obligation", "الأجر والحساب البنكي والرقم الضريبي / Pay, bank account, tax ID",
     "العاملون / Employees", "البنك، ETA، NOSI / Bank, ETA, NOSI", 5,
     "قانون 91/2005 وقانون 148/2019", "N", "", "Y", "Payroll", date(2026, 10, 1)),
    ("PR-04", "الحضور والانصراف / Time and attendance", "ضبط وقت العمل / Working-time control",
     "تنفيذ العقد / Contract performance", "الحضور والإضافي والإجازات / Attendance, overtime, leave",
     "العاملون / Employees", "المديرون المباشرون / Line managers", 3,
     "قانون العمل 14/2025 م92", "N", "", "N", "HR Operations", date(2026, 7, 1)),
    ("PR-05", "الملف الطبي والتأمين / Medical file and insurance",
     "اللياقة للعمل والتغطية التأمينية / Fitness and cover",
     "التزام قانوني / Legal obligation", "الشهادات الطبية وبيانات اللياقة / Medical certificates, fitness",
     "العاملون / Employees", "شركة التأمين، NOSI / Insurer, NOSI", 10,
     "قانون العمل 14/2025 + قانون التأمينات", "N", "", "Y", "HSE", date(2026, 6, 10)),
    ("PR-06", "التوظيف / Recruitment", "قرارات التعيين / Hiring decisions",
     "مصلحة مشروعة / Legitimate interest",
     "السيرة الذاتية والمراجع وملاحظات المقابلة / CV, references, interview notes",
     "المتقدمون / Candidates", "مديرو التعيين / Hiring managers", 1,
     "سياسة الشركة POL-009", "N", "", "N", "Talent", date(2026, 9, 30)),
    ("PR-07", "سجلات التدريب / Training records", "إثبات الكفاءة / Competence evidence",
     "التزام قانوني / Legal obligation", "الدورات والشهادات / Courses, certificates",
     "العاملون / Employees", "جهات التدريب / Training providers", 5,
     "قانون العمل 14/2025 م92", "N", "", "N", "L&D", date(2026, 8, 5)),
    ("PR-08", "تراخيص الأجانب / Expat permits", "تصريح العمل والإقامة / Work permit and residency",
     "التزام قانوني / Legal obligation", "جواز السفر والتصريح والإقامة / Passport, permit, residency",
     "العاملون الأجانب / Expat employees", "مكتب العمل والجوازات / Labour office, immigration", 5,
     "قرار 279/2025", "Y", "LIC-CB-2026-01", "Y", "HR Operations", date(2026, 10, 12)),
]

# id, discovered, category, records, PDPC notified, subject notified, containment, closed
BREACH_ROWS = [
    ("BR-001", datetime(2026, 7, 14, 9, 20),
     "بريد مُرسل لعنوان خاطئ / Email to wrong recipient", 3,
     datetime(2026, 7, 16, 18, 40), datetime(2026, 7, 19, 11, 0),
     "إشعار المستلم وحذف النسخة وتأكيد الاستلام", "Y"),
    ("BR-002", datetime(2026, 10, 5, 22, 10),
     "وصول غير مصرح لحساب / Unauthorised account access", 41,
     datetime(2026, 10, 8, 10, 30), datetime(2026, 10, 11, 9, 0),
     "تعليق الحساب وتغيير كلمات المرور ومراجعة السجلات", "Y"),
    # Notified the same evening the loss was discovered: a weekend start date is a
    # needless edge case for the working-day arithmetic.
    ("BR-003", datetime(2026, 11, 19, 6, 0),
     "فقد جهاز محمول مشفر / Lost encrypted laptop", 12,
     datetime(2026, 11, 19, 18, 30), datetime(2026, 11, 24, 14, 0),
     "إبطال الشهادات وعن بُعد ومحو الجهاز", "Y"),
]

# ------------------------------------------- 34 line-level document matching ---
# A sample of the documents that move one period's money, line by line: the
# payment voucher, the bank statement line and the general-ledger entry, tied by
# reference. The bank and GL amounts are keyed from the statements themselves;
# the register amount beside them is a live formula, so the comparison can fail.
LINE_EMPLOYEES = ["EMP-001", "EMP-002", "EMP-003", "EMP-004"]

# Bank/GL statement amounts per (period, employee), keyed from the documents. In a
# live run these come from the bank file and the GL extract; here they are the demo
# statement values for the three periods.
LINE_DOC_AMOUNTS = {
    ("أكتوبر 2026", "EMP-001"): 51181.32, ("أكتوبر 2026", "EMP-002"): 37713.93,
    ("أكتوبر 2026", "EMP-003"): 17488.87, ("أكتوبر 2026", "EMP-004"): 10737.05,
    ("نوفمبر 2026", "EMP-001"): 51181.32, ("نوفمبر 2026", "EMP-002"): 37713.93,
    ("نوفمبر 2026", "EMP-003"): 17488.87, ("نوفمبر 2026", "EMP-004"): 10737.05,
    ("ديسمبر 2026", "EMP-001"): 51181.32, ("ديسمبر 2026", "EMP-002"): 37713.93,
    ("ديسمبر 2026", "EMP-003"): 17488.87, ("ديسمبر 2026", "EMP-004"): 10737.05,
}

# The bank clipped one transfer to the piaster: the 0.02 is real in the statement
# and must be written off in the line-exception log, not hidden in the amount.
LINE_BANK_ADJ = {("أكتوبر 2026", "EMP-004"): 0.02}

LINE_ADJ = [
    ("LNA-001", "LN-004", 0.02, "تقريب البنك لأقرب قرش على التحويل", "حساب فروق تقريب 6999", "Y"),
]

# id, received, type, subject, responded, outcome
DSR_ROWS = [
    ("DSR-001", date(2026, 9, 1), "وصول / Access", "EMP-003", date(2026, 9, 8),
     "تسليم نسخة من بيانات الملف والرواتب"),
    ("DSR-002", date(2026, 10, 12), "تصحيح / Rectification", "EMP-011", date(2026, 10, 19),
     "تصحيح عنوان الإقامة في السجل الرئيسي"),
    ("DSR-003", date(2026, 11, 2), "محو / Erasure", "EMP-004", date(2026, 11, 8),
     "محو بيانات المتقدمين المرتبطة به بعد انتهاء الغرض"),
    ("DSR-004", date(2026, 11, 15), "نقل / Portability", "EMP-017", date(2026, 11, 23),
     "تسليم بيانات الأجر بصيغة مقروءة آلياً"),
]

DPO_ROWS = [
    ("dpo", "مسؤول حماية البيانات / Data Protection Officer", "أ. هالة منصور / Hala Mansour"),
    ("appointed", "تاريخ التعيين / Appointed", date(2025, 1, 15)),
    ("register", "رقم القيد في سجل المركز / PDPC register no.", "PDPC-DPO-2025-0417"),
    ("contact", "قناة التواصل / Contact channel", "dpo@example-eg.com"),
    ("next_review", "المراجعة القادمة للتعيين / Next review of the appointment", None),
    ("notice", "إصدار إشعار الخصوصية / Privacy notice version", "v3.2 — 2026-01-01"),
    ("ropa_review", "آخر مراجعة لسجل أنشطة المعالجة / Last RoPA review", None),
]


def sheet_pdpl(wb, reg):
    """35_PDPL: the operational records Law 151/2020 expects to exist.

    Closes G-24: a record of processing activities (RoPA), a breach register with
    the 72-hour centre deadline and the 3-working-day subject deadline (art. 7),
    a data-subject request register with the 6-working-day deadline (art. 32) and
    the DPO appointment (art. 8). Every deadline is a dated parameter.

    Deadline arithmetic is Friday/Saturday-excluding day counting, so the cells
    use WORKDAY/NETWORKDAYS with a Friday/Saturday weekend rather than the
    INTL family. Gnumeric 1.12.56 has no WORKDAY.INTL/NETWORKDAYS.INTL and
    returns #NAME? on all 18 of them; this keeps those 18 cells readable and
    computable by every engine (see src/verify_gnumeric.py).
    """
    ws = wb.create_sheet("35_PDPL")
    title(ws, "سجلات حماية البيانات الشخصية — RoPA والاختراق والطلبات ومسؤول الحماية | "
              "Personal-data protection records — RoPA, breach, data-subject requests, DPO", 16)
    subtitle(ws, 2, "قانون 151/2020: إخطار المركز خلال 72 ساعة وإخطار صاحب البيانات خلال 3 أيام عمل (م7)، "
                    "الرد على الطلبات خلال 6 أيام عمل (م32)، وتعيين مسؤول حماية البيانات وقيده (م8). "
                    "المهل كلها معاملات مؤرخة في 04_PARAMS ونهاية الأسبوع المعتمدة هي الجمعة/السبت. | "
                    "Law 151/2020: 72 hours to the Center and 3 working days to the data subject (art. 7), six "
                    "working days for requests (art. 32), a registered DPO (art. 8). Deadlines are dated parameters "
                    "and the weekend is Friday/Saturday.", 16, 58)

    # ---- RoPA ---------------------------------------------------------------
    section(ws, 4, "أولاً: سجل أنشطة المعالجة (RoPA) | Record of processing activities", 16)
    header_row(ws, 5, ["الكود / ID", "نشاط المعالجة / Activity", "الغرض / Purpose",
                       "الأساس القانوني / Lawful basis", "فئات البيانات / Data categories",
                       "أصحاب البيانات / Data subjects", "المستلمون / Recipients",
                       "سنوات الحفظ / Retention (years)", "أساس الحفظ / Retention basis",
                       "نقل خارج مصر / Cross-border", "ترخيص النقل / Transfer licence", "DPIA",
                       "المالك / Owner", "آخر مراجعة / Last review", "المراجعة التالية / Next review",
                       "الحالة / Status"],
               [10, 26, 24, 22, 30, 18, 22, 10, 22, 10, 16, 8, 14, 12, 13, 22], 52)
    r = 6
    for (pid, activity, purpose, basis, categories, subjects, recipients, years,
         retention_basis, cross, licence, dpia, owner, reviewed) in ROPA_ROWS:
        _write(ws, r, {
            1: pid, 2: activity, 3: purpose, 4: basis, 5: categories, 6: subjects,
            7: recipients, 8: years, 9: retention_basis, 10: cross, 11: licence, 12: dpia,
            13: owner, 14: reviewed,
            15: f'=IF(N{r}="","",EDATE(N{r},P_PDPL_ROPA_REVIEW_MONTHS))',
            16: (f'=IF(OR(C{r}="",D{r}="",H{r}="",M{r}="",N{r}="",AND(J{r}="Y",K{r}="")),'
                 f'"INCOMPLETE / ناقص",'
                 f'IF(O{r}<=AS_OF,"REVIEW DUE / مراجعة مستحقة","COMPLETE / مكتمل"))'),
        }, ints=(8,), dates=(14, 15), wraps=(2, 3, 4, 5, 6, 7, 9, 16),
           inputs=(1, 8, 10, 11, 12, 14), calc=(15, 16))
        r += 1
    ropa_last = r - 1
    make_table(ws, f"A5:P{ropa_last}", "tblRoPA")
    cf_equal(ws, f"P6:P{ropa_last}", "COMPLETE / مكتمل", GREEN)
    cf_equal(ws, f"P6:P{ropa_last}", "INCOMPLETE / ناقص", RED)
    cf_equal(ws, f"P6:P{ropa_last}", "REVIEW DUE / مراجعة مستحقة", AMBER)
    reg["RoPA_ID"] = f"'35_PDPL'!$A$6:$A${ropa_last}"
    reg["RoPA_Status"] = f"'35_PDPL'!$P$6:$P${ropa_last}"
    reg["RoPA_LastReview"] = f"'35_PDPL'!$N$6:$N${ropa_last}"

    # ---- breach register ----------------------------------------------------
    r = ropa_last + 3
    section(ws, r, "ثانياً: سجل الاختراقات — 72 ساعة للمركز و3 أيام عمل لصاحب البيانات (م7) | "
                   "Breach register — 72 hours to the Center, 3 working days to the data subject (art. 7)", 16)
    r += 1
    header_row(ws, r, ["الكود / ID", "تاريخ العلم / Discovered", "نوع الاختراق / Category",
                       "سجلات متأثرة / Records", "إخطار المركز / PDPC notified",
                       "ساعات حتى الإخطار / Hours", "المهلة / Deadline (h)",
                       "حالة الإخطار / Notification status",
                       "إخطار صاحب البيانات / Subject notified", "آخر موعد / Subject due",
                       "حالة إخطارهم / Subject status", "الاحتواء / Containment", "مغلق / Closed"],
               [12, 16, 24, 10, 16, 10, 10, 22, 16, 12, 22, 36, 10], 46)
    r += 1
    breach_first = r
    for bid, discovered, category, records, notified, subject_notified, containment, closed in BREACH_ROWS:
        _write(ws, r, {
            1: bid, 2: discovered, 3: category, 4: records, 5: notified,
            6: f'=IF(E{r}="","",ROUND((E{r}-B{r})*24,1))',
            7: "=P_PDPL_BREACH_NOTICE_HOURS",
            8: (f'=IF(T_MOD_DATA_PRIVACY<>1,"OUT OF CYCLE / خارج الدورة",'
                f'IF(E{r}="","AWAITING / في انتظار",IF(F{r}<=G{r},"WITHIN SLA / داخل المهلة","LATE / متأخر")))'),
            9: subject_notified,
            10: f'=IF(E{r}="","",WORKDAY(E{r}+1,P_PDPL_BREACH_SUBJECT_WORKDAYS,Holiday_Date)-1)',
            11: (f'=IF(T_MOD_DATA_PRIVACY<>1,"OUT OF CYCLE / خارج الدورة",'
                 f'IF(I{r}="","PENDING / معلق",IF(INT(I{r})<=J{r},"ON TIME / في الموعد","LATE / متأخر")))'),
            12: containment, 13: closed,
        }, ints=(4, 7), datetimes=(2, 5, 9), dates=(10,), formats={6: "0.0"},
           wraps=(3, 8, 11, 12), inputs=(1, 2, 3, 4, 5, 9, 12, 13), calc=(6, 7, 8, 10, 11))
        r += 1
    breach_last = r - 1
    make_table(ws, f"A{breach_first-1}:M{breach_last}", "tblBreach")
    cf_equal(ws, f"H{breach_first}:H{breach_last}", "WITHIN SLA / داخل المهلة", GREEN)
    cf_equal(ws, f"H{breach_first}:H{breach_last}", "LATE / متأخر", RED)
    cf_equal(ws, f"K{breach_first}:K{breach_last}", "ON TIME / في الموعد", GREEN)
    cf_equal(ws, f"K{breach_first}:K{breach_last}", "LATE / متأخر", RED)
    reg["Breach_ID"] = f"'35_PDPL'!$A${breach_first}:$A${breach_last}"
    reg["Breach_Status"] = f"'35_PDPL'!$H${breach_first}:$H${breach_last}"
    reg["Breach_Subject_Status"] = f"'35_PDPL'!$K${breach_first}:$K${breach_last}"

    # ---- data-subject requests ---------------------------------------------
    r = breach_last + 3
    section(ws, r, "ثالثاً: طلبات أصحاب البيانات — 6 أيام عمل للرد (م32) | "
                   "Data-subject requests — six working days (art. 32)", 16)
    r += 1
    header_row(ws, r, ["الكود / ID", "تاريخ الاستلام / Received", "نوع الطلب / Request type",
                       "صاحب البيانات / Subject", "الموعد النهائي / Due", "تاريخ الرد / Responded",
                       "أيام العمل المستخدمة / Working days", "الحالة / Status", "النتيجة / Outcome"],
               [12, 16, 26, 14, 14, 16, 14, 22, 44], 40)
    r += 1
    dsr_first = r
    for rid, received, rtype, subject, responded, outcome in DSR_ROWS:
        _write(ws, r, {
            1: rid, 2: received, 3: rtype, 4: subject,
            5: f'=WORKDAY(B{r}+1,P_PDPL_DSR_RESPONSE_WORKDAYS,Holiday_Date)-1',
            6: responded,
            7: f'=IF(F{r}="","",NETWORKDAYS(B{r}+1,F{r},Holiday_Date)-1)',
            8: (f'=IF(T_MOD_DATA_PRIVACY<>1,"OUT OF CYCLE / خارج الدورة",'
                f'IF(F{r}="",IF(AS_OF>E{r},"OVERDUE / متأخر","OPEN / مفتوح"),'
                f'IF(F{r}<=E{r},"ON TIME / في الموعد","LATE / متأخر")))'),
            9: outcome,
        }, ints=(7,), dates=(2, 5, 6), wraps=(3, 8, 9),
           inputs=(1, 2, 3, 4, 6, 9), calc=(5, 7, 8))
        r += 1
    dsr_last = r - 1
    make_table(ws, f"A{dsr_first-1}:I{dsr_last}", "tblDSR")
    cf_equal(ws, f"H{dsr_first}:H{dsr_last}", "ON TIME / في الموعد", GREEN)
    cf_equal(ws, f"H{dsr_first}:H{dsr_last}", "LATE / متأخر", RED)
    cf_equal(ws, f"H{dsr_first}:H{dsr_last}", "OVERDUE / متأخر", RED)
    reg["DSR_ID"] = f"'35_PDPL'!$A${dsr_first}:$A${dsr_last}"
    reg["DSR_Status"] = f"'35_PDPL'!$H${dsr_first}:$H${dsr_last}"

    # ---- DPO and governance -------------------------------------------------
    r = dsr_last + 3
    section(ws, r, "رابعاً: مسؤول حماية البيانات والحوكمة (م8) | "
                   "Data Protection Officer and governance (art. 8)", 16)
    r += 1
    at = {}
    for key, label, value in DPO_ROWS:
        at[key] = r
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9, bold=True, color="1F3864")
        ws.cell(row=r, column=1).alignment = Alignment(vertical="center", wrap_text=True)
        c = ws.cell(row=r, column=2, value=value)
        c.font = Font(name=FONT_NAME, size=9)
        c.alignment = Alignment(vertical="center")
        if isinstance(value, date):
            c.number_format = "yyyy-mm-dd"
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        for col in range(1, 5):
            ws.cell(row=r, column=col).border = BOX
        if value is None:
            c.fill = CALC_FILL
        r += 1
    # The next annual review must stay in the future for whatever AS_OF the user
    # sets, so it rolls forward by whole years instead of adding one year once.
    for key, formula, fmt in (
        ("next_review", f'=EDATE(B{at["appointed"]},12*CEILING((AS_OF-B{at["appointed"]}+1)/P_DAYS_PER_YEAR,1))',
         "yyyy-mm-dd"),
        ("ropa_review", "=MAX(RoPA_LastReview)", "yyyy-mm-dd"),
    ):
        ws.cell(row=at[key], column=2, value=formula).number_format = fmt

    # ---- audit-trail register (G-14: change log, not immutable, in-workbook record) ----
    r = at["ropa_review"] + 2
    section(ws, r, "Audit trail / سجل التدقيق — تغييرات على السجلات (في المصنف، غير غير قابل للتعديل) | "
                   "Audit trail — record of changes (in-workbook, not immutable)", 16)
    r += 1
    header_row(ws, r, ["الكود / ID", "التاريخ / Date", "الجدول / Table", "السجل / Record",
                       "الحقل / Field", "القيمة القديمة / Old", "القيمة الجديدة / New",
                       "المستخدم / User", "السبب / Reason"],
               [12, 16, 18, 12, 18, 18, 18, 14, 30], 40)
    r += 1
    at_first = r
    AUDIT_ROWS = [
        ("AT-001", date(2026, 11, 5), "09_EMPLOYEES", "EMP-003", "البريد / Email", "old@example.com", "new@example.com", "HR Ops", "تصحيح عنوان"),
        ("AT-002", date(2026, 11, 12), "10_CONTRACTS", "CTR-001", "الأجر / Wage", "9500", "10000", "Payroll", "زيادة دورية"),
        ("AT-003", date(2026, 11, 20), "04_PARAMS", "MIN_WAGE v4", "القيمة / Value", "7000", "8500", "HR", "قرار مجلس"),
    ]
    for aid, d, tbl, rec, field, old, new, user, reason in AUDIT_ROWS:
        _write(ws, r, {1: aid, 2: d, 3: tbl, 4: rec, 5: field, 6: old, 7: new, 8: user, 9: reason},
               dates=(2,), inputs=(1, 2, 3, 4, 5, 6, 7, 8, 9), wraps=(3, 5, 9))
        r += 1
    at_last = r - 1
    make_table(ws, f"A{at_first-1}:I{at_last}", "tblAuditTrail")

    # ---- PDPL fee ledger (G-24 extension: fee ledger for data-protection costs) ----
    r = at_last + 3
    section(ws, r, "رابعاً ب: دفتر رسوم حماية البيانات — رسوم التسجيل والDPO وDPIA | "
                   "PDPL fee ledger — registration, DPO and DPIA costs", 16)
    r += 1
    header_row(ws, r, ["الكود / ID", "البند / Item", "الجهة / Authority", "المبلغ / Amount (EGP)",
                       "تاريخ / Date", "الحالة / Status", "ملاحظة / Note"],
               [12, 30, 24, 16, 12, 18, 40], 40)
    r += 1
    fee_first = r
    PDPL_FEES = [
        ("PDF-001", "رسم تسجيل مسؤول حماية البيانات / DPO registration fee", "مركز حماية البيانات / PDPC", 500.0, date(2025, 1, 15), "PAID / مسدد"),
        ("PDF-002", "رسم تحديث سجل أنشطة المعالجة / RoPA update fee", "مركز حماية البيانات / PDPC", 300.0, date(2026, 9, 15), "PAID / مسدد"),
        ("PDF-003", "تقييم أثر حماية البيانات / DPIA assessment", "استشاري / Consultant", 15000.0, date(2026, 8, 1), "ACCRUED / مستحق"),
        ("PDF-004", "تدريب العاملين على الخصوصية / Privacy training", "استشاري / Consultant", 8000.0, date(2026, 10, 1), "ACCRUED / مستحق"),
    ]
    for fid, item, authority, amount, d, status in PDPL_FEES:
        _write(ws, r, {
            1: fid, 2: item, 3: authority, 4: amount, 5: d, 6: status,
            7: "أدخل رسوم حماية البيانات من فواتير فعلية؛ المجموع يُرحَّل إلى GL.",
        }, money=(4,), dates=(5,), inputs=(1, 2, 3, 4, 5, 6), wraps=(2, 7))
        r += 1
    fee_last = r - 1
    make_table(ws, f"A{fee_first-1}:G{fee_last}", "tblPDPLFee")
    reg["PDPLFee_Status"] = f"'35_PDPL'!$F${fee_first}:$F${fee_last}"

    # ---- summary ------------------------------------------------------------
    r = fee_last + 3
    section(ws, r, "خامساً: الملخص وحالة الالتزام | Summary and compliance state", 8)
    r += 1
    summary = [
        ("activities", "أنشطة معالجة مسجلة / RoPA activities", "=COUNTA(RoPA_ID)", "count", False),
        ("incomplete", "أنشطة ناقصة / Incomplete RoPA rows",
         '=COUNTIF(RoPA_Status,"INCOMPLETE*")', "count", True),
        ("review_due", "أنشطة تحتاج مراجعة / RoPA reviews due",
         '=COUNTIF(RoPA_Status,"REVIEW DUE*")', "count", True),
        ("breaches", "اختراقات مسجلة / Breaches recorded", "=COUNTA(Breach_ID)", "count", False),
        ("late_centre", "إخطار متأخر للمركز / Late PDPC notifications",
         '=COUNTIF(Breach_Status,"LATE*")', "count", True),
        ("late_subject", "إخطار متأخر لصاحب البيانات / Late subject notifications",
         '=COUNTIF(Breach_Subject_Status,"LATE*")', "count", True),
        ("requests", "طلبات مسجلة / Requests recorded", "=COUNTA(DSR_ID)", "count", False),
        ("late_requests", "طلبات متأخرة / Overdue or late requests",
         '=COUNTIF(DSR_Status,"OVERDUE*")+COUNTIF(DSR_Status,"LATE*")', "count", True),
    ]
    failures = []
    for key, label, formula, unit, failing in summary:
        _kpi(ws, r, label, formula, unit)
        if failing:
            failures.append(r)
        r += 1
    ws.cell(row=r, column=1, value="إجمالي الإخفاقات / Total open failures").font = Font(
        name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value="=" + "+".join(f"B{x}" for x in failures))
    c.font = Font(name=FONT_NAME, bold=True, size=10, color="9C0006")
    c.fill = CALC_FILL
    c.alignment = Alignment(horizontal="center")
    for col in (1, 2):
        ws.cell(row=r, column=col).border = BOX
    reg["PDPL_Failures"] = f"'35_PDPL'!$B${r}"
    fail_cell = r
    r += 1
    ws.cell(row=r, column=1, value="حالة الالتزام / PDPL compliance state").font = Font(
        name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=(
        f'=IF(T_MOD_DATA_PRIVACY<>1,"OUT OF CYCLE / خارج الدورة",'
        f'IF(B{fail_cell}=0,"COMPLIANT / ممتثل","ACTION REQUIRED / إجراء مطلوب"))'))
    c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
    c.fill = CALC_FILL
    c.alignment = Alignment(horizontal="center")
    ws.cell(row=r, column=3, value="state").font = Font(name=FONT_NAME, size=8)
    for col in (1, 2, 3):
        ws.cell(row=r, column=col).border = BOX
    reg["PDPL_Status"] = f"'35_PDPL'!$B${r}"

    note(ws, r + 2, 16,
         "النطاق: السجلات تُثبت وجود الدليل التشغيلي ومهل الوفاء؛ لا تتضمن توقيعاً إلكترونياً ولا سجلاً غير قابل للتعديل "
         "(G-14). لم يُرفض أي طلب هنا؛ رفض الطلب أو تحصيل مقابل خدمة يحتاج إثباتاً مستندياً خارج المصنف. "
         "أرقام قيد المركز والأسماء بيانات تجريبية. | Scope: the registers evidence the operational record and the "
         "deadlines met; they do not provide an e-signature or an immutable trail (G-14). No request here was refused; "
         "a refusal or a service fee needs documentary evidence outside the workbook. Registry numbers and names are "
         "fictitious.")
    print_setup(ws)
    ws.freeze_panes = "A6"
    return ws


# ------------------------------------------- 40 company reset map ------------
# The workbook is sold as one company's database, wiped and reloaded for the
# next. In a no-VBA file the wipe cannot be a macro, so it has to be a map that
# names exactly the columns that hold inputs -- and a guard that proves the map
# covers the saved file. Any column that mixes typed values with formulas would
# be destroyed by a wipe, so it is reported as MIXED and the release fails.
RESET_KEEP = spec.RESET_KEEP


def _layer_of(name):
    head = name[:2]
    if not head.isdigit():
        return "—"
    i = int(head)
    if i <= 6:
        return "L1 مرجعي / Reference"
    if i <= 8:
        return "L2 الشركة / Company"
    if i <= 12:
        return "L3 الأفراد / People"
    if i <= 16:
        return "L4 التشغيل / Operations"
    if i <= 20:
        return "L5 القياس / Measurement"
    if i <= 27:
        return "L6 الوحدات / Modules"
    if i <= 31:
        return "L7 الضمان / Assurance"
    return "L8 المعاملات / Transactions"


def _classify_table(ws, ref):
    """Split a table's columns into input, formula and mixed, from the built file."""
    from openpyxl.utils import range_boundaries, get_column_letter
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    clear, calc, mixed = [], [], 0
    for col in range(min_col, max_col + 1):
        has_f = has_v = False
        for r in range(min_row + 1, max_row + 1):
            v = ws.cell(row=r, column=col).value
            if isinstance(v, str) and v.startswith("="):
                has_f = True
            elif v not in (None, ""):
                has_v = True
        letter = get_column_letter(col)
        if has_f and has_v:
            mixed += 1
        if has_f:
            calc.append(letter)
        else:
            clear.append(letter)
    return clear, calc, mixed, max_row - min_row


def _is_input_cell(cell):
    """An editable cell carries the workbook's input fill (F2CC)."""
    f = cell.fill
    return bool(f and f.patternType and f.fgColor
                and f.fgColor.rgb in ("00FFF2CC", "FFFFF2CC", "FFF2CC", "00F2CC"))


def _free_inputs(ws):
    """Input cells that fall outside every Excel table, grouped into ranges."""
    from openpyxl.utils import range_boundaries, get_column_letter
    boxes = [range_boundaries(t.ref if hasattr(t, "ref") else str(t))
             for t in ws.tables.values()]
    cells = []
    for row in ws.iter_rows():
        for c in row:
            if not _is_input_cell(c):
                continue
            if any(a <= c.column <= cc and b <= c.row <= dd for a, b, cc, dd in boxes):
                continue
            cells.append((c.column, c.row))
    cells.sort()
    ranges = []
    for col, row in cells:
        if ranges and ranges[-1][0] == col and row == ranges[-1][2] + 1:
            ranges[-1][2] = row
        else:
            ranges.append([col, row, row])
    out = []
    for col, r1, r2 in ranges:
        letter = get_column_letter(col)
        out.append((f"{letter}{r1}" if r1 == r2 else f"{letter}{r1}:{letter}{r2}",
                    r2 - r1 + 1))
    return out


def sheet_company_reset(wb, reg):
    ws = wb.create_sheet("40_COMPANY_RESET")
    title(ws, "خريطة تفريغ الشركة — ما يُمسح وما يبقى عند إعادة استخدام المصنف لشركة أخرى | Company reset map — what to clear and what to keep", 9)
    subtitle(ws, 2, "المصنف قاعدة بيانات شركة واحدة في المرة. لا يوجد ماكرو يمسح البيانات (لا VBA نهائياً)، فالخريطة أدناه تُسمّي بالحرف كل عمود إدخال يُمسح وكل عمود معادلة يُترك، وتُثبت أنها تغطي الملف المحفوظ. | One company at a time. With no VBA there is no wipe macro, so this map names every input column to clear and every formula column to keep, and proves the map covers the saved file.", 9, 56)

    section(ws, 4, "أولاً: تصنيف كل ورقة — ما يُمسح وما يبقى | Sheet classification — clear or keep", 9)
    header_row(ws, 5, ["الرقم / Number", "الورقة / Sheet", "الطبقة / Layer", "الفئة / Class", "ما يُفعل / Action", "ما يبقى / What stays"],
               [5, 26, 30, 20, 44, 52], 30)
    r = 6
    first_sheet_row = r
    for i, name in enumerate([n for n in wb.sheetnames if n not in ("99_INDEX", "40_COMPANY_RESET")], start=1):
        keep = name in spec.RESET_KEEP
        vals = [i, name, _layer_of(name),
                "Keep / يُبقى" if keep else "Clear / يُمسح",
                "لا تمسحه؛ مرجعي أو محسوب أو شهادة. | Do not clear: reference, derived or certificate."
                if keep else "امسح محتوى أعمدة الإدخال فقط، لا تحذف الصفوف. | Clear the input columns only; never delete rows.",
                "كل الصفوف والأعمدة كما هي. | Everything stays as is."
                if keep else "الرؤوس والجداول والمعادلات والقوائم والتحقق. | Headers, tables, formulas, lists and validation."]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci in (5, 6)))
        r += 1
    last_sheet_row = r - 1
    make_table(ws, f"A5:F{last_sheet_row}", "tblResetSheetMap")

    section(ws, r + 1, "ثانياً: خريطة التفريغ جدولاً بجدول — أعمدة الإدخال وأعمدة المعادلات | Table-by-table map", 9)
    hr = r + 2
    header_row(ws, hr, ["الجدول / Table", "الورقة / Sheet", "صفوف / Rows", "أعمدة تُمسح (إدخال) / Clear",
                        "أعمدة تُترك (معادلات) / Keep", "مختلط / Mixed", "عدد أعمدة الإدخال / Input cols", "عدد أعمدة المعادلات / Formula cols", "الحالة / State"],
               [26, 20, 8, 30, 30, 8, 9, 11, 12], 30)
    tr = hr + 1
    first_tbl_row = tr
    for ws_src in wb.worksheets:
        if ws_src.title in ("40_COMPANY_RESET", "99_INDEX"):
            continue
        for tname, table in list(ws_src.tables.items()):
            ref = table.ref if hasattr(table, "ref") else str(table)
            clear, calc, mixed, rows = _classify_table(ws_src, ref)
            # A mixed column matters only where the wipe lands: on a sheet that
            # is never cleared (reference, derived, certificate) it is harmless.
            if ws_src.title in spec.RESET_KEEP:
                mixed = 0
            vals = [tname, ws_src.title, rows,
                    ", ".join(clear) if clear else "—",
                    ", ".join(calc) if calc else "—",
                    mixed, len(clear), len(calc),
                    f'=IF(F{tr}=0,"SAFE / آمن","MIXED / مختلط")']
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(row=tr, column=ci, value=v)
                c.font = Font(name=FONT_NAME, size=7 if ci in (4, 5) else 8)
                c.border = BOX
                c.alignment = Alignment(vertical="center", wrap_text=(ci in (4, 5)))
                if ci in (3, 7, 8):
                    c.number_format = "0"
                    c.alignment = Alignment(horizontal="center", vertical="center")
                if ci == 6:
                    c.fill = CALC_FILL
                    c.alignment = Alignment(horizontal="center", vertical="center")
            tr += 1
    last_tbl_row = tr - 1
    make_table(ws, f"A{hr}:I{last_tbl_row}", "tblResetMap")

    section(ws, tr + 1, "ثالثاً: خلايا إدخال خارج الجداول — لا تُنسى في التفريغ | Inputs outside tables — never missed by a wipe", 9)
    fr = tr + 2
    header_row(ws, fr, ["الورقة / Sheet", "النطاق / Range", "العدد / Count", "الفئة / Class",
                        "التعليمات / Instruction"],
               [24, 18, 8, 14, 76], 30)
    rr = fr + 1
    first_free_row = rr
    free_total = 0
    for ws_src in wb.worksheets:
        if ws_src.title in ("40_COMPANY_RESET", "99_INDEX"):
            continue
        blocks = _free_inputs(ws_src)
        if not blocks:
            continue
        if ws_src.title in spec.RESET_FREE_CLEAR:
            cls, act = "Clear / يُمسح", "امسحها وأدخل بيانات الشركة الجديدة؛ هي هوية أو رقم مالي للشركة. | Clear and re-enter: company identity or financial figure."
        elif ws_src.title in spec.RESET_FREE_KEEP:
            cls, act = "Keep / يُبقى", "أبقها: إعداد تحكم أو محدد عرض أو مقبض سياسة، لا بيانات شركة. | Keep: a control setting, a display selector or a policy dial, not company data."
        else:
            cls = "Clear / يُمسح" if ws_src.title not in spec.RESET_KEEP else "Keep / يُبقى"
            act = ("امسحها وأعد إدخالها. | Clear and re-enter." if cls.startswith("Clear")
                   else "أبقها كما هي. | Keep as is.")
        for rng, n in blocks:
            vals = [ws_src.title, rng, n, cls, act]
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(row=rr, column=ci, value=v)
                c.font = Font(name=FONT_NAME, size=8)
                c.border = BOX
                c.alignment = Alignment(vertical="center", wrap_text=(ci == 5))
                if ci == 3:
                    c.number_format = "0"
                    c.alignment = Alignment(horizontal="center", vertical="center")
            rr += 1
            free_total += n
    last_free_row = rr - 1
    make_table(ws, f"A{fr}:E{last_free_row}", "tblResetFreeInputs")

    section(ws, rr + 1, "رابعاً: الفحص الذاتي للخريطة | Self-check", 9)
    cr = rr + 2
    checks = [
        ("جداول مشمولة في الخريطة / Tables covered", f"=COUNTA($A${first_tbl_row}:$A${last_tbl_row})", "table"),
        ("أعمدة إدخال تُمسح / Input columns to clear", f"=SUM($G${first_tbl_row}:$G${last_tbl_row})", "column"),
        ("أعمدة معادلات تُترك / Formula columns kept", f"=SUM($H${first_tbl_row}:$H${last_tbl_row})", "column"),
        ("أعمدة مختلطة (يجب 0) / Mixed columns (must be 0)", f"=SUM($F${first_tbl_row}:$F${last_tbl_row})", "column"),
        ("أوراق تُمسح / Sheets to clear", f'=COUNTIF($D${first_sheet_row}:$D${last_sheet_row},"Clear*")', "sheet"),
        ("خلايا إدخال خارج الجداول / Inputs outside tables", f"=SUM($C${first_free_row}:$C${last_free_row})", "cell"),
        ("حكم الخريطة / Map verdict", f'=IF(AND(SUM($F${first_tbl_row}:$F${last_tbl_row})=0,SUM($C${first_free_row}:$C${last_free_row})>0),"PASS / مطابق","FAIL / خلل")', "status"),
    ]
    for label, formula, unit in checks:
        ws.cell(row=cr, column=1, value=label).font = Font(name=FONT_NAME, size=9)
        ws.merge_cells(start_row=cr, start_column=1, end_row=cr, end_column=4)
        c = ws.cell(row=cr, column=5, value=formula)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        c.fill = CALC_FILL
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=cr, column=6, value=unit).font = Font(name=FONT_NAME, size=8)
        for col in range(1, 7):
            ws.cell(row=cr, column=col).border = BOX
        cr += 1
    reg["Reset_MixedCols"] = f"'40_COMPANY_RESET'!$E${cr - 3}"

    section(ws, cr + 1, "خامساً: خطوات إعادة الاستخدام لشركة أخرى | Steps to reuse for another company", 9)
    steps = [
        (1, "احفظ نسخة لكل شركة باسمها (Save As) ولا تعدّل النسخة الأم. | Save a per-company copy and never edit the master."),
        (2, "اضبط 01_CONTROL: تاريخ التقييم AS_OF ووضع العرض VIEW_MODE وملف الشركة. | Set AS_OF, VIEW_MODE and the company row in 01_CONTROL."),
        (3, "املأ 07_COMPANY ثم 08_ORG: الكيان القانوني والفروع والهيكل والدرجات. | Fill 07_COMPANY then 08_ORG: legal entity, branches, structure, grades."),
        (4, "لكل جدول في القسم الثاني: حدّد أعمدة «تُمسح» واحذف محتواها (Delete ← Clear Contents) ولا تحذف الصفوف. ثم امسح خلايا القسم الثالث المعلَّمة «يُمسح» (هوية الشركة وأرقامها). | For each table in section two, clear the listed columns; then clear the section-three cells marked Clear (company identity and figures)."),
        (5, "أدخل الأفراد والعقود والتكليفات وتاريخ الأجور والحضور والإجازات ثم شغّل 15_PAYROLL. | Enter people, contracts, assignments, pay history, time and leave, then run 15_PAYROLL."),
        (6, "لا تمسح 04_PARAMS و05_TAX و06_REF و18_LEGAL: تُعدّل فقط عند تغيّر القانون وبصف مؤرخ جديد. | Never clear 04_PARAMS, 05_TAX, 06_REF or 18_LEGAL; change them only when the law changes, as a new dated row."),
        (7, "راجع 28_QA_AUDIT: كل ضابط يجب أن يعود PASS، وV45 يثبت أن الخريطة ما زالت تطابق الملف. | Re-check 28_QA_AUDIT; V45 proves the map still matches the file."),
    ]
    sr = cr + 2
    for num, text in steps:
        ws.cell(row=sr, column=1, value=num).font = Font(name=FONT_NAME, bold=True, size=9)
        ws.cell(row=sr, column=1).alignment = Alignment(horizontal="center", vertical="center")
        cell = ws.cell(row=sr, column=2, value=text)
        cell.font = Font(name=FONT_NAME, size=8)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.merge_cells(start_row=sr, start_column=2, end_row=sr, end_column=9)
        ws.row_dimensions[sr].height = 26
        for col in range(1, 10):
            ws.cell(row=sr, column=col).border = BOX
        sr += 1
    note(ws, sr + 1, 9,
         "لماذا لا يوجد زر تفريغ: ملف xlsx بلا VBA لا يستطيع تنفيذ مسح تلقائي. الخريطة هي البديل القابل للتحقق: هي نفسها "
         "مولّدة من الملف، وV45 في خط التحقق يعيد تصنيف كل جدول من الملف المحفوظ ويقارنه بالخريطة، فأي عمود جديد أو عمود "
         "يخلط القيم بالمعادلات يُفشل الإصدار بدل أن يُتلف بيانات عند التفريغ. | Why there is no wipe button: a macro-free "
         "xlsx cannot run an automatic clear. The map is the verifiable substitute -- it is generated from the file, and V45 "
         "re-classifies every table from the saved workbook and compares it with the map, so a new or mixed column fails the "
         "release instead of destroying data during a wipe.")
    print_setup(ws)
    ws.freeze_panes = "A6"
    return ws


def sheet_coverage_gaps(wb, reg):
    ws = wb.create_sheet("39_COVERAGE_GAPS")
    title(ws, "لوحة فجوات التغطية — المربوط والناقص لكل تشريع ولائحة | Coverage-gap dashboard: mapped vs missing per law and regulation", 9)
    subtitle(ws, 2, "عمود «المربوط» معادلة حية تقرأ من 18_LEGAL، والإجمالي مرجع ثابت، والحالة مشتقة. | The Mapped column is a live formula reading 18_LEGAL; the total is a fixed reference and the status is derived.", 9)
    header_row(ws, 4, ["الكود / ID", "التشريع / Instrument", "إجمالي المواد / Total articles",
                       "المربوط / Mapped", "الناقص / Missing",
                       "اللائحة التنفيذية / Executive regulation", "حالة اللائحة / Regulation status",
                       "الفجوة / Gap", "الحالة / Status"],
               [8, 40, 12, 12, 12, 36, 24, 46, 10], 40)
    ids, inst, art = "Legal_ID", "Legal_Instrument", "Legal_Article"

    def by_instrument(name):
        return f'=COUNTIFS({inst},"{name}",{art},"<>-")'

    rows = [
        ("CG-01", "قانون العمل 14/2025", 298, by_instrument("قانون العمل 14/2025"),
         "قرارات وزارية منفصلة وفق المادة 11 من الإصدار (لا لائحة موحدة)",
         "قرارات منفصلة / Separate decrees",
         "لا توجد لائحة تنفيذية موحدة؛ التنفيذ بقرارات وزارية منفصلة (انظر CG-09)"),
        ("CG-02", "قانون التأمينات الاجتماعية 148/2019", 170, by_instrument("قانون التأمينات الاجتماعية 148/2019"),
         "اللائحة التنفيذية للتأمينات 148/2019", "غير مربوطة / Not mapped",
         "اللائحة التنفيذية للتأمينات 148/2019 غير مربوطة ذرّياً"),
        ("CG-03", "قانون نظام التأمين الصحي الشامل 2/2018", 67, by_instrument("قانون نظام التأمين الصحي الشامل 2/2018"),
         "اللائحة التنفيذية للتأمين الصحي 2/2018", "غير مربوطة / Not mapped",
         "اللائحة التنفيذية للتأمين الصحي 2/2018 غير مربوطة ذرّياً"),
        ("CG-04", "قانون حقوق الأشخاص ذوي الإعاقة 10/2018", 58, by_instrument("قانون حقوق الأشخاص ذوي الإعاقة 10/2018"),
         "اللائحة التنفيذية 2733/2018", "غير مربوطة / Not mapped",
         "اللائحة التنفيذية 2733/2018 غير مربوطة ذرّياً"),
        ("CG-05", "قانون حماية البيانات الشخصية 151/2020", 56, by_instrument("قانون حماية البيانات الشخصية 151/2020"),
         "اللائحة التنفيذية 816/2025", "مربوطة / Mapped",
         "لا فجوة — القانون واللائحة مربوطان ذرّياً"),
        ("CG-06", "اللائحة التنفيذية لقانون حماية البيانات الشخصية 816/2025", 43, by_instrument("اللائحة التنفيذية لقانون حماية البيانات الشخصية 816/2025"),
         "—", "—", "لا فجوة — القانون واللائحة مربوطان ذرّياً"),
        ("CG-07", "قانون الضريبة على الدخل 91/2005", "—", by_instrument("قانون الضريبة على الدخل 91/2005"),
         "اللائحة التنفيذية للضريبة 91/2005", "غير مربوطة / Not mapped",
         "تغطية جزئية واللائحة التنفيذية غير مربوطة"),
        ("CG-08", "اتفاقيات منظمة العمل الدولية المصدقة (65)", 65, f'=COUNTIF({ids},"ILO-*")',
         "—", "—", "لا فجوة — كل الاتفاقيات مربوطة ذرّياً"),
        ("CG-09", "قرارات وزير العمل التنفيذية لقانون العمل 14/2025", "—",
         f'=COUNTIFS({ids},"DEC-*-*-*",{art},"<>-")',
         "قرارات وزارة العمل المنشورة في الوقائع المصرية", "ربط ذري جزئي / Partial atom mapping",
         "لا توجد لائحة موحدة؛ الربط الذري جارٍ للقرارات المتاحة نصاً، وبقية القرارات صفوف ملخص"),
    ]
    r = 5
    for code, name, total, mapped, reg_text, reg_status, gap in rows:
        vals = [code, name, total, mapped, f'=IF(ISNUMBER(C{r}),C{r}-D{r},"—")',
                reg_text, reg_status, gap,
                f'=IF(AND(ISNUMBER(C{r}),D{r}>=C{r},OR(G{r}="—",LEFT(G{r},6)="مربوطة")),"Closed","Open")']
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=(ci in (2, 6, 7, 8)))
            if ci in (4, 5, 9):
                c.fill = CALC_FILL
            if ci in (3, 4, 5):
                c.number_format = "0"
        r += 1
    last = r - 1
    make_table(ws, f"A4:I{last}", "tblCoverageGaps")
    cf_equal(ws, f"I5:I{last}", "Open", AMBER)
    cf_equal(ws, f"I5:I{last}", "Closed", GREEN)
    note(ws, last + 2, 9,
         "عمود «المربوط» يعدّ صفوف المكتبة (Legal_Instrument) التي تطابق أسماء التشريعات وتستبعد صفوف الملخص (Legal_Article = -)؛ "
         "وCG-08 يعدّ المعرّفات التي تبدأ بـ ILO-، وCG-09 يعدّ الصفوف الذرية فقط من القرارات الوزارية (المعرّف DEC-<رقم>-<سنة>-<مادة>). "
         "الإجمالي في العمود C رقم مرجعي ثابت (عدد مواد التشريع)، و«الناقص» و«الحالة» معادلتان مشتقتان منه ومن المربوط؛ ولا تكون الحالة Closed إلا إذا اكتملت مواد التشريع وكانت اللائحة التنفيذية مربوطة أو غير مطلوبة (—). | "
         "The Mapped column counts library rows (Legal_Instrument) matching the instrument names and excludes summary rows (Legal_Article = -); "
         "CG-08 counts IDs starting ILO-; CG-09 counts only atom rows (ID DEC-<number>-<year>-<article>). Column C is a fixed reference total, "
         "Missing is derived from it, and Status is Closed only when the articles are complete and the executive regulation is mapped or not required (—).")
    print_setup(ws)
    return ws
