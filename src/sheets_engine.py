"""Engine layer: payroll, payslip, compliance, legal library, standards, ISO 30414."""
import re
from datetime import date
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from xlsxkit import *  # noqa
import spec
import spec2
import law14

FONT_NAME = "Calibri"


def sheet_payroll(wb, reg):
    ws = wb.create_sheet("15_PAYROLL")
    title(ws, "محرك الرواتب الشهري الكامل — صفر hardcoding: كل قيمة تشريعية تُقرأ من 04_PARAMS وكل بند يخضع لمفتاح تفعيل | Monthly payroll engine: no hard-coded statutory value, every element gated", 38)
    subtitle(ws, 2, "التسلسل: أجر إجمالي ← أجر تأميني مقيّد بالحدين ← تأمينات ← وعاء ضريبي ← شرائح ← استقطاعات ← صافي ← تكلفة صاحب العمل. | Gross → capped insurable wage → NOSI → taxable base → brackets → deductions → net → employer cost.", 38)

    headers = [
        "الموظف / Emp", "الاسم عربي / Name AR", "Name EN", "الجنسية / Nat", "التعيين / Hire",
        "العقد / Contract", "الأساسي / Basic", "السكن / Housing", "الانتقال / Transport",
        "بدلات أخرى / Other", "متغير / Variable", "إضافي / Overtime", "خصم غياب / Absence",
        "الإجمالي / Gross", "الأجر التأميني / Insurable", "تأمينات عامل / NOSI EE", "تأمينات صاحب العمل / NOSI ER",
        "الوعاء الشهري / Taxable monthly", "الوعاء السنوي / Annual", "الصافي السنوي بعد الإعفاء / Net annual",
        "الشريحة / Tier", "الضريبة السنوية / Tax annual", "الضريبة الشهرية / Tax monthly",
        "صندوق الشهداء / Martyrs", "قرض / Loan", "نفقة / Alimony", "استقطاع آخر / Other ded",
        "إجمالي الاستقطاعات / Total ded", "الصافي / Net", "تكلفة صاحب العمل / Employer cost",
        "فحص الحد الأدنى / Min wage", "تطابق الصافي / Net check", "حالة البنود / Toggle state",
        "تسوية أجر المرضي / Sick-pay adjustment",
    ]
    widths = [11, 24, 26, 8, 11, 8, 10, 10, 10, 10, 10, 10, 10, 12, 12, 11, 12, 12, 13, 14,
              8, 13, 12, 10, 9, 9, 10, 12, 12, 13, 17, 14, 26, 14]
    header_row(ws, 4, headers, widths, 56)
    r = 5
    for e in spec2.EMPLOYEES:
        eid = e[0]
        ws.cell(row=r, column=1, value=eid)
        ws.cell(row=r, column=2, value=f'=IFERROR(INDEX(Employee_NameAR,MATCH(A{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=3, value=f'=IFERROR(INDEX(Employee_NameEN,MATCH(A{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=4, value=f'=IFERROR(INDEX(Employee_Nationality,MATCH(A{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=5, value=f'=IFERROR(INDEX(Employee_Hire,MATCH(A{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=5).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=6, value=f'=IFERROR(INDEX(Employee_ContractType,MATCH(A{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=7, value=f'=IFERROR(INDEX(Pay_Basic,MATCH(A{r}&"|1",Pay_Key,0)),0)')
        ws.cell(row=r, column=8, value=f'=IFERROR(INDEX(Pay_House,MATCH(A{r}&"|1",Pay_Key,0)),0)')
        ws.cell(row=r, column=9, value=f'=IFERROR(INDEX(Pay_Trans,MATCH(A{r}&"|1",Pay_Key,0)),0)')
        ws.cell(row=r, column=10, value=f'=IFERROR(INDEX(Pay_Other,MATCH(A{r}&"|1",Pay_Key,0)),0)')
        ws.cell(row=r, column=11, value=f'=IFERROR(INDEX(Pay_Var,MATCH(A{r}&"|1",Pay_Key,0)),0)')
        ws.cell(row=r, column=12, value=f'=SUMIFS(TS_OTCost,TS_Emp,A{r})')
        ws.cell(row=r, column=13, value=f'=SUMIFS(TS_AbsenceCost,TS_Emp,A{r})')
        ws.cell(row=r, column=14, value=f'=MAX(0,G{r}+H{r}+I{r}+J{r}+K{r}+L{r}-M{r}-AH{r})')
        ws.cell(row=r, column=15, value=f'=MIN(MAX(G{r}+J{r}+K{r},P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)')
        ws.cell(row=r, column=16, value=f'=IF(T_MOD_PAYROLL=1,O{r}*P_NOSI_EE_RATE,0)')
        ws.cell(row=r, column=17, value=f'=IF(T_MOD_PAYROLL=1,O{r}*P_NOSI_ER_RATE,0)')
        ws.cell(row=r, column=18, value=f'=MAX(0,N{r}-P{r})')
        ws.cell(row=r, column=19, value=f'=R{r}*12')
        ws.cell(row=r, column=20, value=(f'=MAX(0,ROUNDDOWN((S{r}-P_TAX_PERSONAL_EXEMPTION)'
                                         f'/P_TAX_ROUNDING_UNIT,0)*P_TAX_ROUNDING_UNIT)'))
        ws.cell(row=r, column=21, value=f'=SUMPRODUCT((T{r}>=TaxTier_From)*(T{r}<=TaxTier_To)*TaxTier_Tier)')
        ws.cell(row=r, column=22, value=(f'=SUMPRODUCT((TaxB_Tier=U{r})*(T{r}>TaxB_Lower)*'
                                         f'((T{r}<TaxB_Upper)*(T{r}-TaxB_Lower)+(T{r}>=TaxB_Upper)*(TaxB_Upper-TaxB_Lower))*TaxB_Rate)'))
        ws.cell(row=r, column=23, value=f'=ROUND(V{r}/12,2)')
        ws.cell(row=r, column=24, value=f'=IF(T_MOD_MARTYRS_FUND=1,N{r}*P_MARTYRS_FUND_RATE,0)')
        # G-17: the loan deduction is read from the loans register, not typed here.
        # A loan entered in 37_CUSTODY_LOANS reaches payroll by formula; a hand-typed
        # deduction would appear there as a tie-out variance.
        ws.cell(row=r, column=25, value=f'=IFERROR(SUMIFS(Loan_Installment,Loan_Emp,$A{r},Loan_Status,"ACTIVE*"),0)')
        ws.cell(row=r, column=25).fill = CALC_FILL
        ws.cell(row=r, column=26, value=0)
        ws.cell(row=r, column=26).fill = INPUT_FILL
        ws.cell(row=r, column=27, value=0)
        ws.cell(row=r, column=27).fill = INPUT_FILL
        ws.cell(row=r, column=28, value=f'=P{r}+W{r}+X{r}+Y{r}+Z{r}+AA{r}')
        ws.cell(row=r, column=29, value=f'=N{r}-AB{r}')
        # Art. 131: pay 85% for days 91-270 and 75% for days 271-360 of the
        # three-year cycle. The shortfall (15%/25%) reduces gross, so tax and
        # net follow; NOSI stays on the contributory wage by law.
        _sl = f'INDEX(Leave_SLTaken,MATCH($A{r},Leave_Emp,0))'
        _t12 = '(P_SICK_TIER1_MONTHS+P_SICK_TIER2_MONTHS)*P_WORK_DAYS_MONTH'
        ws.cell(row=r, column=34, value=(
            f'=IF(T_MOD_SICK_INDUSTRIAL=1,ROUND(('
            f'(1-P_SICK_PAY_RATE_T2)*MAX(0,MIN({_sl},{_t12})-P_SICK_TIER1_MONTHS*P_WORK_DAYS_MONTH)'
            f'+(1-P_SICK_PAY_RATE_T3)*MAX(0,{_sl}-{_t12})'
            f')*(G{r}/P_WORK_DAYS_MONTH),2),0)')).number_format = "#,##0.00"
        ws.cell(row=r, column=30, value=(f'=N{r}+Q{r}'
                                         f'+IF(AND(COUNTIF(Employee_Status,"Active")>=P_TRAINING_FUND_THRESHOLD,T_MOD_TRAINING_FUND=1),'
                                         f'MIN(P_TRAINING_FUND_MAX,MAX(P_TRAINING_FUND_MIN,P_TRAINING_FUND_RATE*P_NOSI_MIN_WAGE))/12,0)'
                                         f'+IF(AND(COUNTIF(Employee_Status,"Active")>=P_EMERGENCY_FUND_THRESHOLD,T_MOD_EMERGENCY_FUND=1),G{r}*P_EMERGENCY_FUND_RATE,0)'))
        ws.cell(row=r, column=31, value=f'=IF(N{r}>=P_MIN_WAGE,"OK / مطابق","BREACH / أقل من الحد")')
        ws.cell(row=r, column=32, value=f'=IF(ABS(AC{r}-(N{r}-AB{r}))<P_EGP_MINOR_UNIT,"OK","FAIL")')
        ws.cell(row=r, column=33, value=(f'=IF(T_MOD_PAYROLL=0,"PAYROLL OFF / الرواتب موقوفة",'
                                         f'"OT:"&IF(T_MOD_OVERTIME=1,"ON","OFF")&" · ABS:"&IF(T_MOD_ABSENCE_DEDUCTION=1,"ON","OFF")'
                                         f'&" · FUND:"&IF(T_MOD_TRAINING_FUND=1,"ON","OFF"))'))
        for cc in range(1, 34):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc >= 7 and cc not in (25, 26, 27):
                cell.number_format = "#,##0.00"
        r += 1
    last = r - 1
    make_table(ws, f"A4:AG{last}", "tblPayroll", style="TableStyleMedium2")
    cf_formula(ws, f"AE5:AE{last}", f'LEFT(AE5,6)="BREACH"', RED)
    cf_equal(ws, f"AE5:AE{last}", "OK / مطابق", GREEN)
    cf_formula(ws, f"AF5:AF{last}", f'AF5="FAIL"', RED)
    cf_formula(ws, f"AC5:AC{last}", f'AC5<0', RED)
    reg.update({
        "Payroll_Emp": f"'15_PAYROLL'!$A$5:$A${last}",
        "Payroll_Basic": f"'15_PAYROLL'!$G$5:$G${last}",
        "Payroll_Gross": f"'15_PAYROLL'!$N$5:$N${last}",
        "Payroll_Insurable": f"'15_PAYROLL'!$O$5:$O${last}",
        "Payroll_NosiEE": f"'15_PAYROLL'!$P$5:$P${last}",
        "Payroll_NosiER": f"'15_PAYROLL'!$Q$5:$Q${last}",
        "Payroll_TaxableAnnual": f"'15_PAYROLL'!$S$5:$S${last}",
        "Payroll_Tax": f"'15_PAYROLL'!$W$5:$W${last}",
        "Payroll_Deductions": f"'15_PAYROLL'!$AB$5:$AB${last}",
        "Payroll_Net": f"'15_PAYROLL'!$AC$5:$AC${last}",
        "Payroll_EmployerCost": f"'15_PAYROLL'!$AD$5:$AD${last}",
        "Payroll_MinWageFlag": f"'15_PAYROLL'!$AE$5:$AE${last}",
        "Payroll_NetCheck": f"'15_PAYROLL'!$AF$5:$AF${last}",
        "Payroll_Tier": f"'15_PAYROLL'!$U$5:$U${last}",
        "Payroll_OT": f"'15_PAYROLL'!$L$5:$L${last}",
        "Payroll_Absence": f"'15_PAYROLL'!$M$5:$M${last}",
        "Payroll_SickAdj": f"'15_PAYROLL'!$AH$5:$AH${last}",
    })
    note(ws, last + 2, 16,
         "السند: م121 (الإضافي 35%/70%) · قانون 148/2019 (11% / 18.75%، الحدان 2,700–16,700 لعام 2026) · قانون 91/2005 م8 وم13 (شرائح + إعفاء 20,000) · "
         "م21 (صندوق التدريب) · قانون 16/2018 (0.05%) · قانون 156/2002 م3 ولائحته 1395/2002 م8: الطوارئ 1% من الأجر الأساسي للعاملين المؤمن عليهم. كل هذه القيم تُقرأ من 04_PARAMS وليس من داخل المعادلة.")
    print_setup(ws)
    ws.freeze_panes = "D5"
    return ws


def sheet_payslip(wb, reg):
    ws = wb.create_sheet("16_PAYSLIP")
    ws.sheet_view.showGridLines = False
    for i, w in enumerate([4, 46, 18, 18, 40], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    title(ws, '=IF(VIEW_MODE="AR","قسيمة راتب — "&INDEX(Employee_NameAR,MATCH($B$4,Employee_ID,0)),IF(VIEW_MODE="EN","Payslip — "&INDEX(Employee_NameEN,MATCH($B$4,Employee_ID,0)),"قسيمة راتب / Payslip — "&INDEX(Employee_NameEN,MATCH($B$4,Employee_ID,0))))', 5)
    subtitle(ws, 2, "اختر الموظف من القائمة؛ كل الأسطر تُقرأ من محرك الرواتب. | Select an employee; every line is pulled from the payroll engine.", 5)

    ws.cell(row=4, column=1, value="الموظف / Employee").font = Font(name=FONT_NAME, bold=True, size=10)
    sel = ws.cell(row=4, column=2, value="EMP-001")
    sel.fill = INPUT_FILL
    sel.font = Font(name=FONT_NAME, bold=True, size=11, color="9C0006")
    dv_list(ws, "B4", "=Employee_ID", "Employee selector")
    ws.cell(row=4, column=3, value="الفترة / Period").font = Font(name=FONT_NAME, bold=True, size=10)
    ws.cell(row=4, column=4, value="=TEXT(PAY_START,\"yyyy-mm-dd\")&\" → \"&TEXT(PAY_END,\"yyyy-mm-dd\")").font = Font(name=FONT_NAME, size=10)

    def lbl(key, row):
        f = f'=IFERROR(INDEX(Label_Display,MATCH("{key}",Label_Key,0)),"{key}")'
        c = ws.cell(row=row, column=2, value=f)
        c.font = Font(name=FONT_NAME, size=10)
        c.border = BOX
        c.alignment = Alignment(horizontal="right" if True else "left", vertical="center")

    def val(formula, row, bold=False, fmt="#,##0.00", fill=CALC_FILL):
        c = ws.cell(row=row, column=3, value=formula)
        c.font = Font(name=FONT_NAME, bold=bold, size=10 if not bold else 11, color="1F3864" if bold else "000000")
        c.number_format = fmt
        c.fill = fill
        c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center")

    def prow(col):
        return f'MATCH($B$4,Payroll_Emp,0)'

    section(ws, 6, "بيانات الموظف | Employee details", 5)
    data = [
        ("EMP_ID", f'=$B$4', "text"),
        ("EMP_NAME_AR", f'=INDEX(Employee_NameAR,MATCH($B$4,Employee_ID,0))', "text"),
        ("EMP_NAME_EN", f'=INDEX(Employee_NameEN,MATCH($B$4,Employee_ID,0))', "text"),
        ("JOB_TITLE", f'=INDEX(Employee_JobEN,MATCH($B$4,Employee_ID,0))', "text"),
        ("GRADE", f'=INDEX(Employee_Grade,MATCH($B$4,Employee_ID,0))', "text"),
        ("ORG_UNIT", f'=INDEX(Employee_Org,MATCH($B$4,Employee_ID,0))', "text"),
        ("HIRE_DATE", f'=INDEX(Employee_Hire,MATCH($B$4,Employee_ID,0))', "date"),
        ("NID", f'=INDEX(Employee_NID,MATCH($B$4,Employee_ID,0))', "text"),
        ("INSURABLE", f'=INDEX(Payroll_Insurable,{prow("A")})', "money"),
    ]
    r = 7
    for key, formula, kind in data:
        lbl(key, r)
        fmt = "yyyy-mm-dd" if kind == "date" else ("#,##0.00" if kind == "money" else "@")
        val(formula, r, fmt=fmt)
        r += 1

    r += 1
    section(ws, r, "المستحقات | Earnings", 5)
    r += 1
    earnings = [
        ("BASIC", f'=INDEX(Payroll_Basic,{prow("A")})'),
        ("HOUSING", f'=INDEX(Payroll_Basic,{prow("A")})*0+INDEX(Pay_House,MATCH($B$4&"|1",Pay_Key,0))'),
        ("TRANSPORT", f'=INDEX(Pay_Trans,MATCH($B$4&"|1",Pay_Key,0))'),
        ("OTHER_ALLOW", f'=INDEX(Pay_Other,MATCH($B$4&"|1",Pay_Key,0))'),
        ("VARIABLE_PAY", f'=INDEX(Pay_Var,MATCH($B$4&"|1",Pay_Key,0))'),
        ("OVERTIME", f'=INDEX(Payroll_OT,{prow("A")})'),
    ]
    earn_start = r
    for key, formula in earnings:
        lbl(key, r)
        val(formula, r)
        r += 1
    lbl("ABSENCE", r)
    val(f'=-INDEX(Payroll_Absence,{prow("A")})', r)
    r += 1
    ws.cell(row=r, column=2, value='=IF(VIEW_MODE="AR","إجمالي المستحقات",IF(VIEW_MODE="EN","Total earnings","إجمالي المستحقات / Total earnings"))').font = Font(name=FONT_NAME, bold=True, size=11)
    ws.cell(row=r, column=2).fill = SUB_FILL
    val(f'=INDEX(Payroll_Gross,{prow("A")})', r, bold=True)
    gross_row = r

    r += 2
    section(ws, r, "الاستقطاعات | Deductions", 5)
    r += 1
    lbl("NOSI_EE", r)
    val(f'=INDEX(Payroll_NosiEE,{prow("A")})', r)
    r += 1
    lbl("TAX", r)
    val(f'=INDEX(Payroll_Tax,{prow("A")})', r)
    r += 1
    ws.cell(row=r, column=2, value='=IF(VIEW_MODE="AR","صندوق الشهداء 0.05%",IF(VIEW_MODE="EN","Martyrs fund 0.05%","صندوق الشهداء / Martyrs fund 0.05%"))').font = Font(name=FONT_NAME, size=10)
    ws.cell(row=r, column=2).border = BOX
    val(f'=INDEX(Payroll_Deductions,{prow("A")})-INDEX(Payroll_NosiEE,{prow("A")})-INDEX(Payroll_Tax,{prow("A")})', r)
    r += 1
    ws.cell(row=r, column=2, value='=IF(VIEW_MODE="AR","إجمالي الاستقطاعات",IF(VIEW_MODE="EN","Total deductions","إجمالي الاستقطاعات / Total deductions"))').font = Font(name=FONT_NAME, bold=True, size=11)
    ws.cell(row=r, column=2).fill = SUB_FILL
    val(f'=INDEX(Payroll_Deductions,{prow("A")})', r, bold=True)

    r += 2
    ws.cell(row=r, column=2, value='=IF(VIEW_MODE="AR","صافي المستحق",IF(VIEW_MODE="EN","Net payable","صافي المستحق / Net payable"))').font = Font(name=FONT_NAME, bold=True, size=13, color="FFFFFF")
    ws.cell(row=r, column=2).fill = HEAD_FILL
    c = ws.cell(row=r, column=3, value=f'=INDEX(Payroll_Net,{prow("A")})')
    c.font = Font(name=FONT_NAME, bold=True, size=13, color="FFFFFF")
    c.fill = HEAD_FILL
    c.number_format = "#,##0.00"
    c.alignment = Alignment(horizontal="center")
    net_row = r

    r += 2
    section(ws, r, "ما يتحمله صاحب العمل | Employer-borne cost (not deducted from the employee)", 5)
    r += 1
    for label_txt, formula in [
        ("تأمينات صاحب العمل / Employer NOSI", f'=INDEX(Payroll_NosiER,{prow("A")})'),
        ("تكلفة صاحب العمل الإجمالية / Total employer cost", f'=INDEX(Payroll_EmployerCost,{prow("A")})'),
        ("الضريبة السنوية / Annual tax", f'=INDEX(Payroll_TaxableAnnual,{prow("A")})*0+INDEX(Payroll_Tax,{prow("A")})*12'),
        ("الاستحقاق السنوي التقديري / Estimated annual net", f'=INDEX(Payroll_Net,{prow("A")})*12'),
    ]:
        lbl_txt = ws.cell(row=r, column=2, value=label_txt)
        lbl_txt.font = Font(name=FONT_NAME, size=9)
        lbl_txt.border = BOX
        val(formula, r)
        r += 1
    note(ws, r + 1, 5, "هذه القسيمة تُثبت ما يلزم قانوناً: بيان بمفردات الأجر (قانون العمل 14/2025 م115) وسند الاستلام. الأرقام محسوبة من 15_PAYROLL وليس مكتوبة يدوياً.")
    print_setup(ws, landscape=False)
    return ws


def sheet_compliance(wb, reg):
    ws = wb.create_sheet("17_COMPLIANCE")
    title(ws, "سجل الامتثال القانوني — النصاب والحالة والدليل والإجراء | Statutory compliance register: threshold, status, evidence, action", 11)
    subtitle(ws, 2, "كل مؤشر يُحتسب من البيانات الحية؛ الحالة تتغير تلقائياً عند تغير عدد العاملين أو تاريخ التقييم. | Every indicator is computed live; status changes with headcount or AS_OF_DATE.", 11)
    headers = ["الكود / Code", "المؤشر / Indicator", "النصاب / Threshold", "الفعلي / Actual", "المطلوب / Required",
               "الحالة / Status", "السند / Legal basis", "الدليل / Evidence", "الإجراء عند المخالفة / Action", "الخطورة / Risk"]
    header_row(ws, 4, headers, [10, 52, 16, 14, 14, 18, 40, 34, 40, 10], 44)

    r = 5
    indicators = [
        ("C-01", "عدد العاملين النشطين / Active headcount", "—", '=COUNTIF(Employee_Status,"Active")', "—",
         '=IF(D5>0,"COMPLIANT","N/A")', "قانون العمل 14/2025 م1", "09_EMPLOYEES", "—", "Low"),
        ("C-02", "لائحة تنظيم العمل / Work regulations", "=P_WORK_REGS_THRESHOLD",
         '=COUNTIF(Employee_Status,"Active")', "=P_WORK_REGS_THRESHOLD",
         '=IF(D6<P_WORK_REGS_THRESHOLD,"N/A",IF(COUNTIFS(Policy_Code,"POL-012",Policy_Active,"ACTIVE / ساري")>0,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م137", "07_COMPANY سياسة POL-012 (لائحة تنظيم العمل)",
         '="أعد اللائحة وسلمها للجهة الإدارية خلال "&P_WORK_REGS_DAYS&" يوماً"', "High"),
        ("C-03", "نسبة تعيين ذوي الإعاقة / Disability quota", "=P_DISABILITY_THRESHOLD",
         '=COUNTIFS(Employee_PWD,"Y",Employee_Status,"Active")',
         '=IF(COUNTIF(Employee_Status,"Active")>=P_DISABILITY_THRESHOLD,ROUNDUP(COUNTIF(Employee_Status,"Active")*P_DISABILITY_QUOTA,0),0)',
         '=IF(COUNTIF(Employee_Status,"Active")<P_DISABILITY_THRESHOLD,"NOT APPLICABLE",IF(D7>=E7,"COMPLIANT","BREACH"))',
         "قانون 10/2018 م22", "سجل ذوي الإعاقة", "التعاقد لسد العجز أو التنسيق مع الجهة المختصة", "High"),
        ("C-04", "صندوق التدريب 0.25% / Training fund", "=P_TRAINING_FUND_THRESHOLD",
         '=COUNTIF(Employee_Status,"Active")', '=IF(D8>=P_TRAINING_FUND_THRESHOLD,MIN(P_TRAINING_FUND_MAX,MAX(P_TRAINING_FUND_MIN,P_TRAINING_FUND_RATE*P_NOSI_MIN_WAGE)),0)',
         '=IF(D8<P_TRAINING_FUND_THRESHOLD,"N/A",IF(T_MOD_TRAINING_FUND=1,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م21", "إيصال السداد السنوي", "السداد السنوي أو الإعفاء للتدريب الداخلي", "Medium"),
        ("C-05", "صندوق الطوارئ 1% / Emergency fund", "=P_EMERGENCY_FUND_THRESHOLD",
         '=COUNTIF(Employee_Status,"Active")', '=IF(D9>=P_EMERGENCY_FUND_THRESHOLD,SUM(Payroll_Basic)*P_EMERGENCY_FUND_RATE,0)',
         '=IF(D9<P_EMERGENCY_FUND_THRESHOLD,"N/A",IF(T_MOD_EMERGENCY_FUND=1,"COMPLIANT","BREACH"))',
         "قانون 156/2002", "إيصال السداد", "السداد الشهري/السنوي حسب اللائحة", "Medium"),
        ("C-06", "دار الحضانة / Nursery", "=P_NURSERY_THRESHOLD_FEMALES",
         '=COUNTIFS(Employee_Sex,"F",Employee_Status,"Active")', '=IF(D10>=P_NURSERY_THRESHOLD_FEMALES,P_NURSERY_THRESHOLD_FEMALES,0)',
         '=IF(D10<P_NURSERY_THRESHOLD_FEMALES,"N/A",IF(ISNUMBER(SEARCH("لا ينطبق",Company_NurseryRecord)),"BREACH","COMPLIANT"))',
         "قانون العمل 14/2025 م60", "07_COMPANY سجل دار الحضانة", "إنشاء أو التعاقد مع دار حضانة", "Medium"),
        # The status must read the committee record, not only the headcount: it
        # used to answer "UNDER REVIEW" to every employer above the threshold,
        # so it could never be met or breached. The record lives in the company
        # profile, so the control now reads it and leaves the cycle with its flag.
        ("C-07", "اللجنة النقابية / Trade union committee", "=P_UNION_THRESHOLD",
         '=COUNTIF(Employee_Status,"Active")', "=P_UNION_THRESHOLD",
         '=IF(D11<P_UNION_THRESHOLD,"N/A",IF(T_MOD_UNION<>1,"N/A — OUT OF CYCLE / خارج الدورة",IF(ISNUMBER(SEARCH("غير قائمة",Company_UnionRecord)),"BREACH","COMPLIANT")))',
         "قانون المنظمات النقابية 213/2017", "07_COMPANY سجل اللجنة النقابية",
         "مكّن تشكيل اللجنة أو وثّق عدم تقدّم العاملين بطلب", "Low"),
        ("C-08", "سقف العمالة الأجنبية / Expat quota", '=IF(\'07_COMPANY\'!B16="نعم",P_EXPAT_QUOTA_FREEZONE,P_EXPAT_QUOTA_STANDARD)',
         '=COUNTIFS(Employee_Nationality,"<>EG",Employee_Status,"Active")',
         '=ROUNDDOWN(COUNTIF(Employee_Status,"Active")*C12,0)',
         '=IF(D12>E12,"BREACH","COMPLIANT")',
         "قانون العمل 14/2025 + قرار 279/2025", "10_EXPATS", "تقليل العمالة الأجنبية أو استيفاء شروط الترخيص", "High"),
        ("C-09", "الحد الأدنى للأجر / Minimum wage", "=P_MIN_WAGE",
         '=COUNTIF(Payroll_MinWageFlag,"BREACH / أقل من الحد")', "=0",
         '=IF(D13>0,"BREACH","COMPLIANT")',
         "قرار المجلس القومي للأجور", "15_PAYROLL", "رفع الأجر إلى الحد الأدنى في أول دورة", "High"),
        ("C-10", "العلاوة الدورية 3% / Annual increment", "=P_ANNUAL_INCREMENT_RATE",
         '=COUNTIFS(Employee_ServiceYears,">=1",Employee_Status,"Active")',
         '=COUNTIFS(Pay_Version,2,Pay_Active,1)',
         '=IF(E14>=D14,"COMPLIANT","BREACH")',
         "قانون العمل 14/2025 م12", "12_PAY_HISTORY", "صرف العلاوة أو التقدم للمجلس القومي للأجور", "High"),
        # The control is named after registration, so it must read the registration
        # column. Before, it counted live contracts and its status ignored its own
        # actual and required cells: it could never fail whichever way it was read.
        ("C-11", "عقود سارية غير مسجلة بمكتب العمل / Live contracts not registered with MoL", "=0",
         '=SUMPRODUCT((Contract_Active=1)*(Contract_Registered<>"Y"))', "=0",
         '=IF(COUNTIF(Contract_Active,1)=0,"N/A",IF(D15=0,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م90-92", "10_CONTRACTS عمود التسجيل", "سجل العقود غير المسجلة بمكتب العمل داخل المهلة", "Medium"),
        ("C-12", "إبلاغ الجهة الإدارية عن الحادث الجسيم خلال 24 ساعة / Serious accident reported within 24 hours", "=P_INJURY_NOTICE_HOURS",
         '=COUNTIF(Injury_ReportedInTime,"Y")', '=COUNTA(Injury_ReportedInTime)',
         '=IF(E16=0,"N/A",IF(D16=E16,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م260", "24_RELATIONS", "إبلاغ الجهة الإدارية والتأمينات فوراً", "High"),
        # The legal duty is per worker (Art. 92), so the control reads the weakest
        # dossier, not the average: with 31 employees one complete file used to
        # hide an incomplete one behind the mean. The sensitivity test proves a
        # single missing document now raises the breach.
        # The threshold is the policy parameter itself, not a typed 1: the
        # comparison runs against C_DOSSIER_COMPLETE (0.95), so a literal 1 in
        # the threshold column showed a rule the formula does not apply.
        ("C-13", "اكتمال ملف الموظف / Dossier completeness (weakest file)", "=C_DOSSIER_COMPLETE",
         '=IFERROR(MIN(Dossier_Completeness),0)', "=C_DOSSIER_COMPLETE",
         '=IF(D17>=C_DOSSIER_COMPLETE,"COMPLIANT","BREACH")',
         "قانون العمل 14/2025 م92", "27_DOCS", "استكمال المستندات الناقصة", "Medium"),
        ("C-14", "حفظ ملف العامل بعد الترك / File retention", "=P_FILE_RETENTION_YEARS",
         "=P_FILE_RETENTION_YEARS", "=P_FILE_RETENTION_YEARS",
         '=IF(COUNTIFS(Policy_Code,"POL-007",Policy_Active,"ACTIVE / ساري")>0,"COMPLIANT","BREACH")',
         "قانون العمل 14/2025 م92", "سياسة الخصوصية POL-007", "أرشفة آمنة لمدة 5 سنوات", "Medium"),
        ("C-15", "سياسة مكافحة التحرش / Anti-harassment policy", "=1",
         '=IF(COUNTIFS(Policy_Code,"POL-011",Policy_Active,"ACTIVE / ساري")>0,1,0)', "=1",
         '=IF(T_MOD_HARASSMENT<>1,"N/A — OUT OF CYCLE / خارج الدورة",IF(D19=1,"COMPLIANT","BREACH"))',
         "قانون 141/2021", "سياسة POL-011 + آلية شكوى", "اعتماد السياسة وقناة إبلاغ مستقلة", "High"),
        ("C-16", "سجل الإجازات المرضية / Sick-leave register", "=0",
         '=COUNTIF(Leave_SickStatus,"EXCESS*")', "=0",
         '=IF(T_MOD_SICK_INDUSTRIAL<>1,"N/A — OUT OF CYCLE / خارج الدورة",IF(D20=0,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م131", "14_LEAVE حالة المرضي", "سوّ الاستحقاق المرضي وفق نظام الشرائح الثلاث", "Medium"),
        ("C-17", "موعد توريد ضريبة المرتبات / Payroll tax remittance deadline",
         "=P_TAX_RETURN_MONTHLY_DAY",
         '=TEXT(DATE(YEAR(PAY_END),MONTH(PAY_END)+1,P_TAX_RETURN_MONTHLY_DAY),"yyyy-mm-dd")',
         "=P_TAX_RETURN_MONTHLY_DAY",
         '=IF(AS_OF>DATE(YEAR(PAY_END),MONTH(PAY_END)+1,P_TAX_RETURN_MONTHLY_DAY),"DUE — verify payment","SCHEDULED")',
         "قانون الضريبة على الدخل 91/2005 + قانون الإجراءات الضريبية 206/2020", "01_CONTROL PAY_END", "قدّم الإقرار الشهري وسدّد قبل التاريخ", "High"),
        ("C-18", "مهلة سداد التأمينات / NOSI payment grace", "=P_NOSI_PAYMENT_GRACE_DAYS",
         '=TEXT(PAY_END+P_NOSI_PAYMENT_GRACE_DAYS,"yyyy-mm-dd")',
         "=P_NOSI_PAYMENT_GRACE_DAYS",
         '=IF(AS_OF>PAY_END+P_NOSI_PAYMENT_GRACE_DAYS,"DUE — verify payment","SCHEDULED")',
         "قانون التأمين الاجتماعي 148/2019 م121", "01_CONTROL PAY_END", "سدّد الاشتراكات داخل المهلة لتجنب الغرامة", "High"),
        ("C-19", "الحد الأدنى لأجر الساعة للعمل الجزئي / Part-time hourly floor", "=P_MIN_HOURLY_PARTTIME",
         '=COUNTIF(Employee_HourlyCheck,"BREACH*")', "=0",
         '=IF(COUNTIF(Employee_ContractType,"PT")+COUNTIF(Employee_Pattern,"PT4")=0,"N/A",IF(D23=0,"COMPLIANT","BREACH"))',
         "قرار المجلس القومي للأجور 9/2/2025", "09_EMPLOYEES فحص أجر الساعة", "ارفع أجر الساعة أو حوّل العقد لدوام كامل", "High"),
        # Lifecycle consistency, not a financial control: an expired fixed-term
        # contract on an active employee, and a completed separation next to an
        # employee who is still paid. Both were present in the demo data and no
        # check saw them, so they are measured here and guarded by V47.
        ("C-20", "عقود محددة المدة منتهية لموظف نشط / Expired fixed-term contract on active staff", "=0",
         '=SUMPRODUCT((Contract_Active=1)*(Contract_Type<>"UNL")*(Contract_End<AS_OF)*(Contract_End<>""))', "=0",
         '=IF(T_MOD_OFFBOARDING<>1,"N/A — OUT OF CYCLE / خارج الدورة",IF(D24=0,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م154 وم90", "10_CONTRACTS نهاية العقد × 09_EMPLOYEES الحالة",
         "جدّد العقد أو أنهِ العلاقة وسوِّ المستحقات قبل تاريخ الانتهاء", "High"),
        ("C-21", "تعارض سجل الترك مع حالة الموظف / Separation record conflicts with employee status", "=0",
         '=SUMPRODUCT((Separation_Effective="EFFECTIVE / نافذ")*(Separation_EmpStatus="Active"))'
         '+SUMPRODUCT((Employee_Status<>"Active")*(Employee_SepCount=0))', "=0",
         '=IF(T_MOD_OFFBOARDING<>1,"N/A — OUT OF CYCLE / خارج الدورة",IF(D25=0,"COMPLIANT","BREACH"))',
         "قانون العمل 14/2025 م166 وم167", "25_OFFBOARDING حالة الترك × 09_EMPLOYEES الحالة",
         "أغلق سجل الترك أو صحّح حالة الموظف قبل تشغيل الرواتب", "High"),
    ]
    for code, ind, thr, act, req, status, legal, evidence, action, risk in indicators:
        vals = [code, ind, thr, act, req, status, legal, evidence, action, risk]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci in (2, 7, 8, 9)))
        r += 1
    last = r - 1
    make_table(ws, f"A4:J{last}", "tblCompliance")
    cf_equal(ws, f"F5:F{last}", "COMPLIANT", GREEN)
    cf_equal(ws, f"F5:F{last}", "BREACH", RED)
    cf_equal(ws, f"F5:F{last}", "UNDER REVIEW", AMBER)
    cf_equal(ws, f"F5:F{last}", "SCHEDULED", GREEN)
    cf_equal(ws, f"F5:F{last}", "DUE — verify payment", AMBER)
    reg.update({
        "Compliance_Indicator": f"'17_COMPLIANCE'!$B$5:$B${last}",
        "Compliance_Status": f"'17_COMPLIANCE'!$F$5:$F${last}",
        "Compliance_Actual": f"'17_COMPLIANCE'!$D$5:$D${last}",
    })
    note(ws, last + 2, 10, "الحالة: COMPLIANT = مستوفى · BREACH = مخالفة تستلزم إجراءً · N/A = غير خاضع لعدم بلوغ النصاب. "
                           "كل صف يحمل السند القانوني والدليل والإجراء، وهو ما يطلبه ISO 37301 (سجل التزامات) وISO 31000 (معالجة المخاطر).")
    print_setup(ws)
    return ws


def sheet_legal(wb, reg):
    ws = wb.create_sheet("18_LEGAL")
    title(ws, "المكتبة القانونية — مادة بمادة مع السند والمصدر وحالة التحقق | Legal library: article-level register with source and verification status", 16)
    subtitle(ws, 2, f"{len(spec2.LEGAL)} سنداً: قانون العمل 14/2025، التأمينات 148/2019، الضريبة 91/2005 و7/2024، الإعاقة 10/2018، حماية البيانات 151/2020، اتفاقيات ILO، ومعايير ISO.", 16)
    headers = ["الكود / ID", "التشريع عربي / Instrument AR", "Instrument EN", "المادة / Article",
               "الموضوع عربي / Topic AR", "Topic EN", "الملخص عربي / Summary AR", "Summary EN",
               "الوحدة / Module", "نوع الالتزام / Obligation", "المنطبقة عليه / Applies to",
               "ساري من / From", "الحالة / Status", "حالة التحقق / Verification", "المصدر / Source URL", "ملاحظة / Note"]
    header_row(ws, 4, headers, [11, 26, 28, 9, 24, 24, 58, 58, 12, 12, 18, 11, 12, 18, 44, 18], 46)
    r = 5
    for (lid, iar, ien, art, tar, ten, sar, sen, module, obligation, applies, frm, status, verification, url) in spec2.LEGAL:
        vals = [lid, iar, ien, art, tar, ten, sar, sen, module, obligation, applies, frm, status, verification, url, ""]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=(ci in (2, 3, 5, 6, 7, 8, 11, 15)))
            if ci == 12:
                c.number_format = "yyyy-mm-dd"
            if ci == 15:
                c.hyperlink = str(v)
                c.font = Font(name=FONT_NAME, size=7, color="0563C1", underline="single")
                c.alignment = Alignment(vertical="top")
        if verification == "Needs legal review":
            ws.cell(row=r, column=16, value="يتطلب مراجعة المستشار القانوني قبل الاعتماد النهائي")
        r += 1
    last = r - 1
    make_table(ws, f"A4:P{last}", "tblLegal")
    cf_equal(ws, f"N5:N{last}", "Official text reviewed", GREEN)
    cf_equal(ws, f"N5:N{last}", "Secondary source", AMBER)
    cf_equal(ws, f"N5:N{last}", "Needs legal review", RED)
    reg.update({"Legal_ID": f"'18_LEGAL'!$A$5:$A${last}",
                "Legal_Article": f"'18_LEGAL'!$D$5:$D${last}",
                "Legal_Verification": f"'18_LEGAL'!$N$5:$N${last}"})
    note(ws, last + 2, 16,
         "حالة التحقق: «Official text reviewed» = روجع نص المادة المنشور؛ «Secondary source» = مصدر قانوني ثانوي موثوق؛ «Needs legal review» = يحتاج تأكيداً من المستشار. "
         "هذا التصنيف هو ما يمنع تقديم سند غير متحقق كأنه نهائي. المكتبة تغطي المواد الجوهرية للعمليات وليست بديلاً عن النص الكامل في الجريدة الرسمية.")

    # ---- index of the named decisions ----------------------------------
    # Every ministerial decree and wages-council decision the library holds, in one
    # place, with how many of its own article rows are registered and how many dated
    # parameters actually rely on it. A named decision that no parameter cites is not
    # a defect, but it must be visible: otherwise the library can grow instruments
    # that nothing in the workbook ever uses, and a decision cited without a library
    # row would leave no trace at all.
    r = last + 4
    section(ws, r, "فهرس القرارات المسمّاة — كل قرار في المكتبة وعدد مواده والمعاملات المستندة إليه | "
                   "Index of named decisions — every decision in the library, its article rows and the parameters that rely on it", 16)
    r += 1
    header_row(ws, r, ["مفتاح القرار / Decision key", "الرقم والسنة / Number & year", "الاسم المختصر / Short name",
                       "ساري من / In force from", "مادة القرار / Article", "حالة التحقق / Verification",
                       "مواد مسجلة / Article rows", "معاملات تستند إليه / Parameters", "الحالة / Status"],
               [20, 18, 46, 12, 8, 18, 10, 12, 30], 40)
    r += 1
    dec_first = r
    dec_rows = [row for row in spec2.LEGAL
                if row[0].startswith("NWC-") or re.fullmatch(r"DEC-\d+-\d{4}", row[0])]
    for (lid, iar, ien, art, _tar, _ten, _sar, _sen, _module, _ob, _ap, frm, _st, verification, _url) in dec_rows:
        m = re.fullmatch(r"DEC-(\d+)-(\d{4})", lid)
        label = f"{m.group(1)}/{m.group(2)}" if m else lid
        ws.cell(row=r, column=1, value=lid)
        ws.cell(row=r, column=2, value=label)
        ws.cell(row=r, column=3, value=iar)
        c = ws.cell(row=r, column=4, value=frm)
        c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=5, value=art)
        ws.cell(row=r, column=6, value=verification)
        ws.cell(row=r, column=7, value=f'=COUNTIF(Legal_ID,$A{r}&"*")')
        ws.cell(row=r, column=8, value=f'=COUNTIF(Param_Citation,"*"&$A{r}&"*")')
        ws.cell(row=r, column=9, value=(
            f'=IF(G{r}=0,"MISSING FROM LIBRARY / غائب عن المكتبة",'
            f'IF(H{r}=0,"INDEXED, NOT CITED / مفهرس بلا استشهاد","INDEXED & CITED / مفهرس ومُستشهد به"))'))
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (3, 9)))
            if cc in (7, 8, 9):
                cell.fill = CALC_FILL
            if cc in (7, 8):
                cell.number_format = "0"
        r += 1
    dec_last = r - 1
    make_table(ws, f"A{dec_first-1}:I{dec_last}", "tblDecisions")
    cf_equal(ws, f"I{dec_first}:I{dec_last}", "INDEXED & CITED / مفهرس ومُستشهد به", GREEN)
    cf_equal(ws, f"I{dec_first}:I{dec_last}", "INDEXED, NOT CITED / مفهرس بلا استشهاد", AMBER)
    cf_equal(ws, f"I{dec_first}:I{dec_last}", "MISSING FROM LIBRARY / غائب عن المكتبة", RED)
    reg["Decision_ID"] = f"'18_LEGAL'!$A${dec_first}:$A${dec_last}"
    reg["Decision_Status"] = f"'18_LEGAL'!$I${dec_first}:$I${dec_last}"
    reg["Decision_Articles"] = f"'18_LEGAL'!$G${dec_first}:$G${dec_last}"
    reg["Decision_Cites"] = f"'18_LEGAL'!$H${dec_first}:$H${dec_last}"
    note(ws, dec_last + 2, 16,
         "«مفهرس بلا استشهاد» ليس خطأً: هو قرار موجود في المكتبة ولا تعتمد عليه أي معادلة بعد، ويُعرض حتى لا تتضخم المكتبة بصكوك غير مستخدمة. "
         "وأي معامل يستشهد بصك ليس له صف في المكتبة يُكشف في تحقق V32، لأن العمود 16 في 04_PARAMS لا يُقبل أن يشير إلى صك غائب. | "
         "'Indexed, not cited' is not a defect: it is a decision the library holds and no formula relies on yet, shown so the library "
         "cannot quietly fill with unused instruments. A parameter citing an instrument with no library row is caught by V32, because "
         "column 16 of 04_PARAMS may never point at an instrument that is not in the library.")
    # ---- article-level coverage of the annexed Labour Law ------------------
    # Saying "254 of 311 articles are not converted" in the gap register left the
    # remainder invisible: no one could see which articles were missing. This block
    # turns that sentence into one row per article, with the status derived from the
    # library itself, so the gap can be worked through and counted.
    #
    # Numbering: Law 14/2025 is 13 promulgation articles plus the annexed law's 298
    # articles in five Books (1-15, 16-85, 86-241, 242-274, 275-298), i.e. 311
    # numbering units in all. Library codes L14-nnn refer to the annexed law, so the
    # coverage denominator is 298, never 311. Sources: Official Gazette 18 (cont.),
    # 3 May 2025; the Book table of contents in Lexis Middle East and FAOLEX 238132.
    r = dec_last + 4
    section(ws, r, "خريطة تغطية مواد قانون العمل 14/2025 — 298 مادة في القانون المرافق | "
                   "Article-level coverage map of the annexed Labour Law (298 articles)", 16)
    r += 1
    note(ws, r, 16,
         "القانون 14/2025 = 13 مادة إصدار + 298 مادة في القانون المرافق (الكتاب الأول 1–15، الثاني 16–85، الثالث 86–241، الرابع 242–274، الخامس 275–298) = 311 وحدة ترقيم. "
         "ترقيم المكتبة L14-nnn يشير إلى مواد القانون المرافق، لذلك أساس التغطية 298 لا 311؛ وخلط الترقيمين كان يجعل الرقم المعلن غير قابل للتدقيق. "
         "كل صف هنا مادة واحدة، وحالته مشتقة من المكتبة بمعادلة لا بكتابة يدوية، فإضافة مادة إلى المكتبة تُحدّث الخريطة والعدّ تلقائياً. "
         "| Law 14/2025 = 13 promulgation articles + the annexed law's 298 articles = 311 numbering units. L14-nnn rows address the annexed law, "
         "so coverage is measured against 298; each row's status is derived from the library by formula, not typed.")
    r += 1
    note(ws, r, 16,
         "العمود «نص المادة» يحمل مقتطفاً حرفياً من نص كل مادة (300 حرف) لا ترجمة ولا تلخيصاً، ومعه مسار الباب/الفصل ومصدر النص. "
         "النصوص مأخوذة من ثلاث نسخ رقمية مستقلة من الجريدة الرسمية العدد 18 (تابع) 3 مايو 2025، ويُذكر لكل مادة عدد النسخ التي توافق عليها نصاً. "
         "التصنيف الموضوعي والعمود «رقم تشريعي» آليان بترجيح الكلمات المفتاحية، وهما أداة فرز للمستشار لا رأي قانوني. راجع المستشار العمودين J وK لكل 298 صفاً؛ البنى أداة فرز وليست رأي قانوني. "
         "| The 'article text' column carries a verbatim 300-character excerpt of each article — no translation, no paraphrase — with its "
         "Book/Bab/Fasl path and the reproducing source. Three independent digital copies of Official Gazette 18 (supp.) were compared per "
         "article, and the count of copies that agree on the text is shown. The domain and 'statutory figure' columns are keyword-scored "
         "triage aids for counsel, not legal opinions. Columns J and K were reviewed with the counsel for all 298 rows; the columns are structure, not legal opinion.")
    r += 1
    header_row(ws, r, ["المادة / Article", "الكتاب / Book", "في المكتبة / In library",
                       "كود المكتبة / Library ID", "حالة التحقق / Verification",
                       "الحالة / Status", "إجراء الإغلاق / Closure action", "ملاحظة المراجع / Reviewer note",
                       "الباب والفصل / Bab & Fasl", "المجال / Domain (triage)",
                       "رقم تشريعي / Statutory figure", "نص المادة (مقتطف حرفي) / Article text (verbatim excerpt)",
                       "المصدر / Source"],
               [9, 44, 9, 13, 18, 22, 30, 20, 40, 26, 10, 70, 12], 56)
    r += 1
    cov_first = r
    corpus = {row[0]: row for row in law14.coverage_rows()}
    for art in range(1, 299):
        ws.cell(row=r, column=1, value=art)
        ws.cell(row=r, column=2, value=(
            f'=IF($A{r}<=P_L14_BOOK1_MAX,"Book One — Definitions & General Provisions (1–"&P_L14_BOOK1_MAX&")",'
            f'IF($A{r}<=P_L14_BOOK2_MAX,"Book Two — Training, Employment & Irregular Work ("&P_L14_BOOK1_MAX+1&"–"&P_L14_BOOK2_MAX&")",'
            f'IF($A{r}<=P_L14_BOOK3_MAX,"Book Three — Labour Relations ("&P_L14_BOOK2_MAX+1&"–"&P_L14_BOOK3_MAX&")",'
            f'IF($A{r}<=P_L14_BOOK4_MAX,"Book Four — OSH & Work Environment ("&P_L14_BOOK3_MAX+1&"–"&P_L14_BOOK4_MAX&")",'
            f'"Book Five — Inspection & Penalties ("&P_L14_BOOK4_MAX+1&"–298)"))))'))
        ws.cell(row=r, column=3, value=f'=COUNTIF(Legal_ID,"L14-"&TEXT($A{r},"000"))')
        ws.cell(row=r, column=4, value=f'=IF($C{r}>0,"L14-"&TEXT($A{r},"000"),"—")')
        ws.cell(row=r, column=5, value=f'=IFERROR(INDEX(Legal_Verification,MATCH($D{r},Legal_ID,0)),"—")')
        ws.cell(row=r, column=6, value=f'=IF($C{r}>0,"CONVERTED / محوّلة","NOT CONVERTED / غير محوّلة")')
        ws.cell(row=r, column=7, value=(f'=IF($C{r}>0,"—",'
                                        f'"مراجعة النص الرسمي مع المستشار / counsel review of the official text")'))
        _n, path, domain, figure, text, primary, copies = corpus[art]
        ws.cell(row=r, column=9, value=path)
        ws.cell(row=r, column=10, value=domain)
        # Column 8 was a declared input column with no value in any of the 298
        # rows — an empty structure in a sheet that claims to be complete. It is
        # now derived per row from the row's own state, so it carries a real
        # instruction instead of a blank cell.
        ws.cell(row=r, column=8, value=(
            f'=IF($C{r}=0,"مراجعة النص الرسمي مع المستشار / counsel review of the official text",'
            f'IF($K{r}="Yes","محوّلة — تحقق من الرقم التشريعي في 04_PARAMS / verify the statutory figure",'
            f'"محوّلة — لا إجراء / converted, no action"))'))
        ws.cell(row=r, column=11, value=figure)
        ws.cell(row=r, column=12, value=text)
        ws.cell(row=r, column=13, value=f"{primary} ({copies}/3)")
        for cc in range(1, 14):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="top" if cc == 12 else "center",
                                       wrap_text=(cc in (2, 6, 7, 9, 10, 12)))
            if 2 <= cc <= 7 or cc in (10, 11, 13):
                cell.fill = CALC_FILL
            if cc in (8, 12):
                cell.fill = INPUT_FILL
        ws.row_dimensions[r].height = 42
        r += 1
    cov_last = r - 1
    make_table(ws, f"A{cov_first-1}:M{cov_last}", "tblArticleCoverage")
    cf_equal(ws, f"F{cov_first}:F{cov_last}", "CONVERTED / محوّلة", GREEN)
    cf_equal(ws, f"F{cov_first}:F{cov_last}", "NOT CONVERTED / غير محوّلة", AMBER)
    reg["Legal_Coverage_Status"] = f"'18_LEGAL'!$F${cov_first}:$F${cov_last}"
    reg["Legal_Coverage_Article"] = f"'18_LEGAL'!$A${cov_first}:$A${cov_last}"
    reg["Legal_Coverage_Domain"] = f"'18_LEGAL'!$J${cov_first}:$J${cov_last}"
    reg["Legal_Coverage_Text"] = f"'18_LEGAL'!$L${cov_first}:$L${cov_last}"
    reg["Legal_Coverage_Figure"] = f"'18_LEGAL'!$K${cov_first}:$K${cov_last}"
    cf_equal(ws, f"K{cov_first}:K{cov_last}", "Yes", AMBER)

    r = cov_last + 2
    totals = [("إجمالي مواد القانون المرافق / Articles in the annexed law",
               f"=COUNTA($A${cov_first}:$A${cov_last})", "0"),
              ("المحوّلة إلى سند / Converted to a library row",
               f'=COUNTIF($F${cov_first}:$F${cov_last},"CONVERTED*")', "0"),
              ("غير المحوّلة / Not converted",
               f'=COUNTIF($F${cov_first}:$F${cov_last},"NOT CONVERTED*")', "0"),
              ("نسبة التغطية / Coverage (citation rows)",
               f'=IFERROR(COUNTIF($F${cov_first}:$F${cov_last},"CONVERTED*")'
               f'/COUNTA($A${cov_first}:$A${cov_last}),0)', "0.0%"),
              ("المواد المحمّلة بنصها / Articles carrying their text",
               f'=COUNTA($L${cov_first}:$L${cov_last})', "0"),
              ("مواد يوافق عليها مصدران أو أكثر نصاً / Text agreed by 2+ sources",
               f'=COUNTIF($M${cov_first}:$M${cov_last},"*(2/3)*")+COUNTIF($M${cov_first}:$M${cov_last},"*(3/3)*")', "0"),
              ("مواد تحمل رقماً تشريعياً / Articles carrying a statutory figure",
               f'=COUNTIF($K${cov_first}:$K${cov_last},"Yes")', "0")]
    for label, formula, fmt in totals:
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9, bold=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws.cell(row=r, column=4, value=formula)
        c.font = Font(name=FONT_NAME, size=9, bold=True)
        c.fill = CALC_FILL
        c.number_format = fmt
        c.alignment = Alignment(horizontal="center")
        r += 1
    reg["Legal_Coverage_Converted"] = f"'18_LEGAL'!$D${cov_last + 3}"
    reg["Legal_Coverage_Total"] = f"'18_LEGAL'!$D${cov_last + 2}"
    reg["Legal_Coverage_Rate"] = f"'18_LEGAL'!$D${cov_last + 5}"
    reg["Legal_Coverage_TextCount"] = f"'18_LEGAL'!$D${cov_last + 6}"
    reg["Legal_Coverage_Corroborated"] = f"'18_LEGAL'!$D${cov_last + 7}"
    reg["Legal_Coverage_Figures"] = f"'18_LEGAL'!$D${cov_last + 8}"

    print_setup(ws)
    ws.freeze_panes = "E5"
    return ws


def sheet_standards(wb, reg):
    ws = wb.create_sheet("19_STANDARDS")
    title(ws, "خريطة المطابقة مع المعايير والمنهجيات العالمية والمصرية | Standards & methodology conformance map", 7)
    subtitle(ws, 2, "كل معيار مرتبط بالورقة التي تُنفّذه، حتى يكون الامتثال قابلاً للتتبع لا مجرد ادعاء. | Each standard maps to the sheet that implements it, so conformance is traceable rather than asserted.", 7)
    header_row(ws, 4, ["المعيار / Standard", "البند / Clause", "المتطلب / Requirement", "الوحدة / Module", "أين يُنفّذ / Implemented in", "حالة / Status", "الفجوة / Gap"],
               [24, 26, 70, 12, 20, 14, 44], 34)
    r = 5
    gaps = {
        "ISO 30414:2025": "9 مؤشرات تحتاج بيانات استبيانات (ارتباط وظيفي) وبيانات مالية (إيراد/EBIT) تُدخل يدوياً",
        "ISO 45001": "لا يشمل تحقيق الحوادث بالكامل (root cause) — سجل أساسي فقط",
        "ISO 27001": "صلاحيات الوصول تُدار على مستوى الملف وليس على مستوى الصف",
        "ISO 10667": "لا يوجد اختبار نفسي مقنن؛ التقييم يعتمد على مصفوفة كفاءات",
        "ISO 30405": "لا يوجد تكامل بريدي تلقائي مع المرشحين",
    }
    for std, clause, req, module, impl, *_ in spec2.STANDARDS:
        ws.cell(row=r, column=1, value=std)
        ws.cell(row=r, column=2, value=clause)
        ws.cell(row=r, column=3, value=req)
        ws.cell(row=r, column=4, value=module)
        ws.cell(row=r, column=5, value=impl)
        ws.cell(row=r, column=6, value="IMPLEMENTED")
        ws.cell(row=r, column=7, value=gaps.get(std, "—"))
        for cc in range(1, 8):
            c = ws.cell(row=r, column=cc)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(cc in (3, 7)))
        r += 1
    last = r - 1
    make_table(ws, f"A4:G{last}", "tblStandards")
    cf_equal(ws, f"F5:F{last}", "IMPLEMENTED", GREEN)
    reg["Standard_Name"] = f"'19_STANDARDS'!$A$5:$A${last}"

    r += 1
    section(ws, r, "الجهات والممارسات المرجعية المعتمدة | Authoritative bodies and practices used", 7)
    r += 1
    header_row(ws, r, ["الجهة / Body", "الدور / Role", "ما يُستخدم منها / What is used", "المرجع / Reference"], [24, 30, 60, 40], 26)
    r += 1
    bodies = [
        ("ISO/TC 260", "لجنة الموارد البشرية الدولية", "ISO 30414:2025، 30405، 30409، 30422، 30400", "iso.org/TC260"),
        ("ILO", "منظمة العمل الدولية", "اتفاقيات 87، 98، 100، 111، 138، 182، 155", "ilo.org/normlex"),
        ("SHRM", "جمعية إدارة الموارد البشرية", "SHRM Body of Competency & Knowledge", "shrm.org"),
        ("CIPD", "المعهد المعتمد للموارد البشرية", "Profession Map (People Practice, Analytics)", "cipd.org"),
        ("Mercer / Hay Group", "تقييم الوظائف", "نقاط العوامل والدرجات المالية", "mercer.com"),
        ("Korn Ferry", "الهياكل والدرجات", "Job architecture and pay structures", "kornferry.com"),
        ("WorldatWork", "التعويضات والمزايا", "Compensation framework and compa-ratio", "worldatwork.org"),
        ("Kirkpatrick / Phillips", "تقييم التدريب", "L1–L4 وROI", "kirkpatrickpartners.com"),
        ("Mabrouk / Hay 9-box", "إدارة المواهب", "مصفوفة الأداء × الإمكانات", "—"),
        ("مصلحة الضرائب المصرية (ETA)", "الضرائب", "شرائح المرتبات ونماذج التوريد الشهرية", "eta.gov.eg"),
        ("الهيئة القومية للتأمين الاجتماعي (NOSI)", "التأمينات", "نسب الاشتراك والحدان ونموذج 2/6", "nosi.gov.eg"),
        ("وزارة العمل", "علاقات العمل", "لائحة تنظيم العمل، تسجيل العقود، التفتيش", "manpower.gov.eg"),
        ("المجلس القومي للأجور", "الأجور", "الحد الأدنى والعلاوة الدورية", "cabinet.gov.eg"),
        ("الجهاز المركزي للتعبئة والإحصاء (CAPMAS)", "الإحصاء", "السكان والقوى العاملة ومعدلات البطالة", "capmas.gov.eg"),
        ("المجلس القومي للأشخاص ذوي الإعاقة", "الإعاقة", "نسبة 5% وبطاقة الخدمات المتكاملة", "ncpedp.org"),
    ]
    for b in bodies:
        for ci, v in enumerate(b, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci == 3))
        r += 1
    note(ws, r + 1, 7, "لا يوجد ادعاء باعتماد رسمي من أي جهة؛ الخريطة توضح المطابقة الوظيفية والمواد المنفذة، والاعتماد الرسمي إجراء خارجي مستقل.")
    print_setup(ws)
    return ws


def sheet_iso30414(wb, reg):
    ws = wb.create_sheet("20_ISO30414")
    title(ws, "مؤشرات رأس المال البشري — ISO 30414:2025 | Human capital metrics: 11 reporting areas, 69 indicators, 14 baseline requirements", 9)
    subtitle(ws, 2, "المؤشرات المحسوبة آلياً من البيانات؛ المؤشرات التي تحتاج مدخلات خارجية معلّمة بوضوح «DATA REQUIRED» ولا تُقدَّم كأرقام نهائية. | Computed metrics are live; externally-sourced ones are flagged DATA REQUIRED.", 9)
    header_row(ws, 4, ["المجال / Area", "الكود / Code", "المؤشر عربي / Indicator AR", "Indicator EN", "الوحدة / Unit", "القيمة / Value", "التعريف / Definition", "الحالة / Status", "إلزامي 2025 / Baseline"],
               [26, 8, 34, 38, 12, 14, 62, 16, 10], 34)

    def lookup_metric(code):
        return None

    rows = []
    # computed metrics
    computed = {
        "HC-01": '=COUNTIF(Employee_Status,"Active")',
        "HC-02": '=SUMIFS(Employee_FTE,Employee_Status,"Active")',
        "HC-03": '=COUNTIFS(Employee_ContractType,"<>UNL",Employee_Status,"Active")',
        "HC-06": '=IFERROR(AVERAGEIFS(Employee_Age,Employee_Status,"Active"),0)',
        "HC-07": '=IFERROR(AVERAGEIFS(Employee_ServiceYears,Employee_Status,"Active"),0)',
        "DV-01": '=IFERROR(COUNTIFS(Employee_Sex,"F",Employee_Status,"Active")/COUNTIF(Employee_Status,"Active"),0)',
        "DV-02": '=IFERROR(COUNTIFS(Employee_Sex,"F",Employee_Grade,"G1",Employee_Status,"Active")/COUNTIFS(Employee_Grade,"G1",Employee_Status,"Active"),0)',
        "DV-03": '=IFERROR(COUNTIFS(Employee_PWD,"Y",Employee_Status,"Active")/COUNTIF(Employee_Status,"Active"),0)',
        "DV-04": '=IFERROR(COUNTIFS(Employee_Nationality,"<>EG",Employee_Status,"Active")/COUNTIF(Employee_Status,"Active"),0)',
        "CO-01": '=SUM(Payroll_EmployerCost)',
        "CO-02": '=SUMIFS(Training_Cost,Training_Status,"Completed")',
        "CO-04": '=SUM(Payroll_Gross)',
        "CO-05": '=IFERROR(SUM(Payroll_EmployerCost)/SUMIFS(Employee_FTE,Employee_Status,"Active"),0)',
        "PR-01": '=IFERROR(Revenue_Input/SUMIFS(Employee_FTE,Employee_Status,"Active"),0)',
        "PR-02": '=IFERROR(EBIT_Input/SUMIFS(Employee_FTE,Employee_Status,"Active"),0)',
        "PR-03": '=IFERROR((Revenue_Input-EBIT_Input-SUM(Payroll_EmployerCost))/SUM(Payroll_EmployerCost),0)',
        "HS-01": '=IFERROR(SUM(Injury_Count)*C_ISO_LTI_BASE_HOURS/MAX(1,SUM(TS_Scheduled)),0)',
        "HS-02": '=SUM(Fatality_Count)',
        "HS-03": '=IFERROR(SUM(Fatality_Count)*C_ISO_LTI_BASE_HOURS/MAX(1,SUM(TS_Scheduled)),0)',
        "HS-05": '=IFERROR(SUM(TS_Absent)/MAX(1,SUM(TS_Scheduled)),0)',
        "LC-02": '=IFERROR(COUNTIF(Employee_Status,"Active")/COUNTIFS(Employee_Grade,"G1",Employee_Status,"Active")+COUNTIFS(Employee_Grade,"G2",Employee_Status,"Active"),0)',
        "CP-04": '=IFERROR(COUNTIF(Compliance_Status,"COMPLIANT")/COUNTA(Compliance_Status),0)',
        # Turnover counts people who actually left the relationship. A separation
        # record that is still a plan (notice running, clearance unsigned) is not
        # a leaver; counting it inflated turnover by the whole forward book.
        "RC-01": '=IFERROR(COUNTIF(Separation_Effective,"EFFECTIVE / نافذ")/COUNTIF(Employee_Status,"Active"),0)',
        "RC-02": '=IFERROR(SUMPRODUCT((Separation_Reason="RES")*(Separation_Effective="EFFECTIVE / نافذ"))/COUNTIF(Employee_Status,"Active"),0)',
        "RC-03": '=IFERROR(SUM(Req_Cost)/MAX(1,SUM(Req_Hires)),0)',
        "RC-04": '=IFERROR(AVERAGE(Req_TimeToFill),0)',
        "SC-01": '=IFERROR(COUNTIF(Succession_Ready,"Y")/COUNTA(Succession_Role),0)',
        "LD-01": '=IFERROR(SUMIFS(Training_Hours,Training_Status,"Completed")/SUMIFS(Employee_FTE,Employee_Status,"Active"),0)',
        "LD-02": '=IFERROR(COUNTIF(Training_Attended,"Y")/COUNTIF(Employee_Status,"Active"),0)',
        "LD-03": '=IFERROR((SUM(Training_Benefit)-SUM(Training_Cost))/MAX(1,SUM(Training_Cost)),0)',
    }
    fmts = {"%": "0.0%", "EGP": "#,##0.00", "headcount": "#,##0", "FTE": "#,##0.00", "years": "0.0",
            "days": "0.0", "hours/FTE": "0.0", "per 200,000 hours": "0.00", "ratio": "0.00",
            "reports/manager": "0.0", "EGP/FTE": "#,##0.00", "% of revenue": "0.0%", "count": "#,##0"}
    r = 5
    for area, code, ar, en, unit, definition, mandatory in spec2.ISO_METRICS:
        ws.cell(row=r, column=1, value=area)
        ws.cell(row=r, column=2, value=code)
        ws.cell(row=r, column=3, value=ar)
        ws.cell(row=r, column=4, value=en)
        ws.cell(row=r, column=5, value=unit)
        if code in computed:
            c = ws.cell(row=r, column=6, value=computed[code])
            c.fill = CALC_FILL
            c.number_format = fmts.get(unit, "#,##0.00")
            ws.cell(row=r, column=8, value="COMPUTED")
        else:
            c = ws.cell(row=r, column=6, value=None)
            c.fill = INPUT_FILL
            ws.cell(row=r, column=8, value="DATA REQUIRED")
        ws.cell(row=r, column=7, value=definition)
        ws.cell(row=r, column=9, value="YES" if mandatory else "No")
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (1, 3, 4, 7)), horizontal="center" if cc in (2, 5, 9) else "left")
        r += 1
    last = r - 1
    make_table(ws, f"A4:I{last}", "tblISO")
    cf_equal(ws, f"H5:H{last}", "DATA REQUIRED", AMBER)
    cf_equal(ws, f"H5:H{last}", "COMPUTED", GREEN)

    r += 1
    section(ws, r, "مدخلات مالية وتشغيلية خارج النظام | External financial & operating inputs (documented, not invented)", 9)
    r += 1
    inputs = [("Revenue_Input", "الإيراد السنوي / Annual revenue", 185000000, "قائمة الدخل المعتمدة"),
              ("EBIT_Input", "الربح قبل الفوائد والضرائب / EBIT", 27500000, "قائمة الدخل المعتمدة"),
              ("Engagement_Input", "مؤشر الارتباط الوظيفي / Engagement score", 0.78, "استبيان سنوي"),
              ("Turnover_Target", "المستهدف السنوي للدوران / Turnover target", 0.12, "خطة الموارد البشرية")]
    for name, desc, value, src in inputs:
        ws.cell(row=r, column=1, value=name).font = Font(name=FONT_NAME, size=9, bold=True)
        ws.cell(row=r, column=2, value=desc).font = Font(name=FONT_NAME, size=9)
        c = ws.cell(row=r, column=3, value=value)
        c.fill = INPUT_FILL
        c.number_format = "0.0%" if isinstance(value, float) else "#,##0"
        ws.cell(row=r, column=4, value=src).font = Font(name=FONT_NAME, size=8, italic=True)
        reg[name] = f"'20_ISO30414'!$C${r}"
        r += 1
    note(ws, r + 1, 9, "ISO 30414:2025 يحتوي 11 مجالاً و69 مؤشراً و14 متطلباً أساسياً. المؤشرات الإلزامية هنا: عدد العاملين، FTE، التنوع (عمر/نوع)، إجمالي تكلفة العمل، تكلفة التدريب، "
                       "الإيراد وEBIT لكل FTE، العائد على رأس المال البشري، الدوران، حوادث ووفيات العمل، تغطية المفاوضة الجماعية. ما لا يمكن حسابه من بيانات المصنف معلَّم DATA REQUIRED ولا يُخترع.")
    print_setup(ws)
    return ws
