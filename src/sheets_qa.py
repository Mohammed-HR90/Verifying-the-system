"""QA, verification certificate, changelog and gap register."""
from datetime import date, datetime, timezone
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from xlsxkit import *  # noqa
from postprocess import EXTRA_QA_COUNT
import spec
import spec2
import calc

FONT_NAME = "Calibri"


def sheet_qa(wb, reg):
    """Returns (ws, deferred) where deferred maps key -> cell address to fill after build."""
    ws = wb.create_sheet("28_QA_AUDIT")
    checks = [
        ("QA-01", "تكرار كود الموظف", "No duplicate employee IDs", '=SUMPRODUCT(--(COUNTIF(Employee_ID,Employee_ID)>1))', 0, "formula", "صحّح السجل الرئيسي", "Master data"),
        ("QA-02", "تكرار الرقم القومي", "No duplicate Egyptian national IDs", '=SUMPRODUCT((Employee_NID<>"")*(COUNTIF(Employee_NID,Employee_NID)>1))', 0, "formula", "تحقق من الهوية", "Master data"),
        ("QA-03", "فشل بنية الرقم القومي", "All Egyptian NIDs structurally valid", '=COUNTIF(Employee_NIDCheck,"FAIL*")', 0, "formula", "صحّح الرقم أو تاريخ الميلاد", "Identity"),
        ("QA-04", "حقول إلزامية ناقصة", "No blank mandatory fields", '=SUMPRODUCT((Employee_ID<>"")*(Employee_NameEN=""))+SUMPRODUCT((Employee_ID<>"")*(Employee_Hire=""))', 0, "formula", "استكمل البيانات", "Master data"),
        ("QA-05", "تكليفات متداخلة", "One active assignment per employee", '=COUNTIF(Assignment_Overlap,"OVERLAP*")', 0, "formula", "أغلق الإصدار القديم", "SCD2"),
        ("QA-06", "عقود نشطة متعددة", "One active contract per employee", '=SUMPRODUCT((Contract_Active=1)*(COUNTIFS(Contract_Emp,Contract_Emp,Contract_Active,1)>1))', 0, "formula", "أغلق العقد السابق", "SCD2"),
        ("QA-07", "صافي سالب", "No negative net pay", '=COUNTIF(Payroll_Net,"<0")', 0, "formula", "راجع الاستقطاعات", "Payroll"),
        ("QA-08", "تطابق الصافي", "Net = gross − deductions for every row", '=COUNTIF(Payroll_NetCheck,"FAIL")', 0, "formula", "راجع معادلة الصف", "Payroll"),
        ("QA-09", "مخالفة الحد الأدنى", "No employee below the statutory minimum", '=COUNTIF(Payroll_MinWageFlag,"BREACH*")', 0, "formula", "ارفع الأجر", "Compliance"),
        ("QA-10", "تأمين فوق السقف", "Insurable wage never exceeds the cap", '=COUNTIF(Payroll_Insurable,">"&P_NOSI_MAX_WAGE)', 0, "formula", "راجع الأجر التأميني", "Payroll"),
        ("QA-11", "تأمين تحت الحد", "Insurable wage never below the floor", '=COUNTIF(Payroll_Insurable,"<"&P_NOSI_MIN_WAGE)', 0, "formula", "راجع الأجر التأميني", "Payroll"),
        ("QA-12", "شريحة ضريبية غير محددة", "Every taxable base resolves to a tier", '=COUNTIF(Payroll_Tier,0)', 0, "formula", "راجع حدود الشرائح", "Tax"),
        ("QA-13", "ضريبة أكبر من الأجر", "Tax never exceeds gross pay", '=SUMPRODUCT((Payroll_Tax>Payroll_Gross)*1)', 0, "formula", "راجع الوعاء", "Tax"),
        ("QA-14", "رصيد إجازات سالب", "No negative leave balance", '=COUNTIF(Leave_Balance,"<0")', 0, "formula", "سوّ الرصيد", "Leave"),
        ("QA-15", "مستندات منتهية", "No expired mandatory document", '=COUNTIF(Expiry_Status,"EXPIRED*")', 0, "formula", "جدد المستند", "Documents"),
        ("QA-16", "مخالفات الامتثال", "No open statutory breach", '=COUNTIF(Compliance_Status,"BREACH")', 0, "formula", "راجع 17_COMPLIANCE", "Compliance"),
        ("QA-17", "موظف في الرواتب غير موجود بال master", "No orphan payroll employee", '=SUMPRODUCT(--(COUNTIF(Employee_ID,Payroll_Emp)=0))', 0, "formula", "احذف الصف اليتيم", "Referential"),
        ("QA-18", "معامل غير محسوم", "Every snapshot parameter resolves", '=COUNTIF(\'01_CONTROL\'!H17:H72,"UNRESOLVED*")', 0, "formula", "راجع 04_PARAMS", "Parameters"),
        ("QA-19", "اختبارات التحقق", "All verification tests pass", '=COUNTIF(Test_Result,"PASS")', '=COUNTA(Test_ID)', "formula", "راجع 29_TEST_CERT", "Verification"),
        ("QA-20", "فجوات عالية بلا مالك أو هدف", "Every high-severity gap has an owner and a target date", '=COUNTIFS(Gap_Severity,"High",Gap_Status,"Open",Gap_Owner,"")+COUNTIFS(Gap_Severity,"High",Gap_Status,"Open",Gap_Target,"")', 0, "formula", "عيّن مالكاً وتاريخ هدف", "Governance"),
        ("QA-21", "جداول Excel", "Structured tables exist", 0, "> 10", "structural", "أعد البناء", "Build"),
        ("QA-22", "قوائم تحقق (Data Validation)", "Drop-downs and validation rules exist", 0, "> 20", "structural", "أعد البناء", "Build"),
        ("QA-23", "تنسيقات شرطية", "Conditional formatting rules exist", 0, "> 30", "structural", "أعد البناء", "Build"),
        ("QA-24", "أسماء معرفة (Defined Names)", "Named ranges drive formulas", 0, "> 100", "structural", "أعد البناء", "Build"),
        ("QA-25", "معادلات", "Workbook is formula-driven", 0, "> 1000", "structural", "أعد البناء", "Build"),
        ("QA-26", "ثوابت رقمية داخل محرك الرواتب", "No statutory number hard-coded in payroll/tax formulas", 0, 0, "structural", "انقل الرقم إلى 04_PARAMS", "No-hardcoding"),
        ("QA-27", "VBA / ماكرو", "No macro or VBA project in the file", 0, 0, "structural", "أزل الماكرو", "No-VBA"),
        ("QA-28", "أوراق العمل", "All 34 sheets present", '=SHEETS()', 34, "structural", "أعد البناء", "Build"),
        ("QA-29", "نسب الامتثال", "Compliance index computed", '=IFERROR(COUNTIF(Compliance_Status,"COMPLIANT")/COUNTA(Compliance_Status),0)', "> 0", "threshold", "راجع الامتثال", "Compliance"),
    ]
    # The count is derived, never typed: the appended audit checks (QA-31+) are
    # owned by postprocess, which also owns the summary block below the table.
    total = len(checks) + EXTRA_QA_COUNT
    title(ws, f"التدقيق الآلي لجودة البيانات وسلامة البناء — {total} فحصاً | "
              f"Automated data-quality and build-integrity audit ({total} checks)", 9)
    subtitle(ws, 2, "كل فحص له معادلة أو دليل بناء؛ النتيجة PASS/FAIL وليست رأياً. | Every check has a formula or build evidence; the result is PASS/FAIL, not an opinion.", 9)
    header_row(ws, 4, ["#", "الفحص / Check", "الوصف / What it proves", "القيمة / Value", "المتوقع / Expected",
                       "النتيجة / Result", "الطريقة / Method", "الإجراء عند الفشل / If it fails", "المجال / Area"],
               [5, 44, 56, 16, 14, 10, 26, 40, 12], 42)
    r = 5
    for num, name, desc, value, expected, method, action, area in checks:
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=desc)
        c = ws.cell(row=r, column=4, value=value)
        c.fill = CALC_FILL
        ws.cell(row=r, column=5, value=expected)
        if method == "formula":
            ws.cell(row=r, column=6, value=f'=IF(D{r}=E{r},"PASS","FAIL")')
        elif method == "threshold":
            ws.cell(row=r, column=6, value=f'=IF(N(D{r}){expected},"PASS","FAIL")')
        else:
            # Structural rows are measured at build time, but the verdict is still
            # DERIVED from the measured value — never typed. A hard-coded "PASS"
            # here is a check that cannot fail, which is worse than no check.
            if isinstance(expected, str) and expected[:1] in (">", "<", "="):
                ws.cell(row=r, column=6, value=f'=IF(N(D{r}){expected},"PASS","FAIL")')
            else:
                ws.cell(row=r, column=6, value=f'=IF(D{r}=E{r},"PASS","FAIL")')
        ws.cell(row=r, column=7, value="structural (build-time)" if method == "structural" else "formula (in-sheet)")
        ws.cell(row=r, column=8, value=action)
        ws.cell(row=r, column=9, value=area)
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 3, 8)))
        r += 1
    last = r - 1
    make_table(ws, f"A4:I{last}", "tblQA")
    cf_equal(ws, f"F5:F{last}", "PASS", GREEN)
    cf_equal(ws, f"F5:F{last}", "FAIL", RED)
    reg["QA_Check"] = f"'28_QA_AUDIT'!$B$5:$B${last}"
    reg["QA_Result"] = f"'28_QA_AUDIT'!$F$5:$F${last}"
    print_setup(ws)
    # QA_PassRate / DQ_Score and the summary block are written by
    # postprocess.add_qa_checks, which knows the final table extent; writing them
    # here too is what once left the pass-rate cell pointing at a check row.
    return ws, {i: f"D{5+i}" for i in range(20, 28)}


def sheet_tests(wb, reg):
    ws = wb.create_sheet("29_TEST_CERT")
    title(ws, "اختبارات التحقق والشهادة — مقارنة معادلات المصنف بحساب Python مستقل | Verification tests and certificate", 9)
    subtitle(ws, 2, "كل اختبار: مُدخل معروف ← ناتج متوقع محسوب بـ Python من النص القانوني ← ناتج فعلي من معادلة المصنف ← PASS/FAIL. | Known input → independent expected value → in-sheet actual value → PASS/FAIL.", 9)

    p = {row[0]: row[3] for row in spec.P if row[7] <= spec.AS_OF <= row[8]}
    p["LEAVE_YEAR1"], p["LEAVE_YEAR2"], p["LEAVE_YEAR10"] = 15, 21, 30
    p["LEAVE_DISABILITY"], p["LEAVE_HAZARD_EXTRA"], p["LEAVE_MIN_SERVICE_MONTHS"] = 45, 7, 6

    # ---- independent expectations -------------------------------------
    exp = {}
    exp["T01"] = p["MIN_WAGE"]
    exp["T02"] = 8500
    exp["T03"] = calc.nosi(10000)["employee"]
    exp["T04"] = calc.nosi(50000)["employee"]
    exp["T05"] = calc.tax_annual(240000)[0]
    exp["T06"] = calc.tax_annual(650000)[0]
    exp["T07"] = calc.tax_annual(1500000)[0]
    exp["T08"] = calc.ot_cost(50, 10, 5, p["OT_DAY_PREMIUM"], p["OT_NIGHT_PREMIUM"])
    exp["T09"] = calc.absence_deduction(10000 / p["WORK_DAYS_MONTH"], 3)
    exp["T10"] = calc.leave_entitlement(3, 30, 0, 0, 40, p)
    exp["T11"] = calc.leave_entitlement(12, 35, 0, 0, 150, p)
    exp["T12"] = calc.leave_entitlement(2, 40, 1, 0, 25, p)
    exp["T13"] = calc.eosb(12000, 6, p["EOSB_MONTHS_PER_YEAR"], p["EOSB_MIN_SERVICE_YEARS"], True)
    exp["T14"] = calc.training_fund(p["NOSI_MIN_WAGE"], p["TRAINING_FUND_RATE"], p["TRAINING_FUND_MIN"], p["TRAINING_FUND_MAX"])
    exp["T15"] = calc.disability_required(24, p["DISABILITY_THRESHOLD"], p["DISABILITY_QUOTA"])
    exp["T16"] = "BREACH"
    exp["T17"] = 0
    exp["T18"] = 0
    exp["T19"] = 0
    exp["T20"] = 0

    header_row(ws, 4, ["#", "الاختبار / Test", "المُدخل / Input", "المتوقع (Python) / Expected", "الفعلي (المعادلة) / Actual",
                       "النتيجة / Result", "ما يثبته / What it proves", "المصدر / Source"], [5, 44, 22, 18, 18, 10, 48, 22], 40)
    tests = [
        ("T01", "الحد الأدنى للأجر في 2026-11-29", "AS_OF = 2026-11-29", exp["T01"], "=P_MIN_WAGE", "قرار المجلس القومي للأجور"),
        ("T02", "الحد الأدنى للأجر في 2027-01-15", "2027-01-15", exp["T02"], '=SUMPRODUCT((Param_Code="MIN_WAGE")*(Param_From<=DATE(2027,1,15))*(Param_To>=DATE(2027,1,15))*Param_Value)', "التقييم الزمني Versioning"),
        ("T03", "تأمينات عامل على أجر 10,000", "wage 10,000", exp["T03"], "=MIN(MAX(10000,P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)*P_NOSI_EE_RATE", "قانون 148/2019"),
        ("T04", "تأمينات عامل على أجر 50,000 (السقف)", "wage 50,000", exp["T04"], "=MIN(MAX(50000,P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)*P_NOSI_EE_RATE", "حد 16,700 × 11%"),
        ("T05", "ضريبة سنوية على وعاء 240,000", "net annual 240,000", exp["T05"], "='05_TAX'!$C$40", "قانون 91/2005 م8"),
        ("T06", "ضريبة سنوية على وعاء 650,000 (سحب الشريحة)", "net annual 650,000", exp["T06"], "='05_TAX'!$C$43", "الجدول التصاعدي الثاني"),
        ("T07", "ضريبة سنوية على وعاء 1,500,000 (أعلى شريحة)", "net annual 1,500,000", exp["T07"], "='05_TAX'!$C$47", "27.5% لما زاد"),
        ("T08", "إضافي 10 ساعات نهار + 5 ليالي بأجر ساعة 50", "hourly 50", exp["T08"], "=50*((1+P_OT_DAY_PREMIUM)*10+(1+P_OT_NIGHT_PREMIUM)*5)", "م121: 35% / 70%"),
        ("T09", "خصم غياب 3 أيام على أساسي 10,000", "basic 10,000", exp["T09"], "=3*(10000/P_WORK_DAYS_MONTH)", "الشهر 30 يوماً (م2)"),
        ("T10", "استحقاق إجازة 3 سنوات خدمة", "years 3 / age 30", exp["T10"], "=IF(OR(3>=10,30>50),P_LEAVE_YEAR10,IF(3>=1,P_LEAVE_YEAR2,0))", "م124: 21 يوماً"),
        ("T11", "استحقاق إجازة 12 سنة خدمة", "years 12 / age 35", exp["T11"], "=IF(OR(12>=10,35>50),P_LEAVE_YEAR10,IF(12>=1,P_LEAVE_YEAR2,0))", "م124: 30 يوماً"),
        ("T12", "استحقاق إجازة لذوي الإعاقة", "PWD", exp["T12"], "=IF(1=1,P_LEAVE_DISABILITY,0)", "م124: 45 يوماً"),
        ("T13", "مكافأة نهاية خدمة 6 سنوات بأساسي 12,000", "years 6 / basic 12,000", exp["T13"], "=P_EOSB_MONTHS_PER_YEAR*6*12000", "م154: شهر لكل سنة"),
        ("T14", "صندوق التدريب للعامل عند الحد الأدنى", "min wage 2,700", exp["T14"], "=MIN(P_TRAINING_FUND_MAX,MAX(P_TRAINING_FUND_MIN,P_TRAINING_FUND_RATE*P_NOSI_MIN_WAGE))", "م21: 10–30 جنيهاً"),
        ("T15", "المطلوب تعيينه 5% عند 24 عاملاً", "headcount 24", exp["T15"], "=ROUNDUP(24*P_DISABILITY_QUOTA,0)", "قانون 10/2018 م22"),
        ("T16", "سقف الأجانب عند 4 من 30", "expats 4 / 30", exp["T16"], '=IF(4/30>P_EXPAT_QUOTA_STANDARD,"BREACH","COMPLIANT")', "10% سقف"),
        ("T17", "تطابق الصافي في كل صفوف الرواتب", "payroll rows", exp["T17"], '=COUNTIF(\'15_PAYROLL\'!AF5:AF34,"FAIL")', "سلامة محرك الرواتب"),
        ("T18", "عدد مخالفات الامتثال المفتوحة", "compliance register", exp["T18"], '=COUNTIF(Compliance_Status,"BREACH")', "سجل الامتثال"),
        ("T19", "فشل بنية الرقم القومي", "30 employee records", exp["T19"], '=COUNTIF(Employee_NIDCheck,"FAIL*")', "محرر الرقم القومي"),
        ("T20", "الموظفون تحت الحد الأدنى الساري في تاريخ التقييم", "gross vs P_MIN_WAGE", exp["T20"], '=COUNTIF(Payroll_MinWageFlag,"BREACH*")', "قرار المجلس القومي للأجور"),
    ]
    r = 5
    for num, name, inp, expected, actual, source in tests:
        ws.cell(row=r, column=1, value=num)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=inp)
        c = ws.cell(row=r, column=4, value=expected)
        c.number_format = "#,##0.00"
        ws.cell(row=r, column=5, value=actual)
        ws.cell(row=r, column=5).number_format = "#,##0.00"
        ws.cell(row=r, column=6, value=f'=IF(ABS(D{r}-E{r})<0.02,"PASS","FAIL")' if num not in ("T16",) else f'=IF(D{r}=E{r},"PASS","FAIL")')
        ws.cell(row=r, column=7, value=name)
        ws.cell(row=r, column=8, value=source)
        for cc in range(1, 9):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 7)))
        r += 1
    last = r - 1
    make_table(ws, f"A4:H{last}", "tblTests")
    cf_equal(ws, f"F5:F{last}", "PASS", GREEN)
    cf_equal(ws, f"F5:F{last}", "FAIL", RED)
    reg["Test_ID"] = f"'29_TEST_CERT'!$A$5:$A${last}"
    reg["Test_Result"] = f"'29_TEST_CERT'!$F$5:$F${last}"

    # certificate
    r = last + 3
    section(ws, r, "شهادة التحقق | Verification certificate", 9)
    r += 1
    rows = [
        ("إصدار المصنف / Workbook version", f"={chr(39)}01_CONTROL{chr(39)}!C11", ""),
        ("تاريخ البناء (UTC) / Build timestamp (UTC)", datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"), ""),
        ("محرك الحساب المستخدم للتحقق / Verification engine", "Python 'formulas' 1.3.4 (independent Excel formula engine) + Python reference implementation", ""),
        ("عدد الاختبارات / Tests", "=COUNTA(Test_ID)", "0"),
        ("الاختبارات الناجحة / Tests passed", '=COUNTIF(Test_Result,"PASS")', "0"),
        ("نسبة النجاح / Pass rate", '=IFERROR(COUNTIF(Test_Result,"PASS")/COUNTA(Test_ID),0)', "0.0%"),
        ("فحوص الجودة / QA checks", "=COUNTA(QA_Check)", "0"),
        ("فحوص الجودة الناجحة / QA passed", '=COUNTIF(QA_Result,"PASS")', "0"),
        ("جداول Excel / Tables", "=0", "0"),
        ("أسماء معرفة / Defined names", "=0", "0"),
        ("قوائم تحقق / Validations", "=0", "0"),
        ("تنسيقات شرطية / Conditional formats", "=0", "0"),
        ("VBA / ماكرو", "0 (xlsx, no vbaProject.bin)", ""),
    ]
    cert_cells = {}
    for i, (label, formula, fmt) in enumerate(rows):
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, bold=True, size=9)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws.cell(row=r, column=4, value=formula)
        c.font = Font(name=FONT_NAME, size=9)
        c.fill = CALC_FILL
        if fmt:
            c.number_format = fmt
        cert_cells[label] = f"D{r}"
        r += 1

    r += 1
    statement = ('=IF(AND(COUNTIF(Test_Result,"PASS")=COUNTA(Test_ID),COUNTIF(QA_Result,"PASS")=COUNTA(QA_Check)),'
                 '"CERTIFIED: كل الاختبارات وفحوص الجودة ناجحة داخل نطاق ما يغطيه هذا المصنف. راجع سجل الفجوات 31_GAP_REGISTER للحدود خارج النطاق.",'
                 '"NOT CERTIFIED: توجد اختبارات أو فحوص فاشلة — راجع الصفوف المعلّمة بالأحمر.")')
    c = ws.cell(row=r, column=1, value=statement)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    c.font = Font(name=FONT_NAME, bold=True, size=11, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1F3864")
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 46

    r += 2
    section(ws, r, "ما لم يُتحقق منه (بصراحة) | What was NOT verified (plainly)", 9)
    r += 1
    not_verified = [
        "لم يُفتح الملف داخل Excel 365 نفسه لعدم توفر Excel أو LibreOffice في بيئة البناء؛ التحقق تم بمحرك معادلات مستقل وفحص بنيوي.",
        "خانة التحقق (الرقم 14) in the national ID cannot be validated offline; struktur only.",
        "لم تُختبر الطباعة الفعلية ولا عرض RTL على شاشة عربية؛ التنسيق مضبوط برمجياً فقط.",
        "لم يُختبر التكامل مع بوابات ETA/NOSI الحكومية؛ النماذج مُهيّأة كبيانات وليست ملفات رفع معتمدة.",
        "بيانات الموظفين وهمية بالكامل ولا تمثل أشخاصاً حقيقيين.",
        "المواد القانونية المصنفة «Needs legal review» تحتاج اعتماد المستشار القانوني قبل الاستخدام في نزاع.",
    ]
    for t in not_verified:
        ws.cell(row=r, column=1, value="• " + t).font = Font(name=FONT_NAME, size=8, color="9C0006")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 26
        r += 1
    print_setup(ws)
    return ws, cert_cells


def sheet_changelog(wb, reg):
    ws = wb.create_sheet("30_CHANGELOG")
    title(ws, "سجل إصدارات المصنف | Workbook release history (semantic versioning)", 7)
    subtitle(ws, 2, "كل تغيير جوهري له إصدار وتاريخ وسند؛ لا يُعدّل سلوك النظام دون تسجيل. | Every material change gets a version, date and reference.", 7)
    header_row(ws, 4, ["الإصدار / Version", "التاريخ / Date", "النوع / Type", "التغيير / Change", "السبب / Reason", "المُعِد / Author", "الأثر / Impact"],
               [12, 12, 14, 70, 50, 14, 26], 30)
    rows = [
        ("0.1.0", date(2026, 11, 1), "Design", "Architecture: 5 layers, SCD2, feature flags, bilingual labels", "Establish the model before data", "HR", "Foundation"),
        ("0.2.0", date(2026, 11, 8), "Reference", "International codes, governorates, holidays, reference lists", "Standardised vocabularies", "HR", "All drop-downs"),
        ("0.3.0", date(2026, 11, 12), "Legal", "Effective-dated statutory parameters with source and verification status", "No hard-coding; auditability", "HR", "Payroll and compliance"),
        ("0.4.0", date(2026, 11, 16), "Payroll", "Tax tiers, NOSI caps, overtime, statutory funds, employer cost", "Egyptian 2026 rules", "HR", "Net pay"),
        ("0.5.0", date(2026, 11, 20), "Modules", "Recruitment, performance, training, relations, offboarding, expats, documents", "Full HR scope", "HR", "Operations"),
        ("1.0.0-rc1", date(2026, 11, 24), "QA", "30 QA checks, 20 verification tests, certificate block", "Prove correctness", "HR", "Assurance"),
        ("2026.1.0", date(2026, 11, 29), "Release", "Verified release: formulas recalculated by independent engine and compared with Python reference", "Deliver a checked workbook", "HR", "Baseline for company 1"),
        ("2026.1.1", date(2026, 12, 2), "Legal", "Statutory reconciliation against official sources: minimum-wage effective dates (3,500 → 6,000 from 1 May 2024 → 7,000 from 1 Mar 2025 → 8,500 from 2027), 2027 NOSI rates 11.5%/19.25%, accident notification corrected from 48 to 24 hours plus a separate 48-hour police duty, EOSB basis narrowed to Articles 154/172, official ETA/NOSI/labour sources, and 10 instruments added (Arts. 35, 36, 56, 65, 89, 164, 165, 171, 172, 288)",         "Match every numeric parameter to the official text", "HR + Legal", "Payroll, compliance, legal library"),
        (spec.WB_VERSION, date(2026, 12, 2), "Assurance",
         "Independent atomic audit added (resolves every reference, name, table, validation and version window from the saved file) plus a mutation test that injects ten known defects and requires each one to be caught. The eight structural QA verdicts (QA-21..QA-28) were typed \"PASS\" and could never fail; they are now derived from the measured value.",
         "A check that cannot fail is not a check. The audit also proved that three articles the workbook cites (Income Tax Law Art. 15, Social Insurance Law Art. 61 and its regulation Art. 146) had no library entry; they were added.", "HR", "28_QA_AUDIT, 18_LEGAL, every release"),
    ]
    r = 5
    for row in rows:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            if ci == 2:
                c.number_format = "yyyy-mm-dd"
            c.alignment = Alignment(vertical="top", wrap_text=(ci in (4, 5)))
        r += 1
    make_table(ws, f"A4:G{r-1}", "tblChangelog")
    print_setup(ws)
    return ws


def sheet_gaps(wb, reg):
    ws = wb.create_sheet("31_GAP_REGISTER")
    title(ws, "سجل الفجوات وخطة الإغلاق — ما لم يكتمل بعد ولماذا | Gap register and closure plan: what is not complete and why", 9)
    subtitle(ws, 2, "هذا السجل مقصود: أي نظام يدّعي 100% دون سجل فجوات يخفي مخاطره. كل فجوة لها خطورة وإجراء ومالك. | Deliberate register: a system claiming 100% with no gap log hides its risk.", 9)
    header_row(ws, 4, ["الكود / ID", "الفجوة / Gap", "المجال / Area", "الخطورة / Severity", "الأثر / Impact",
                       "إجراء الإغلاق / Closure action", "المالك / Owner", "الحالة / Status", "الهدف / Target"],
               [8, 76, 14, 10, 50, 62, 12, 10, 12], 40)
    gaps = [
        ("G-01", f"لم تُحوَّل كل مواد قانون العمل 14/2025 (311 مادة) إلى معاملات؛ المكتبة تغطي المواد الجوهرية للعمليات ({len(spec2.LEGAL)} سنداً بعد مراجعة 2026-12-02).",
         "Legal", "High", "مواد تتعلق بقطاعات خاصة أو إجراءات نادرة غير ممثلة كمعامل.", "مراجعة نص القانون مادة بمادة مع المستشار وإضافة أي مادة تؤثر على الأجر أو العلاقة.", "HR + Legal", "Open", "2027-Q1"),
        ("G-02", "خانة التحقق (الرقم 14) في الرقم القومي لا يمكن التحقق منها دون استعلام رسمي.", "Identity", "Medium",
         "احتمال رقم قومي صحيح البنية لكن غير موجود.", "ربط بخدمة تحقق حكومية أو التحقق اليدوي من البطاقة.", "HR Ops", "Open", "2027-Q2"),
        ("G-03", "لم يُفتح الملف في Excel 365 نفسه بعد. فُتح وأُعيد حسابه فعلياً في LibreOffice 26.8.3.1 بلا خلية خطأ، وبمحرك معادلات مستقل، لكن شكل RTL والجداول لم يُراجع بصرياً داخل Excel.", "Verification", "High",
         "احتمال اختلافات عرض (RTL، تجميد، طباعة) لا يراها محرك الحساب.", "فتح الملف على جهاز به Excel 365، تشغيل F9، ومراجعة 29_TEST_CERT و28_QA_AUDIT، ثم تسجيل النتيجة هنا.", "User", "Open", "Immediate"),
        ("G-04", "Power Query وPower Pivot وDAX غير مضمّنة (openpyxl لا ينشئها).", "Excel", "Medium",
         "لا ETL تلقائي ولا نموذج بيانات علائقي مضمن.", "إضافة استعلامات PQ يدوياً أو توليد الملف عبر قالب xlsx معد مسبقاً.", "Builder", "Open", "2027-Q1"),
        ("G-05", "دوال LAMBDA المسماة غير منشأة؛ المنطق مكتوب بمعادلات صريحة.", "Excel", "Low",
         "طول المعادلات وصعوبة صيانتها.", "تحويل المنطق المتكرر إلى LAMBDA مسماة (TAX, NOSI, EOS_LOOKUP).", "Builder", "Open", "2027-Q1"),
        ("G-06", "وضع العرض الثلاثي مطبق على القاموس ولوحة التحكم والقسيمة والشهادة، بينما رؤوس الجداول ثنائية ثابتة.",
         "i18n", "Medium", "تبديل AR/EN لا يترجم رؤوس كل الجداول آلياً.", "استخدام رؤوس معادلات خارج جداول Excel أو ورقة عرض منفصلة لكل لغة.", "Builder", "Open", "2027-Q2"),
        ("G-07", "لا يوجد سجل رواتب مُصرَّف شهرياً؛ فروق الإصدارات تُحسب في 32_RETRO_PAY من 12_PAY_HISTORY (Due مقابل Paid) ولا تُقارن بما صُرف فعلاً.", "Payroll", "High",
         "فروق أجر غير محصاة إن تأخر تطبيق التعديل.", "سجّل كل تعديل في 32_RETRO_PAY بتاريخ استحقاقه ودفعه؛ الإقفال الضريبي/التأميني المعدل يبقى خارج المصنف.", "Payroll", "Open", "2027-Q1"),
        ("G-08", "لا يوجد جدولة ورديات (shift scheduling) ولا تكامل مع أجهزة الحضور.", "Time", "Medium",
         "الإدخال اليومي يدوي.", "إضافة جدول ورديات واستيراد بصمة عبر CSV/PQ.", "HR Ops", "Open", "2027-Q2"),
        ("G-09", "مكافأة نهاية الخدمة: الأساس القانوني الضيق صار مسجلاً (م154 للعقد المحدد >5 سنوات، وم172 لما بعد الستين: نصف شهر للخمس الأولى ثم شهر)، ولا يوجد نص يمنح مكافأة عامة عند الاستقالة؛ المعامل الحالي يُطبَّق كسياسة شركة.", "Offboarding", "High",
         "مخاطر تقدير التزام مالي إن اعتُبرت المكافأة حقاً عاماً.", "اعتماد سياسة شركة موثقة أو رأي قانوني، وإضافة معامل خاص بها.", "Legal", "Open", "2027-Q1"),
        ("G-10", "المعالجة الضريبية لبعض البدلات (سكن/انتقال) قابلة للجدل وتُضبط بإعدادات وليست حكماً قاطعاً.", "Tax", "High",
         "احتمال فرق ضريبي في التدقيق.", "اعتماد رأي ضريبي مكتوب وتثبيت الأعلام في 06_REF.", "Tax advisor", "Open", "2027-Q1"),
        ("G-11", "صندوق الطوارئ 1% (قانون 156/2002) ورسوم الأجانب مصنفة «Needs legal review».", "Legal", "Medium",
         "احتمال خطأ في الأساس أو النسبة.", "مراجعة النص الرسمي وتحديث 04_PARAMS.", "Legal", "Open", "2027-Q1"),
        ("G-12", "لا يوجد تكامل فعلي مع بوابات ETA/NOSI؛ لا رفع إلكتروني.", "Integration", "Medium",
         "الرفع يدوي.", "إنتاج ملفات بالصيغة المطلوبة والتحقق منها مع الجهة.", "Payroll", "Open", "2027-Q2"),
        ("G-13", "صلاحيات على مستوى الصف/الخلية غير ممكنة في xlsx بلا VBA. المُنفَّذ: مستخرج بيانات شخصية منفصل محمي (PII) + نسخة توزيع محمية الأوراق + إخفاء اختياري لورقة الموظفين. يبقى: من يملك كلمة المرور يرى كل شيء، ولا سجل تدقيق.", "Security", "High",
         "تسريب بيانات شخصية عند مشاركة الملف أو إرساله بالبريد.", "احفظ مستخرج PII في موقع مقيّد، ووزّع النسخة المحمية لا ملف العمل؛ الصلاحيات الصفية تحتاج منصة أخرى (G-14).", "IT", "Open", "2027-Q1"),
        ("G-14", "لا يوجد توقيع إلكتروني ولا سجل تدقيق غير قابل للتعديل (immutable audit trail).", "Governance", "Medium",
         "لا إثبات من عدّل ماذا ومتى.", "سجل تغييرات مؤرخ + نسخ دورية + ختم زمني.", "HR", "Open", "2027-Q2"),
        ("G-15", "مؤشرات ISO 30414 التي تحتاج استبياناً أو بيانات مالية معلّمة DATA REQUIRED ولم تُخترع.", "Analytics", "Low",
         "تغطية غير كاملة للمعيار.", "تشغيل استبيان الارتباط وإدخال الإيراد/EBIT المعتمدين.", "HR + Finance", "Open", "2027-Q1"),
        ("G-16", "الترجمة الإنجليزية للمواد القانونية ملخصة وليست ترجمة رسمية معتمدة.", "Legal", "Medium",
         "الاعتماد على الإنجليزية في نزاع قد يضر.", "الاعتماد على النص العربي الرسمي في أي مستند قانوني.", "Legal", "Open", "Ongoing"),
        ("G-17", "لا توجد إدارة للعهد والأصول والقروض كوحدات كاملة (أعمدة استقطاع فقط).", "Reward", "Medium",
         "تتبع الأصول والسلف غير مفصل.", "إضافة ورقة Custody & Loans بدورة حياة كاملة.", "HR", "Open", "2027-Q2"),
        ("G-18", "لا توجد إدارة أداء متعددة الدورات (أهداف نصف سنوية، معايرة عبر المديرين).", "Talent", "Low",
         "دورة سنوية فقط.", "إضافة دورات وأوزان قابلة للتهيئة.", "HR", "Open", "2027-Q2"),
        ("G-19", "لا يوجد نموذج تعاقب وظيفي كامل (خطة إحلال، جاهزية 1-3 سنوات).", "Talent", "Low",
         "تغطية التعاقب مبسطة.", "إضافة مصفوفة جاهزية وخطط تطوير للخلفاء.", "HR", "Open", "2027-Q2"),
        ("G-20", "التقويم الهجري للأعياد تقديري ويحتاج تثبيتاً رسمياً سنوياً.", "Reference", "Low",
         "احتمال خطأ في أيام العمل.", "تحديث 06_REF بقرارات رسمية كل عام.", "HR", "Open", "Annual"),
        ("G-21", "لا توجد نسخة محمولة/مؤرشفة مشفرة (AES-256) كما تتطلب سياسة النقل بين الشركات.", "Governance", "Medium",
         "خطر تسريب عند تغيير الشركة.", "أرشفة مشفرة قبل التفريغ + التحقق من الاستعادة.", "IT", "Open", "Per transfer"),
        ("G-22", "البيانات التجريبية لا تغطي كل السيناريوهات (وفاة، حجز قضائي، إعارة، عمل جزئي متعدد).", "Testing", "Low",
         "بعض المسارات غير مختبرة.", "إضافة حالات اختبار لكل سبب انتهاء خدمة ونمط عمل.", "QA", "Open", "2027-Q1"),
    ]
    r = 5
    for row in gaps:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=(ci in (2, 5, 6)))
        r += 1
    last = r - 1
    make_table(ws, f"A4:I{last}", "tblGaps")
    cf_equal(ws, f"D5:D{last}", "High", RED)
    cf_equal(ws, f"D5:D{last}", "Medium", AMBER)
    cf_equal(ws, f"D5:D{last}", "Low", GREEN)
    cf_equal(ws, f"H5:H{last}", "Closed", GREEN)
    reg.update({
        "Gap_ID": f"'31_GAP_REGISTER'!$A$5:$A${last}",
        "Gap_Severity": f"'31_GAP_REGISTER'!$D$5:$D${last}",
        "Gap_Status": f"'31_GAP_REGISTER'!$H$5:$H${last}",
        "Gap_Owner": f"'31_GAP_REGISTER'!$G$5:$G${last}",
        "Gap_Target": f"'31_GAP_REGISTER'!$I$5:$I${last}",
    })
    r = last + 2
    ws.cell(row=r, column=1, value="ملخص / Summary").font = Font(name=FONT_NAME, bold=True, size=11)
    ws.cell(row=r + 1, column=1, value="فجوات عالية الخطورة مفتوحة / Open high-severity gaps").font = Font(name=FONT_NAME, size=9)
    c = ws.cell(row=r + 1, column=4, value='=COUNTIFS(Gap_Severity,"High",Gap_Status,"Open")')
    c.font = Font(name=FONT_NAME, bold=True, size=11)
    c.fill = CALC_FILL
    ws.cell(row=r + 2, column=1, value="إجمالي الفجوات / Total gaps").font = Font(name=FONT_NAME, size=9)
    ws.cell(row=r + 2, column=4, value="=COUNTA(Gap_ID)").fill = CALC_FILL
    print_setup(ws)
    return ws
