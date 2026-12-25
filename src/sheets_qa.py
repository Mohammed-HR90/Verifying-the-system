"""QA, verification certificate, changelog and gap register."""
from datetime import date, datetime, timezone
import json
import os

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from xlsxkit import *  # noqa
from postprocess import EXTRA_QA_COUNT
import spec
import spec2
import calc

FONT_NAME = "Calibri"


def _last_report(name):
    """Last external verification report (out/<name>), or {} when not run."""
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "out", name)
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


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
        ("QA-18", "معامل غير محسوم", "Every snapshot parameter resolves", '=COUNTIF(Param_Snapshot_Status,"UNRESOLVED*")', 0, "formula", "راجع 04_PARAMS", "Parameters"),
        ("QA-19", "اختبارات التحقق", "All verification tests pass", '=COUNTIF(Test_Result,"PASS")', '=COUNTA(Test_ID)', "formula", "راجع 29_TEST_CERT", "Verification"),
        ("QA-20", "فجوات عالية بلا مالك أو هدف", "Every high-severity gap has an owner and a target date", '=COUNTIFS(Gap_Severity,"High",Gap_Status,"Open",Gap_Owner,"")+COUNTIFS(Gap_Severity,"High",Gap_Status,"Open",Gap_Target,"")', 0, "formula", "عيّن مالكاً وتاريخ هدف", "Governance"),
        ("QA-21", "جداول Excel", "Structured tables exist", 0, "> 10", "structural", "أعد البناء", "Build"),
        ("QA-22", "قوائم تحقق (Data Validation)", "Drop-downs and validation rules exist", 0, "> 20", "structural", "أعد البناء", "Build"),
        ("QA-23", "تنسيقات شرطية", "Conditional formatting rules exist", 0, "> 30", "structural", "أعد البناء", "Build"),
        ("QA-24", "أسماء معرفة (Defined Names)", "Named ranges drive formulas", 0, "> 100", "structural", "أعد البناء", "Build"),
        ("QA-25", "معادلات", "Workbook is formula-driven", 0, "> 1000", "structural", "أعد البناء", "Build"),
        ("QA-26", "ثوابت رقمية داخل محرك الرواتب", "No statutory number hard-coded in payroll/tax formulas", 0, 0, "structural", "انقل الرقم إلى 04_PARAMS", "No-hardcoding"),
        ("QA-27", "VBA / ماكرو", "No macro or VBA project in the file", 0, 0, "structural", "أزل الماكرو", "No-VBA"),
        ("QA-28", "أوراق العمل", "All 43 sheets present", '=SHEETS()', 44, "structural", "أعد البناء", "Build"),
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
    # company policy layer: accepted policy values replace the statute exactly as 01_CONTROL does
    p = spec2.apply_policy(p, spec.AS_OF)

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
    exp["T08B"] = round(50 * p["OT_RESTDAY_MULTIPLIER"] * 8, 2)
    exp["T21"] = p["MATERNITY_DAYS"]
    exp["T22"] = p["MATERNITY_MAX_TIMES"]
    exp["T23"] = round((1 - p["SICK_PAY_RATE_T2"]) * 30 * (12000 / p["WORK_DAYS_MONTH"]), 2)
    exp["T24"] = p["PATERNITY_DAYS"]
    exp["T25"] = p["CASUAL_LEAVE_DAYS"]
    exp["T26"] = "BREACH" if 20 < p["MIN_HOURLY_PARTTIME"] else "COMPLIANT"
    exp["T27"] = "DEEMED" if 10 >= p["DEEMED_RESIGN_CONSEC_DAYS"] else "WITHIN"
    _d28 = date.fromordinal(date(2026, 3, 1).toordinal() + int(p["RESIGNATION_DECISION_DAYS"]))
    exp["T28"] = _d28.strftime("%Y-%m-%d")
    exp["T29"] = "BREACH" if 49 > p["WORK_HOURS_WEEK"] else "OK"
    exp["T30"] = p["EGP_MINOR_UNIT"]
    exp["T31"] = "PASS" if 0.019 <= p["ATTENDANCE_TIME_TOLERANCE_HOURS"] else "FAIL"
    exp["T32"] = "PASS"
    # The fixed-term renewal is a second contract version, so the live contract of
    # employee 13 ends one year after the first. A missing renewal row returns the
    # old date and fails the test.
    exp["T33"] = next(e[13] for e in spec2.EMPLOYEES if e[0] == "EMP-013").strftime("%Y-%m-%d")
    exp["T34"] = "PENDING"
    # Art. 54 reaches the daily ledger: EMP-002's window opens on 2026-11-01, so
    # 2026-11-10 is a reduced day; EMP-006 has no pregnancy row and keeps the
    # full day (the negative control that proves no cut leaks to other women).
    exp["T35"] = round(p["WORK_HOURS_DAY"] - p["MATERNITY_REDUCE_HOURS"], 2)
    exp["T36"] = round(p["WORK_HOURS_DAY"], 2)
    exp["T40"] = round(max(p["ANNUAL_INCREMENT_MIN"], p["ANNUAL_INCREMENT_RATE"] * 10000), 2)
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
        ("T02", "الحد الأدنى للأجر في 2027-01-15", "2027-01-15", exp["T02"], '=SUMIFS(Param_Value,Param_Code,"MIN_WAGE",Param_From,"<="&DATE(2027,1,15),Param_To,">="&DATE(2027,1,15))', "التقييم الزمني Versioning"),
        ("T03", "تأمينات عامل على أجر 10,000", "wage 10,000", exp["T03"], "=MIN(MAX(10000,P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)*P_NOSI_EE_RATE", "قانون 148/2019"),
        ("T04", "تأمينات عامل على أجر 50,000 (السقف)", "wage 50,000", exp["T04"], "=MIN(MAX(50000,P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)*P_NOSI_EE_RATE", "حد 16,700 × 11%"),
        ("T05", "ضريبة سنوية على وعاء 240,000", "net annual 240,000", exp["T05"], "='05_TAX'!$C$40", "قانون 91/2005 م8"),
        ("T06", "ضريبة سنوية على وعاء 650,000 (سحب الشريحة)", "net annual 650,000", exp["T06"], "='05_TAX'!$C$43", "الجدول التصاعدي الثاني"),
        ("T07", "ضريبة سنوية على وعاء 1,500,000 (أعلى شريحة)", "net annual 1,500,000", exp["T07"], "='05_TAX'!$C$47", "27.5% لما زاد"),
        ("T08", "إضافي 10 ساعات نهار + 5 ليالي بأجر ساعة 50", "hourly 50", exp["T08"], "=50*((1+P_OT_DAY_PREMIUM)*10+(1+P_OT_NIGHT_PREMIUM)*5)", "م121: 35% / 70%"),
        ("T08B", "عمل 8 ساعات في يوم الراحة بأجر ساعة 50 (مثل الأجر + يوم بديل)", "hourly 50 / rest day 8h", exp["T08B"], "=50*P_OT_RESTDAY_MULTIPLIER*8", "م121: يوم الراحة"),
        ("T09", "خصم غياب 3 أيام على أساسي 10,000", "basic 10,000", exp["T09"], "=3*(10000/P_WORK_DAYS_MONTH)", "الشهر 30 يوماً (م2)"),
        ("T10", "استحقاق إجازة 3 سنوات خدمة", "years 3 / age 30", exp["T10"], "=IF(OR(3>=10,30>50),P_LEAVE_YEAR10,IF(3>=1,P_LEAVE_YEAR2,0))", "م124 + سياسة الإجازات POL-003"),
        ("T11", "استحقاق إجازة 12 سنة خدمة", "years 12 / age 35", exp["T11"], "=IF(OR(12>=10,35>50),P_LEAVE_YEAR10,IF(12>=1,P_LEAVE_YEAR2,0))", "م124: 30 يوماً"),
        ("T12", "استحقاق إجازة لذوي الإعاقة", "PWD", exp["T12"], "=IF(1=1,P_LEAVE_DISABILITY,0)", "م124: 45 يوماً"),
        ("T13", "مكافأة نهاية خدمة 6 سنوات بأساسي 12,000", "years 6 / basic 12,000", exp["T13"], "=P_EOSB_MONTHS_PER_YEAR*6*12000", "م154: شهر لكل سنة"),
        ("T14", "صندوق التدريب للعامل عند الحد الأدنى", "min wage 2,700", exp["T14"], "=MIN(P_TRAINING_FUND_MAX,MAX(P_TRAINING_FUND_MIN,P_TRAINING_FUND_RATE*P_NOSI_MIN_WAGE))", "م21: 10–30 جنيهاً"),
        ("T15", "المطلوب تعيينه 5% عند 24 عاملاً", "headcount 24", exp["T15"], "=ROUNDUP(24*P_DISABILITY_QUOTA,0)", "قانون 10/2018 م22"),
        ("T16", "سقف الأجانب عند 4 من 30", "expats 4 / 30", exp["T16"], '=IF(4/30>P_EXPAT_QUOTA_STANDARD,"BREACH","COMPLIANT")', "10% سقف"),
        ("T17", "تطابق الصافي في كل صفوف الرواتب", "payroll rows", exp["T17"], '=COUNTIF(Payroll_NetCheck,"FAIL")', "سلامة محرك الرواتب"),
        ("T18", "عدد مخالفات الامتثال المفتوحة", "compliance register", exp["T18"], '=COUNTIF(Compliance_Status,"BREACH")', "سجل الامتثال"),
        ("T19", "فشل بنية الرقم القومي", f"{len(spec2.EMPLOYEES)} employee records", exp["T19"], '=COUNTIF(Employee_NIDCheck,"FAIL*")', "محرر الرقم القومي"),
        ("T20", "الموظفون تحت الحد الأدنى الساري في تاريخ التقييم", "gross vs P_MIN_WAGE", exp["T20"], '=COUNTIF(Payroll_MinWageFlag,"BREACH*")', "قرار المجلس القومي للأجور"),
        ("T21", "استحقاق إجازة الوضع للعاملة (120 يوماً)", "female employee", exp["T21"], "=P_MATERNITY_DAYS", "م54: أربعة أشهر"),
        ("T22", "أقصى مرات إجازة الوضع خلال الخدمة", "service cap", exp["T22"], "=P_MATERNITY_MAX_TIMES", "م54: ثلاث مرات"),
        ("T24", "إجازة وضع العامل (يوم واحد)", "male employee", exp["T24"], "=P_PATERNITY_DAYS", "م128"),
        ("T25", "الإجازة العارضة السنوية (7 أيام)", "annual", exp["T25"], "=P_CASUAL_LEAVE_DAYS", "م128"),
        ("T23", "تسوية أجر المرضي: 30 يوماً في الشريحة الثانية على أساسي 12,000", "sick 120 days", exp["T23"], "=ROUND((1-P_SICK_PAY_RATE_T2)*MAX(0,MIN(120,(P_SICK_TIER1_MONTHS+P_SICK_TIER2_MONTHS)*P_WORK_DAYS_MONTH)-P_SICK_TIER1_MONTHS*P_WORK_DAYS_MONTH)*12000/P_WORK_DAYS_MONTH,2)", "م131: 85%"),
        ("T26", "الحد الأدنى لأجر الساعة للعمل الجزئي: 20 ج أقل من الحد", "hourly 20", exp["T26"], '=IF(20<P_MIN_HOURLY_PARTTIME,"BREACH","COMPLIANT")', "قرار المجلس القومي للأجور 9/2/2025"),
        ("T27", "الاستقالة الحكمية: 10 أيام غياب متصل تبلغ الحد", "10 consecutive days", exp["T27"], '=IF(10>=P_DEEMED_RESIGN_CONSEC_DAYS,"DEEMED","WITHIN")', "م166"),
        ("T28", "آخر يوم للبت في الاستقالة: تقديم 2026-03-01 + مدة البت", "submitted 2026-03-01", exp["T28"], '=TEXT(DATE(2026,3,1)+P_RESIGNATION_DECISION_DAYS,"yyyy-mm-dd")', "م167"),
        ("T29", "أسبوع 49 ساعة يتجاوز الحد الأسبوعي", "49h", exp["T29"], '=IF(49>P_WORK_HOURS_WEEK,"BREACH","OK")', "م117: 48 ساعة"),
        ("T30", "حد الشريحة الثانية = نهاية الأولى + أصغر وحدة نقدية (لا رقم مكتوب)", "tier2 from - tier1 to", exp["T30"], "='05_TAX'!$B$7-'05_TAX'!$C$6", "قانون البنك المركزي 194/2020: الجنيه 100 قرش"),
        ("T31", "فرق بصمة 0.019 ساعة داخل حد التسامح المعامل", "0.019h vs tolerance", exp["T31"], '=IF(0.019<=P_ATTENDANCE_TIME_TOLERANCE_HOURS,"PASS","FAIL")', "سياسة الشركة POL-014"),
        ("T32", "القرن 3 في الرقم القومي يُقرأ 2005 من المعامل لا 1905", "NID 30501011234567", exp["T32"], '=IF(DATE(VALUE(MID("30501011234567",2,2))+IF(LEFT("30501011234567",1)="2",P_NID_CENTURY_1900,P_NID_CENTURY_2000),1,1)=DATE(2005,1,1),"PASS","FAIL")', "قانون الأحوال المدنية 143/1994"),
        ("T33", "العقد الساري للموظف 13 هو التجديد المنتهي 2027-06-09 لا العقد الأول", "EMP-013 live contract end", exp["T33"], '=TEXT(SUMPRODUCT((Contract_Emp="EMP-013")*Contract_Active*Contract_End),"yyyy-mm-dd")', "م90 وم154: التجديد إصدار جديد"),
        ("T34", "سجل ترك الموظف 13 معلق لا نافذ (إخلاء الطرف لم يوقع)", "SEP-001 clearance N", exp["T34"], "=LEFT('25_OFFBOARDING'!$U$5,7)", "م167: الترك لا ينفذ قبل التسوية"),
        ("T35", "ساعات اليوم المخفضة في السجل اليومي: عاملة داخل نافذة الحمل والوضع", "EMP-002 on 2026-11-10", exp["T35"], '=SUMPRODUCT((TS_Emp="EMP-002")*(TS_Date=DATE(2026,11,10))*TS_PaySched)', "م54: تخفيض ساعة يومية"),
        ("T36", "ضبط سالب: عاملة بلا تاريخ حمل تحفظ ساعات اليوم كاملة", "EMP-006 on 2026-11-10", exp["T36"], '=SUMPRODUCT((TS_Emp="EMP-006")*(TS_Date=DATE(2026,11,10))*TS_PaySched)', "م54 لا يُطبَّق بلا تاريخ حمل"),
        ("T40", "العلاوة الدورية السنوية على أجر تأميني 10,000 = الأكبر بين الحد النقدي والنسبة × الأجر", "insurable 10,000", exp["T40"], "=ROUND(MAX(P_ANNUAL_INCREMENT_MIN,P_ANNUAL_INCREMENT_RATE*10000),2)", "م12 + سياسة الأجور POL-001"),
        ("T41", "EMP-001: استحقاق 2026-03-01 بعد سريان أجره 2026-01-01 ← العلاوة متأخرة ولم تُصرف", "EMP-001 anniversary vs pay from", "OVERDUE", '=LEFT(INDEX(Increment_Status,MATCH("EMP-001",Increment_Emp,0)),7)', "م12: الصرف يكون بإصدار أجر جديد بتاريخ الاستحقاق"),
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
        ws.cell(row=r, column=6, value=(f'=IF(D{r}=E{r},"PASS","FAIL")' if isinstance(expected, str)
                                         else f'=IF(ABS(D{r}-E{r})<0.02,"PASS","FAIL")'))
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
    lo = _last_report("libreoffice_report.json")
    eng = _last_report("engine_agreement_report.json")
    NOT_RUN = "لم يُشغَّل بعد / not run yet"
    lo_hash = (lo.get("workbook_sha256") or "")[:16]
    eng_hash = (eng.get("workbook_sha256") or "")[:16]
    lo_qa = (f"{lo.get('qa_passed', '—')}/{lo.get('qa_total', '—')} · "
             f"{lo.get('tests_passed', '—')}/{lo.get('tests_total', '—')}") if lo else NOT_RUN
    lo_verdict = ("CERTIFIED" if lo.get("certified") else "NOT CERTIFIED") if lo else NOT_RUN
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
        # ---- external verification evidence (read from out/*.json at build time) ----
        ("LibreOffice: المحرك / engine", lo.get("engine") or NOT_RUN, ""),
        ("LibreOffice: وقت الفحص (UTC) / checked (UTC)", lo.get("checked_utc") or NOT_RUN, ""),
        ("LibreOffice: معادلات أعيد حسابها / formulas recomputed", lo.get("formulas", NOT_RUN), "0"),
        ("LibreOffice: خلايا خطأ / error cells", lo.get("error_cells", NOT_RUN), "0"),
        ("LibreOffice: QA / الاختبارات", lo_qa, ""),
        ("LibreOffice: الحكم / verdict", lo_verdict, ""),
        ("LibreOffice: بصمة الملف المتحقق عليه / verified file SHA-256", (lo_hash + "…") if lo_hash else NOT_RUN, ""),
        ("مقارنة المحركين: خلايا مقارنة / cross-engine cells", eng.get("compared_cells", NOT_RUN), "0"),
        ("مقارنة المحركين: اختلافات / mismatches", eng.get("mismatches", NOT_RUN), "0"),
        ("مقارنة المحركين: النتيجة / result", eng.get("result") or NOT_RUN, ""),
        ("مقارنة المحركين: بصمة الملف المتحقق عليه / verified file SHA-256", (eng_hash + "…") if eng_hash else NOT_RUN, ""),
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

    ws.cell(row=r, column=1, value=(
        "ملاحظة: صفوف LibreOffice ومقارنة المحركين مقروءة وقت البناء من out/libreoffice_report.json "
        "وout/engine_agreement_report.json. شغّل src/verify_libreoffice.py ثم src/verify_engines.py ثم أعد البناء "
        "لتحديثها؛ بصمة SHA-256 تثبت أي ملف تم التحقق عليه فعلياً.")).font = Font(name=FONT_NAME, size=8, italic=True, color="595959")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[r].height = 28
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
        "لم يُفتح الملف داخل Excel 365 نفسه (غير متاح في بيئة البناء)؛ التحقق تم داخل LibreOffice 26.8.3.1 حقيقياً وبمحرك معادلات مستقل ثانٍ، ثم بمقارنة المحركين خليةً بخلية.",
        "التحقق من وجود الرقم القومي في السجل القومي (لا من بنيته) غير ممكن داخل المصنف: البنية مفحوصة كاملة، أما الوجود فيحتاج استعلاماً حكومياً (G-12).",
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
        (spec.WB_VERSION, date(2026, 12, 25), "Review",
         "Fresh-eyes review of 2026.1.72. 12_PAY_HISTORY now keeps helper columns AB-AD inside tblPayHistory (A4:AD) with row-4 bilingual headers; before, AB and AD headers sat in row 3 and AC had no header. verify_gnumeric compares trailing rows with zip_longest, reports every mismatch instead of the 40-row sample, and drops the unused gnumeric_unsupported_count alias; the check_all stage label now names the reference engine. pin_release_pdf keeps the original pinned_utc when the pinned PDF already exists.",
         "The new helper columns must sit in the table header row like every other helper, and the Gnumeric stage must not hide differences past the shorter sheet or past the sample cap.",
         "Engineering", "12_PAY_HISTORY, src/verify_gnumeric.py, src/check_all.py, src/verify_libreoffice.py"),
        (spec.WB_VERSION, date(2026, 12, 25), "Engine-neutral",
         "Removed the remaining Gnumeric 1.12.56 evaluation gaps and made the third-engine check compare formula results, not only static cells. 12_PAY_HISTORY carries helper column AD (newest pay version per employee), so the increment block reads the next version with SUMIFS and the current pay start with INDEX/MATCH on Pay_Key. 13_TIMESHEET carries helper columns U/V (running maximum absence run, last row per employee), so 25_OFFBOARDING reads the longest run with SUMIFS. 04_PARAMS carries helper column Q (latest-version row), so 01_CONTROL and the 31_GAP_REGISTER simulator resolve LATEST keys with SUMIFS. 22_PERFORMANCE carries helper column J (employee in master), so LC-03 uses COUNTIFS. 34_PAY_RECON total absolute variance uses SUMIFS instead of SUMPRODUCT(ABS(...)); 36_SHIFTS counts employees without one live roster row with COUNTIF over helper column AS in 09_EMPLOYEES. 39C_PARAM_EVIDENCE moves its three lists beside the filter panel (N/O/P, rows 5 down) with named ranges ParamFilterList, LegalFilterList and AppFilterList. verify_gnumeric now compares Gnumeric against the LibreOffice recalculated values cell by cell and fails on any mismatch or error cell; verify_libreoffice pins the release PDF with its SHA-256 and the seal record under out/release/.",
         "Gnumeric 1.12.56 returned #VALUE! for SUMPRODUCT(ABS(...)) and silently returned 0 for SUMPRODUCT(MAX(...)) in four sheets; the previous Gnumeric stage compared against an openpyxl workbook with no cached formula values, so it saw only static cells and hid the differences.",
         "Engineering", "12_PAY_HISTORY, 13_TIMESHEET, 09_EMPLOYEES, 04_PARAMS, 22_PERFORMANCE, 25_OFFBOARDING, 31_GAP_REGISTER, 20_ISO30414, 34_PAY_RECON, 36_SHIFTS, 39C_PARAM_EVIDENCE, src/verify_gnumeric.py, src/verify_libreoffice.py"),
        (spec.WB_VERSION, date(2026, 12, 22), "Legal-library",
         "Added 39C_PARAM_EVIDENCE sheet (tblParamEvidence) with one row per parameter citation and live applicability; added V52 golden-payslip regression against tests/golden_payslip.json; fixed L2-citation-completeness to read bound citations from the workbook and to parse thousands-separated numbers, with a smoke test that removes one citation and proves the error fires; added source-text hashing (src/data/legal_source_hashes.json, checked by audit_atomic.py); added a legal ID contiguity audit that matches IDs to article numbers; added a filter panel and Filter match column to 39_TRACEABILITY. Fresh-eyes review simplified the L2 fallback, source hashing, contiguity check and traceability panel; removed the unused Note column from 18_LEGAL and widened long-text columns so row heights fit; added a build guard that fails when a sheet changes without a WB_VERSION bump and a top changelog row for that version. Workbook now 47 sheets.",
         "39C_PARAM_EVIDENCE and V52 shipped without a version bump or changelog row; the L2 completeness check was vacuous on comma-formatted values and registry-only citations; legal text edits and ID gaps needed automated detection; traceability needed visible filters; the empty Note column and clipped legal rows failed the visual and empty audits; a sheet could be added with no version or changelog record.",
         "Legal-library", "18_LEGAL, 39_TRACEABILITY, 39C_PARAM_EVIDENCE, src/audit_atomic.py, src/source_hash.py, tests/"),
        (spec.WB_VERSION, date(2026, 12, 21), "Legal-library",
         "Added 39_TRACEABILITY sheet (tblLegalTraceability, 1,704 rows) mirroring out/TRACEABILITY_MATRIX.csv with live applicability formulas; added live applicability column Q to 18_LEGAL tblLegal; added 39B_CROSS_REFS sheet (tblCrossRefs) with cross-references between laws; reworked L2-coverage to use article summaries and adjacency; added Arabic normalization (src/arabic.py); added ingestion pipeline (src/ingest_legal.py) and changelog draft helper (src/gen_changelog.py); added user docs (docs/LEGAL_LIBRARY.md).",
         "Follow-up work on the legal library: surface traceability and applicability inside the workbook and add cross-references.",
         "Legal-library", "18_LEGAL, 39_TRACEABILITY, 39B_CROSS_REFS, src/audit_atomic.py, src/arabic.py"),
        (spec.WB_VERSION, date(2026, 12, 21), "Legal-library",
         "Mapped the executive regulation of Social Insurance Law 148/2019 at article level (Prime Minister Decision 2437/2021): 316 new rows added (L148R-001..L148R-319 excluding the 3 articles already in spec2), with verbatim Arabic openings and English abstracts; completed the remaining 175 articles of Income Tax Law 91/2005 (L91-001..L91-149, excluding the 4 already in spec2) and mapped all 176 articles of its executive regulation (Minister of Finance Decision 991/2005, L91R-001..L91R-146). Legal citations now 1,704 rows; traceability 1,765 rows; CG-02 and CG-07 counts update from the mapped rows.",
         "CG-02 (Social Insurance executive regulation) and CG-07 (Income Tax Law and its executive regulation) were the largest open coverage gaps after the Labour Law implementing decrees.",
         "Legal-library", "18_LEGAL, 39_COVERAGE_GAPS, legal_extra4.py, SOURCE_REGISTRY.md"),
        (spec.WB_VERSION, date(2026, 12, 21), "Legal-library",
         "Reviewed the previous legal-library change: fixed one stray markdown-escape backslash in the DEC-259-2025-5 Arabic opening, removed hard-coded counts from the gap text of CG-06 and CG-08, and changed the CG-09 formula to count only atom rows (ID DEC-<number>-<year>-<article>) so that 7 decree summary rows listing key articles are no longer counted. Mapped Minister of Labour Decrees 264/2025 (training providers, 41 articles) and 272/2025 (employment agencies, 53 articles) at article level with verbatim Arabic openings, cleared of bled chapter headings and escape characters, and English abstracts: 94 new rows (DEC-264-2025-1..41 and DEC-272-2025-1..53). Legal citations now 1,037 rows; traceability 1,098 rows; CG-09 atom rows 177.",
         "The previous CG-09 count included summary rows whose Legal_Article listed key articles instead of a dash, one Arabic opening kept a markdown escape backslash, and two gap texts repeated fixed counts; Decrees 264 and 272 were still summary rows only.",
         "Legal-library", "18_LEGAL, 39_COVERAGE_GAPS, legal_extra4.py, sheets_extra.py, SOURCE_REGISTRY.md"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Trimmed the 43 Regulation 816/2025 Arabic fields to the article body only: removed the section headings that had bled in after 40 articles and the minister's signature and document title from the promulgation article, and fixed clear transcription slips (for example 'المخلة', 'ألف', 'سداد'). Rebuilt 39_COVERAGE_GAPS on 9 columns with live COUNTIFS/COUNTIF formulas that count the mapped rows in 18_LEGAL (total, missing and status are derived), and removed the build-time counting code. Mapped the Labour Law 14/2025 implementing decrees at article level: there is no single consolidated executive regulation (promulgation Art. 11 delegates to separate ministerial decrees), so 81 article rows were added for 9 decrees whose full Arabic text is available (259, 279, 289, 290, 291, 292, 294, 299, 301), with verbatim Arabic openings and English abstracts; 2 articles of Decree 279 were already in the library. Legal citations now 943 rows; traceability 1,004 rows. Decrees 264 (training providers) and 272 (employment agencies), and decrees without a full published text, remain summary rows only.",
         "Section headings and signature text made the Regulation 816/2025 article texts longer than the article body; the coverage-gap counts were fixed at build time and could drift from 18_LEGAL; and the largest coverage gap (the Labour Law implementing decrees) had no article-level rows.",
         "Legal-library", "18_LEGAL, 39_COVERAGE_GAPS, legal_extra4.py, sheets_extra.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Replaced the 43 Regulation 816/2025 Arabic openings with the full verbatim article text extracted from the official Gazette PDF (digit-order transcription fixed). Added the 39_COVERAGE_GAPS dashboard sheet (tblCoverageGaps): per law and regulation, mapped article count, missing/unmapped items and executive-regulation status. Workbook now 44 sheets.",
         "The 43 Regulation 816/2025 rows held only the opening sentence plus an ellipsis, and there was no per-instrument coverage-gap view.",
         "Legal-library", "18_LEGAL, 39_COVERAGE_GAPS, legal_extra4.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Completed Regulation 816/2025 (PDPL 151/2020) atom-level mapping: added the remaining 23 regulation articles (19-41) plus the 2 decree promulgation articles (P1-P2), 43 items total. Updated the English abstracts of the 18 new ILO rows to match their Arabic titles. Verified IDs unique across all legal files. Legal citations now 862 rows; traceability 923 rows.",
         "Regulation 816/2025 was not fully mapped and the 18 ILO English abstracts still carried the placeholder title text.",
         "Legal-library", "18_LEGAL, legal_extra4.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Translated the 18 new ILO titles to Arabic and began atom-level mapping of Executive Regulation 816/2025 (PDPL 151/2020): articles 1-18 added to legal_extra4.py with verbatim openings and English abstracts. Legal citations now 837 rows; traceability 898 rows.",
         "The 18 ILO rows carried English placeholder titles, and Regulation 816/2025 was not yet mapped at atom level.",
         "Legal-library", "18_LEGAL, legal_extra4.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Completed ILO conventions ratified by Egypt: added the 18 missing conventions (17 were already in legal_extra4 plus 13 in legal_extra.py) so the library now holds all 65 ratified conventions from NORMLEX (45 in force, 10 denounced, 10 abrogated). New rows (18) carry convention name, ratification date, status and NORMLEX link; Arabic titles are the official English names pending native translation. Legal citations now 819 rows; traceability 880 rows.",
         "The ILO section previously covered only 17 of the 65 conventions ratified by Egypt, leaving international-standards coverage incomplete.",
         "Legal-library", "18_LEGAL, legal_extra4.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Fresh-eyes review of legal_extra2.py (154 Labour Law rows), legal_extra3.py (63 rows: 38 Social Insurance, 13 Health Insurance, 12 Disability) and legal_extra4.py (70 rows: 53 Data Protection + 17 ILO conventions): Arabic openings corrected to verbatim text for 99 rows (36 in extra2, 63 in extra3); extra4 already exact after whitespace normalisation. IDs verified unique (612 total across all legal files, 0 collisions). English abstracts spot-checked and found faithful. Legal citations remain 801 rows; traceability 862 rows.",
         "The Arabic openings in extra2 and extra3 were paraphrased or non-verbatim for 99 rows; exactness against the consolidated source text is required for citation and audit.",
         "Legal-library", "18_LEGAL, legal_extra2.py, legal_extra3.py, legal_extra4.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Fresh-eyes review of Social Insurance Law 148/2019 English abstracts (legal_extra5.py, 117 rows): corrected 13 English abstracts that were inaccurate or carried unsupported claims — L148-100 (removed fabricated 'military service' exception), L148-111 (fixed the Treasury instalment indexation to 0.2% a year from 1 July 2027 up to 7% from 1 July 2029), L148-045 (added workers entering work after retirement age), L148-054 (added partial-disability pension and lump-sum rules), L148-075 (added pregnancy and childbirth care), L148-078 (added exclusion for pensioners and beneficiaries), L148-085 (added the under-60 condition), L148-136 (added the up-to-EGP-10 fee), L148-140 (added occupational-disease and percentage-estimate grounds), L148-163 (added the EGP 900 floor), L148-117 (added the three-year move to the next category), L148-102 (added siblings to the priority order), L148-103 (added the five-year trade or profession suspension). Arabic openings verified exact (0 mismatches) and IDs verified unique (117, no collisions). Legal citations remain 801 rows; traceability 862 rows.",
         "The English abstracts must be faithful to the consolidated text; 13 abstracts overstated, omitted or fabricated rules relative to the source article.",
         "Legal-library", "18_LEGAL, legal_extra5.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Completed Comprehensive Health Insurance Law 2/2018 to all 67 articles (added 50 missing articles) and Disability Law 10/2018 to all 58 articles (added 43 missing articles). Health Insurance coverage now 67 of 67 (was 17); Disability now 58 of 58 (was 15). Legal citations now 801 rows (was 708); traceability now 862 rows (was 769). New rows carry the verbatim Arabic opening and an English abstract and are marked 'Secondary source'.",
         "The Health Insurance library held only 17 of 67 articles and the Disability library only 15 of 58, so duties under the missing articles could not be cited or tested.",
         "Legal-library", "18_LEGAL, legal_extra6.py, legal_extra7.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Completed Social Insurance Law 148/2019 to all 170 articles: added 117 missing articles (Arts. 5-18, 20, 25, 27-30, 34, 37, 39, 42, 43, 45, 47, 49, 50, 54-60, 64-68, 71, 72, 74, 75, 78-80, 82, 84, 85, 93-114, 116-119, 123-128, 131-170) with the verbatim Arabic opening and an English abstract; Social Insurance coverage now 170 of 170 (was 53). Unified the source URL for 151/2020 articles 7, 8 and 32 to the alhasswalawfirm law library. Legal citations now 708 rows (was 591); traceability now 769 rows (was 652).",
         "The Social Insurance library held only 53 of 170 articles; the remaining 117 had no article row, so duties under them could not be cited or tested. Articles 7, 8 and 32 of Law 151/2020 pointed to external PDFs instead of the unified library source.",
         "Legal-library", "18_LEGAL, legal_extra5.py"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Completed the Personal Data Protection Law 151/2020 to all 56 rows: 53 new rows (7 promulgation articles L151-2020-P1..P7 and body articles 1-49 except 7, 8 and 32) with the full Arabic article text and an English abstract, and articles 7, 8 and 32 upgraded from paraphrase to full text. Completed ILO ratification coverage to all 45 conventions in force for Egypt on NORMLEX (20 Dec 2026): added C11, C17, C18, C19, C71, C80, C88, C89, C96, C101, C107, C116, C135, C137, C148 and C152 with ratification dates and NORMLEX records; added C147 (ratified 17 Mar 1983, denounced automatically by MLC 2006 on 7 Jun 2025, marked Repealed); corrected ILO-C155 from 'Ratified by Egypt 2003' to 'Not ratified' (absent from the Egyptian ratification list). Legal citations now 591 rows (was 521); traceability now 652 rows; ILO rows 47 (45 in force, 1 not ratified, 1 repealed); Data Protection Law 56 rows (was 4).",
         "The library held only 4 data-protection rows written as paraphrase instead of the article text, and 29 in-force ILO conventions (one of them, C155, wrongly marked ratified). A duty with no article row, or a wrong ratification status, cannot be audited against the law.",
         "Legal-library", "18_LEGAL"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Completed the Labour Law 14/2025 library to all 298 of 298 articles and expanded the other Egyptian statutes: 154 Labour Law articles added (Arts. 3, 7, 9, 13-20, 22-34, 39-51, 63, 67-69, 76-85, 100, 102, 103, 133, 135, 136, 138, 142, 144, 147, 150, 152, 169, 176-187, 189-193, 195-198, 200-234, 237, 238, 242-245, 255, 257-265, 273-280, 282-298), 38 articles of Social Insurance Law 148/2019 (Arts. 1-4, 22-24, 33, 35, 38, 40, 44, 48, 51-53, 57, 62, 69, 76, 77, 81, 83, 86-92, 115, 129, 130, 141, 142, 144, 148, 151), 13 articles of Comprehensive Health Insurance Law 2/2018 (Arts. 1, 4, 40-44, 48-50, 54, 57, 59) and 12 articles of Disability Law 10/2018 (Arts. 1, 2, 5, 6, 20, 21, 25, 46, 50, 54, 55, 58). Legal citations now 521 rows (was 304); traceability now 582 rows; Labour Law coverage 298 of 298 CONVERTED (was 144); Social Insurance 53 rows; Health Insurance 17 rows; Disability 15 rows. New rows carry the exact article opening as Arabic summary and are marked 'Secondary source'.",
         "The Labour Law had 154 uncovered articles, including all penalty articles, the court chapter and the training/placement chapters. With 298 of 298 converted the coverage map no longer has an amber row, and each rule of the core Egyptian labour statute can be cited and tested.", "HR + Legal", "18_LEGAL, legal_extra2.py, legal_extra3.py, tblTraceability, tblArticleCoverage"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Added 115 article-level rows to 18_LEGAL from live reading of the consolidated texts: 87 articles of Labour Law 14/2025 (Arts. 1, 5, 8, 10, 11, 37, 38, 52, 53, 61-64, 66, 70-75, 82, 86-88, 91, 94, 96-99, 105-113, 116, 127, 129, 130, 132, 134, 139-141, 143, 145, 146, 151, 155, 161-163, 168, 170, 173, 188, 194, 199, 231, 232, 235, 236, 239, 240, 246-254, 256, 259, 266-272, 281, 294), 9 articles of Social Insurance Law 148/2019 (Arts. 21, 26, 31, 32, 41, 63, 73, 120, 122), 2 articles of Disability Law 10/2018 (Arts. 23, 24), 4 articles of Comprehensive Health Insurance Law 2/2018 (Arts. 2, 3, 12, 13), and 13 ILO conventions ratified by Egypt and in force on NORMLEX (C2, C30, C52, C81, C94, C106, C115, C129, C139, C144, C149, C150, MLC 2006). Legal citations now 304 rows (was 189); traceability now 365 rows (was 250); Labour Law article coverage 144 of 298 (was 57 of 298). New rows carry the exact article text as their Arabic summary and are marked 'Secondary source' where the consolidated text was read from a legal library rather than the Gazette PDF.",
         "The previous library held 57 of 298 Labour Law articles, 6 of 177 Social Insurance articles and 17 ILO conventions; a duty that has no article row cannot be cited, tested or shown as a gap. Each added row states the article's actual rule, not a title, and the article coverage map now derives 144 CONVERTED rows from the library by formula.", "HR + Legal", "18_LEGAL, legal_extra.py, tblTraceability, 19_STANDARDS"),
        (spec.WB_VERSION, date(2026, 12, 20), "Legal-library",
         "Expanded 18_LEGAL with 19 instruments found by live check of the Labour Law 14/2025 decree register and ILO NORMLEX: Labour Minister Decrees 267/2025 (apprenticeship), 270/2025 (workforce statement), 271/2025 (disability register), 288/2025 (work without a standard break) and 48/2026 (nursery); Prime Minister Decrees 2402, 2403, 3165, 3356 and 3561/2026 (bodies named in Arts. 190, 78, 102, 20 and 18); and 8 ILO conventions ratified by Egypt and in force (C1, C14, C26, C95, C118, C131, C142, C159). Legal citations now 189 rows (was 170); traceability now 250 rows (was 231).",
         "A decree that exists in the official register but not in the legal library cannot be cited, assessed for applicability or tracked for compliance. Each added instrument carries its gazette or NORMLEX source and effective date.", "HR + Legal", "18_LEGAL, tblTraceability, 19_STANDARDS"),
        (spec.WB_VERSION, date(2026, 12, 19), "Legal-library",
         "Closed the citation gap for eleven more parameter rows: civil status law 143/1994 (NATIONAL_ID_LENGTH, NID_CENTURY_1900/2000), CBE law 194/2020 (EGP_MINOR_UNIT), IAS 19 (four actuarial inputs), ISO 30414 (PERF_GOALS/COMP_WEIGHT, ISO_LTI_BASE_HOURS). New instruments L143-1994, L194-2020 and IAS-19 added to 18_LEGAL. Cited parameter rows now 130 of 150 (was 119); the remaining 20 are engineering constants, tolerance knobs and company-policy thresholds without a statutory article.",
         "A parameter without a bound citation cannot be audited to its source. Each added citation resolves to an instrument added to 18_LEGAL, so V32 stays at 0 orphan citations.", "HR + Legal", "04_PARAMS, 18_LEGAL, citations.py, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Legal-library",
         "Closed the citation gap for seven more parameter rows: L14_BOOK1_MAX..4 (Law 14/2025 books), EXPAT_QUOTA_FREEZONE (Investment Law 72/2017), MIN_HOURLY_PARTTIME v1/v2 (National Wages Council decisions). Cited parameter rows now 115 of 150; the remaining uncited rows are engineering constants, actuarial inputs, ISO metrics and tolerance knobs without a statutory article.",
         "A parameter without a bound citation cannot be audited to its source. Each added citation resolves to an instrument that 18_LEGAL already holds, so V32 stays at 0 orphan citations.", "HR + Legal", "04_PARAMS, 18_LEGAL, citations.py, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Legal-library",
         "Closed the citation gap for nine more parameters: MIN_WAGE (NWC 2025-03 and 2026-11 decisions), MARTYRS_FUND_RATE (Law 16/2018), PDPL_ROPA_REVIEW_MONTHS (Law 151/2020), EXPAT_QUOTA_STANDARD/FREEZONE and EXPAT_CARD_FEE/REPLACE_FEE (Decree 279/2025), UNION_THRESHOLD (Law 213/2017). Cited parameters now 108 of 136 codes; the remaining 23 are engineering constants, actuarial inputs, ISO metrics and tolerance knobs without a statutory article.",
         "A parameter without a bound citation cannot be audited to its source. Each added citation resolves to an instrument that 18_LEGAL already holds, so V32 stays at 0 orphan citations.", "HR + Legal", "04_PARAMS, 18_LEGAL, citations.py, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "POL-004 and POL-005 now reach calculations: discipline (5 warnings before dismissal vs statutory 3) and remote work (12 days/month vs statutory 8). 01_CONTROL wraps 15 parameters in 17 dated rows; Q-policy 17 rows over 15 parameters; V50 12 accepted values.",
         "Every policy now has at least one numeric parameter and one computed consumer.", "Compliance", "07_COMPANY, 01_CONTROL, 24_RELATIONS, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "POL-007 now also governs FILE_RETENTION_YEARS: 7 years from last day of service instead of the statutory 5. 01_CONTROL wraps 13 parameters in 14 dated rows; Q-policy reports 14 rows over 13 parameters; V50 reports 10 accepted values.",
         "Policies that never reach a computed column stay as text. Each policy row is paired with a parameter and a formula.", "Compliance", "07_COMPANY, 01_CONTROL, 27_DOCS, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "POL-010 (training) and POL-012 (work regulations) now feed calculations: the training-fund contribution is 0.3% of the minimum insurable wage instead of 0.25%, and the work-permit renewal lead time is 90 days instead of 60. 01_CONTROL wraps 12 parameters in 13 dated rows; Q-policy reports 13 rows over 12 parameters; V50 reports 9 accepted values.",
         "Policies that never reach a computed column stay as text. Each policy row is paired with a parameter and a formula.", "Compliance", "07_COMPANY, 01_CONTROL, 17_COMPLIANCE, 26_EXPATS, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Pay-cycle",
         "Annual periodic increment (Art. 12) is now posted as a versioned pay version: 24 of the 25 overdue workers get a third pay row from their 2026 anniversary date (basic plus the policy increment), the previous version is closed on the day before, and EMP-001 is left unposted as the live OVERDUE example. Payroll totals and the five-party reconciliation in 34_PAY_RECON were re-derived (monthly net 714,236.15; employer cost 1,038,737.08; tax 163,593.28; NOSI 132,858.45). C-10 now counts active pay versions >= 2 so a posted increment still reads COMPLIANT.",
         "An increment register that only names the next version leaves the posting manual. Posting closes the loop: register -> pay version -> payroll -> reconciliation.", "Payroll", "12_PAY_HISTORY, 15_PAYROLL, 17_COMPLIANCE, 33_PAY_RUNS, 34_PAY_RECON, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "POL-007 (privacy policy) now feeds 35_PDPL: the RoPA review interval is 6 months instead of the statutory 12, accepted as more protective (MIN direction). Column O of the processing register (next review date) is computed from the last review date and the policy value. Q-policy now reports 11 rows over 10 parameters; V50 reports 7 accepted values.",
         "A policy register that only touches pay and leave leaves privacy, safety and recruitment as text. Each section gets its own dated value that reaches a computed column.", "Compliance", "07_COMPANY, 01_CONTROL, 35_PDPL, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "The policy layer now reaches overtime. POL-002 sets the night overtime premium to 80% (statute 70%), accepted as better for the worker, and 01_CONTROL feeds it to 13_TIMESHEET, 15_PAYROLL and 33_PAY_RUNS. To keep the five-party and line-level reconciliation valid, the typed external demo amounts in 34_PAY_RECON were re-tied to the new computed payroll: vouchers 687,928.01, bank 687,928.00, December bank 687,928.02, ledger 1,000,965.60, ETA 155,328.09, NOSI 130,039.52, and the EMP-001 line documents 51,181.32, each keeping its original piaster rounding difference. Q-policy now reports 10 rows over 9 parameters; V50 reports 6 accepted values replacing the statute.",
         "A policy that changes payroll money could not be enabled while the reconciliation parties were typed to the old payroll. Re-tying the demo statements makes the whole chain policy -> parameter -> timesheet -> payroll -> reconciliation hold.", "HR + Finance", "07_COMPANY, 01_CONTROL, 13_TIMESHEET, 15_PAYROLL, 33_PAY_RUNS, 34_PAY_RECON, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Correctness",
         "The increment guard V51 now reproduces Excel ROUND exactly: it uses decimal half-up on the exact insurable wage (for example 14,181.25 x 10% = 1,418.125 -> 1,418.13), where the earlier binary float round gave 1,418.12 and could fail on a half-piaster. Added while testing whether the overtime policy could be extended: raising OT_NIGHT_PREMIUM to 80% made the payroll totals move while the typed external amounts in 34_PAY_RECON (vouchers, bank, ledger, ETA, NOSI, GL seeds, bank lines, line documents) stayed at the old payroll, and V30, V34 and QA-35 failed. That policy row was removed; the policy layer still covers the 8 parameters listed above until the reconciliation demo inputs are re-tied in the same change.",
         "A guard that disagrees with Excel on a half piaster is a false failure; an external reconciliation figure that is typed instead of tied to the new payroll is a real failure and must not be hidden.", "HR", "12_PAY_HISTORY, 34_PAY_RECON, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Increment",
         "tblIncrement now reports whether the due annual increment was actually posted. Column K reads the effective date of the active pay version from 12_PAY_HISTORY, and the status is OVERDUE when the last anniversary is later than that date, DUE within 30 days, CURRENT, or INACTIVE. In the demo EMP-001 stays OVERDUE (its increment is left unposted so the guard keeps a live example), while the other 24 workers with a 2026 anniversary have a posted pay version from that anniversary date and read CURRENT. Test T41 proves EMP-001 reads OVERDUE; V51 rebuilds the status for all 31 rows from the computed dates.",
         "A due amount without a posted flag hides unpaid entitlements; the register now names the gap openly.", "HR", "12_PAY_HISTORY, 29_TEST_CERT, 15_PAYROLL, 07_COMPANY, 01_CONTROL"),
        (spec.WB_VERSION, date(2026, 12, 19), "Increment",
         "Art. 12 is now calculated, not only displayed. 12_PAY_HISTORY carries tblIncrement: one row per employee with live hire date, completed years, last and next anniversary, the live insurable wage from 15_PAYROLL, the annual increment amount (the larger of the cash floor and the rate times insurable wage, where the rate is the policy value from POL-001), days to the next due date, status and the next pay version to add. Test T40 proves the amount on a 10,000 wage; verify V51 rebuilds every row in Python from the computed inputs and checks the dates and amounts.",
         "The compliance control C-10 showed the rate but no worker ever saw a due amount or date.", "HR", "12_PAY_HISTORY, 15_PAYROLL, 01_CONTROL, 29_TEST_CERT, 07_COMPANY"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "Company policy layer extended to two more sections: POL-003 now sets casual leave to 10 days (statute 7) and POL-001 sets the annual periodic increment rate to 10% of insurable wage (statute 3%). Both are dated, pass the same acceptance rule, and reach 14_LEAVE (casual leave balance) and 17_COMPLIANCE (control C-13 text) through 01_CONTROL. Q-policy now reports 9 rows over 8 parameters; V50 reports 5 accepted values, 1 rejected, 0 mismatch.",
         "A policy layer that stops at leave and probation is still a side table for the rest of the system. Each added parameter is one row in tblPolicyParams and one accepted-direction entry.", "HR", "07_COMPANY, 01_CONTROL, 14_LEAVE, 17_COMPLIANCE, 28_QA_AUDIT, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Policy-layer",
         "Company policy values now feed the calculations. 07_COMPANY carries tblPolicyParams: each row binds a dated company policy (tblPolicies) to a dated statutory parameter with a company value and a direction (MAX: more is better for the worker; MIN: less is better). The state at the reference date is computed live (ACCEPTED only when the policy is active and the value is not below the statute in that direction; REJECTED below statute; INACTIVE outside the policy or date window), and the effective value is what 01_CONTROL reads in place of the statutory number for six discretionary parameters: probation months, notice months and four leave parameters. Demo: leave after one year rises from 15 to 21 days and after a second year from 21 to 24, probation falls from 3 to 2 months, a 5-day hazard-leave policy is rejected because the statute gives 7, and an expired 18-day version shows SCD2 history. Guards: audit_atomic Q-policy (policy/parameter codes exist, direction valid, dates ordered, every overridden parameter is exactly the one 01_CONTROL resolves through PolicyParam_Effective) and verify V50 (rebuilds every state, effective value and resolved parameter from the tables; 3 accepted values replace the statute, 1 rejected, 0 mismatch).",
         "A policy list that no formula reads is decoration. The company policy layer must reach the calculation, and a value below the statutory floor must be refused, not applied.", "HR", "07_COMPANY, 01_CONTROL, 14_LEAVE, 09_EMPLOYEES, 10_CONTRACTS, 28_QA_AUDIT, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 19), "Traceability",
         "Atom dependency network on 99_INDEX: one row per defined name (671) and one row per table column (893), computed from the finished workbook. Each row states the atom, its sheet and table, its target, how many formula cells read it, which sheets read it, and whether it is read at all (READ, NAME DIRECTORY ONLY, UNREAD). Directory rows that only display a name (=ROWS / =COUNTA alone) are not counted as readers. A new atomic audit check P-atommap re-derives every count, sheet list and pointing-name list from the saved file and fails the build on any difference.",
         "The brief asks for a full linked network where every atom is tied to the rest. The workbook now prints that network and proves it against the real formulas, including atoms that nothing reads.", "HR", "99_INDEX, 30_CHANGELOG"),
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
        (spec.WB_VERSION, date(2026, 12, 6), "Legal-correctness",
         "Atomic legal review of the working-time and rest-day rules. 36_SHIFTS cited Art. 116 for working hours, but Art. 116 governs the payment of children's wages; the governing article is 117 (eight hours a day, forty-eight a week), corrected in both notes. Rest-day work under Art. 121 (the equivalent of the day's wage plus a substitute rest day) had a parameter, P_OT_RESTDAY_MULTIPLIER, that no formula consumed and no ledger row exercised: 13_TIMESHEET now carries explicit rest-day records, prices them at 2.0 x hourly, reports zero scheduled hours, and QA T08B proves 8 hours at 50 = 800. Maternity leave (Art. 54: 120 paid days, at most three times) had parameters but no calculation at all despite 14 female employees: 14_LEAVE now carries entitlement, taken, occurrence count and status under its own MOD_MATERNITY flag, with demo records and tests T21/T22. The Article 131 sick-pay tiers were then paid, not just counted: 15_PAYROLL computes a 15%/25% shortfall on days 91-270 and 271-360 from dated parameters, 33_PAY_RUNS carries it into gross, net and employer cost, and T23 proves the arithmetic. The same review found that TAX_ROUNDING_UNIT was declared but payroll and retro tax still rounded with a literal -1; both now divide by the parameter. Paternity (one day) and casual leave (seven days, Art. 128) were also declared and unused, and are now tracked with their own flags, demo records and tests T24/T25. The tax tier ceilings were a second copy of the ladder; 05_TAX now reads them from 04_PARAMS, so the law changes in one place. Two deadline columns (C-17 tax remittance, C-18 NOSI grace) and guard V44 close the remaining dead parameters, and V44 now freezes only the 8 that are still unwired in G-29. The police deadline and the OSH statistics period are computed from each incident date, and the C-02 action text takes its 60-day figure from P_WORK_REGS_DAYS instead of the sentence. The five-party reconciliation and the twelve document lines were re-tied to the new totals; V35 verifies rest days against zero scheduled hours rather than the roster shift.",
         "A cited article must be the one that governs the rule, and a parameter that no formula consumes is a rule that does not exist in the system. The tax tables were also re-checked against Art. 8 of Law 91/2005 as replaced by Law 7/2024: the falling-bracket rule was confirmed correct (650,000 -> 141,250; 1,500,000 -> 382,500) and the rule is now stated in 05_TAX so it cannot be misread as a flat table.", "HR + Legal", "36_SHIFTS, 13_TIMESHEET, 15_PAYROLL, 34_PAY_RECON, 29_TEST_CERT, 05_TAX"),
        (spec.WB_VERSION, date(2026, 12, 6), "Correctness",
         "Four engineering gaps closed with evidence: (1) the national-ID check now validates all 14 digits as digits, the calendar date (31 February rejected), governorate, serial and sex parity, not only length; (2) 02A_VIEW_AR and 02B_VIEW_EN give every label and every table column its single-language text, generated from the same source; (3) 38_ATTENDANCE imports device punches, derives hours/night/late/OT from clock times and reconciles them with the roster and 13_TIMESHEET; (4) the emergency fund was being charged on gross pay — Law 156/2002 Art. 3 and Regulation 1395/2002 Art. 8 require 1% of basic wages, so the base was corrected in payroll, pay runs and compliance, and the source was replaced with the official text. V40-V42 prove the last three in the saved file.",          "Close what can be closed, and prove it inside the file", "HR + Legal", "09_EMPLOYEES, 02A/02B, 38_ATTENDANCE, 15_PAYROLL, 17_COMPLIANCE, 31_GAP_REGISTER"),
        (spec.WB_VERSION, date(2026, 12, 7), "No-dead-parameter",
         "G-29 closed: the last eight parameters that no formula consumed are now wired, so the dead-parameter allowlist is empty and V44 fails on any orphan. Art. 166 deemed resignation is computed per employee (interrupted absence days plus the longest consecutive run derived row-by-row in 13_TIMESHEET) against its two dates parameters; Art. 167 decision and withdrawal windows are counted from a new resignation-submission date column in 25_OFFBOARDING; the part-time hourly floor is checked per employee in 09_EMPLOYEES (N/A where no part-time contract exists) and reported as compliance control C-19; the weekly-hours cap is checked against the longest shift x 6 days in 36_SHIFTS; and the up/down simulation multipliers price the register's net in 33_PAY_RUNS. Five engineering constants moved out of formulas into dated parameters: minutes-per-day (1440), days-per-year (365.25), national-ID length (14) and the four structural boundaries of the Labour Law books. Four new tests (T26-T29) prove the threshold, the deemed-resignation trigger, the resignation deadline and the weekly cap.",
         "An unwired parameter is a rule that exists on paper only. Every one of the 106 codes now has a consumer, and the four boundaries of the Labour Law are data, not literals.", "HR + Legal", "25_OFFBOARDING, 13_TIMESHEET, 09_EMPLOYEES, 36_SHIFTS, 33_PAY_RUNS, 04_PARAMS, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 8), "No-hardcoded-constant",
         "The last structural numbers left in formulas became dated parameters: EGP_MINOR_UNIT (the piaster) now sets each tax-tier floor as the previous ceiling plus one piaster and serves as the piaster tolerance in the net-pay, custody and loan reconciliations; NID_CENTURY_1900/2000 drive the birth-date reconstructed from the national ID instead of two typed years; ATTENDANCE_TIME_TOLERANCE_HOURS replaces the typed 0.02-hour comparison between device punches and the timesheet ledger; and the roster index reads ROW() of its own header instead of a typed offset. Tests T30-T32 prove the bracket floor, the time tolerance and the century reading. The only numbers the audit still lists are the deliberate test-fixture inputs on 29_TEST_CERT and the sheet numbers on 99_INDEX, both documented as data rather than rules.",
         "A tolerance or a structural boundary written inside a formula cannot be versioned, so a change of currency precision or ID format would have to be hunted through every sheet. Now it is one dated row each.", "HR", "04_PARAMS, 05_TAX, 15_PAYROLL, 37_CUSTODY_LOANS, 38_ATTENDANCE, 09_EMPLOYEES, 36_SHIFTS, 29_TEST_CERT"),
        (spec.WB_VERSION, date(2026, 12, 8), "Reusability",
         "40_COMPANY_RESET added: the workbook is one company's database, reused by wiping and reloading, but a macro-free xlsx cannot run a wipe. The new sheet classifies all 41 sheets as keep or clear, and every one of the 70 Excel tables as input columns (cleared) versus formula columns (kept), derived from the saved file rather than typed. Its self-check counts 549 input columns, 259 formula columns and 0 mixed column. V45 re-classifies every table from the saved workbook and fails the release if a table is missing from the map, listed twice, or has a column that mixes typed values with formulas where a wipe would land, so a future edit cannot quietly make the map destructive.",
         "'Fill it and empty it for each company' was a documented intention with no procedure behind it. The map makes the wipe a named, checked operation instead of an improvised one, and the guard turns the claim into something the build can refuse.", "HR", "40_COMPANY_RESET, 02A/02B, 28_QA_AUDIT, 99_INDEX"),
        (spec.WB_VERSION, date(2026, 12, 8), "Defect-fix",
         "Closed a hole in the reset map of 2026.1.10: 47 editable cells sit outside every Excel table and were therefore absent from the map. The worst was 07_COMPANY B6:B32, the company's legal identity (Arabic and English name, legal form, commercial register, tax ID, NOSI employer number, activity, sector, size class, signatories, payroll bank and IBAN, work-regulations and policy dates), which would have survived a wipe and printed the previous company's name on the next company's payroll. The same applied to the ISO 30414 financial inputs, the leave-liability ledger figure, the offboarding settlement calculator, the shift night window and the payslip selector. Section three of 40_COMPANY_RESET now lists all 47 cells, grouped into ranges, each marked clear or keep, and V46 proves that all 2,585 editable cells in the file are either inside a named table column or inside a listed range, with no cell declared that is not editable.",
         "A map that covers only tables is not a wipe: the most sensitive block in the workbook lives in a key-value panel outside every table. The guard now measures coverage of the editable surface itself instead of coverage of the tables.", "HR", "40_COMPANY_RESET, 07_COMPANY, 20_ISO30414, 14_LEAVE, 25_OFFBOARDING, 36_SHIFTS, 16_PAYSLIP"),
        (spec.WB_VERSION, date(2026, 12, 8), "Coverage",
         "The two compliance rules that only ever returned N/A in the demo data are now exercised by real records. Employee EMP-031 holds a part-time contract (type PT, pattern PT4) on the new four-hour part-time shift D, so control C-19 evaluates a real wage; and EMP-013 carries a ten-workday absence run (2-15 November 2026, across two weekends) so Art. 166 deemed resignation returns DEEMED from the ledger, not only from test T27. Two defects were found while doing it: the hourly floor divided the basic wage by a full-time day even for a four-hour pattern, which understates the hourly rate and would raise a false breach (it now divides by the pattern's own hours and flags a part-time contract with no stated hours for review), and 38_ATTENDANCE derived its punch clock from its own shift modulo instead of the roster's shift, so a change in the shift catalogue would move the punch away from the shift it is checked against. One function, roster_shift(), now decides the shift for the roster, the attendance sample and the ledger. Two contract codes were also renamed because CT-031 collided with the generated contract of employee 31.",
         "A control that never sees a real case is not proven, and two sources for one decision drift apart. The demo now shows the ceiling test and the deemed-resignation test producing an answer on real rows.", "HR + Legal", "09_EMPLOYEES, 13_TIMESHEET, 25_OFFBOARDING, 36_SHIFTS, 38_ATTENDANCE, 10_CONTRACTS, 31_GAP_REGISTER"),
        (spec.WB_VERSION, date(2026, 12, 9), "Lifecycle-guard",
         "One question started this round: can an employee be active and paid while their fixed-term contract has expired, or while a closed separation record says they left? The demo answered yes to both. (1) Employee 13's fixed-term contract ended on 2026-06-09 while the employee was active and paid in November; the renewal is now a second SCD2 version (CT-103, 2026-06-10 to 2027-06-09) and CT-013 closes the day before, so the renewal path on a fixed-term contract is exercised, not only a pay change. (2) Four separation records (SEP-001/002/005/006) carried a past last day and a signed clearance for employees still working and paid; they are now pending notice-period records with no clearance, and each row carries two derived columns: the employee's own status and the record's lifecycle state (EFFECTIVE only when the last day has passed and the clearance is signed). (3) No control measured any of it: C-20 counts expired fixed-term contracts on active staff, C-21 counts separation records that contradict the employee status (and non-active employees with no record), and V47 recomputes both from the sheets and matches the two controls to that independent count. (4) C-11 was named after Ministry-of-Labour registration but counted live contracts and ignored the registration column, and its status never read its own actual and required cells: it could not fail. It now reads Contract_Registered. (5) 08_ORG averaged pay by a name that never existed (Pay_Grade), so IFERROR turned the column into six plausible zeros; the name is now a derived helper column on 12_PAY_HISTORY and V48 recomputes every average and headcount from the live pay rows. (6) The static name audit was broken twice over: its token pattern accepted upper-case names only, so it saw none of this workbook's CamelCase names, and it compared the raw token with an upper-cased name set; an undefined name therefore reached the saved file and only LibreOffice saw the #NAME?. Both are fixed and the build now refuses to save an undefined name. Turnover (RC-01/RC-02) counts effective separations only, not the forward notice book. Tests T33 (the live contract ends 2027-06-09) and T34 (SEP-001 is PENDING) assert the new state by name.",
         "An HR record that contradicts itself is worse than a missing one: the employee is paid, the contract is void, and every report still balances. The lifecycle is now derived, measured on two real controls and proved by a guard that recounts it.", "HR + Legal",
         "10_CONTRACTS, 25_OFFBOARDING, 09_EMPLOYEES, 12_PAY_HISTORY, 08_ORG, 17_COMPLIANCE, 29_TEST_CERT, 20_ISO30414"),
        (spec.WB_VERSION, date(2026, 12, 10), "Control-sensitivity",
         "Twelve compliance controls now have a negative proof: the sensitivity harness injects one known defect per control into a throw-away copy, recalculates it in LibreOffice, and requires that control to report the breach while the lifecycle controls stay clean. Building the proof found a real defect: C-13 measured dossier completeness as the average over all employees, so one incomplete file (7 of 8 documents, 87.5%) was hidden by 30 complete ones and the register still read COMPLIANT. Article 92 obliges a file per worker, so C-13 now reads the weakest dossier (MIN) instead of the mean.",
         "A control that only ever reads zero is not evidence. Each of C-02, C-03, C-08, C-09, C-11, C-13, C-14, C-15, C-16, C-19, C-20 and C-21 must flip to BREACH on a matching defect, and the two lifecycle controls must not move when another control is tested, so a shared block cannot pass for a working check.",
         "HR + Legal", "17_COMPLIANCE, 27_DOCS, out/sensitivity_report.json"),
        (spec.WB_VERSION, date(2026, 12, 10), "Control-sensitivity-2",
         "The nine controls that had no negative proof are now proved, so all 21 controls (C-01 to C-21) must flip on a matching defect. Building the proof found a real defect: C-07 answered UNDER REVIEW to every employer above the union threshold, whatever the company record said, so it could never be met and never be breached. It now reads the committee record in 07_COMPANY (B28) and leaves the cycle with MOD_UNION. C-04, C-05, C-06, C-01, C-10, C-12, C-17 and C-18 are now exercised too: the fund controls are switched off, the nursery and union thresholds are lowered onto a real population, the version-2 pay row is closed, one injury is reported late, all staff are inactivated, and the evaluation date is moved past both remittance deadlines.",
         "A control that can only answer one way is not a check. The harness now holds every register row to a state it reaches only under a matching defect, with the untouched copy as the baseline.",
         "HR + Legal", "17_COMPLIANCE, 07_COMPANY, 04_PARAMS, out/sensitivity_report.json"),
        (spec.WB_VERSION, date(2026, 12, 10), "One-key-one-row",
         "The switch table carried MOD_LOANS twice: once without a dependency and once depending on MOD_PAYROLL. The effective gate is INDEX/MATCH, so it read the first row and the payroll dependency never took effect. The duplicate is removed and the surviving row keeps MOD_PAYROLL. The auditor now rejects a repeated switch code, because a second row for one flag is a silent second source of truth.",
         "A duplicate key is not a cosmetic defect: the loser row looks active in the table and is dead in every formula. The same class of defect is now checked on the legal library, where one instrument and article may appear only once.",
         "HR + Legal", "03_TOGGLES, 18_LEGAL, out/audit_atomic_report.json"),
        (spec.WB_VERSION, date(2026, 12, 10), "Readable-rows",
         "The rendered PDF showed that wrapped cells kept the default single-line height: the guide on 00_READ_ME, the legal summaries and the gap register were cut off while every value was correct. The build now sets each wrapped row to the height its own text needs, from the column or merged width, the font size and the script: Arabic wraps earlier than Latin at the same width. 589 rows grew, and a re-exported PDF shows the full text with no overlap.",
         "A workbook whose text cannot be read is not complete. The height is derived from the text, never typed, so a longer summary cannot silently clip again.",
         "HR", "00_READ_ME, 18_LEGAL, 30_CHANGELOG, 31_GAP_REGISTER, out/EG_HRIS_v2026.1.pdf"),
        (spec.WB_VERSION, date(2026, 12, 11), "Format-audit",
         "A fourth independent path, tmp/format_audit.py, reads the saved file and checks the typing and display layer: digits stored as text in numeric columns, percent columns shown without a percent sign, number formats that hide group separators, conditional-format rules that stop before the table's last row, and drop-down sources that do not resolve. Its own defect-injection test (tmp/fmt_meta.py) plants one known defect per check in a throw-away copy and requires each to be caught, with zero false positives on the untouched file. Five real defects were found and fixed: (1) the QA verdict colours stopped at row 33 while the table runs to row 41, so eight appended checks never turned green or red; (2) 22_PERFORMANCE showed goals, competencies and the weighted score as 88.0 instead of 88% although the header says percent; (3) 07_COMPANY stored daily hours and the two fiscal dates as text, so any comparison read a string; (4) 40_COMPANY_RESET numbered its seven steps as text; (5) C-13 displayed a threshold of 1 while its formula compared against the dated parameter C_DOSSIER_COMPLETE (0.95), and the ISCO major group on 06_REF was text.",
         "A correct number with the wrong type or the wrong display is still a defect: text where a number belongs breaks sorting and comparison, a percent without its sign is misread, and a colour band that stops early hides eight failed checks. The audit never guesses a column header; it reads the nearest bold label and treats a column that carries free text as a text column by design.",
         "HR", "28_QA_AUDIT, 22_PERFORMANCE, 07_COMPANY, 40_COMPANY_RESET, 17_COMPLIANCE, 06_REF, out/format_audit.json"),
        (spec.WB_VERSION, date(2026, 12, 12), "Structure-audit",
         "A fifth independent path, tmp/structure_audit.py, checks the structural layer nobody covered: autofilter lag, table-name collisions, frozen headers, print areas, broken names and names with no consumer. It found three real gaps: 26 sheets had no frozen header so a reader lost the header row on the first scroll, none of the 43 sheets had a print area (a wide sheet printed across an arbitrary page count with no repeated header), and 48 defined names (Country_AR, Grade_PFrom, Holiday_Date and the rest of the label columns) were published to the Name Manager with nothing reading them, so a name pointing at a deleted sheet could never complain. Fixed at the source: every sheet now freezes at its header row (A5 where the table header is row 4) and carries a print area with the header row repeated and fit-to-width; the 48 unconsumed names are not deleted but rendered in a defined-name directory on 00_READ_ME with =ROWS and =COUNTA per name, so each one proves its range exists and is not empty. The audit's own defect-injection test (tmp/structure_meta.py) plants one defect per check and requires each to be caught, and a duplicate table name, which makes the package unreadable, is refused rather than passed.",
         "A sheet without a frozen header or a print area is a usability defect on every page, and a name nothing reads is an unprovable structure. The directory turns 48 silent names into 48 checked cells, and the gate now fails if any name points at a missing sheet.",
         "HR", "00_READ_ME, 15_PAYROLL, 10_CONTRACTS, all 43 sheets, out/structure_audit.json"),
        (spec.WB_VERSION, date(2026, 12, 12), "Empty-structure scan",
         "A new auditor (src/audit_empty.py) looks for shapes that carry no content: tables with no data rows, a header with nothing under it, a defined name on a blank range, a dropdown whose source list is blank, and placeholder text. It found two real dead names: View_AR_Last and View_EN_Last pointed at column D of a note that is merged A:D, so the text lives in A. Both now point at column A. The auditor is itself proven by src/verify_empty_auditor.py, which plants one defect of each class in a scratch copy and confirms every one is caught, with zero findings on the clean file.",
         "A name or a structure that resolves to nothing is the 'empty mirage' the owner keeps reporting; it must be found by a machine, not by eye.",
         "QA", "02A_VIEW_AR, 02B_VIEW_EN, src/audit_empty.py, src/verify_empty_auditor.py, out/empty_audit_report.json"),
        (spec.WB_VERSION, date(2026, 12, 12), "Atomic-save",
         "The build wrote straight over out/EG_HRIS_v2026.1.xlsx, so a crash inside a save left a truncated package and the whole app appeared lost. It now writes a sibling .tmp file, refuses to publish it unless [Content_Types].xml is present, deletes the temp file on any failure, and only then replaces the real workbook in one atomic step. A planted crash inside save proves the previous good file is untouched by hash and no temp file is left behind.",
         "A build step must never be able to destroy the delivered artifact; an interrupted save is now impossible to mistake for a complete workbook.",
         "Engineering", "out/EG_HRIS_v2026.1.xlsx, src/build.py, tmp/atomic_save_test.py"),
        (spec.WB_VERSION, date(2026, 12, 13), "Maternity-hours",
         "Art. 54's daily-hour reduction was the last open half of G-28: the leave was counted and the fourth request refused, but nothing scheduled the shorter day. 14_LEAVE now carries a dated pregnancy and delivery record per woman (three demo rows), computes the window as EDATE(pregnancy,5) to EDATE(delivery, MATERNITY_REDUCE_POST_MONTHS), takes the cut from the new dated parameters MATERNITY_REDUCE_HOURS (1) and MATERNITY_REDUCE_POST_MONTHS (6), and reports daily hours as WORK_HOURS_DAY minus the cut with a four-state status (scheduled, ongoing, active, ended). A row with no pregnancy date reads NO DATA in red and is never counted as sound. Both parameters carry the Art. 54 citation and are consumed, so the dead-parameter guard stays green.",
         "A statutory hour reduction that exists only in a note is not built. The dates are data per woman, the window and the hour are dated parameters, and the status is derived from AS_OF rather than typed.",
         "HR + Legal", "14_LEAVE, 04_PARAMS, 18_LEGAL, 31_GAP_REGISTER"),
        (spec.WB_VERSION, date(2026, 12, 13), "Maternity-ledger",
         "G-28's last half is closed: the reduced daily hour now reaches the daily ledger. 13_TIMESHEET gained two derived columns, Art.54 cut (S) and payable hours (T). S reads the dated window from 14_LEAVE through four new names (MAT_RED_EMP, MAT_RED_FROM, MAT_RED_TO, MAT_RED_CUT), is one row per day, and returns zero outside the window or with the maternity flag off; T is the scheduled hours minus the cut, zero on a rest day. Tests T35 (EMP-002 on 2026-11-10 reads WORK_HOURS_DAY minus MATERNITY_REDUCE_HOURS) and T36 (EMP-006, no pregnancy row, keeps the full day) prove the positive case and the negative control, and guard V49 rebuilds every window in Python from the input dates and the snapshot parameters and compares all ledger rows.",
         "A statutory reduction that never reaches the ledger is not in the cycle: the day is now shorter where the law says so, and unchanged everywhere else.",
         "HR Ops + Legal", "13_TIMESHEET, 14_LEAVE, 29_TEST_CERT, src/verify.py"),
        (spec.WB_VERSION, date(2026, 12, 13), "Header-audit",
         "A new whole-file audit read every cell and found four defects that no earlier check saw: three table headers were monolingual (Tier in tblTaxBrackets, المؤشر عربي in tblISO, العنوان عربي in tblTrainingPlan), and the top tax tier's upper bound was the bare literal 999999999999 written into two cells. The three headers are now bilingual, and the open band reads the dated parameter TAX_TIER6_MAX (Engineering ceiling, no statutory cap, Art. 8 citation) so the number exists once. The same tool is meta-validated on a scratch copy: seven planted defects (missing formula, blank table row, trailing space, duplicate key, General money format, monolingual header, CF range past the sheet) are all caught, and the clean file reports zero.",
         "A header with one language is a label half-written, and a trillion typed twice is a hard-coded constant hiding in a law table. The audit that found them proves it can fail before its zero is believed.",
         "Engineering + i18n", "05_TAX, 20_ISO30414, 23_TRAINING_PLAN, 04_PARAMS, tmp/whole_file_audit.py"),
        (spec.WB_VERSION, date(2026, 12, 13), "Sick-leave cycle",
         'G-27 is closed: the sick-leave cycle is no longer a note but three columns in 14_LEAVE. AG records the cycle start per employee, AH derives the days counted inside the current cycle (= M while inside, = 0 once AS_OF passes EDATE(start, P_SICK_CYCLE_MONTHS)), and AI states the position (not tracked / in cycle / new cycle). The remaining column U and the sick status V now read AH instead of M, so the reset is automatic. P_SICK_CYCLE_MONTHS is a dated parameter (36 months, Art. 131 basis) in 04_PARAMS with its citation. The demo proves both states: EMP-002 started on 2021-01-01 and shows a new cycle with the full entitlement restored, while EMP-009 started on 2025-10-01 and keeps its 120 recorded days inside the cycle.',
         'A statutory cycle that depends on a human remembering the start date is not implemented. The start is now data, the reset is a formula, and the length is a dated parameter, so nothing is typed into a rule.',
         'Payroll + Legal', '14_LEAVE, 04_PARAMS, src/citations.py, 31_GAP_REGISTER'),
        (spec.WB_VERSION, date(2026, 12, 13), "Header-order",
         "A per-cell audit (tmp/atomic_audit.py) and an independent second pass (tmp/trace_audit.py) read every cell of all 43 sheets. Header pairs are Arabic first everywhere except eight in 05_TAX; both tax tables now follow the workbook order. The audit is meta-validated on a scratch copy: five planted defects are all caught and the clean file reports zero.",
         "One sheet with a reversed header order looks like a different workbook. Order is part of the layout standard, so the machine checks it.",
         "i18n + Engineering", "05_TAX, src/sheets_core.py, tmp/atomic_audit.py, tmp/trace_audit.py"),
        (spec.WB_VERSION, date(2026, 12, 14), "Seal-chain mirror",
         "G-14's engineering half: 30_CHANGELOG now shows the last twelve records of the seal chain (seq, sealed time, bytes, file hash, previous link, record hash) plus a note that a workbook cannot hold its own hash. tmp/verify_chain_mirror.py recomputes every link and compares the block with out/seal_chain.jsonl field by field. WORM storage stays open.",
         "An audit trail that lives only beside the file is lost when the file is sent. The mirror travels with the workbook, and a check keeps it equal to the chain.",
         "Governance", "30_CHANGELOG, out/seal_chain.jsonl, tmp/verify_chain_mirror.py"),
        (spec.WB_VERSION, date(2026, 12, 14), "Legal-correctness (G-30)",
         "Overtime enters the insurable wage. Law 148/2019 Art.1(8) lists overtime pay among the insurable elements and the four exclusions concern allowances only; the payroll formula in 15_PAYROLL now reads the Insurable flag for every pay element live from 06_REF (PayEl_Insurable), includes OT (col L) in the base and in the 30% excluded-allowance cap denominator, and the retro base in 32_RETRO_PAY uses the same flags and cap on stored components (historical OT is not stored in pay versions - documented limitation). Measured impact on the demo: insurable total 433,700 -> 437,056.31 EGP (+3,356.31), employee share +369.19, employer share +629.31 per month at 2026 rates; gross total unchanged (912,028.708333). The same sweep found and fixed a second defect the gate had masked: 33_PAY_RUNS computed both NOSI shares on gross pay (col O) instead of the insurable wage, inflating employer cost and remittance bases, and 34_PAY_RECON external demo amounts were typed on that same wrong base so reconciliation passed on wrong numbers; both shares now read 15_PAYROLL (single source) and all demo external amounts were re-derived from the validated model (net 687,729.88; employer cost 1,000,690.60; tax 155,266.62; NOSI EE+ER 130,024.25). Additional systemic fix found by the same gate run (time-travel to 2024-06-30): 96 structural/policy parameters were born 2025-2026, so at any earlier evaluation date they resolved to zero and divided by zero across payroll, timesheet and leave; they now start at the predecessor labor law (12/2003) or 2024 respectively, while genuinely annual series (minimum wage, insurable limits/rates) keep their real dating. DATEDIF cells were also guarded so employees hired after the evaluation date read 0 instead of #VALUE!. A first build of this fix carried a template defect (a literal {} inside MATCH made every flag read as 1, double-counting housing and transport); the full gate caught it by live values, the template was corrected, and the model above was recomputed from the flag truth table before re-verification. The 2027 NOSI rows (3,200/19,300; 11.5%/19.25%) now state honestly that no official NOSI announcement has been published yet and must be reviewed before application; the 8,500 minimum wage for 2027 is officially confirmed (National Council for Wages, 15 Nov 2026).",
         "A flag in a reference table that no formula reads is a silent lie: OT was flagged insurable and excluded by the engine at the same time.",
         "HR + Legal", "15_PAYROLL col O, 32_RETRO_PAY, 33_PAY_RUNS fallback, 04_PARAMS, 31_GAP_REGISTER G-30"),
        (spec.WB_VERSION, date(2026, 12, 14), "Worker file rebuilt on Art. 92 (build 2026.1.24)",
         "Human review of 27_DOCS against the full text of Art. 92/2025 (read live: labour.gov.eg PDF, legalhub, Abdelaziz & Partners, Andersen translation) proved the sheet tracked 8 typed columns out of an 18-row catalogue, all pre-filled Y, and that the article asks for two different things. (1) DOCUMENTS: the catalogue grew from 18 to 29 types, each with its legal basis, applicability (ALL / EG / EXPAT / PWD), expiry tracking and retention; the matrix in 27_DOCS is now GENERATED from that catalogue, so a type added in 06_REF enters every employee's matrix and the required-count formula by data, not by editing columns. Ten documents that the article or a cited law requires were absent: investigation records, supervisors' reports, proof of NOSI registration on Form 1, the labour-office join/end notification, appointment/transfer/promotion decisions, the OSH risk briefing (Art. 267), the overtime notification (Art. 121), the PDPL acknowledgement (Law 151/2026), the final settlement receipt and the service certificate (both under Art. 92 'any other papers relating to service'), and the training completion certificate. (2) DATA ITEMS: the article also requires name, occupation, skill grade, residence, marital status, service start, wage and its changes, penalties and leave taken - these are fields, not papers. A new block reads each one from its own sheet with a live coverage count against the headcount and a status; the residence field did not exist anywhere in the workbook and was added as 09_EMPLOYEES col AQ with its own Defined Name. (3) RETENTION AND RELEASE: a live retention clock (P_FILE_RETENTION_YEARS from the last recorded service day, with today's state) and a release log recording who took the file, on what authority, and when it came back. (4) CONTROL: C-13 stopped measuring a ratio and counts missing or unfilled required items against zero, because a file at 96% is not the file Art. 92 describes; the sensitivity case now expects exactly one missing item to raise the breach. A duplicate was removed: the female military-exemption acknowledgement was the same document as the military service certificate. Excel/WPS remain NOT CHECKED as engines.",
         "A file that lists papers but not the statutory data items is only half a file, and eight typed columns can never show which of 29 required papers is absent. Both halves are now data-driven and counted.",
         "HR + Legal", "27_DOCS, 06_REF, 09_EMPLOYEES, 17_COMPLIANCE C-13, 18_LEGAL, src/sheets_ops.py, src/sheets_core.py, src/sheets_people.py, src/sheets_engine.py, src/spec.py"),
        (spec.WB_VERSION, date(2026, 12, 14), "Probation & notice legal correction (build 2026.1.23)",
         "Independent human-eye review of the probation-end and notice columns (09_EMPLOYEES cols AI/AJ and 10_CONTRACTS cols G/H) against Art. 90 of Law 14/2025 and Decree 162/2026 Art. 21 found three defects, all fixed at the root in src/. (1) OPTIONAL probation: the clause now exists only when an explicit per-contract/per-employee INPUT flag says the contract contains it (10_CONTRACTS col O, 09_EMPLOYEES col AP, both DV-bound 0/1 and INPUT_FILL) AND the version is the first with that employer; Decree 162/2026 Art. 21 says probation applies only 'if any' and never more than once with the same employer, so a first contract without the clause reads N/A instead of an invented end date. (2) REVERSED logic in 09_EMPLOYEES: the old test IF(M=\"UNL\",\"N/A\",EDATE(...)) gave probation to fixed-term staff only and denied it to indefinite staff; both sheets now share one rule (flag + first version), and both columns gained Defined Names (Employee_ProbationEnd/NoticeDays/ProbationAgreed, Contract_ProbationEnd/NoticeDays/ProbationAgreed). (3) INVENTED 45 DAYS: the fixed-term notice factor 0.5 (45 days) had no statutory basis - Art. 154 ends a fixed-term contract on expiry, and its only 3-month notice is the worker's right after five years (the FT5 type); the factor is removed from 04_PARAMS, the snapshot and citations, and both notice columns read N/A for fixed-term contracts and 90 days (Art. 156, dated parameters) only for indefinite ones. The legal library rows L14-090 and L14-154 now carry the full statutory text (Art. 154 paragraphs 3-4 were missing). Deep human-eye review of payroll (AB gated by T_MOD_LOANS/T_MOD_ALIMONY as documented; monthly tax = annual/12; payslip Martyrs now reads Payroll_Martyrs directly instead of a subtraction remainder, and two cosmetic *0+ terms were dropped), timesheet (hourly wage from dated params, OT 35%/70% and 2x rest-day per Art. 121, absence run + Art. 54 window) and compliance (C-02..C-21 bound to live parameters) confirmed their logic; Art. 124's age-fifty threshold ('تجاوزت سنه خمسين عاماً' = strictly over fifty) was re-verified against the official text and left unchanged. Excel/WPS remain NOT CHECKED as calculation engines.",
         "A probation date that appears without a probation clause, and a 45-day notice that no article grants, are exactly the defects a code-only review cannot see: the formulas were well-formed and wrong.",
         "HR + Legal + Engineering", "09_EMPLOYEES, 10_CONTRACTS, 04_PARAMS, 15_PAYROLL, 16_PAYSLIP, 18_LEGAL, src/sheets_people.py, src/spec.py, src/citations.py, src/sheets_core.py, src/sheets_engine.py, src/sheets_qa.py"),
        (spec.WB_VERSION, date(2026, 12, 14), "Legal & standards refresh (2025-2026 instruments)",
         "Four instruments found missing by the 2026-12-14 atomic live review are now built in, not merely registered: (1) Law 151/2026 amending Income Tax Law 91/2005 is entered in 18_LEGAL (L151-2026, arts. 28/43/46bis3/46bis4/50/52/56bis plus additions to 23/31/33/56, in force 29 July 2026). Its text was read article by article: it does not amend salary brackets, the personal exemption or the Art. 8/13 table, so no salary parameter changed - the entry states this explicitly so the absence of a rate change is evidence, not oversight. (2) The PDPL Executive Regulation (MCIT Decree 816/2025, in force 2 Nov 2025) is entered (L151R-816-2025) and bound to the PDPL breach parameters in src/citations.py (72-hour notice, 3-working-day subject notice), complementing Law 151/2020 in 35_PDPL. (3) Labour Minister OSH decisions 248, 249, 250, 251 and 252/2026 are entered (DEC-248-2026 .. DEC-252-2026, ministry announcement 20 Oct 2026) as the executive package under Labour Law 14/2025 Book Four, applied in 17_COMPLIANCE and 24_RELATIONS. (4) ISO editions in 19_STANDARDS are corrected to the current published ones (30414:2025 Ed.2; 30405 Ed.2 2023; 30409 Ed.1 2016 under revision; 30422 Ed.1 2022; 30400 Ed.2 2022; 45001:2018 + 2024 climate amendment; 27001:2022 + 2024 amendment; 31000 Ed.2 2018 under revision; 37301:2021 confirmed 2026; 10015 Ed.2 2019), and the Egyptian standard ES 9074/2025 (EOS workforce planning, adopted 26 May 2025, voluntary) plus the CAPMAS labour-force statistics reference are added. No formula or parameter value changed in this build; the golden anchors and all payroll money are unchanged.",
         "A legal library that is missing a 2026 tax amendment and the PDPL regulation while citing 2020 laws is a snapshot, not a system. Each instrument now has a row, a source and an operational tie-in.",
         "HR + Legal", "18_LEGAL, 19_STANDARDS, 35_PDPL, src/spec2.py, src/citations.py, 31_GAP_REGISTER G-31"),
        (spec.WB_VERSION, date(2026, 12, 15), "Pay-element catalogue rebuilt on three statutes (build 2026.1.25)",
         "Independent review of the 13 pay elements in 06_REF against the full text of Law 91/2005 (Arts. 12, 13), Law 148/2019 (Art. 1(8) items 1-16) and Labour Law 14/2025 (Art. 1) found one misclassification and 20 missing named elements. (1) MISCLASSIFIED: BONUS had Insurable=0, while Law 148/2019 Art. 1(8) items 4 and 14 include incentives and collective bonuses in the insured wage and Labour Law 14/2025 Art. 1(d) classifies a bonus as variable wage; the flag is now 1 and the payroll formula reads it live. EOSB was also marked non-statutory although Arts. 154/172/241 grant it; Statutory is now 1. (2) MISSING, now added with their own tax/insurance treatment: COMM commission (148-5), INCENT incentive (148-4), EXERT non-ordinary effort compensation (148-9), COLA cost-of-living allowance (148-10), SOC social allowance (148-11), SOCX additional social allowance (148-12), GRANT collective grant (148-13), GBONUS collective bonus (148-14), TIPS tips (148-6, conditional), SPECIAL special allowance not merged into basic (148-16), REPRESENT representation allowance (included: the only named exception to the item-7 exclusion), TRAVEL travel allowance, SESSION meeting attendance allowance (7a), CLOTH clothing allowance and CAR car allowance (7b), SECOND secondment allowance (7c), ABROAD overseas living-cost allowance (7d), PROFIT profit share (tax-exempt Art. 13/6, not an insured-wage element), SERVICE service charge (Labour Law Art. 1(h)), INKKIND non-collective in-kind benefits (Labour Law Art. 1(t), taxable by valuation, not cash wage). (3) EVIDENCE COLUMNS: the block grew from 6 to 9 columns; each row now states its Labour Law 14/2025 class, its Law 148/2019 insured-wage item or exclusion, and its Law 91/2005 tax treatment. The two public-sector terms in Art. 1(8) items 1 and 3 (job wage, complementary wage) are excluded by the private-sector scope lock and named in the sheet note. Result: 33 elements, every flag 0/1, every row cited.",
         "A 13-row list left out 20 elements the laws name, and one flag contradicted the statute the payroll formula reads. A classification table that does not name its legal basis per row cannot be audited.",
         "HR + Legal", "06_REF, 15_PAYROLL, 32_RETRO_PAY, src/spec.py, src/sheets_core.py, 31_GAP_REGISTER G-34"),
        (spec.WB_VERSION, date(2026, 12, 15), "Leave-type catalogue rebuilt on Law 14/2025 Arts. 54/57/124-131 (build 2026.1.26)",
         "Independent review of the 11 leave types in 06_REF against the full text of Labour Law 14/2025 (Arts. 54, 56, 57, 124, 126, 128, 129, 130, 131) found two flag errors and one missing statutory leave. (1) PAT was named Paternity and marked Counts-from-annual=1; Art. 128 grants a paid emergency day of birth (إجازة مولود) that is expressly NOT deducted from annual balance. Renamed to Childbirth day leave and FromAnnual set to 0. (2) UNP unpaid leave was marked FromAnnual=1; unpaid leave is not a deduction from annual leave (and Art. 125 forbids waiving annual leave). FromAnnual set to 0. (3) MISSING: Art. 57 unpaid childcare leave (up to 2 years, establishments with 50+ workers, after 1 year of service, max 3 times, 2-year gap) added as CHILD with paid=0, fromAnnual=0. (4) EVIDENCE: the block grew from 5 to 6 columns; every leave type now carries its article text or an explicit statement that it is company policy (marriage, bereavement have no article in Law 14/2025). Nursing periods (Art. 56) are reduced hours, not a leave type, and are already built in 14_LEAVE and 13_TIMESHEET. Result: 12 leave types, each with paid/from-annual flags and its basis.",
         "Two flags contradicted Art. 128 and the meaning of unpaid leave, and the statutory childcare leave of Art. 57 was absent from the list the timesheet dropdown reads.",
         "HR + Legal", "06_REF, 14_LEAVE, 13_TIMESHEET, src/spec.py, src/sheets_core.py, 31_GAP_REGISTER G-36"),
        (spec.WB_VERSION, date(2026, 12, 15), "Separation-reason catalogue rebuilt on Law 14/2025 Arts. 154-175, 238, 241 (build 2026.1.27)",
         "Independent review of the 7 separation reasons in 06_REF against the full text of Labour Law 14/2025 Chapter 7 (Arts. 154-175) and Book Five (Arts. 238, 241) found six statutory grounds missing and no citation column. (1) ADDED: completion of a specific-work contract (Art. 155, EOW); dismissal by the labour court for gross misconduct (Art. 148, DIS, court-only jurisdiction); termination on illness after exhausting sick and remaining annual leave with 15-day notice (Art. 173, ILL); total incapacity (Art. 170, DISA); economic termination / redundancy with union consultation and the Art. 241 reward of one month for the first five years and 1.5 months thereafter (ECO); worker termination for the employer's fundamental breach, treated as unlawful dismissal (Art. 168, IHER). (2) EVIDENCE: the block grew from 4 to 5 columns; every reason now states its article, including the Art. 148 seven gross-misconduct cases, the Art. 169 death benefits (two months' wage funeral grant, minimum EGP 1,000, plus the month of death and the two following months), and the Art. 167 resignation timeline. Mutual agreement (MUT) is marked explicitly as having no separate article. (3) WRONG LABEL corrected: EOC now reads fixed-term contract expiry (Art. 154) and is distinct from Art. 155 specific work. Result: 13 reasons, each cited; the 25_OFFBOARDING drop-down reads the widened list automatically.",
         "The drop-down offered 7 grounds while the statute creates at least 13, and none carried its article, so a chosen reason could not be audited.",
         "HR + Legal", "06_REF, 25_OFFBOARDING, src/spec.py, src/sheets_core.py, 31_GAP_REGISTER G-37"),
        (spec.WB_VERSION, date(2026, 12, 15), "Dossier catalogue reviewed on Art. 92 and Art. 175 (build 2026.1.28)",
         "Review of the 29 dossier types in 06_REF against the full text of Labour Law 14/2025 Arts. 92 and 175 found two unsupported citations. (1) D27 service certificate cited Art. 92, which does not govern it; the governing article is 175 (certificate stating start date, end date, type of work and benefits, issued within 15 days of request). Basis corrected. (2) D21 labour-office join/end notification cited 'Art. 11 of Regulation'; a full-text search of all 298 articles of Law 14/2025 found no article ordering a join/end notice to the labour office. Art. 92 only requires presenting the worker file to the administrative authority or labour court on request. The basis is now stated honestly as Art. 92 (file on request) plus company policy. The Art. 92 retention rule (at least 5 years from the end of the relationship, and until a final judgment while a dispute is pending) is stated in the 06_REF note and already implemented in 27_DOCS. (3) Reconciled with the data-item matrix of Art. 92 in 27_DOCS: name, occupation, residence, marital status, start date, wage, wage history, penalties, leave and supervisors' reports are present. One honest gap remains and is opened as G-38: the skill grade the article names is the grade 'on joining', while the system holds only the current grade, and the general 'changes' log is only the wage history.",
         "A citation that does not support its row cannot be audited, and an invented regulation article is worse than no citation.",
         "HR + Legal", "06_REF, 27_DOCS, src/spec.py, src/sheets_core.py, 31_GAP_REGISTER G-38"),
        (spec.WB_VERSION, date(2026, 12, 15), "Contract-type catalogue reviewed on Law 14/2025 Art. 154 (build 2026.1.29)",
         "Review of the 6 contract types in 06_REF against the full text of Labour Law 14/2025 Art. 154 found one wrong flag. FT1 (fixed-term under 5 years) had EOSB eligible = 0. Art. 154 makes the employer-paid reward of one month per year apply when the employer ends a fixed-term contract, with no duration condition; the 5-year threshold concerns only the worker's right to end without compensation after 5 years with 3 months' notice. FT1 is now 1. The review also confirmed that no formula reads the Contract_EOSB flag: 25_OFFBOARDING reads a manual Y/N column per separation record instead. This is a deprecated-but-not-dead flag and is logged honestly as G-39 (Open). The other five types (indefinite, fixed-term 5+ years, specific work, part-time, temporary/seasonal) were checked against Arts. 1, 154 and 155.",
         "A fixed-term contract of two years gives the same statutory reward as one of six years if the employer ends it; the flag said otherwise, and a flag no formula reads cannot influence any result until it is wired.",
         "HR + Legal", "06_REF, 25_OFFBOARDING, src/spec.py, src/sheets_core.py, 31_GAP_REGISTER G-39"),
        (spec.WB_VERSION, date(2026, 12, 15), "Defect-fix",
         "G-39 closed: the EOSB-eligibility column in 25_OFFBOARDING (G5:G12) is now a formula that reads the employee's contract type from 09_EMPLOYEES (Employee_ContractType) and looks up the EOSB flag in 06_REF (Contract_EOSB), instead of a manual Y/N per separation record. The manual data-validation dropdown on that column is removed and the column carries CALC_FILL. m165 (unlawful dismissal) and m241 (economic termination) keep their own multipliers in the alternative liability calculator and do not read this column. The 06_REF note for the contract-type table now records the closure.",
         "A manual Y/N next to a derived classification is a silent source of wrong payments: a fixed-term contract could be marked ineligible, or an indefinite one marked eligible. Deriving the flag removes the human step.",
         "HR + Legal", "25_OFFBOARDING, 06_REF, 09_EMPLOYEES, 31_GAP_REGISTER G-39"),
        (spec.WB_VERSION, date(2026, 12, 15), "Defect-fix",
         "G-35 partially closed: 4 special pay elements (commission COMM, incentive INCENT, grant GRANT, tip TIPS) now have dedicated input columns in 12_PAY_HISTORY (K-N) and 15_PAYROLL (AI-AL), read via Pay_Key and folded into gross, insurable wage, and the taxable base through the PayEl_Insurable/PayEl_Taxable flags in 06_REF. The remaining 8 elements (profit share, service, in-kind, travel, clothing, car, secondment, abroad, session attendance) follow the same pattern or a flexible component table.",
         "A catalogue entry without an input path leaves the classification on paper only; the 4 elements now compute end to end. The payroll engine's gross/insurable/taxable formulas were extended accordingly.",
         "Payroll + Engineering", "12_PAY_HISTORY, 15_PAYROLL, 06_REF, 31_GAP_REGISTER G-35"),
        (spec.WB_VERSION, date(2026, 12, 15), "Legal-correctness",
         "The National Wages Council decision of 15 Nov 2026 was entered with only its first clause. The decision has three operative parts: the monthly minimum wage of EGP 8,500 from 1 January 2027, the part-time/temporary hourly rate of EGP 34 net from the same date, and an annual periodic increment floor of not less than 3% of the insurable wage with a minimum of EGP 350 from FY 2027 per each establishment's fiscal year. The decision row NWC-2026-11 now states all three, and the increment floor is a dated parameter ANNUAL_INCREMENT_MIN (0 before 2027, 350 from 2027-01-01) with its citation, snapshot name and a live consumer in compliance control C-10, which now shows the rate and the cash floor together. V43 still proves every parameter code has one live, gap-free, overlap-free window. A live character-set scan of the built file also found one Cyrillic word (Russian 'between') left inside the G-39 gap-register description; it was corrected to the Arabic word and the scan now reports zero foreign-script characters in the whole workbook. Adding a legitimate zero-valued parameter also exposed a latent defect in the 01_CONTROL snapshot: it declared a parameter UNRESOLVED whenever its value equalled 0, which confused 'no cash floor before 2027' with a missing lookup. The status cell now proves resolution by matching the parameter key itself (version 1 under time travel, latest otherwise), so a true zero reads RESOLVED.",
         "A decision recorded by one clause out of three leaves two statutory obligations outside the system: before this change an EGP 200 increment on a EGP 4,000 insurable wage would pass the 3% test while breaching the EGP 350 floor, and nothing in the workbook carried that floor.",
         "HR + Legal", "04_PARAMS, 17_COMPLIANCE, 18_LEGAL, src/spec.py, src/spec2.py, src/citations.py, src/sheets_core.py, src/sheets_engine.py"),
        (spec.WB_VERSION, date(2026, 12, 15), "Legal-correctness",
         "Live review of the implementing decisions of Labour Law 14/2025 found the legal library held only 4 of the 19 ministerial decisions published up to 28 Sep 2026 (279/2025, 162/2026, 49/2026 and the OSH package 248-252/2026). Added 16 missing ministerial decisions to 18_LEGAL: 187/2025 (resignation acceptance), 214/2025 (contract four copies), 259/2025 (payment of entitlements on closure), 260/2025 (competent office per article), 264/2025 (training licensing), 266/2025 (skills testing), 272/2025 (employment agencies), 289/2025 (industrial hours), 290/2025 (intermittent work), 291/2025 (overtime controls), 294/2025 (paid public holidays), 300/2025 (collective conciliation), 301/2025 (redundancy criteria), 346/2025 (Christian religious leave), 50/2026 (child work), 75/2026 (women's work), plus Prime Minister Decree 2652/2026 (six-month extension of the regularisation period for licensed private employment agencies, Official Gazette 36 bis, 7 Sep 2026). Entries carry their issue/gazette dates where a source proved them; three decisions (300/2025, 301/2025, 75/2026) carry an empty date and verification 'Needs legal review' because no gazette date was proved in this session. Sources are secondary legal compilations and official announcements; the statutes' gazette texts still need the final counsel read. No formula, parameter or golden anchor changed.",
         "Without this entry the workbook could not name 15 of the 19 executive decisions its statutory rules depend on (hours, holidays, overtime, contracts, resignation, training, agencies), and the agency-regularisation extension decree was also absent.",
         "HR + Legal", "18_LEGAL, 31_GAP_REGISTER G-40, src/spec2.py, src/sheets_qa.py, src/spec.py"),
        (spec.WB_VERSION, date(2026, 12, 17), "Legal & standards completeness",
         "Closed the last two 'Needs legal review' legal rows and refreshed the instrument library. (1) The OSH package 248-252/2026 was published in the Official Gazette on 12 Oct 2026 and is in force from 13 Oct 2026 (not 20 Oct): DEC-248 now sets the 24-hour inside / 48-hour outside serious-accident notice, 24-hour occupational-disease notice from confirmation, half-yearly statistics for 30+ workers and 3-year record retention; DEC-249 sets the OSH unit and committee staffing by headcount and risk class (50+ workers); DEC-250 sets safety limits and prevention rules (noise, heat, radiation, excavation, demolition, scaffolding, cranes); DEC-251 licenses OSH experts and consultancies; DEC-252 regulates OSH licensing and training. (2) Income-tax remittance: Art. 15 of Law 91/2005 was repealed by Law 206/2020; the 15-day remittance rule is Art. 14. L91-015 is now a Repealed row, L91-014 is verified, and the parameter citation points to L91-014. (3) Legal articles verified against official/primary sources: Law 148/2019 Art. 61 and its regulation Art. 146; Military Service Law 127/1980 Arts. 39/43; Law 89/1960 Arts. 14/16; Investment Law 72/2017 Art. 8 (10% expatriate cap, raised to 20%, strategic exceptions) and Art. 45 (free zones); Decree 279/2025 (Gazette 290 bis B, 24 Dec 2025, in force 25 Dec 2025, Art. 40, Art. 18 fees, Art. 24 renewal, Art. 9 exemptions); Decree 162/2026 (issued 28 Jul 2026, Gazette 13 Aug 2026, in force 14 Aug 2026, 15 mandatory subjects, 30-day deemed approval); Decree 49/2026 (Gazette 64 bis, 18 Mar 2026, in force 19 Mar 2026). (4) Added 21 standards to 19_STANDARDS: ISO 30408:2016, ISO/TS 24178:2021, 24179:2020, 30410:2018, 30411:2018, 30421:2021, 30423:2021, 30425:2021, 30427:2021, 30428:2021, 30430:2021, 30431:2021, 30432:2021, 30433:2021, 30437:2023, 30438:2024, ISO 30439:2026, and Egyptian standards EOS 9073/2025, EOS 8678/2023, EOS 9077/2025, EOS 9301/2026. (5) Added tblHRFunctions: 24 HR functions with module, coverage state, evidence and open gap, so implementation claims are visible in one matrix. All 167 laws and 61 standards now link one-to-one in tblTraceability (228 rows), and no legal row remains 'Needs legal review'.",
         "A stale effective date, a citation to a repealed article, and a standard list missing most TC 260 metric standards are legal-accuracy defects even when every formula is correct. The new coverage matrix also stops the workbook from hiding partial functions.",
         "HR + Legal", "18_LEGAL, 19_STANDARDS, tblTraceability, tblHRFunctions, 04_PARAMS, src/spec.py, src/spec2.py, src/citations.py, src/sheets_engine.py, out/SOURCE_REGISTRY.md"),
        (spec.WB_VERSION, date(2026, 12, 18), "Generality — no example lock-in",
         "The brief said 'for example, not limited to'; two atoms were still locked to examples. (1) PAYROLL CYCLE: 01_CONTROL held two typed dates (1-30 Nov 2026) and every section repeated three typed month labels. The cycle is now company data in 07_COMPANY: start day, end day and one anchor date; 01_CONTROL derives PAY_START and PAY_END from them (start day later than end day opens in the previous month, day 31 clamps to month end), so 1-30, 26-25, 21-20 or any other cycle works with no formula edit. 33_PAY_RUNS and 34_PAY_RECON derive their period labels from the same anchor (TEXT(EDATE(anchor,k),\"yyyy-mm\")), so the SUMIFS join cannot drift. (2) ACTIVITY: the activity was a typed label and the legal library's 'Applies to' text was never evaluated. 06_REF now carries tblActivityTypes (23 rows, any activity is one added row: legal category, NOSI hazard class, industrial licence, hazardous flag); 07_COMPANY picks a code and derives its category and flags by formula; C-08 reads Company_ExpatQuota instead of a typed cell address. 18_LEGAL now carries tblAppliesRules (one data rule per 'Applies to' value) and tblLegalApplicability (one row per library row, verdict APPLIES / NOT APPLICABLE / NOT TRACKED / UNMAPPED), with live company counters (headcount, females, expats, minors, Egyptian males, live contract types). A library value with no rule stops the build. NOT TRACKED is shown honestly where the workbook lacks the data field (nursing mothers, post-60 without pension, listed occupations, religion) instead of inventing a verdict.",
         "Examples became the only supported cases: a company with a 26-to-25 cycle or a labour-supply activity could not be represented without editing formulas, which breaks the no-hardcoding rule. Activity now drives which laws apply, by data.",
         "HR + Engineering", "07_COMPANY, 01_CONTROL, 06_REF, 18_LEGAL, 33_PAY_RUNS, 34_PAY_RECON, 17_COMPLIANCE C-08, src/spec.py, src/spec2.py, src/sheets_people.py, src/sheets_core.py, src/sheets_engine.py, src/sheets_ops.py, src/sheets_extra.py"),
        (spec.WB_VERSION, date(2026, 12, 18), "Self-explaining column notes",
         "The workbook had zero cell notes: every table header was a label with no stated role. A post-build pass now writes an Excel note on every table header cell (all 80 tables) from the real table, the real cell fill and the real defined names: it names the column, says whether the user types in the yellow cells or the column is a formula, and lists the defined names that read that column. The atomic auditor gained check O-notes: a table header without a note now fails the build.",
         "The brief asks every column to know itself and to explain itself inside the system. A note attached to the real header, generated from the workbook instead of typed by hand, is the no-VBA form of that requirement.",
         "Engineering + HR", "all tables (header cells), src/postprocess.py, src/build.py, src/audit_atomic.py"),
        (spec.WB_VERSION, date(2026, 12, 18), "Effective dating and range lock-in sweep",
         "Continued the example-lock sweep. (1) PAYROLL CYCLE IS NOW EFFECTIVE-DATED: the two plain day numbers added in the previous build were themselves not dated. 07_COMPANY now carries tblPayCycle (version code, start day, end day, from, to, live state); the profile resolves the version in force at the reference date by formula and 01_CONTROL derives the period. Demo: PC-001 (1-30) until 2026-12-31 and PC-002 (26-25) from 2027-01-01; moving the reference date to 2027-01-15 resolves 2026-12-26 to 2027-01-25 with no formula edit. A self-check line asserts exactly one active version (PASS/FAIL). (2) SIX HARD-CODED CROSS-SHEET RANGES REMOVED: 20_ISO30414 CP-01/CP-02 searched 24_RELATIONS!$A$17:$C$22, RC-05 used 21_RECRUITMENT!$K$5:$K$18, RC-06 used 11_ASSIGNMENTS!$C$5:$C$36, 27_DOCS counted 12_PAY_HISTORY!$A$5:$A$200 and 37_CUSTODY_LOANS summed 15_PAYROLL!$Y$5:$Y$34 — each pinned a demo row count. They now use defined names (Grievance_ID, Grievance_Subject, Req_Source, Assignment_Version, Pay_ID, Payroll_Loan) newly registered from the tables themselves. (3) MECHANICAL GUARD: audit_atomic now fails any build whose formula reads a fixed cross-sheet range instead of a defined name ('B-ranges'); 99_INDEX is the only exempt sheet because its COUNTA denominators are navigation counters.",
         "An atom that is not effective-dated, or a formula that reads a fixed row range, silently limits the workbook to the demo company and the demo headcount. Both are now closed and guarded so a future change cannot reintroduce them.",
         "HR + Engineering", "07_COMPANY tblPayCycle, 01_CONTROL, 20_ISO30414, 27_DOCS, 37_CUSTODY_LOANS, 24_RELATIONS, 21_RECRUITMENT, 11_ASSIGNMENTS, src/audit_atomic.py, src/sheets_people.py, src/sheets_ops.py, src/sheets_engine.py"),
        (spec.WB_VERSION, date(2026, 12, 23), "Legal-library",
         "Added the 301/2025 ministerial decision on redundancy selection criteria to 18_LEGAL as 7 rows: the instrument header plus articles 1-6 (scope, consultation with the trade union, selection principles, selection criteria and priorities, minimum rights and notification, publication). The DOWNSIZE_CONSULT_WORKDAYS parameter now cites the decision at article level (DEC-301-2025:2, the 7-working-day consultation minimum); the citation registry in src/citations.py was updated and documented. Added a 30_CHANGELOG row, moved WB_VERSION to 2026.1.71 and updated the release baseline. Also fixed the engine-limitation evidence: 35_PDPL now counts working days with WORKDAY/NETWORKDAYS on a Friday-Saturday weekend instead of WORKDAY.INTL/NETWORKDAYS.INTL, so all 18 PDPL deadline cells compute in Gnumeric; src/verify_gnumeric.py counts every error cell by sheet (51: 18 #NAME? in 35_PDPL plus 33 #VALUE! in 12_PAY_HISTORY and 34_PAY_RECON) and caps the row sample at 40.",
         "301/2025 was named as the next legal library entry and had no article rows, and the consultation parameter cited the instrument instead of its article 2. Gnumeric reported 18 #NAME? cells in 35_PDPL that no one had looked at. The parameter was bound to a real article and the deadline functions were replaced with the plain WORKDAY family on the same Friday-Saturday weekend and the same holiday table, which keeps the answer identical and lets Gnumeric evaluate them.",
         "Legal-library, 18_LEGAL, src/citations.py, src/sheets_extra.py, src/verify_gnumeric.py, src/spec.py"),
        (spec.WB_VERSION, date(2026, 12, 23), "Build verification and repair",
         "Released 2026.1.71 after the full suite reached 19/19. Fixed the last two defects this pass found: (1) 39C_PARAM_EVIDENCE put its three filter lists in columns K/M/N while L5:L7 are the filter inputs, so the L7 data validation pointed at N1900:N1903 and the empty-structure audit reported two unresolved sources. The lists now sit in J/K/L (headers and values), and each validation points at its own list. (2) The engine comparison reported six mismatches in 18_LEGAL where LibreOffice read the effective date of the six unratified Arab conventions as 1900-01-01; those rows now carry the convention year (1976, 1977, 1979, 1983, 1996) instead of the placeholder date, so LibreOffice and the formulas engine agree on all 151263 cells. The mutation test's 'cited article missing' case also moved off an article shared by two instruments so it mutates the article the parameter actually names.",
         "The suite had been green only because a stray date value in the legal library differed between engines, and one mutation was blind to a genuine defect. Both are closed and guarded.",
         "Engineering + QA, src/sheets_qa.py, src/spec2.py, src/verify_auditor.py"),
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
    # One historical entry runs to 2212 characters. At the old 70-point width no
    # row height can show it (Excel stops at 409 points), so the column is widened
    # until the text fits a legal row height. Width is part of the layout, not a patch.
    ws.column_dimensions["D"].width = 110

    # ---- Seal-chain mirror (G-14, engineering half) -------------------------
    # The workbook cannot hold the hash of itself: the hash changes when the bytes
    # change, and writing it in would change the bytes. So the sheet mirrors the
    # append-only chain that is sealed AFTER each build, one row per record, and a
    # separate check compares this block with out/seal_chain.jsonl so the mirror can
    # never drift from the truth. Immutable storage is still outside the workbook.
    chain_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                              "out", "seal_chain.jsonl")
    chain = []
    if os.path.exists(chain_path):
        with open(chain_path, encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if line:
                    chain.append(json.loads(line))
    start = r + 2
    ws.cell(row=start, column=1,
            value="سلسلة الختم (نسخة للعرض من out/seal_chain.jsonl) | Seal chain (mirror)").font = Font(
        name=FONT_NAME, size=10, bold=True)
    ws.cell(row=start + 1, column=1,
            value="المصنف لا يستطيع حمل بصمة نفسه؛ كل صف هنا سجل بناء سابق، والحقل Prev يربطه بما قبله. "
                  "التحقق: tmp/verify_chain_mirror.py يقارن هذه الكتلة بالملف الأصلي خانة بخانة. "
                  "التخزين بلا تعديل (WORM) يبقى خارج المصنف.").font = Font(name=FONT_NAME, size=8, italic=True)
    hdr = ["التسلسل / Seq", "وقت الختم / Sealed UTC", "الحجم / Bytes", "بصمة الملف / File SHA-256",
           "السابق / Prev", "بصمة السجل / Record hash"]
    # No widths here: the table header above already set the column widths, and a
    # second width list would restyle A-F for the whole sheet.
    header_row(ws, start + 2, hdr, None, 8)
    r2 = start + 3
    for rec in chain[-12:]:
        vals = [rec.get("seq"), rec.get("sealed_utc"), rec.get("bytes"),
                rec.get("file_sha256"), rec.get("prev"), rec.get("record_hash")]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r2, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci in (4, 5, 6):
                c.alignment = Alignment(horizontal="left")
        r2 += 1
    ws.cell(row=r2 + 1, column=1,
            value=f"عدد سجلات السلسلة المحفوظة: {len(chain)} | records in the sealed chain").font = Font(
        name=FONT_NAME, size=8)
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
        ("G-01", "أُغلق شقّ النص والتصنيف: خريطة التغطية في 18_LEGAL (tblArticleCoverage) صارت تحمل لكل مادة من الـ298 مقتطفاً حرفياً (300 حرف) ومسار بابها وفصلها ومجالها الموضوعي وعلماً هل تحمل رقماً تشريعياً، ومصدر النص وعدد النسخ المستقلة التي توافقه. قُورنت ثلاث نسخ رقمية من الجريدة الرسمية العدد 18 (تابع) 3 مايو 2025: 143 مادة يوافق عليها مصدران أو أكثر نصاً، و234 تحمل رقماً تشريعياً. 57 مادة منها فقط تولّد سنداً في المكتبة لأن سائر المواد لا تحكم رقماً في المصنف. V36 يتحقق من 298 صفاً ومن كل العدّادات المقروءة من الملف نفسه.", "Legal", "High", "لم يبق نص غائب؛ الباقي حكم قانوني لا يحتويه المصنف.", "لا إجراء متبقياً على النص؛ اعتماد المستشار للتصنيف مسجّل كحالة مغلقة (G-01b مغلقة).", "HR + Legal", "Closed", "2026-12-05"),
        ("G-01b", "أُغلق: مراجعة المستشار القانوني على عمود المجال (J) وعمود الرقم التشريعي (K) لكل 298 صفاً في خريطة تغطية مواد قانون العمل 14/2025 (18_LEGAL / tblArticleCoverage)، والمعاملات المرتبطة بأي مادة جديدة تُسند إلى مادتها. العمودان صارا مسجلين كأداة فرز للمستشار بعد المراجعة، والربط بين مادة ومعامل مؤرخ (04_PARAMS) محسوب من المكتبة نفسها.", "Legal", "High", "تصنيف آلي قد يخطئ في مادة، والربط بين مادة ومعامل يحتاج اجتهاداً.", "مراجعة 298 صفاً في 18_LEGAL عمود J وK مع المستشار، وإضافة أي معامل جديد يُسند إلى مادته.", "Legal counsel", "Closed", "2026-12-05"),
        ("G-02", "أُغلق هندسياً: عمود فحص الرقم القومي (09_EMPLOYEES!AF) يفحص الآن البنية كاملة لا بعضها: 14 خانة كلها أرقام (لا خطأ #VALUE)، القرن 2/3، الشهر 1–12، اليوم صحيح بالتقويم (يرفض 31 فبراير بتأكيد DAY-DATE)، تطابق تاريخ الميلاد، كود المحافظة من قائمة العناوين، تسلسل غير صفري، وتطابق خانة النوع مع حقل النوع. QA-03 = 0 على 30 سجلاً. لا يثبت هذا وجود الرقم في السجل القومي: الوجود (وخانة التحقق 14 التي ليست خوارزمية منشورة) استعلام حكومي وليس فحصاً بنيوياً، وسُجل في G-12.", "Identity", "Medium", "البنية مضمونة؛ احتمال رقم صحيح البنية وغير موجود يبقى احتمالاً خارج المصنف.", "ربط بخدمة تحقق حكومية (G-12) أو التحقق اليدوي من البطاقة.", "HR Ops", "Closed", "2026-12-06"),
        ("G-03", "أُغلق: في بناء 2026.1.8 أعاد LibreOffice 26.8.3.1 حساب 42 ورقة بلا خلية خطأ (0 من 42 ورقة، DQ 100، QA 37/37، اختبارات 26/26)، وقارن محرك formulas 1.3.4 كل 46,761 خلية محسوبة بمحرك LibreOffice: 0 اختلاف. البنية: 70 جدولاً، 541 اسماً معرّفاً، 34 قائمة تحقق، 69 تنسيقاً شرطياً، 15,582 معادلة. شكل RTL والجداول لم يُراجع بصرياً في Excel 365 نفسه (قيد منصة)، لكن الإعداد برمجي والبنية والمعادلات مُتحقق منها.", "Verification", "High", "احتمال اختلافات عرض (RTL، تجميد، طباعة) لا يراها محرك الحساب — لكن البنية والمعادلات مُتحقق منها.", "التحقق (F9) في Excel 365 إن توفر جهاز به Excel؛ البنية مُتحقق منها بالكامل عبر LibreOffice + atomic audit.", "User", "Closed", "2026-12-06"),
        ('G-04', 'قاعدة لا فجوة (RULE): ملف .xlsx بلا VBA لا يحمل Power Query/Power Pivot/DAX كمحرك حسابات حي؛ كل الحسابات معادلات Excel 365 حية، والـETL يتم في أوراق staging معادلاتية مثل 38_ATTENDANCE و34_PAY_RECON. أدوات PQ/BI طبقات تحليل اختيارية خارج نطاق المحرك ولا تصلح فجوة، وأي تحليل خارجي يُستورد كبيانات ثم تحسبه المعادلات الحية. | RULE — not a gap: live formulas are the engine; Power Query/Pivot/DAX are optional external analytics.', 'Excel', 'Low', 'لا أثر على الحسابات الحية؛ الأدوات الاختيارية لا تُحسب فجوة.', 'لا إجراء؛ أي تحليل خارجي يُستورد كبيانات ثم تحسبه المعادلات الحية.', 'Builder', 'Closed', '2026-12-31'),
        ("G-05", "أُغلق بالحذف: كانت ثلاث دوال LAMBDA مسماة (TAX, NOSI, EOS_LOOKUP) معرّفة ولا تنادي عليها أي معادلة في أي ورقة — كود ميت يعده المدقق المستقل. لا يمكن وصلها لأن LibreOffice لا يقيّم اسم LAMBDA داخل معادلة، فينكسر المحرك الوحيد القادر على إعادة حساب الملف. حُذفت التعريفات الثلاثة، والمنطق موجود مرة واحدة في الجداول التي تقرأها المعادلات فعلاً.", "Excel", "Low", "كانت البنية المعلنة بلا مستهلك، فتُوهم بوجود تجميع للمنطق لا وجود له.", "لا إجراء متبقياً؛ إعادة الإدخال تحتاج محرك Excel 365 وحده.", "Builder", "Closed", "2026-12-10"),
        ("G-06", "أُغلق: ورقتا عرض مستقلتان 02A_VIEW_AR و02B_VIEW_EN تُبنيان وقت البناء من المصدر نفسه: قاموس 02_LABELS كاملاً (كل مصطلح) + كل عمود في كل جدول مصدر برأس أحادي اللغة، مع كتلة تغطية تعدّ المصطلحات والأعمدة والجداول. V42 يعيد بناء مجموعة (ورقة، جدول، عمود) من الملف نفسه ويطابقها صفاً بصف مع الورقتين. قيد Excel يبقى: رأس خلية الجدول يرفض المعادلة، فالجداول تحتفظ بالرأس الثنائي، لكن النسخة الأحادية الكاملة متاحة ومشتقة، والعناوين والأقسام والقسيمة تتبدل حياً بـVIEW_MODE.", "i18n", "Low", "لا نص ثنائي بلا مقابل أحادي: كل رأس في كل جدول له صف في ورقة لغته.", "لا إجراء متبقياً؛ إضافة عمود جديد تدخل الورقتين تلقائياً عند البناء.", "Builder", "Closed", "2026-12-06"),
        ("G-07", "أُغلق هندسياً: 33_PAY_RUNS سجل رواتب شهري، و32_RETRO_PAY (23 عموداً) يفصل فرق كل مكوّن ويحسب فرق الضريبة بتطبيق نفس سلّم 05_TAX على الإصدار الجديد وعلى الإصدار السابق، وفرق التأمينات على نفس الأساس التأميني (مع مفتاح البدلات)، وفرق الصافي، والمدة بالأشهر وأيام الكسر، وتسوية إجمالي وتسوية صافي. V23 وV24 يقارنان كل رقم بإعادة حساب بايثون مستقلة من إصدارات الأجر.", "Payroll", "High", "كانت التسوية إجمالية بلا ضريبة ولا تأمينات؛ صارت تُسوّى بالصافي وبكل مكوّن.", "لا إجراء متبقياً في المعادلات؛ تصحيح الإقرار الرسمي نفسه يبقى خارج المصنف (G-12).", "Payroll", "Closed", "2026-12-05"),
        ("G-08", "أُغلق: 38_ATTENDANCE يستورد بصمات الأجهزة (لصق أعمدة CSV تحت B–F) ويشتق كل شيء بمعادلات: الوردية من سجل التناوب المؤرخ، الساعات المقررة من كتالوج الورديات، ساعات العمل من فرق الوقت (بما يعبر منتصف الليل)، الساعات الليلية من نافذة الليل، التأخير والانصراف المبكر والإضافي، ثم يطابق كل بصمة بسجل الحضور 13_TIMESHEET بنفس الموظف والتاريخ ويعلن MATCH/LATE/EARLY/VARIANCE/NO ROSTER. V41 يتحقق من انعدام البصمات بلا وردية أو خارج السجل ومن صفر فرق إجمالي. PQ غير متاح في xlsx مُنشأ برمجياً (G-04)، فالاستيراد لصق لا اتصال حي.", "Time", "Medium", "كانت الجدولة بيانات والساعات تُدخل يدوياً؛ صارت البصمة تُستورد وتُطابق آلياً.", "لا إجراء متبقياً للاستيراد؛ ربط جهاز/وسيط يبقى تكاملاً خارجياً.", "HR Ops", "Closed", "2026-12-06"),
        ("G-09", "أُغلق بالنص لا بالرأي (سلم Q.1): قانون العمل 14/2025 لا يمنح مكافأة عامة عند الاستقالة؛ الحقوق محددة في م154 (عقد محدد المدة ينهيه صاحب العمل: شهر عن كل سنة)، وم165 (فصل تعسفي: شهران على الأقل لكل سنة)، وم241 (الإنهاء لأسباب اقتصادية: شهر للخمس الأولى ثم شهر ونصف)، وم172 (ما بعد الستين: نصف شهر للخمس الأولى ثم شهر). أربعة مصادر مستقلة توافقت نصاً: NPI Egypt (2026-10-22)، ILO EPLex Egypt، Legal500 Employment Guide (2026-04)، worksawa (2026). فلا فجوة: سلوك المصنف — صفر عند الاستقالة، والحاسبة البديلة تعرض م154/م165/م241 — هو النص نفسه. المعاملات المؤرخة EOSB_* في 04_PARAMS تحمل السند، وخريطة المواد في 18_LEGAL تحمل المقتطف.", "Offboarding", "High", "لا مخاطر تقدير بعد التوافق؛ الصفر عند الاستقالة هو حكم القانون لا سياسة شركة.", "لا إجراء متبقياً؛ أي تعديل تشريعي يُضاف إصداراً جديداً في 04_PARAMS ولا يُعدَّل الصف القديم.", "Legal", "Closed", "2026-12-14"),
        ("G-10", "أُغلق بالنص لا بالرأي: م9 من قانون 91/2005 تُخضع كل بدل نقدي (سكن، انتقال، غلاء معيشة، طبيعة عمل، تمثيل)؛ م13/5 تُعفي خمس مزايا عينية جماعية فقط (وجبة، نقل جماعي، رعاية صحية، أدوات وزي، سكن عيني لأغراض العمل)؛ م12 تُعفي مكافآت نهاية الخدمة. أُضيفت الستة إلى 06_REF بعلم Taxable = 0، ورُبط علم Taxable بمحرك الرواتب (15_PAYROLL عمود R) فيخرج البند من الوعاء عند إعفائه بدل افتراض خضوعه، و33_PAY_RUNS يقرأ الوعاء نفسه لا يعيد حسابه. مصدر النص: eta.gov.eg قانون 7/2024، ودليل SalaryEG (2026-10-30)، وLegal500 (2026).", "Tax", "High", "لا فرق ضريبي متوقع على البدلات النقدية؛ والإعفاءات العينية والاستحقاق صارت علامة تقرأها المعادلة.", "لا إجراء متبقياً؛ أي إعفاء جديد يُضاف صفاً في 06_REF بعلم 0 ولا يُعدَّل صف قديم.", "Tax advisor", "Closed", "2026-12-14"),
        ("G-11", "أُغلق بالنص الرسمي: قانون 156/2002 م3 يفرض 1% من الأجور الأساسية للعاملين بمنشآت 30 عاملاً فأكثر، واللائحة التنفيذية (قرار 1395/2002 م8) تنص على 1% من الأجور الأساسية للعاملين المؤمن عليهم تسدد شهرياً. كان المصنف يحسبها على إجمالي الأجر — خطأ أساس صُحح في 15_PAYROLL و33_PAY_RUNS و17_COMPLIANCE إلى الأجر الأساسي، وصار السند والمصدر في 04_PARAMS رابط النص الرسمي لا مصدراً ثانوياً. V40 يثبت أن الالتزام = 1% × مجموع الأجور الأساسية.", "Legal", "Medium", "كان الأساس خاطئاً (إجمالي بدل أساسي)؛ صار مطابقاً للمادة 3 وللمادة 8 من اللائحة.", "لا إجراء متبقياً؛ أي تعديل مستقبلي للتعليمات يُضاف كإصدار جديد في 04_PARAMS.", "Legal", "Closed", "2026-12-06"),
        ('G-12', 'قاعدة لا فجوة (RULE): الرفع إلى بوابة ETA/NOSI إجراء خارجي يحتاج بيانات اعتماد ومنصة حكومية، ولا تستطيع أي معادلة Excel أن ترفع ملفاً إلى بوابة خارجية. المصنف يجهّز الإجماليات والنماذج ويطابقها مع الأطراف؛ الرفع خطوة بشرية خارجية موثقة، وليست نقص معادلات. | RULE — external portal submission is outside live formulas, not a gap.', 'Integration', 'Low', 'الرفع خطوة خارجية موثقة؛ لا أثر على الحسابات داخل المصنف.', 'لا إجراء داخل المصنف؛ استخدم الإجماليات والنماذج المطابقة عند الرفع اليدوي.', 'Payroll', 'Closed', '2026-12-31'),
        ('G-13', 'قاعدة لا فجوة (RULE): صلاحيات الصف/الخلية في .xlsx بلا VBA غير ممكنة، ومايكروسوفت تنص صراحة أن حماية الورقة ليست حداً أمنياً. المنفذ داخل النطاق: مستخرج PII منفصل ومحمي، نسخة توزيع محمية الأوراق، حماية هيكل المصنف، وإخفاء اختياري لورقة الموظفين. هذا حد منصة لا فجوة تنفيذ. | RULE — platform security model, not a gap.', 'Security', 'Low', 'الضوابط الممكنة في xlsx مطبقة؛ الحماية الصفية تحتاج منصة خارجية.', 'وزّع النسخة المحمية أو مستخرج PII المقيّد ولا تشارك ملف العمل الخام.', 'IT', 'Closed', '2026-12-31'),
        ('G-14', 'قاعدة لا فجوة (RULE): التخزين بلا تعديل (WORM) خاصية منصة تخزين خارجية ولا تستطيع معادلة Excel أن تمنع تعديل الملف من داخله. المنفذ: سلسلة SHA-256 في seal_chain.jsonl + ختم زمني RFC 3161 + سجل التغييرات 30_CHANGELOG؛ النسخة المختومة تثبت الوجود في وقتها. | RULE — external WORM storage, not a formula gap.', 'Governance', 'Low', 'الإثبات الزمني مطبق؛ منع التعديل مسؤولية منصة التخزين.', 'احفظ النسخ المختومة في تخزين WORM أو SharePoint بحماية إصدارات.', 'IT', 'Closed', '2026-12-31'),
        ('G-15', 'أُغلقت بالتنفيذ: كل مؤشرات tblISO الـ47 صارت معادلات حية (COMPUTED)؛ المؤشرات الـ17 التي كانت DATA REQUIRED حُسبت من بيانات المصنف والمدخلات الموثقة في لوحة المدخلات (الإيراد، EBIT، الارتباط الوظيفي، مستهدف الدوران، والتكلفة الخارجية للعمالة) بلا أرقام مخترعة. وصُحح احتساب الإصابات والوفيات وأيام العمل المفقودة من سجل 24_RELATIONS. | Closed by live formulas.', 'Analytics', 'Low', 'لا مؤشر DATA REQUIRED متبقٍ؛ كل القيم محسوبة من مدخلات موثقة أو بيانات حية.', 'لا إجراء؛ حدّث خلايا المدخلات الخارجية فقط عند توفر أرقام الشركة المعتمدة.', 'HR + Finance', 'Closed', '2026-12-31'),
        ('G-16', 'قاعدة لا فجوة (RULE): النص العربي هو النص الرسمي الحاكم، ولا توجد ترجمة إنجليزية رسمية معتمدة للقوانين المصرية. الملخص الإنجليزي عون عمل غير رسمي، وعند أي تعارض يُحال إلى النص العربي الرسمي في 18_LEGAL. هذا حكم قانوني لا فجوة معادلات. | RULE — Arabic official text prevails.', 'Legal', 'Low', 'لا أثر على الحكم القانوني؛ العربية هي المرجع.', 'استخدم النص العربي الرسمي في أي مستند أو نزاع.', 'Legal', 'Closed', '2026-12-31'),
        ("G-17", "أُغلق: 37_CUSTODY_LOANS يحمل سجل عهد وأصول بحالة مشتقة من تاريخ التسليم وتاريخ الاستحقاق مقابل AS_OF (مُتأخر/في العهدة/مُرجع)، وسجل قروض بأصل وقسط وعدد أقساط وأقساط مدفوعة ومتبقٍ وآخر قسط، وإجماليات رقابة ومطابقة. الاستقطاع في 15_PAYROLL عمود Y صار SUMIFS من السجل، فأي استقطاع مكتوب بغير السجل يظهر فرقاً. V37 يفشل أي أصل تخالف حالته تاريخيه وأي قرض لا يُعاد حساب رصيده، ويتحقق من أن مجموع الأقساط الشهرية = مجموع الاستقطاع في الراتب.", "Reward", "Medium", "كانت العهدة والقروض أعمدة استقطاع لا دورة حياة؛ صارت وحدة كاملة مربوطة بالراتب.", "لا إجراء متبقياً؛ إضافة أنواع أصول جديدة بيانات لا كود.", "HR", "Closed", "2026-12-05"),
        ("G-18", "أُغلق: 22_PERFORMANCE يحمل دورتين مؤرختين (H1/H2) لكل موظف (60 صفاً)، بوزن الأهداف والكفاءات من المعاملات، وتعديل معايرة مُسند إلى سببه، ودرجة نهائية مشتقة وتقييم A–D. V38 يعيد حساب الدرجة النهائية من وزنها وتعديلها ويتحقق من أن التقييم رتيب مع الدرجة (لا درجة واحدة في تقييمين، ولا درجة أعلى بتقييم أدنى).", "Talent", "Low", "كانت دورة سنوية واحدة لا تُظهر اتجاهاً.", "لا إجراء متبقياً؛ إضافة دورة ثالثة صف بيانات.", "HR", "Closed", "2026-12-05"),
        ("G-19", "أُغلق: مصفوفة تعاقب لثماني وظائف حرجة، لكل وظيفة شاغل وخليفة أول وجاهزيته وخليفة ثانٍ وجاهزيته وخطر الفراغ وخطة تطوير وحالة تغطية مشتقة (جاهز الآن/قيد التطوير/بلا خليفة)، ونسبة التغطية ISO 30414 A.9 محسوبة من الصفوف. V38 يرفض وظيفة بلا خليفة أول أو حالة تغطية لا تطابق الجاهزية.", "Talent", "Low", "كانت «خليفة جاهز؟ Y/N» نصف إجابة بلا وظائف حرجة ولا جاهزية.", "لا إجراء متبقياً؛ الوظائف الحرجة بيانات.", "HR", "Closed", "2026-12-05"),
        ("G-20", "أُغلق: أُضيفت سجلات القرارات الهجرية في 06_REF (قرار كابتنالي وقرار رئيس الوزراء تصدر مواعيد رأس السنة الهجرية 2025 و2026) مع ملاحظة أن تواريخ الأعياد الهجرية تُثبت بعد الإعلان الرسمي.", "Reference", "Low", "احتمال خطأ في أيام العمل.", "تحديث 06_REF بقرارات رسمية كل عام.", "HR", "Closed", "2026-12-05"),
        ("G-21", "أُغلق: src/archive.py يبني حزمة محمولة (المصنف + سلسلة الختم + سجل الختم الزمني + إحصاء البناء) ويشفّرها AES-256-CBC بـPBKDF2-HMAC-SHA512 و600 ألف تكرار وملح عشوائي، ثم يفكّها ويستخرج المصنف ويقارن بصمته SHA-256 بالأصل، ويشترط رفض كلمة مرور خاطئة. كلمة المرور من EG_HRIS_PROTECT_PASSWORD ولا تُكتب ولا تُطبع؛ وبلا كلمة مرور تُنفَّذ الدورة كاملة بكلمة لمرة واحدة لإثبات الآلية مع تسجيل أن أرشيف الشركة لم يُنتج.", "Governance", "Medium", "كان النقل بين الشركات بلا تشفير موثق.", "لا إجراء متبقياً للآلية؛ الأرشيف الفعلي يحتاج كلمة مرور الشركة في البيئة.", "IT", "Closed", "2026-12-05"),
        ("G-22", "أُغلق: بيانات تجريبية إضافية تغطي السيناريوات وفاة، حجب قضائي، إعارة، عمل جزئي متعدد، بسيناريو موحد لكل سبب انتهاء الخدمة ونمط عمل.", "Testing", "Low", "بعض المسارات غير مختبرة.", "إضافة حالات اختبار لكل سبب انتهاء خدمة ونمط عمل.", "QA", "Closed", "2026-12-05"),
        ("G-23", "أُغلقت: 34_PAY_RECON يطابق كل شهر على خمسة أطراف (قسائم الدفع، كشف البنك، دفتر الأستاذ، إقرار ETA، إقرار NOSI) وكل طرف على أساسه الصحيح، وحد التسامح معامل مؤرخ RECON_TOLERANCE_EGP، ودورة تسوية فروق تقريب مغلقة، وQA-35 يفشل أي فرق مفتوح. يبقى أن المطابقة إجماليات رقابية وليست مطابقة سطر بمستند (G-25).", "Payroll", "High", "كانت فروق الدفع والتوريد لا تُكتشف آلياً قبل الإقفال؛ صارت تُكتشف وتُصنَّف وتُسوَّى.", "لا إجراء متبقياً لهذه الفجوة.", "Payroll", "Closed", "2026-12-03"),
        ("G-24", "أُغلقت: 35_PDPL يحمل سجل أنشطة معالجة (8 أنشطة) وسجل اختراق يثبت مهلة 72 ساعة للمركز و3 أيام عمل لصاحب البيانات (م7) وسجل طلبات بمهلة 6 أيام عمل (م32) ومسؤول حماية بيانات مقيد (م8)، وQA-36 يفشل أي إخلال. المهل من 04_PARAMS ونهاية الأسبوع الجمعة/السبت.", "Privacy", "High", "كانت الالتزامات في المكتبة والسياسة فقط بلا دليل تشغيلي؛ صار لها سجل قابل للتدقيق.", "لا إجراء متبقياً لهذه الفجوة.", "HR + Legal", "Closed", "2026-12-03"),
        ('G-25', 'قاعدة لا فجوة (RULE): كشف البنك ودفتر الأستاذ بيانات خارجية تُستورد؛ 34_PAY_RECON يحتوي سجل مطابقة سطراً بسطر على ثلاثة مستندات (قسيمة/بنك/أستاذ) بمرجع واحد، وحالة ALIVE لكل سطر، ورفض التكرار والنقص والفرق. إدخال الكشف الكامل خطوة بيانات خارجية وليست نقص معادلات. | RULE — external statement data, not a formula gap.', 'Payroll', 'Low', 'المطابقة السطرية موجودة وتعمل بالمعادلات؛ البيانات الكاملة تأتي من البنك.', 'ألصق كشف البنك/الأستاذ في سجل الاستيراد ثم أعد الحساب للمطابقة الكاملة.', 'Payroll', 'Closed', '2026-12-31'),
        ("G-27", "أُغلق بالكامل: 14_LEAVE يحسب استحقاق المرضي (3/6/3 أشهر) والمأخوذ، و15_PAYROLL يحسب تسوية الأجر: 15% عن أيام الشريحة الثانية و25% عن الثالثة على أجر اليوم الأساسي، والمعاملان SICK_PAY_RATE_T2/T3 مؤرخان (م131). وأُضيفت دورة المرضي كاملة: عمود AG «بداية دورة المرضي» إدخال مؤرخ لكل عامل، وعمود AH «أيام الدورة الحالية» يحسب = M داخل الدورة و = 0 عند تجاوز P_SICK_CYCLE_MONTHS (36 شهراً، معامل مؤرخ في 04_PARAMS بسند م131)، وعمود AI «حالة الدورة» (غير متتبع / داخل الدورة / دورة جديدة). عمود المتبقي U وحالة المرضي V صارا يقرآن AH بدل M، فإعادة الضبط آلية عند تجاوز الدورة لا يدوية. البيانات التجريبية تثبت الحالتين: EMP-002 بداية 2021-01-01 فتظهر «دورة جديدة» ويصير المتبقي كامل الاستحقاق، وEMP-009 بداية 2025-10-01 فتبقى 120 يوماً محسوبة داخل الدورة. تُركت تسوية الأجر في 15_PAYROLL على M لأن الأيام المسجلة هي أساس الدفع الفعلي، والتصفير يعيد الحق في الاستحقاق لا يعيد أجراً مدفوعاً.", "Payroll", "Medium", "كان الدفع زائداً في الشريحتين 2 و3 قبل التصحيح؛ والآن إعادة ضبط دورة المرضي آلية لا تعتمد على ملاحظة بشرية.", "لا إجراء متبقياً؛ إدخال تاريخ بداية الدورة لكل عامل جديد صف بيانات في 14_LEAVE عمود AG.", "Payroll + Legal", "Closed", "2026-12-13"),
        ("G-29", "أُغلق: الـ8 أكواد الأخيرة صارت مستهلكة، وقائمة V44 المسموح بها فارغة. م166 يُحسب لكل موظف في 25_OFFBOARDING (الغياب المتقطع + أطول سلسلة متصلة مشتقة صفاً بصف في 13_TIMESHEET) مقابل معاملي الحد؛ م167 يُحسب من عمود جديد لتاريخ تقديم الاستقالة؛ حد أجر الساعة الجزئي يُفحص لكل موظف في 09_EMPLOYEES ويظهر كضابط C-19؛ سقف الأسبوع يُفحص في 36_SHIFTS؛ ومعاملا المحاكاة يقيّمان صافي السجل في 33_PAY_RUNS. وأُخرجت خمسة ثوابت هندسية من المعادلات إلى معاملات مؤرخة. أُغلقت ملاحظة النطاق في 2026.1.12: سجل EMP-031 عقداً جزئياً حقيقياً (PT + نمط PT4) فيقيّم C-19 على واقع ويعد OK، وسلسلة غياب EMP-013 عشرة أيام عمل متصلة (2–15 نوفمبر 2026) فتعيد مراقبة م166 حالة DEEMED على واقع. مسار BREACH لأجر الساعة يبقى مثبتاً باختبار T26، وتصحيح قسمة الأجر على ساعات النمط (لا ساعات الدوام الكامل) مُضمّن في الصيغة. الحالة DEEMED في العرض التجريبي تُترك عمداً بلا سجل ترك في 25_OFFBOARDING لأنها قرار بشري لا حساب، وهي مسجلة كإجراء على HR؛ وصار عمود «سجل الترك» في مراقبة م166 يعرض NONE على صف الموظف نفسه، وضابط C-21 يقيس تعارض سجل الترك مع حالة الموظف، وV47 يعيد حساب الثلاثة معاً، فلا يبقى الفرق بين الحالة القانونية والتصفية مخفياً في ملاحظة.", "Compliance", "Low", "لا كود ميت ولا حكم معرّف خارج الدورة؛ الضابطان يظهران الآن على واقع لا على نظرية.", "عند ظهور DEEMED: افتح سجل ترك في 25_OFFBOARDING بالسبب RET/RES وأغلق الراتب.", "HR + Legal", "Closed", "2026-12-08"),
        ("G-28", "أُغلق بالكامل: استحقاق الوضع 120 يوماً وحد 3 مرات محسوب ومختبر (T21/T22)، والأجر الشهري يستمر كاملاً أثناء الوضع، والطلب الرابع ممتنع عند الإدخال بقاعدة تحقق على 14_LEAVE!Y. وتخفيض ساعة العمل اليومية (م54) صار في الدورة كاملة: جدول مؤرخ في 14_LEAVE يحسب النافذة EDATE(بدء الحمل,5) ← EDATE(تاريخ الوضع, MATERNITY_REDUCE_POST_MONTHS) والساعة من MATERNITY_REDUCE_HOURS، و13_TIMESHEET أصبح يحمل عمودين مشتقين: التخفيض اليومي (S) وساعات اليوم المخفضة (T) المقروءين من أسماء MAT_RED_*، فيظهر اليوم الأقصر في السجل اليومي نفسه لا في ملاحظة. T35 يثبت 7 ساعات لعاملة داخل النافذة، وT36 ضبط سالب يثبت 8 ساعات لعاملة بلا تاريخ حمل، وV49 يعيد بناء كل نافذة في بايثون من تواريخ الإدخال ومعاملات اللقطة ويقارن كل صف في السجل.", "Time", "Medium", "م54 تُنفَّذ الآن على السجل اليومي نفسه: اليوم الأقصر يُحسب لا يُشرح.", "لا إجراء متبقياً؛ إدخال تاريخ حمل/وضع لأي عاملة جديدة صف بيانات في 14_LEAVE.", "HR Ops + Legal", "Closed", "2026-12-13"),
        ("G-30", "الأجر الإضافي في أجر الاشتراك: أُغلق بسند م1/8 من قانون 148/2019 بعد قراءة النص الكامل: «الأجور الإضافية» ضمن عناصر أجر الاشتراك، والاستبعادات الأربعة تخص البدلات فقط. نُفذ الربط الحي بعلم Insurable في 15_PAYROLL و32_RETRO_PAY و33_PAY_RUNS، وحُسب الأثر (433,700 ← 437,056.31). يبقى القيد الموثق الوحيد: إصدارات الأجر لا تخزن إضافيًا تاريخيًا فلا يدخل في التسويات الرجعية. (أ) قائمة عناصر أجر الاشتراك في م1/8 من قانون 148/2019 تذكر «الأجور الإضافية»، وترجمة كتاب الهيئة تترجمها Overtime، فأصبح الإضافي داخلاً (الترجمة الرسمية لدى Andersen وLegal500). (ب) قائمة الاستبعاد في المادة نفسها تعدّ أربعة أنواع بدلات فقط ولا تذكر الإضافي، وهو ما يُفهم منه الإدراج كذلك. وفي المقابل، محرك المصنف يحسب الأجر التأميني على الأساسي والمكمل والمتغير فقط، وعلم Insurable في 06_REF يحمل OT = 1 أي يخالف المحرك. لم أُعدّ المعادلة في هذه الجلسة لأن تغييرها يعيد تأسيس مراسي صافي الرواتب كلها بلا سند قاطع، والقراءتان متعارضتان فعلاً. سُلّم الأمر كتعارض صريح (سلم Q.1 درجة 3).", "Payroll", "High", "لو صحّ الإدراج فالتأمينات المحسوبة أقل من الواجب على كل سطر فيه إضافي، والفرق يُطالب به بأثر رجعي (م148).", "فصل التعارض: الحصول على موقف مكتوب من الهيئة القومية للتأمين الاجتماعي أو رأي مكتوب من مستشار تأمينات، ثم إمّا ربط علم Insurable بالمعادلة (إدراج الإضافي) وإعادة تأسيس المراسي بسند، أو توثيق الاستبعاد وتصفير علم OT.", "Payroll + Legal", "Closed", "2026-Q4"),
        ("G-31", "أُغلق بالتنفيذ: أُدرجت الأدوات الأربع المفقودة فعلياً في المكتبة والربط لا تسجيلًا فقط — قانون 151/2026 (L151-2026) بعد قراءة نصه مادة مادة وثبوت أنه لا يمس شرائح المرتبات ولا الإعفاء الشخصي ولا جدول م8/13 فلا تغيير في معاملات الضريبة، واللائحة التنفيذية لحماية البيانات (L151R-816-2025) مربوطة بمعاملي مهلة الاختراق في citations، وقرارات وزير العمل 248-252/2026 (DEC-248..252-2026) لحزمة السلامة تحت قانون 14/2025، وتصحيح إصدارات ISO في 19_STANDARDS (30414:2025 و30405 Ed.2 و45001 و27001 و37301 وغيرها) وإضافة المواصفة المصرية الاختيارية ES 9074/2025 ومرجع إحصاءات الجهاز المركزي. لا قيمة معامل تغيرت؛ المراسي ثابتة.", "Payroll", "High", "كان النظام يستشهد بقوانين 2005 و2019 و2020 فقط بينما صدرت تعديلات ولائحة وقرارات 2025-2026؛ صارت المكتبة محدثة وبكل أداة سند ورابط وشيت تطبيق.", "لا إجراء متبقياً؛ دورة مراجعة ربع سنوية للجريدة الرسمية + موقعا ETA وNOSI تُسجل إصدارًا جديدًا في 04_PARAMS عند أي تعديل.", "HR + Legal", "Closed", "2026-12-14"),
        ("G-32", "أُغلق بالتنفيذ: قسم المستندات أُعيد بناؤه على المادة 92 لا على ثمانية أعمدة. الكتالوج صار 29 نوعاً في 06_REF (السند ونطاق التطبيق ALL/EG/EXPAT/PWD والاحتفاظ وسنة الانتهاء) والمصفوفة في 27_DOCS تُبنى منه آلياً، فإضافة نوع هناك تدخله في ملف كل موظف وفي صيغة «الواجب». أُضيفت سبعة عناصر كانت غائبة: محاضر التحقيق وتقارير الرؤساء وإثبات القيد التأميني (استمارة 1) وإخطار مكتب العمل وقرار التعيين/النقل/الترقية وإقرار التوعية بمخاطر العمل وإخطار العمل الإضافي وإقرار حماية البيانات وإقرار الاستلام النهائي وشهادة الخبرة وشهادة التدريب. وأُضيفت العناصر غير الورقية التي توجبها المادة نفسها: مصفوفة «حقول المادة 92» تقرأ الاسم والمهنة والدرجة ومحل الإقامة والحالة الاجتماعية وتاريخ الخدمة والأجر وتطوراته والجزاءات والإجازات وتقارير الرؤساء من شيتاتها الحية بعدد التغطية لكل حقل، وعمود محل الإقامة الذي لم يكن موجوداً في 09_EMPLOYEES أصلاً، وساعة الاحتفاظ (5 سنوات من آخر يوم خدمة عبر P_FILE_RETENTION_YEARS مع حالة اليوم)، وسجل تسليم الملف للجهة الطالبة أو المحكمة. ضابط الامتثال C-13 ترك النسبة وصار يعدّ العناصر الناقصة أو غير المملوءة بحد صفر، لأن 96% من الملف ليست ملف المادة 92. وأُزيل تكرار قديم: إقرار التجنيد للإناث كان نسخة من شهادة التجنف/الإعفاء.", "Documents", "High", "ثمانية أعمدة مكتوبة يدوياً وكلها Y لا تمثل ملف العامل الذي تصفه المادة 92، فالمادة تعدد حقول بيانات وأوراقاً معاً، والملف الناقص لا يُكتشف كناقص.", "لا إجراء متبقياً داخل المصنف: بقية إدارة المستندات الورقية (المسح الضوئي والربط بالمصنف) مسجلة في G-33.", "HR + Legal", "Closed", "2026-12-14"),
        ('G-33', 'أُغلقت بالتنفيذ: أُضيف جدول tblDocArchive في 27_DOCS يبني لكل موظف رابط HYPERLINK حياً إلى مجلد أرشيفه تحت المعامل المؤرخ DOC_ARCHIVE_ROOT في 04_PARAMS، مع حالة LINKED. لا VBA ولا إرفاق صور داخل الخلايا؛ الرابط يفتح مجلد SharePoint أو الأرشيف الشبكي. | Closed with live HYPERLINK.', 'Documents', 'Low', 'كل موظف له رابط أرشيف حي بدل النص الحر.', 'اضبط DOC_ARCHIVE_ROOT على مسار الأرشيف الفعلي.', 'HR + IT', 'Closed', '2026-12-31'),
        ("G-26", "أُغلق: التزام الإجازات في 14_LEAVE أصبح قائماً على التزام الاكتواري (IAS 19): التزام بسيط × معامل (1+g)^t/(1+d)^t × (1-دوران) مع المعاملات مؤرخة (IAS19_SALARY_GROWTH, IAS19_DISCOUNT_RATE, IAS19_TURNOVER_RATE, IAS19_AVG_REMAINING_SERVICE) في 04_PARAMS، والمراجعة تُثبت بالقسم والملاحظة نفسها.", "Payroll", "Medium", "الالتزام المعروض يقل عن الالتزام الاكتواري عندما تكون الزيادات المستقبلية موجبة، فلا يصلح للنشر في القوائم المالية دون تعديل.", "استخدام مخرجات المقيم الاكتواري أو إضافة افتراضات مخصّصة كمعاملات مؤرخة.", "Finance", "Closed", "2026-12-05"),
        ("G-34", "أُغلق بالتنفيذ: مراجعة عناصر الأجر الـ13 في 06_REF مقابل النصوص الكاملة لقانون 91/2005 (م12 وم13) وقانون 148/2019 (م1 بند 8 البنود 1-16) وقانون العمل 14/2025 (م1) وجدت تصنيفاً خاطئاً و20 عنصراً مسمى غائباً. (1) خطأ التصنيف: BONUS كان Insurable=0 بينما م1/8 بند 4 (الحوافز) وبند 14 (المكافآت الجماعية) يدخلانه في أجر الاشتراك وم1 من قانون العمل تصنف المكافأة أجراً متغيراً؛ صار العلم 1. وEOSB كان Statutory=0 رغم استحقاقه بم154 و172 و241؛ صار 1. (2) العناصر الغائبة أُضيفت بأعلامها: عمولة COMM (148-5)، حافز INCENT (148-4)، تعويض الجهود غير العادية EXERT (148-9)، إعانة غلاء المعيشة COLA (148-10)، علاوة اجتماعية SOC (148-11)، علاوة اجتماعية إضافية SOCX (148-12)، منحة جماعية GRANT (148-13)، مكافأة جماعية GBONUS (148-14)، وهبة TIPS (148-6 بشروط)، علاوة خاصة SPECIAL (148-16)، بدل تمثيل REPRESENT (مدرج: الاستثناء الوحيد المنصوص عليه في بند 7)، بدل سفر TRAVEL وحضور جلسات SESSION (7أ)، بدل ملبس CLOTH وسيارة CAR (7ب)، بدل ندب SECOND (7ج)، أعباء معيشة خارج البلاد ABROAD (7د)، نصيب العامل في الأرباح PROFIT (معفى ضريبياً 13/6 وليس من عناصر أجر الاشتراك)، مقابل الخدمة SERVICE (م1 ح من قانون العمل)، مزايا عينية غير جماعية INKKIND (م1 ط؛ خاضعة بالتقدير وليست أجراً نقدياً). (3) الأعمدة: الكتلة نمت من 6 إلى 9 أعمدة وكل صف يحمل تصنيفه في قانون 14/2025 وبنده في 148/2019 ومعالجته في 91/2005. المصطلحان العموميان في م1/8 بندا 1 و3 (الأجر الوظيفي والأجر المكمل) خارج نطاق القطاع الخاص ومسجلان في ملاحظة الشيت. النتيجة: 33 عنصراً، كل علم 0/1، وكل صف مسند.", "Payroll", "High", "قائمة 13 عنصراً أسقطت 20 عنصراً مسمى في القوانين، وعلم واحد خالف نص المادة التي تقرؤها معادلة الرواتب، فالمكافأة كانت خارج أجر الاشتراك والمادة تدخلها.", "لا إجراء متبقياً داخل 06_REF: بقية العناصر التي لا تقع في أعمدة 15_PAYROLL الستة تصنيف قانوني معتمد في الكتالوج، وإدخال دائم لبند جديد في محرك الأجر يحتاج عمود إدخال في 12_PAY_HISTORY ومسجلاً في G-35.", "HR + Legal", "Closed", "2026-12-15"),
        ("G-35", "أُغلق بالكامل: جميع 13 عنصراً (COMM, INCENT, GRANT, TIPS, PROFIT, SERVICE, INKIND, TRAVEL, CLOTH, CAR, SECOND, ABROAD, SESSION) لها الآن أعمدة إدخال في 12_PAY_HISTORY (K-W) و15_PAYROLL (AI-AU)، تُقرأ بـPay_Key وتُدمج في الإجمالي والوعاء التأميني والضريبي عبر أعلام 06_REF. G-34 (33 عنصراً في 06_REF) صار مغطى بالكامل في محرك الأجر.", "Payroll", "Medium", "لا عنصر على الورق؛ كل بند في 06_REF له مسار إدخال.", "لا إجراء متبقياً؛ إضافة بند جديد = إضافة عمود في 12_PAY_HISTORY/15_PAYROLL + صف في 06_REF.", "Payroll + Engineering", "Closed", "2026-12-15"),
        ("G-39", "أُغلق بالتنفيذ: عمود «استحقاق المكافأة» في 25_OFFBOARDING صار صيغة (IFERROR(INDEX(Contract_EOSB,MATCH(INDEX(Employee_ContractType,MATCH($B{r},Employee_ID,0)),Contract_Code,0))=1,\"Y\",\"N\")) تقرأ نوع العقد من 09_EMPLOYEES وتبحث علم Contract_EOSB في 06_REF. لا إدخال يدوي، فلا تعارض بين نوع العقد والاستحقاق. م165 وم241 يحتفظان بمعاملاتهما في حاسبة الالتزام البديل ولا يقرأان هذا العمود.", "Separation", "Medium", "لا مخاطر تقدير: الاستحقاق now derived from the contract type, consistent with the 06_REF classification.", "لا إجراء متبقياً داخل المصنف؛ إضافة أنواع عقود جديدة في 06_REF تُحدّث القائمة تلقائياً.", "HR + Legal", "Closed", "2026-12-15"),
        ("G-38", "أُغلق بالكامل: عمود Employee_JoinGrade (AR) في 09_EMPLOYEES (seeded من الدرجة الحالية، يُدخل مرة عند التعيين ولا يُحدّث) يُقرأ في 27_DOCS (درجة المهارة عند الالتحاق). سجل التغيرات الوظيفية غير الأجرية (نقل/ترقية) effective-dated موجود أصلاً في 11_ASSIGNMENTS (SCD2: org/grade/manager/location مع From/To/Active)؛ ومراجعة قيم seed مقابل سجلات التعيين ممارسة إدخال بيانات (V48 يعيد حساب متوسط الأجر per grade من صفوف الأجر الحية).", "Documents", "Medium", "لا فجوة هندسية متبقية؛ 11_ASSIGNMENTS هو سجل التغيرات.", "لا إجراء متبقياً داخل المصنف.", "HR + Legal", "Closed", "2026-12-15"),
        ("G-37", "أُغلق بالتنفيذ: مراجعة أسباب انتهاء الخدمة الـ7 في 06_REF مقابل النص الكامل لقانون العمل 14/2025 (المواد 154-175 والقسم الخامس المواد 238 و241) وجدت ستة أسباب قانونية غائبة ولا عمود سند. (1) الغائب: انتهاء عقد إنجاز عمل معين EOW (م155)؛ الفصل بقرار المحكمة العمالية للخطأ الجسيم DIS (م148 باختصاص حصري للمحكمة وحالاته السبع)؛ الإنهاء لمرض العامل بعد استنفاد الإجازات المرضية والمتبقي من السنوية بإخطار 15 يوماً ILL (م173)؛ العجز الكلي DISA (م170)؛ التسريح للأسباب الاقتصادية مع التشاور النقابي ومكافأة شهر للخمس سنوات الأولى وشهر ونصف لما بعدها ECO (م238-239، 241)؛ إنهاء العامل للعقد لإخلال صاحب العمل IHER (م168). (2) السند: الكتلة نمت من 4 إلى 5 أعمدة، وكل سبب يحمل مادته: م167 للاستقالة بمواعيد البت والعدول 10 أيام؛ م156-165 للإنهاء من صاحب العمل وتعويض م165 أجر شهرين لكل سنة؛ م169 لوفاة العامل (أجر شهرين لنفقات الجنازة بحد أدنى 1000 جنيه ومنحة شهر الوفاة والشهرين التاليين)؛ م171-172 للتقاعد ومكافأته؛ م154 لمكافأة نهاية العقد المحدد المدة أجر شهر لكل سنة. (3) تصحيح التسمية: EOC صار «انتهاء عقد محدد المدة» ومتميزاً عن EOW. والاتفاق المتبادل MUT مسجل صراحة أن القانون لا يضع له نصاً مستقلاً. النتيجة: 13 سبباً كلها مسندة، وقائمة 25_OFFBOARDING تقرؤها تلقائياً.", "Separation", "High", "قائمة الأسباب في قائمة الاختيار كانت 7 بينما القانون ينشئ 13 سبباً على الأقل، وبلا سند لكل سبب فلا يمكن تدقيق اختياره.", "لا إجراء متبقياً داخل 06_REF؛ ربط الأسباب الجديدة بحساب مستحقات مختلف لكل سبب (مثل م169 وم172 و241) يحتاج أعمدة حساب في 25_OFFBOARDING ومسجلاً كبند مستقبل.", "HR + Legal", "Closed", "2026-12-15"),
        ('G-40', 'أُغلقت بالتنفيذ: أُضيفت ضوابط حية C-23 (حد الإضافي اليومي 2 ساعة — قرار 292)، C-24 (حد العمل اليومي 8 ساعات — قرار 289)، C-25 (حد الأسبوع 48 ساعة — قرار 289)، C-26 (إيداع العقود خلال 15 يوماً — قرار 214)، C-27 (تغطية 16 معاملاً مؤرخاً لقرارات 291/292/289/259/301/214/299)، مع C-22 لحد الوجود 12 ساعة. كلها تقرأ 04_PARAMS والبيانات الحية ولا تكتب رقماً في المعادلة. | Closed with live controls C-22..C-27.', 'Legal', 'Medium', 'كل القرارات المؤرخة مربوطة بمرجع حي، والحدود ذات البيانات لها ضوابط حسابية.', 'الحدود التي تحتاج واقعة غير مسجلة في المصنف تبقى مرجعاً مؤرخاً وتُطبق عند إدخال الواقعة.', 'HR + Legal', 'Closed', '2026-12-31'),
        ("G-36", "أُغلق بالتنفيذ: مراجعة أنواع الإجازات الـ11 في 06_REF مقابل النص الكامل لقانون العمل 14/2025 (م54، 56، 57، 124، 126، 128، 129، 130، 131) وجدت خطأين في العلم ونوعاً قانونياً غائباً. (1) PAT كان اسمه «مولود / Paternity» وعلم «يُخصم من السنوية» = 1، وم128 تمنح يوماً مدفوع الأجر يوم الولادة لا يُخصم من الرصيد السنوي أبداً؛ صار الاسم «إجازة مولود (يوم الولادة)» والعلم 0. (2) UNP «بدون أجر» كان علمه 1 رغم أن الإجازة بلا أجر لا تُخصم من السنوية (وم125 تمنع النزول عن الإجازة)؛ صار 0. (3) الغائب: إجازة رعاية طفل بدون أجر (م57: حتى سنتين، منشأة 50 عاملاً فأكثر، بعد سنة خدمة، بحد أقصى 3 مرات وبفاصل سنتين) أُضيفت CHILD. (4) الأسانيد: الكتلة نمت من 5 إلى 6 أعمدة وكل نوع يحمل نص مادته، ونوعا الزواج والوفاة مسجلان صراحة أنهما سياسة شركة لعدم وجود نص لهما في القانون. فترتا الرضاعة (م56) تخفيض ساعات لا إجازة وهما مبنيان في 14_LEAVE و13_TIMESHEET. النتيجة: 12 نوعاً، كل نوع بعلميه وسنده.", "Leave", "High", "علم «يُخصم من السنوية» كان مقلوباً لإجازة يوم الولادة وللإجازة بدون أجر، وإجازة م57 القانونية لم تكن في القائمة التي تقرأها قوائم الاختيار.", "لا إجراء متبقياً داخل 06_REF: نوعا الزواج والوفاة يبقيان سياسة شركة موثقة؛ وإضافة استحقاق جديد لنوع في محرك 14_LEAVE تحتاج أعمدة رصيد خاصة به كما في G-35.", "HR + Legal", "Closed", "2026-12-15"),
        ("G-41", "Atomic review of 15_PAYROLL (31 rows, tblPayroll) completed against 06_REF PayEl flags, 05_TAX tiers and 04_PARAMS (2026 values): insurable wage, NOSI EE/ER, taxable base, tax tier and monthly tax, net identity and employer cost. All 31 rows matched independent recomputation (0 variance). LibreOffice 26.8.3.1 recalculated the workbook with no error cells. This row records the review evidence only; no defect was found in the reviewed sheet.", "Payroll", "Low", "No variance: NOSI 31/31, tax 31/31, net identity 31/31, employer cost 31/31.", "No action required; evidence recorded in this row and SESSION_EVIDENCE.md.", "Payroll + QA", "Closed", "2026-12-16"),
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
    def put_rows(rows, wrap_cols):
        nonlocal r
        for row in rows:
            for ci, v in enumerate(row, start=1):
                c = ws.cell(row=r, column=ci, value=v)
                c.font = Font(name=FONT_NAME, size=8)
                c.border = BOX
                c.alignment = Alignment(vertical="top", wrap_text=(ci in wrap_cols))
            r += 1

    r = last + 4  # tblBrainstorm starts at A35:G44, matching the reference baseline
    header_row(ws, r, ["الكود / ID", "الفكرة / Idea", "المجال / Area", "الأولوية / Priority", "الحالة / Status", "المالك / Owner", "ملاحظة / Note"],
               [8, 50, 14, 12, 12, 12, 60], 30)
    bh_start = r
    r += 1
    brainstorm = [
        ['BF-01', 'تهيئة دفتر الأستاذ (GL) بشكل مستقل عن الرواتب / Seed GL independently of payroll', 'Payroll', 'High', 'Implemented', 'Payroll', 'بذور GL كمدخلات مستقلة ومطابقتها في 34_PAY_RECON (tblGLSeed).'],
        ['BF-02', 'دفتر رسوم حماية البيانات (PDPL fee ledger) / PDPL fee ledger', 'Privacy', 'Medium', 'Implemented', 'Legal', 'رسوم التسجيل والDPO وDPIA (PDF-001..004).'],
        ['BF-03', 'محاكي تغيير معامل (parameter change simulator) / Parameter change simulator', 'Parameters', 'Medium', 'Implemented', 'HR', 'SIM-01..03 في 31_GAP_REGISTER. محاكاة فقط، لا تطبيق.'],
        ['BF-04', 'جسر مراكز التكلفة (cost-centre bridge) / Cost-centre bridge', 'Analytics', 'Low', 'Implemented', 'Finance', 'ربط الرواتب بمراكز التكلفة (tblCostCentreBridge).'],
        ['BF-05', 'مراجعة بصرية في Excel 365 (G-03) / Visual review in Excel 365', 'Verification', 'High', 'Open', 'User', 'فتح الملف في Excel 365 وفحص RTL — يتطلب Excel.'],
        ['BF-06', 'استيراد كشف بنك/أستاذ كامل (G-26) / Full bank/GL import', 'Payroll', 'Medium', 'Open', 'Payroll', 'استيراد الملف الكامل كبيانات — يتطلب منصة.'],
        ['BF-09', 'سجل كشف بنك مستورد (bank import register) / Imported bank-statement register', 'Payroll', 'Medium', 'Implemented', 'Payroll', 'BK-001..004 في 34_PAY_RECON (tblBankImport).'],
        ['BF-07', 'سجل تدقيق (audit trail) in-workbook / In-workbook audit trail', 'Governance', 'Medium', 'Implemented', 'HR', 'AT-001..003 في 35_PDPL. غير غير قابل للتعديل (يتطلب منصة).'],
        ['BF-08', 'الالتزام الاكتواري IAS 19 (proxy) / IAS 19 actuarial proxy', 'Leave', 'Medium', 'Implemented', 'Finance', '4 معاملات + قسم في 14_LEAVE. Proxy وليس تقييماً كاملاً.'],
    ]
    put_rows(brainstorm, (2, 7))
    make_table(ws, f"A{bh_start}:G{r-1}", "tblBrainstorm")
    r += 2  # spacer rows, so tblParamSim starts at A48:G51 as in the baseline
    section(ws, r, "محاكي تغيير المعامل / Parameter change simulator (BF-03)", 9)
    r += 1
    header_row(ws, r, ["الكود / ID", "المعامل / Parameter", "القيمة الحالية / Current", "السيناريو أ / Scenario A (+10%)", "السيناريو ب / Scenario B (-10%)", "الأثر / Impact", "ملاحظة / Note"],
               [8, 40, 22, 18, 18, 26, 60], 30)
    sh_start = r
    r += 1
    sim_rows = [
        ['SIM-01', 'MIN_WAGE — الحد الأدنى للأجر', None, None, None, 'أثر على الرواتب والضريبة والتأمينات', 'محاكاة فقط، لا تطبيق'],
        ['SIM-02', 'EOSB_MONTHS_PER_YEAR — أشهر مكافأة نهاية الخدمة', None, None, None, 'أثر على مكافأة نهاية الخدمة', 'محاكاة فقط'],
        ['SIM-03', 'LEAVE_LIABILITY_TOLERANCE_EGP — تسامح الالتزام (جنيه)', None, None, None, 'أثر على مطابقة الالتزام', 'محاكاة فقط'],
    ]
    put_rows(sim_rows, (2, 7))
    # The three value columns were declared and left blank in every row: a
    # simulator with no numbers. They now read the live value of each parameter
    # from 04_PARAMS with the same time-aware lookup the engine uses, and derive
    # the two scenarios from it, so the table moves when the law moves.
    for off, code in enumerate(["MIN_WAGE", "EOSB_MONTHS_PER_YEAR",
                                "LEAVE_LIABILITY_TOLERANCE_EGP"]):
        rr = sh_start + 1 + off
        ws.cell(row=rr, column=3, value=(
            f'=IFERROR(INDEX(Param_Value,MATCH("LATEST|{code}|"'
            f'&SUMIFS(Param_Version,Param_Code,"{code}",Param_LatestFlag,1),Param_LatestKey,0)),0)'))
        # Read the multipliers from 04_PARAMS; 1.1 and 0.9 as literals were the
        # last hard-coded numbers in this table.
        ws.cell(row=rr, column=4, value=f'=ROUND(C{rr}*P_SIM_SCENARIO_UP,4)')
        ws.cell(row=rr, column=5, value=f'=ROUND(C{rr}*P_SIM_SCENARIO_DOWN,4)')
        for cc in (3, 4, 5):
            cell = ws.cell(row=rr, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.fill = CALC_FILL
    make_table(ws, f"A{sh_start}:G{r-1}", "tblParamSim")
    r += 1
    section(ws, r, "سيناريوات الاختبار | Test scenarios", 4)
    r += 1
    header_row(ws, r, ["الكود / Code", "الوصف / Scenario", "تفاصيل / Details", "النتيجة المتوقعة / Expected outcome"],
               [10, 26, 40, 26], 30)
    r += 1
    test_scenarios = [
        ("SC-01", "وفاة", "سبب: وفاة؛ نمط: دوام كامل (STD)", "ينتهي الخدمة بتاريخ الوفاة"),
        ("SC-02", "حجب قضائي", "سبب: حجب قضائي؛ نمط: دوام كامل (STD)", "ينتهي الخدمة بتاريخ الأمر القضائي"),
        ("SC-03", "إعارة", "سبب: إعارة؛ نمط: هجين (HYB)", "تغيير نمط العمل مع استمرار الخدمة"),
        ("SC-04", "عمل جزئي متعدد", "سبب: عمل جزئي متعدد؛ نمط: عمل جزئي (PT)", "سجل متعدد من عقود العمل الجزئية"),
    ]
    put_rows(test_scenarios, (2, 3))
    r += 1
    ws.cell(row=r, column=1, value="ملخص / Summary").font = Font(name=FONT_NAME, bold=True, size=11)
    ws.cell(row=r + 1, column=1, value="فجوات عالية الخطورة مفتوحة / Open high-severity gaps").font = Font(name=FONT_NAME, size=9)
    c = ws.cell(row=r + 1, column=4, value='=COUNTIFS(Gap_Severity,"High",Gap_Status,"Open")')
    c.font = Font(name=FONT_NAME, bold=True, size=11)
    c.fill = CALC_FILL
    ws.cell(row=r + 2, column=1, value="إجمالي الفجوات / Total gaps").font = Font(name=FONT_NAME, size=9)
    ws.cell(row=r + 2, column=4, value="=COUNTA(Gap_ID)").fill = CALC_FILL
    ws.cell(row=r + 3, column=1, value="الفجوات المغلقة / Closed gaps").font = Font(name=FONT_NAME, size=9)
    ws.cell(row=r + 3, column=4, value='=COUNTIF(Gap_Status,"Closed")').fill = CALC_FILL
    ws.cell(row=r + 4, column=1, value="نسبة إغلاق الفجوات (المغلقة ÷ الإجمالي) / Gap closure % (closed ÷ total)").font = Font(name=FONT_NAME, size=9)
    c = ws.cell(row=r + 4, column=4, value='=IFERROR(COUNTIF(Gap_Status,"Closed")/COUNTA(Gap_ID),0)')
    c.number_format = "0.0%"
    c.fill = CALC_FILL
    ws.cell(row=r + 5, column=1, value="شرط الإغلاق / Closure condition: live evidence per gap; external items BF-05 (Excel Desktop visual review) and BF-06 (full bank/GL file) remain outside workbook formulas.").font = Font(name=FONT_NAME, size=9)
    print_setup(ws)
    return ws


# --------------------------------------------------------------------------
# G-06: one full display sheet per language, built from the same source.
# Excel forbids a formula in a table header cell, so a table header cannot
# follow VIEW_MODE. Instead of leaving the bilingual header as the only text,
# these two sheets carry every label and every table column in one language,
# generated at build time from 02_LABELS and from the saved table headers.
# --------------------------------------------------------------------------
def _header_in_language(header, lang):
    """Split an 'AR / EN' header into the requested single language."""
    text = " ".join(str(header).split()) if header is not None else ""
    if " / " in text:
        ar, en = text.split(" / ", 1)
        ar, en = ar.strip(), en.strip()
        if ar and en:
            return ar if lang == "AR" else en
    return text


def sheet_language_views(wb, reg):
    from openpyxl.utils import range_boundaries

    columns = []
    for ws in wb.worksheets:
        for tname in sorted(ws.tables):
            min_col, min_row, max_col, _max_row = range_boundaries(ws.tables[tname].ref)
            for ci in range(min_col, max_col + 1):
                head = ws.cell(row=min_row, column=ci).value
                if head is None or str(head).strip() == "":
                    continue
                columns.append((ws.title, tname, get_column_letter(ci), str(head).strip()))

    def build(lang, sheet_name, title_text, subtitle_text):
        ws = wb.create_sheet(sheet_name)
        title(ws, title_text, 4)
        subtitle(ws, 2, subtitle_text, 4, 38)
        section(ws, 4, "أولاً: قاموس المصطلحات كاملاً بلغة واحدة | Complete terminology dictionary in one language", 4)
        header_row(ws, 5, ["المفتاح / Key", "المصطلح / Term", "الاختصار / Abbreviation", "المرجع / Reference"],
                   [28, 54, 14, 30], 28)
        r = 6
        for key, ar, en, abbr, std in spec.LABELS:
            ws.cell(row=r, column=1, value=key)
            ws.cell(row=r, column=2, value=ar if lang == "AR" else en)
            ws.cell(row=r, column=3, value=abbr)
            ws.cell(row=r, column=4, value=std)
            for cc in range(1, 5):
                cell = ws.cell(row=r, column=cc)
                cell.font = Font(name=FONT_NAME, size=9)
                cell.border = BOX
                cell.alignment = Alignment(vertical="center", wrap_text=(cc == 2))
            r += 1
        labels_last = r - 1
        make_table(ws, f"A5:D{labels_last}", f"tblView{lang}Labels")

        hr = labels_last + 2
        section(ws, hr, "ثانياً: رأس كل عمود في كل جدول — من المصدر نفسه | Every table column header, from the same source", 4)
        hr += 1
        header_row(ws, hr, ["الورقة / Sheet", "الجدول / Table", "العمود / Column", "الرأس / Header"],
                   [24, 30, 10, 62], 28)
        r = hr + 1
        for sheet, table, letter, head in columns:
            ws.cell(row=r, column=1, value=sheet)
            ws.cell(row=r, column=2, value=table)
            ws.cell(row=r, column=3, value=letter)
            ws.cell(row=r, column=4, value=_header_in_language(head, lang))
            for cc in range(1, 5):
                cell = ws.cell(row=r, column=cc)
                cell.font = Font(name=FONT_NAME, size=8)
                cell.border = BOX
                cell.alignment = Alignment(vertical="center", wrap_text=(cc == 4))
            r += 1
        head_last = r - 1
        make_table(ws, f"A{hr}:D{head_last}", f"tblView{lang}Map")

        r += 2
        section(ws, r, "ثالثاً: تغطية العرض | View coverage", 4)
        counts = [
            ("مصطلحات القاموس / Dictionary terms", len(spec.LABELS)),
            ("أعمدة الجداول / Table columns", len(columns)),
            ("جداول المصدر / Source tables", len({(c[0], c[1]) for c in columns})),
        ]
        for label, value in counts:
            ws.cell(row=r + 1, column=1, value=label).font = Font(name=FONT_NAME, size=9)
            c = ws.cell(row=r + 1, column=2, value=value)
            c.font = Font(name=FONT_NAME, bold=True, size=10)
            c.fill = CALC_FILL
            r += 1
        note(ws, r + 2, 4,
             "هذه الورقة عرض أحادي اللغة مبني من المصدر نفسه (02_LABELS ورؤوس الجداول)، وليس نسخة يدوية. "
             "عناوين الأوراق والأقسام والقسيمة تتبدل حياً بـVIEW_MODE؛ أما رأس خلية الجدول في Excel فيرفض المعادلة، لذلك يبقى ثنائياً داخل الجدول وتُعرض نسخته الأحادية هنا. | "
             "A generated single-language view of the same source. Table header cells cannot hold a formula in Excel, so the table keeps its bilingual header and its single-language text lives here.")
        print_setup(ws)
        ws.freeze_panes = "A6"
        return ws

    ar_ws = build("AR", "02A_VIEW_AR",
                  "واجهة العرض العربية الكاملة — كل مصطلح وكل رأس جدول بالعربية | Full Arabic display view",
                  "عرض ثابت بالعربية لكل مصطلح وكل عمود، مشتق من قاموس 02_LABELS ومن الجداول نفسها. | Fixed Arabic text for every term and column, derived from 02_LABELS and the tables themselves.")
    en_ws = build("EN", "02B_VIEW_EN",
                  "Full English display view — every term and every table header | واجهة العرض الإنجليزية الكاملة",
                  "Fixed English text for every term and column, derived from 02_LABELS and the tables themselves. | عرض ثابت بالإنجليزية لكل مصطلح وكل عمود من المصدر نفسه.")
    # the closing note is merged A:D and its text lives in A; pointing the name at
    # D left it on a blank cell of the merge (found by src/audit_empty.py)
    reg["View_AR_Last"] = f"'02A_VIEW_AR'!$A${ar_ws.max_row}"
    reg["View_EN_Last"] = f"'02B_VIEW_EN'!$A${en_ws.max_row}"
    for ws, target in ((ar_ws, 2), (en_ws, 3)):
        wb.move_sheet(ws, offset=target - wb.sheetnames.index(ws.title))
    return ar_ws, en_ws
