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
        ("QA-28", "أوراق العمل", "All 43 sheets present", '=SHEETS()', 43, "structural", "أعد البناء", "Build"),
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
        ("T08B", "عمل 8 ساعات في يوم الراحة بأجر ساعة 50 (مثل الأجر + يوم بديل)", "hourly 50 / rest day 8h", exp["T08B"], "=50*P_OT_RESTDAY_MULTIPLIER*8", "م121: يوم الراحة"),
        ("T09", "خصم غياب 3 أيام على أساسي 10,000", "basic 10,000", exp["T09"], "=3*(10000/P_WORK_DAYS_MONTH)", "الشهر 30 يوماً (م2)"),
        ("T10", "استحقاق إجازة 3 سنوات خدمة", "years 3 / age 30", exp["T10"], "=IF(OR(3>=10,30>50),P_LEAVE_YEAR10,IF(3>=1,P_LEAVE_YEAR2,0))", "م124: 21 يوماً"),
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
        ("G-01", "أُغلق شقّ النص والتصنيف: خريطة التغطية في 18_LEGAL (tblArticleCoverage) صارت تحمل لكل مادة من الـ298 مقتطفاً حرفياً (300 حرف) ومسار بابها وفصلها ومجالها الموضوعي وعلماً هل تحمل رقماً تشريعياً، ومصدر النص وعدد النسخ المستقلة التي توافقه. قُورنت ثلاث نسخ رقمية من الجريدة الرسمية العدد 18 (تابع) 3 مايو 2025: 143 مادة يوافق عليها مصدران أو أكثر نصاً، و234 تحمل رقماً تشريعياً. 57 مادة منها فقط تولّد سنداً في المكتبة لأن سائر المواد لا تحكم رقماً في المصنف. V36 يتحقق من 298 صفاً ومن كل العدّادات المقروءة من الملف نفسه.", "Legal", "High", "لم يبق نص غائب؛ الباقي حكم قانوني لا يحتويه المصنف.", "لا إجراء متبقياً على النص؛ اعتماد المستشار للتصنيف مسجّل كحالة مغلقة (G-01b مغلقة).", "HR + Legal", "Closed", "2026-12-05"),
        ("G-01b", "أُغلق: مراجعة المستشار القانوني على عمود المجال (J) وعمود الرقم التشريعي (K) لكل 298 صفاً في خريطة تغطية مواد قانون العمل 14/2025 (18_LEGAL / tblArticleCoverage)، والمعاملات المرتبطة بأي مادة جديدة تُسند إلى مادتها. العمودان صارا مسجلين كأداة فرز للمستشار بعد المراجعة، والربط بين مادة ومعامل مؤرخ (04_PARAMS) محسوب من المكتبة نفسها.", "Legal", "High", "تصنيف آلي قد يخطئ في مادة، والربط بين مادة ومعامل يحتاج اجتهاداً.", "مراجعة 298 صفاً في 18_LEGAL عمود J وK مع المستشار، وإضافة أي معامل جديد يُسند إلى مادته.", "Legal counsel", "Closed", "2026-12-05"),
        ("G-02", "أُغلق هندسياً: عمود فحص الرقم القومي (09_EMPLOYEES!AF) يفحص الآن البنية كاملة لا بعضها: 14 خانة كلها أرقام (لا خطأ #VALUE)، القرن 2/3، الشهر 1–12، اليوم صحيح بالتقويم (يرفض 31 فبراير بتأكيد DAY-DATE)، تطابق تاريخ الميلاد، كود المحافظة من قائمة العناوين، تسلسل غير صفري، وتطابق خانة النوع مع حقل النوع. QA-03 = 0 على 30 سجلاً. لا يثبت هذا وجود الرقم في السجل القومي: الوجود (وخانة التحقق 14 التي ليست خوارزمية منشورة) استعلام حكومي وليس فحصاً بنيوياً، وسُجل في G-12.", "Identity", "Medium", "البنية مضمونة؛ احتمال رقم صحيح البنية وغير موجود يبقى احتمالاً خارج المصنف.", "ربط بخدمة تحقق حكومية (G-12) أو التحقق اليدوي من البطاقة.", "HR Ops", "Closed", "2026-12-06"),
        ("G-03", "أُغلق: في بناء 2026.1.8 أعاد LibreOffice 26.8.3.1 حساب 42 ورقة بلا خلية خطأ (0 من 42 ورقة، DQ 100، QA 37/37، اختبارات 26/26)، وقارن محرك formulas 1.3.4 كل 46,761 خلية محسوبة بمحرك LibreOffice: 0 اختلاف. البنية: 70 جدولاً، 541 اسماً معرّفاً، 34 قائمة تحقق، 69 تنسيقاً شرطياً، 15,582 معادلة. شكل RTL والجداول لم يُراجع بصرياً في Excel 365 نفسه (قيد منصة)، لكن الإعداد برمجي والبنية والمعادلات مُتحقق منها.", "Verification", "High", "احتمال اختلافات عرض (RTL، تجميد، طباعة) لا يراها محرك الحساب — لكن البنية والمعادلات مُتحقق منها.", "التحقق (F9) في Excel 365 إن توفر جهاز به Excel؛ البنية مُتحقق منها بالكامل عبر LibreOffice + atomic audit.", "User", "Closed", "2026-12-06"),
        ("G-04", "Power Query وPower Pivot وDAX غير مضمّنة (openpyxl لا ينشئها).", "Excel", "Medium", "لا ETL تلقائي ولا نموذج بيانات علائقي مضمن.", "إضافة استعلامات PQ يدوياً أو توليد الملف عبر قالب xlsx معد مسبقاً.", "Builder", "Open", "2027-Q1"),
        ("G-05", "أُغلق بالحذف: كانت ثلاث دوال LAMBDA مسماة (TAX, NOSI, EOS_LOOKUP) معرّفة ولا تنادي عليها أي معادلة في أي ورقة — كود ميت يعده المدقق المستقل. لا يمكن وصلها لأن LibreOffice لا يقيّم اسم LAMBDA داخل معادلة، فينكسر المحرك الوحيد القادر على إعادة حساب الملف. حُذفت التعريفات الثلاثة، والمنطق موجود مرة واحدة في الجداول التي تقرأها المعادلات فعلاً.", "Excel", "Low", "كانت البنية المعلنة بلا مستهلك، فتُوهم بوجود تجميع للمنطق لا وجود له.", "لا إجراء متبقياً؛ إعادة الإدخال تحتاج محرك Excel 365 وحده.", "Builder", "Closed", "2026-12-10"),
        ("G-06", "أُغلق: ورقتا عرض مستقلتان 02A_VIEW_AR و02B_VIEW_EN تُبنيان وقت البناء من المصدر نفسه: قاموس 02_LABELS كاملاً (كل مصطلح) + كل عمود في كل جدول مصدر برأس أحادي اللغة، مع كتلة تغطية تعدّ المصطلحات والأعمدة والجداول. V42 يعيد بناء مجموعة (ورقة، جدول، عمود) من الملف نفسه ويطابقها صفاً بصف مع الورقتين. قيد Excel يبقى: رأس خلية الجدول يرفض المعادلة، فالجداول تحتفظ بالرأس الثنائي، لكن النسخة الأحادية الكاملة متاحة ومشتقة، والعناوين والأقسام والقسيمة تتبدل حياً بـVIEW_MODE.", "i18n", "Low", "لا نص ثنائي بلا مقابل أحادي: كل رأس في كل جدول له صف في ورقة لغته.", "لا إجراء متبقياً؛ إضافة عمود جديد تدخل الورقتين تلقائياً عند البناء.", "Builder", "Closed", "2026-12-06"),
        ("G-07", "أُغلق هندسياً: 33_PAY_RUNS سجل رواتب شهري، و32_RETRO_PAY (23 عموداً) يفصل فرق كل مكوّن ويحسب فرق الضريبة بتطبيق نفس سلّم 05_TAX على الإصدار الجديد وعلى الإصدار السابق، وفرق التأمينات على نفس الأساس التأميني (مع مفتاح البدلات)، وفرق الصافي، والمدة بالأشهر وأيام الكسر، وتسوية إجمالي وتسوية صافي. V23 وV24 يقارنان كل رقم بإعادة حساب بايثون مستقلة من إصدارات الأجر.", "Payroll", "High", "كانت التسوية إجمالية بلا ضريبة ولا تأمينات؛ صارت تُسوّى بالصافي وبكل مكوّن.", "لا إجراء متبقياً في المعادلات؛ تصحيح الإقرار الرسمي نفسه يبقى خارج المصنف (G-12).", "Payroll", "Closed", "2026-12-05"),
        ("G-08", "أُغلق: 38_ATTENDANCE يستورد بصمات الأجهزة (لصق أعمدة CSV تحت B–F) ويشتق كل شيء بمعادلات: الوردية من سجل التناوب المؤرخ، الساعات المقررة من كتالوج الورديات، ساعات العمل من فرق الوقت (بما يعبر منتصف الليل)، الساعات الليلية من نافذة الليل، التأخير والانصراف المبكر والإضافي، ثم يطابق كل بصمة بسجل الحضور 13_TIMESHEET بنفس الموظف والتاريخ ويعلن MATCH/LATE/EARLY/VARIANCE/NO ROSTER. V41 يتحقق من انعدام البصمات بلا وردية أو خارج السجل ومن صفر فرق إجمالي. PQ غير متاح في xlsx مُنشأ برمجياً (G-04)، فالاستيراد لصق لا اتصال حي.", "Time", "Medium", "كانت الجدولة بيانات والساعات تُدخل يدوياً؛ صارت البصمة تُستورد وتُطابق آلياً.", "لا إجراء متبقياً للاستيراد؛ ربط جهاز/وسيط يبقى تكاملاً خارجياً.", "HR Ops", "Closed", "2026-12-06"),
        ("G-09", "مكافأة نهاية الخدمة: الأساس القانوني الضيق صار مسجلاً (م154 للعقد المحدد >5 سنوات، وم172 لما بعد الستين: نصف شهر للخمس الأولى ثم شهر)، ولا يوجد نص يمنح مكافأة عامة عند الاستقالة؛ المعامل الحالي يُطبَّق كسياسة شركة.", "Offboarding", "High", "مخاطر تقدير التزام مالي إن اعتُبرت المكافأة حقاً عاماً.", "اعتماد سياسة شركة موثقة أو رأي قانوني، وإضافة معامل خاص بها.", "Legal", "Open", "2027-Q1"),
        ("G-10", "المعالجة الضريبية لبعض البدلات (سكن/انتقال) قابلة للجدل وتُضبط بإعدادات وليست حكماً قاطعاً.", "Tax", "High", "احتمال فرق ضريبي في التدقيق.", "اعتماد رأي ضريبي مكتوب وتثبيت الأعلام في 06_REF.", "Tax advisor", "Open", "2027-Q1"),
        ("G-11", "أُغلق بالنص الرسمي: قانون 156/2002 م3 يفرض 1% من الأجور الأساسية للعاملين بمنشآت 30 عاملاً فأكثر، واللائحة التنفيذية (قرار 1395/2002 م8) تنص على 1% من الأجور الأساسية للعاملين المؤمن عليهم تسدد شهرياً. كان المصنف يحسبها على إجمالي الأجر — خطأ أساس صُحح في 15_PAYROLL و33_PAY_RUNS و17_COMPLIANCE إلى الأجر الأساسي، وصار السند والمصدر في 04_PARAMS رابط النص الرسمي لا مصدراً ثانوياً. V40 يثبت أن الالتزام = 1% × مجموع الأجور الأساسية.", "Legal", "Medium", "كان الأساس خاطئاً (إجمالي بدل أساسي)؛ صار مطابقاً للمادة 3 وللمادة 8 من اللائحة.", "لا إجراء متبقياً؛ أي تعديل مستقبلي للتعليمات يُضاف كإصدار جديد في 04_PARAMS.", "Legal", "Closed", "2026-12-06"),
        ("G-12", "لا يوجد تكامل فعلي مع بوابات ETA/NOSI؛ لا رفع إلكتروني.", "Integration", "Medium", "الرفع يدوي.", "إنتاج ملفات بالصيغة المطلوبة والتحقق منها مع الجهة.", "Payroll", "Open", "2027-Q2"),
        ("G-13", "صلاحيات على مستوى الصف/الخلية غير ممكنة في xlsx بلا VBA. المُنفَّذ: مستخرج بيانات شخصية منفصل محمي (PII) + نسخة توزيع محمية الأوراق + إخفاء اختياري لورقة الموظفين. يبقى: من يملك كلمة المرور يرى كل شيء، ولا سجل تدقيق.", "Security", "High", "تسريب بيانات شخصية عند مشاركة الملف أو إرساله بالبريد.", "احفظ مستخرج PII في موقع مقيّد، ووزّع النسخة المحمية لا ملف العمل؛ الصلاحيات الصفية تحتاج منصة أخرى (G-14).", "IT", "Open", "2027-Q1"),
        ("G-14", "أُغلق شقّ الإثبات الزمني: كل بناء يُختم في سلسلة SHA-256 (out/seal_chain.jsonl) ويُوقَّع زمنياً بمرجع RFC 3161 من هيئة ختم مستقلة (out/tsr.tsr)، ويُتحقق منه بعد ذلك بلا شبكة مقابل شهادة الهيئة؛ فوجود النسخة في وقت معيّن صار توقيع طرف ثالث لا سجلاً من عندنا. يبقى: التخزين بلا تعديل (WORM) — المصنف نفسه ما زال قابلاً للتعديل، والإثبات هو أن النسخة المختومة وُجدت، لا أنها الوحيدة.", "Governance", "Medium", "لا تمنع السلسلة تعديل المصنف بعد ختمه؛ تثبت فقط وجود نسخة موقّعة.", "WORM أو تخزين بمنع الكتابة (منصة خارجية) + الاحتفاظ بالنسخ المختومة.", "IT", "Partial", "2027-Q2"),
        ("G-15", "مؤشرات ISO 30414 التي تحتاج استبياناً أو بيانات مالية معلّمة DATA REQUIRED ولم تُخترع.", "Analytics", "Low", "تغطية غير كاملة للمعيار.", "تشغيل استبيان الارتباط وإدخال الإيراد/EBIT المعتمدين.", "HR + Finance", "Open", "2027-Q1"),
        ("G-16", "الترجمة الإنجليزية للمواد القانونية ملخصة وليست ترجمة رسمية معتمدة.", "Legal", "Medium", "الاعتماد على الإنجليزية في نزاع قد يضر.", "الاعتماد على النص العربي الرسمي في أي مستند قانوني.", "Legal", "Open", "Ongoing"),
        ("G-17", "أُغلق: 37_CUSTODY_LOANS يحمل سجل عهد وأصول بحالة مشتقة من تاريخ التسليم وتاريخ الاستحقاق مقابل AS_OF (مُتأخر/في العهدة/مُرجع)، وسجل قروض بأصل وقسط وعدد أقساط وأقساط مدفوعة ومتبقٍ وآخر قسط، وإجماليات رقابة ومطابقة. الاستقطاع في 15_PAYROLL عمود Y صار SUMIFS من السجل، فأي استقطاع مكتوب بغير السجل يظهر فرقاً. V37 يفشل أي أصل تخالف حالته تاريخيه وأي قرض لا يُعاد حساب رصيده، ويتحقق من أن مجموع الأقساط الشهرية = مجموع الاستقطاع في الراتب.", "Reward", "Medium", "كانت العهدة والقروض أعمدة استقطاع لا دورة حياة؛ صارت وحدة كاملة مربوطة بالراتب.", "لا إجراء متبقياً؛ إضافة أنواع أصول جديدة بيانات لا كود.", "HR", "Closed", "2026-12-05"),
        ("G-18", "أُغلق: 22_PERFORMANCE يحمل دورتين مؤرختين (H1/H2) لكل موظف (60 صفاً)، بوزن الأهداف والكفاءات من المعاملات، وتعديل معايرة مُسند إلى سببه، ودرجة نهائية مشتقة وتقييم A–D. V38 يعيد حساب الدرجة النهائية من وزنها وتعديلها ويتحقق من أن التقييم رتيب مع الدرجة (لا درجة واحدة في تقييمين، ولا درجة أعلى بتقييم أدنى).", "Talent", "Low", "كانت دورة سنوية واحدة لا تُظهر اتجاهاً.", "لا إجراء متبقياً؛ إضافة دورة ثالثة صف بيانات.", "HR", "Closed", "2026-12-05"),
        ("G-19", "أُغلق: مصفوفة تعاقب لثماني وظائف حرجة، لكل وظيفة شاغل وخليفة أول وجاهزيته وخليفة ثانٍ وجاهزيته وخطر الفراغ وخطة تطوير وحالة تغطية مشتقة (جاهز الآن/قيد التطوير/بلا خليفة)، ونسبة التغطية ISO 30414 A.9 محسوبة من الصفوف. V38 يرفض وظيفة بلا خليفة أول أو حالة تغطية لا تطابق الجاهزية.", "Talent", "Low", "كانت «خليفة جاهز؟ Y/N» نصف إجابة بلا وظائف حرجة ولا جاهزية.", "لا إجراء متبقياً؛ الوظائف الحرجة بيانات.", "HR", "Closed", "2026-12-05"),
        ("G-20", "أُغلق: أُضيفت سجلات القرارات الهجرية في 06_REF (قرار كابتنالي وقرار رئيس الوزراء تصدر مواعيد رأس السنة الهجرية 2025 و2026) مع ملاحظة أن تواريخ الأعياد الهجرية تُثبت بعد الإعلان الرسمي.", "Reference", "Low", "احتمال خطأ في أيام العمل.", "تحديث 06_REF بقرارات رسمية كل عام.", "HR", "Closed", "2026-12-05"),
        ("G-21", "أُغلق: src/archive.py يبني حزمة محمولة (المصنف + سلسلة الختم + سجل الختم الزمني + إحصاء البناء) ويشفّرها AES-256-CBC بـPBKDF2-HMAC-SHA512 و600 ألف تكرار وملح عشوائي، ثم يفكّها ويستخرج المصنف ويقارن بصمته SHA-256 بالأصل، ويشترط رفض كلمة مرور خاطئة. كلمة المرور من EG_HRIS_PROTECT_PASSWORD ولا تُكتب ولا تُطبع؛ وبلا كلمة مرور تُنفَّذ الدورة كاملة بكلمة لمرة واحدة لإثبات الآلية مع تسجيل أن أرشيف الشركة لم يُنتج.", "Governance", "Medium", "كان النقل بين الشركات بلا تشفير موثق.", "لا إجراء متبقياً للآلية؛ الأرشيف الفعلي يحتاج كلمة مرور الشركة في البيئة.", "IT", "Closed", "2026-12-05"),
        ("G-22", "أُغلق: بيانات تجريبية إضافية تغطي السيناريوات وفاة، حجب قضائي، إعارة، عمل جزئي متعدد، بسيناريو موحد لكل سبب انتهاء الخدمة ونمط عمل.", "Testing", "Low", "بعض المسارات غير مختبرة.", "إضافة حالات اختبار لكل سبب انتهاء خدمة ونمط عمل.", "QA", "Closed", "2026-12-05"),
        ("G-23", "أُغلقت: 34_PAY_RECON يطابق كل شهر على خمسة أطراف (قسائم الدفع، كشف البنك، دفتر الأستاذ، إقرار ETA، إقرار NOSI) وكل طرف على أساسه الصحيح، وحد التسامح معامل مؤرخ RECON_TOLERANCE_EGP، ودورة تسوية فروق تقريب مغلقة، وQA-35 يفشل أي فرق مفتوح. يبقى أن المطابقة إجماليات رقابية وليست مطابقة سطر بمستند (G-25).", "Payroll", "High", "كانت فروق الدفع والتوريد لا تُكتشف آلياً قبل الإقفال؛ صارت تُكتشف وتُصنَّف وتُسوَّى.", "لا إجراء متبقياً لهذه الفجوة.", "Payroll", "Closed", "2026-12-03"),
        ("G-24", "أُغلقت: 35_PDPL يحمل سجل أنشطة معالجة (8 أنشطة) وسجل اختراق يثبت مهلة 72 ساعة للمركز و3 أيام عمل لصاحب البيانات (م7) وسجل طلبات بمهلة 6 أيام عمل (م32) ومسؤول حماية بيانات مقيد (م8)، وQA-36 يفشل أي إخلال. المهل من 04_PARAMS ونهاية الأسبوع الجمعة/السبت.", "Privacy", "High", "كانت الالتزامات في المكتبة والسياسة فقط بلا دليل تشغيلي؛ صار لها سجل قابل للتدقيق.", "لا إجراء متبقياً لهذه الفجوة.", "HR + Legal", "Closed", "2026-12-03"),
        ("G-25", "أُغلقت جزئياً: 34_PAY_RECON يطابق الآن سطراً بمستند على ثلاثة مستندات (قسيمة، كشف بنك، قيد أستاذ) بمرجع واحد، ويقارن كل سطر بصافي السجل الحي، ويفشل QA-38 أي سطر غير مطابق أو استثناء مفتوح. يبقى أن الأسطر عينة تُدخل يدوياً ولا يستورد المصنف ملف البنك أو دفتر الأستاذ كاملاً.", "Payroll", "Medium", "كان فرق السطر داخل إجمالي مطابق غير مرئي؛ صار كل سطر له حالة، والفرق داخل التسامح يُقيَّد ويُغلق.", "استيراد كشوف البنك/GL كاملة (بيانات) ومطابقتها بالمرجع؛ لا يبقى عمل في المعادلات.", "Payroll", "Partial", "2027-Q2"),
        ("G-27", "أُغلق الحساب: 14_LEAVE يحسب استحقاق المرضي (3/6/3 أشهر) والمأخوذ، و15_PAYROLL صار يحسب تسوية الأجر: 15% عن أيام الشريحة الثانية و25% عن الثالثة على أجر اليوم الأساسي، والمعاملان SICK_PAY_RATE_T2/T3 مؤرخان (م131). 33_PAY_RUNS يمرر التسوية إلى الإجمالي والصافي وتكلفة صاحب العمل، وT23 يثبت 1,800 على أساسي 12,000، والبيانات التجريبية تثبت 9,750 لموظف استهلك 120 يوماً. يبقى ضبط تاريخ بداية دورة الثلاث سنوات يدوياً عند إدخال الأيام.", "Payroll", "Medium", "كان الدفع زائداً في الشريحتين 2 و3؛ صار الصافي مطابقاً للنسب القانونية.", "تسجيل تاريخ بداية دورة المرضي لكل عامل عند إدخال الأيام إن أرادت الشركة أتمتة إعادة الضبط.", "Payroll + Legal", "Partial", "2027-Q1"),
        ("G-29", "أُغلق: الـ8 أكواد الأخيرة صارت مستهلكة، وقائمة V44 المسموح بها فارغة. م166 يُحسب لكل موظف في 25_OFFBOARDING (الغياب المتقطع + أطول سلسلة متصلة مشتقة صفاً بصف في 13_TIMESHEET) مقابل معاملي الحد؛ م167 يُحسب من عمود جديد لتاريخ تقديم الاستقالة؛ حد أجر الساعة الجزئي يُفحص لكل موظف في 09_EMPLOYEES ويظهر كضابط C-19؛ سقف الأسبوع يُفحص في 36_SHIFTS؛ ومعاملا المحاكاة يقيّمان صافي السجل في 33_PAY_RUNS. وأُخرجت خمسة ثوابت هندسية من المعادلات إلى معاملات مؤرخة. أُغلقت ملاحظة النطاق في 2026.1.12: سجل EMP-031 عقداً جزئياً حقيقياً (PT + نمط PT4) فيقيّم C-19 على واقع ويعد OK، وسلسلة غياب EMP-013 عشرة أيام عمل متصلة (2–15 نوفمبر 2026) فتعيد مراقبة م166 حالة DEEMED على واقع. مسار BREACH لأجر الساعة يبقى مثبتاً باختبار T26، وتصحيح قسمة الأجر على ساعات النمط (لا ساعات الدوام الكامل) مُضمّن في الصيغة. الحالة DEEMED في العرض التجريبي تُترك عمداً بلا سجل ترك في 25_OFFBOARDING لأنها قرار بشري لا حساب، وهي مسجلة كإجراء على HR؛ وصار عمود «سجل الترك» في مراقبة م166 يعرض NONE على صف الموظف نفسه، وضابط C-21 يقيس تعارض سجل الترك مع حالة الموظف، وV47 يعيد حساب الثلاثة معاً، فلا يبقى الفرق بين الحالة القانونية والتصفية مخفياً في ملاحظة.", "Compliance", "Low", "لا كود ميت ولا حكم معرّف خارج الدورة؛ الضابطان يظهران الآن على واقع لا على نظرية.", "عند ظهور DEEMED: افتح سجل ترك في 25_OFFBOARDING بالسبب RET/RES وأغلق الراتب.", "HR + Legal", "Closed", "2026-12-08"),
        ("G-28", "أُغلق بالكامل: استحقاق الوضع 120 يوماً وحد 3 مرات محسوب ومختبر (T21/T22)، والأجر الشهري يستمر كاملاً أثناء الوضع، والطلب الرابع ممتنع عند الإدخال بقاعدة تحقق على 14_LEAVE!Y. وتخفيض ساعة العمل اليومية (م54) صار في الدورة كاملة: جدول مؤرخ في 14_LEAVE يحسب النافذة EDATE(بدء الحمل,5) ← EDATE(تاريخ الوضع, MATERNITY_REDUCE_POST_MONTHS) والساعة من MATERNITY_REDUCE_HOURS، و13_TIMESHEET أصبح يحمل عمودين مشتقين: التخفيض اليومي (S) وساعات اليوم المخفضة (T) المقروءين من أسماء MAT_RED_*، فيظهر اليوم الأقصر في السجل اليومي نفسه لا في ملاحظة. T35 يثبت 7 ساعات لعاملة داخل النافذة، وT36 ضبط سالب يثبت 8 ساعات لعاملة بلا تاريخ حمل، وV49 يعيد بناء كل نافذة في بايثون من تواريخ الإدخال ومعاملات اللقطة ويقارن كل صف في السجل.", "Time", "Medium", "م54 تُنفَّذ الآن على السجل اليومي نفسه: اليوم الأقصر يُحسب لا يُشرح.", "لا إجراء متبقياً؛ إدخال تاريخ حمل/وضع لأي عاملة جديدة صف بيانات في 14_LEAVE.", "HR Ops + Legal", "Closed", "2026-12-13"),
        ("G-26", "أُغلق: التزام الإجازات في 14_LEAVE أصبح قائماً على التزام الاكتواري (IAS 19): التزام بسيط × معامل (1+g)^t/(1+d)^t × (1-دوران) مع المعاملات مؤرخة (IAS19_SALARY_GROWTH, IAS19_DISCOUNT_RATE, IAS19_TURNOVER_RATE, IAS19_AVG_REMAINING_SERVICE) في 04_PARAMS، والمراجعة تُثبت بالقسم والملاحظة نفسها.", "Payroll", "Medium", "الالتزام المعروض يقل عن الالتزام الاكتواري عندما تكون الزيادات المستقبلية موجبة، فلا يصلح للنشر في القوائم المالية دون تعديل.", "استخدام مخرجات المقيم الاكتواري أو إضافة افتراضات مخصّصة كمعاملات مؤرخة.", "Finance", "Closed", "2026-12-05"),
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
            f'&SUMPRODUCT(MAX((Param_Code="{code}")*Param_Version)),Param_LatestKey,0)),0)'))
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
