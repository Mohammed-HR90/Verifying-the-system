"""People & relationship layer: company, org, master data, SCD2 history, time, leave."""
from datetime import date, timedelta
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from xlsxkit import *  # noqa
import spec
import spec2

FONT_NAME = "Calibri"

# The general-ledger accrual balance for leave, keyed from the ledger for the demo
# period. It is an external figure: if a ledger formula or a days-taken input moves,
# the variance to this balance opens and QA-37 fails, which is the point of it.
LEAVE_GL_ACCRUAL = 413540.70


def sheet_company(wb, reg):
    ws = wb.create_sheet("07_COMPANY")
    title(ws, "الملف القانوني للشركة والسياسات المؤرخة — شركة واحدة في المرة | Company legal profile & versioned policies (one company at a time)", 8)
    subtitle(ws, 2, "هذه الطبقة تُفرّغ وتُملأ لكل شركة جديدة؛ لا تُلمس الطبقة المرجعية (00–06). | Wipe and reload this layer for each new company; never touch the reference layer (00–06).", 8)

    section(ws, 4, "أولاً: البيانات القانونية والتشغيلية | Legal & operating profile", 8)
    header_row(ws, 5, ["الحقل / Field", "القيمة / Value", "المصدر / Evidence", "إلزامي / Mandatory", "ملاحظة / Note"], [34, 46, 30, 12, 50], 26)
    profile = [
        ("اسم الشركة (عربي)", "شركة النيل المتقدمة للصناعات والحلول الهندسية ش.م.م", "السجل التجاري", "Yes", "استبدلها باسم شركتك"),
        ("Company name (English)", "Nile Advanced Industries & Engineering Solutions LLC", "Commercial Register", "Yes", ""),
        ("الشكل القانوني / Legal form", "شركة ذات مسئولية محدودة", "السجل التجاري", "Yes", "يحدد النظام القانوني والعمالي"),
        ("رقم السجل التجاري / CR number", "123456", "السجل التجاري", "Yes", ""),
        ("الرقم الضريبي / Tax ID", "123-456-789", "مصلحة الضرائب", "Yes", "يُستخدم في نموذج ETA"),
        ("رقم صاحب العمل التأميني / NOSI employer no.", "1234567", "الهيئة القومية للتأمين الاجتماعي", "Yes", "ملف التأمينات"),
        ("رقم ملف ضريبة المرتبات", "PAY-2026-001", "مصلحة الضرائب", "Yes", ""),
        ("النشاط / Activity", "تصنيع وتوريد حلول هندسية — خدمات موارد بشرية خارجية", "السجل التجاري", "Yes", "وصف حر لنشاط الشركة"),
        ("كود النشاط / Activity code", "IND-ENG", "كتالوج الأنشطة — 06_REF", "Yes", "اختر من القائمة؛ أضف صفاً لأي نشاط آخر في الكتالوج"),
        ("فئة النشاط القانونية / Activity legal category", "=IFERROR(INDEX(Act_Category,MATCH($B${code_row},Act_Code,0)),\"\")", "06_REF كتالوج الأنشطة", "Calc", "تقود انطباق القوانين في 18_LEGAL"),
        ("درجة خطورة النشاط / Activity hazard class", "=IFERROR(INDEX(Act_Hazard,MATCH($B${code_row},Act_Code,0)),\"\")", "06_REF كتالوج الأنشطة", "Calc", "1–4؛ تقديرية لمخصصات السلامة"),
        ("أعمال خطرة / Hazardous activity (1/0)", "=IFERROR(INDEX(Act_Hazardous,MATCH($B${code_row},Act_Code,0)),0)", "06_REF كتالوج الأنشطة", "Calc", "1 = نشاط تدخل أعماله في قرار الأعمال الخطرة"),
        ("القطاع / Sector", "الصناعة والخدمات الهندسية", "—", "Yes", ""),
        ("تصنيف المنشأة / Establishment size class", "متوسطة (30–199 عاملاً)", "قانون العمل 14/2025", "Yes", "يحدد النصاب القانوني"),
        ("منطقة حرة / استثمارية؟", "لا", "قانون الاستثمار 72/2017", "Yes", "نعم/لا؛ تحدد سقف الأجانب 10% أو 20%"),
        ("علم المنطقة الحرة / Free-zone flag (1/0)", "=IF($B${free_row}=\"نعم\",1,0)", "مشتق", "Calc", "يقرأه محرك الانطباق في 18_LEGAL"),
        ("ترخيص صناعي / Industrial licence (Law 15/2017)", "=IFERROR(INDEX(Act_Licence,MATCH($B${code_row},Act_Code,0)),0)", "06_REF كتالوج الأنشطة", "Calc", "1 = يخضع لنظام المنشآت الصناعية 15/2017"),
        ("سقف الأجانب المطبق / Applicable expat quota", "=IF($B${free_row}=\"نعم\",P_EXPAT_QUOTA_FREEZONE,P_EXPAT_QUOTA_STANDARD)", "قانون العمل 14/2025 + قانون الاستثمار 72/2017", "Calc", "10% أو 20%؛ يقرأه الضابط C-08"),
        ("مجموعة التأمين / NOSI group", "المجموعة الأولى — القطاع الخاص", "قانون 148/2019", "Yes", "11% عامل / 18.75% صاحب عمل"),
        ("أيام العمل / Work week", "الأحد — الخميس", "لائحة تنظيم العمل", "Yes", "الجمعة والسبت راحة"),
        # Payroll cycle is an effective-dated company policy (tblPayCycle at the
        # foot of this sheet). One reference date selects the month; the version
        # in force at that date supplies the start and end days by formula.
        ("مرجع شهر دورة الرواتب / Payroll cycle reference date", spec.PAY_CYCLE_ANCHOR, "سياسة الشركة — دورة الرواتب", "Yes", "أي تاريخ داخل شهر الدورة؛ تُحسم منه نسخة الدورة السارية"),
        ("بداية دورة الرواتب — يوم الشهر / Payroll cycle start day", "=IFERROR(INDEX(PayCycle_Start,MATCH(1,INDEX((PayCycle_From<=PAY_CYCLE_ANCHOR)*(PayCycle_To>=PAY_CYCLE_ANCHOR),0),0)),1)", "tblPayCycle — النسخة السارية", "Calc", "1–31؛ إن زاد على يوم النهاية بدأت الدورة في الشهر السابق"),
        ("نهاية دورة الرواتب — يوم الشهر / Payroll cycle end day", "=IFERROR(INDEX(PayCycle_End,MATCH(1,INDEX((PayCycle_From<=PAY_CYCLE_ANCHOR)*(PayCycle_To>=PAY_CYCLE_ANCHOR),0),0)),DAY(EOMONTH(PAY_CYCLE_ANCHOR,0)))", "tblPayCycle — النسخة السارية", "Calc", "1–31؛ 31 تعني آخر يوم في الشهر"),
        # A daily-hours figure and two fiscal dates are numbers/dates, not text:
        # text here would make every downstream comparison silently wrong.
        ("ساعات العمل اليومية / Daily hours", 8, "قانون العمل م117", "Yes", "اقرأها من 04_PARAMS"),
        ("بداية السنة المالية / Fiscal year start", date(2026, 1, 1), "النظام المحاسبي", "Yes", ""),
        ("نهاية السنة المالية / Fiscal year end", date(2026, 12, 31), "النظام المحاسبي", "Yes", ""),
        ("المدير المسئول / Authorised signatory", "أحمد مصطفى عبد الرحمن — مدير العمليات", "تفويض مجلس الإدارة", "Yes", ""),
        ("مسئول الموارد البشرية / HR owner", "منى كامل السيد — مدير الموارد البشرية", "الهيكل التنظيمي", "Yes", ""),
        ("البنك / Payroll bank", "البنك الأهلي المصري", "اتفاقية الرواتب", "Yes", ""),
        ("رقم الحساب / IBAN", "EG380019000500000000263180002", "البنك", "Yes", "ملف التحويل البنكي"),
        ("لائحة تنظيم العمل / Work regulations", "معتمدة — 2025-11-01", "قانون العمل م137", "Yes", "إلزامية عند 10 عمال فأكثر"),
        ("اللجنة النقابية / Union committee", "غير قائمة", "قانون 213/2017", "No", "عند بلوغ النصاب"),
        ("دار الحضانة / Nursery", "لا ينطبق (أقل من 100 عاملة)", "قانون العمل م60", "No", ""),
        ("سياسة العمل عن بُعد / Remote work policy", "معتمدة — إصدار 2", "سياسة الشركة", "No", ""),
        ("سياسة مكافحة التحرش / Anti-harassment policy", "معتمدة — 2025-09-01", "قانون 141/2021", "Yes", "إلزامية"),
        ("سياسة الخصوصية / Data privacy policy", "معتمدة — 2026-01-01", "قانون 151/2020", "Yes", "حماية بيانات العاملين"),
    ]
    # Row numbers of the two referenced inputs are derived from the profile
    # itself, so reordering the profile cannot point a formula at the wrong row.
    code_row = 6 + [p[0] for p in profile].index("كود النشاط / Activity code")
    free_row = 6 + [p[0] for p in profile].index("منطقة حرة / استثمارية؟")
    r = 6
    field_row = {}
    for a, b, c, d, e in profile:
        field_row[a] = r
        ws.cell(row=r, column=1, value=a).font = Font(name=FONT_NAME, size=9, bold=True)
        if isinstance(b, str) and b.startswith("="):
            b = b.replace("{code_row}", str(code_row)).replace("{free_row}", str(free_row))
        v = ws.cell(row=r, column=2, value=b)
        v.fill = CALC_FILL if (isinstance(b, str) and b.startswith("=")) else INPUT_FILL
        v.font = Font(name=FONT_NAME, size=9)
        if isinstance(b, date):
            v.number_format = "yyyy-mm-dd"
        elif isinstance(b, (int, float)):
            v.number_format = "#,##0"
        ws.cell(row=r, column=3, value=c).font = Font(name=FONT_NAME, size=8, italic=True)
        ws.cell(row=r, column=4, value=d).font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=5, value=e).font = Font(name=FONT_NAME, size=8, italic=True, color="595959")
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).border = BOX
            ws.cell(row=r, column=cc).alignment = Alignment(vertical="center", wrap_text=(cc == 5))
        r += 1

    # The two statutory control records are addressed by name, not by a typed
    # row number: compliance reads them, so a reordered profile cannot make the
    # control read the wrong field.
    reg["Company_UnionRecord"] = f"'07_COMPANY'!$B${field_row['اللجنة النقابية / Union committee']}"
    reg["Company_NurseryRecord"] = f"'07_COMPANY'!$B${field_row['دار الحضانة / Nursery']}"
    reg.update({
        "PAY_CYCLE_START_DAY": f"'07_COMPANY'!$B${field_row['بداية دورة الرواتب — يوم الشهر / Payroll cycle start day']}",
        "PAY_CYCLE_END_DAY": f"'07_COMPANY'!$B${field_row['نهاية دورة الرواتب — يوم الشهر / Payroll cycle end day']}",
        "PAY_CYCLE_ANCHOR": f"'07_COMPANY'!$B${field_row['مرجع شهر دورة الرواتب / Payroll cycle reference date']}",
        "Company_ActivityCode": f"'07_COMPANY'!$B${field_row['كود النشاط / Activity code']}",
        "Company_ActivityCategory": f"'07_COMPANY'!$B${field_row['فئة النشاط القانونية / Activity legal category']}",
        "Company_ActivityHazard": f"'07_COMPANY'!$B${field_row['درجة خطورة النشاط / Activity hazard class']}",
        "Company_IndustrialLicence": f"'07_COMPANY'!$B${field_row['ترخيص صناعي / Industrial licence (Law 15/2017)']}",
        "Company_HazardousFlag": f"'07_COMPANY'!$B${field_row['أعمال خطرة / Hazardous activity (1/0)']}",
        "Company_FreeZoneInput": f"'07_COMPANY'!$B${field_row['منطقة حرة / استثمارية؟']}",
        "Company_FreeZoneFlag": f"'07_COMPANY'!$B${field_row['علم المنطقة الحرة / Free-zone flag (1/0)']}",
        "Company_ExpatQuota": f"'07_COMPANY'!$B${field_row['سقف الأجانب المطبق / Applicable expat quota']}",
    })
    dv_list(ws, f"B{field_row['كود النشاط / Activity code']}", "=Act_Code", "Activity code",
            "Pick an activity from 06_REF; add a row there for any other activity.")

    r += 1
    section(ws, r, "ثانياً: الفروع ومواقع العمل | Branches & work sites", 8)
    r += 1
    header_row(ws, r, ["كود الفرع / Branch", "العربية", "English", "المحافظة / Governorate", "الموقع / Site", "نشط؟ / Active"], [14, 34, 36, 16, 24, 10], 24)
    r += 1
    first = r
    for b in spec2.BRANCHES:
        for ci, val in enumerate(b, start=1):
            c = ws.cell(row=r, column=ci, value=val)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
        ws.cell(row=r, column=6, value="Y")
        r += 1
    make_table(ws, f"A{first-1}:F{r-1}", "tblBranches")
    reg["Branch_Code"] = f"'07_COMPANY'!$A${first}:$A${r-1}"
    reg["Branch_AR"] = f"'07_COMPANY'!$B${first}:$B${r-1}"

    # policies SCD2
    r += 1
    section(ws, r, "ثالثاً: سياسات الشركة المؤرخة (طبقة فوق القانون) | Company policies (the layer above statute, SCD2)", 8)
    r += 1
    header_row(ws, r, ["كود السياسة / Policy", "العربية", "English", "الإصدار / Version", "ساري من / From", "ساري إلى / To",
                       "المالك / Owner", "الاعتماد / Approved by", "الحالة / Status"], [14, 34, 38, 8, 12, 12, 18, 22, 12], 24)
    r += 1
    first = r
    for p in spec2.POLICIES:
        for ci, val in enumerate(p, start=1):
            c = ws.cell(row=r, column=ci, value=val)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            if ci in (5, 6):
                c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=9, value=f'=IF(AND(E{r}<=AS_OF,F{r}>=AS_OF),"ACTIVE / ساري","SUPERSEDED / ملغى")')
        r += 1
    make_table(ws, f"A{first-1}:I{r-1}", "tblPolicies")
    reg["Policy_Code"] = f"'07_COMPANY'!$A${first}:$A${r-1}"
    reg["Policy_Active"] = f"'07_COMPANY'!$I${first}:$I${r-1}"
    note(ws, r + 1, 8, "السياسة لا يجوز أن تقل عن الحد القانوني؛ عند التعارض يُطبَّق الأفضل للعامل (قانون العمل 14/2025 م6). أي سياسة أقل من القانون تُعدّ باطلة.")

    # ---- company policy parameters: the layer that feeds the formulas ----
    # A policy list that no calculation reads is decoration. Each row here
    # binds a company policy to one dated statutory parameter and a company
    # value. The dated state is computed live: a value accepted only when the
    # policy is active at AS_OF and the value is not below the statutory one
    # in the direction stated (MAX = more is better for the worker, MIN = less
    # is better). 01_CONTROL reads the accepted value in place of the statute.
    r += 3
    section(ws, r, "رابعاً: قيم سياسات الشركة — الطبقة التي تُغذّي الحسابات | "
                   "Company policy values — the layer that feeds the calculations", 12)
    r += 1
    header_row(ws, r, ["كود السياسة / Policy", "كود المعامل / Parameter", "القيمة / Value",
                       "اتجاه الأفضل للعامل / Direction", "ساري من / From", "ساري إلى / To",
                       "الإصدار / Version", "الاعتماد / Approved by", "ملاحظة / Note",
                       "الحالة في التاريخ المرجعي / State at AS_OF",
                       "القيمة السارية / Effective value",
                       "مقابل القانون / Versus statute"],
               [12, 24, 10, 10, 12, 12, 8, 12, 38, 38, 13, 32], 44)
    r += 1
    first = r
    for pol, code, val, direction, dfrom, dto, ver, approver, pnote in spec2.POLICY_PARAMS:
        vals = [pol, code, val, direction, dfrom, dto, ver, approver, pnote]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci == 9))
            if ci == 3:
                c.fill = INPUT_FILL
                c.number_format = "General"
            if ci in (5, 6):
                c.number_format = "yyyy-mm-dd"
        stat = f'IFERROR(INDEX(Param_Value,MATCH($B{r}&"|1",Param_Key,0)),0)'
        ws.cell(row=r, column=10, value=(
            f'=IF(COUNTIFS(Policy_Code,$A{r},Policy_Active,"ACTIVE*")=0,"POLICY INACTIVE / السياسة غير سارية",'
            f'IF(OR($E{r}>AS_OF,$F{r}<AS_OF),"INACTIVE — OUT OF WINDOW / خارج نطاق التاريخ",'
            f'IF(IF($D{r}="MAX",$C{r}>={stat},$C{r}<={stat}),"ACCEPTED / مقبولة",'
            f'"REJECTED — BELOW STATUTORY / مرفوضة — أقل من القانون")))'))
        ws.cell(row=r, column=11, value=f'=IF(LEFT($J{r},8)="ACCEPTED",$C{r},{stat})')
        ws.cell(row=r, column=12, value=(
            f'=IF(IF($D{r}="MAX",$C{r}>={stat},$C{r}<={stat}),'
            f'"FAVOURABLE OR EQUAL / أفضل أو مساوٍ","BELOW STATUTORY / أقل من القانون")'))
        for ci in (10, 11, 12):
            c = ws.cell(row=r, column=ci)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.fill = CALC_FILL
            c.alignment = Alignment(vertical="center", wrap_text=(ci > 10))
        r += 1
    make_table(ws, f"A{first-1}:L{r-1}", "tblPolicyParams")
    reg["PolicyParam_Policy"] = f"'07_COMPANY'!$A${first}:$A${r-1}"
    reg["PolicyParam_Code"] = f"'07_COMPANY'!$B${first}:$B${r-1}"
    reg["PolicyParam_Value"] = f"'07_COMPANY'!$C${first}:$C${r-1}"
    reg["PolicyParam_Dir"] = f"'07_COMPANY'!$D${first}:$D${r-1}"
    reg["PolicyParam_From"] = f"'07_COMPANY'!$E${first}:$E${r-1}"
    reg["PolicyParam_To"] = f"'07_COMPANY'!$F${first}:$F${r-1}"
    reg["PolicyParam_Effective"] = f"'07_COMPANY'!$K${first}:$K${r-1}"
    reg["PolicyParam_State"] = f"'07_COMPANY'!$J${first}:$J${r-1}"
    cf_formula(ws, f"J{first}:J{r-1}", f'LEFT(J{first},8)="ACCEPTED"', GREEN)
    cf_formula(ws, f"J{first}:J{r-1}", f'ISNUMBER(SEARCH("REJECTED",J{first}))', RED)
    cf_formula(ws, f"J{first}:J{r-1}", f'ISNUMBER(SEARCH("INACTIVE",J{first}))', AMBER)
    note(ws, r + 1, 10,
         "كل صف يربط سياسة شركة مؤرخة بمعامل قانوني مؤرخ بقيمة للشركة واتجاه الأفضل للعامل: MAX يعني الزيادة أفضل (إجازة، إشعار)، MIN يعني النقص أفضل (مدة الاختبار). "
         "القيمة تُقبل فقط إذا كانت السياسة السارية في التاريخ المرجعي وقيمتها لا تقل عن حد القانون في هذا الاتجاه؛ وإلا تُرفض ويبقى حد القانون. "
         "عمود «القيمة السارية» هو ما يقرأه 01_CONTROL مكان الرقم القانوني، ولذلك تنعكس السياسة فوراً في الإجازات والاختبار والإشعار والعقود. "
         "| Each row binds a dated company policy to a dated statutory parameter with a company value and a direction (MAX: more is better; MIN: less is better). "
         "A value is accepted only when its policy is active at the reference date and the value is not below the statutory floor in that direction; otherwise it is rejected and the law applies. "
         "The 'Effective value' column is what 01_CONTROL reads in place of the statutory number, so the policy reaches leave, probation, notice and contracts immediately.")

    # ---- effective-dated payroll cycle ----------------------------------
    # The cycle is a company policy with versions, not two fixed numbers: a
    # company can move from the calendar month to 26-to-25 on a known date and
    # the system resolves the version live at the reference date. Add a row for
    # any other cycle; old rows stay for history.
    r += 3
    section(ws, r, "دورة الرواتب كسياسة مؤرخة — نسخ متعددة والنسخة السارية تُحسم بتاريخ المرجع | "
                   "Payroll cycle as an effective-dated policy — versions, with the live version resolved at the reference date", 8)
    r += 1
    header_row(ws, r, ["كود النسخة / Cycle", "بداية يوم الشهر / Start day", "نهاية يوم الشهر / End day",
                       "ساري من / From", "ساري إلى / To", "الحالة في التاريخ المرجعي / State at reference date",
                       "ملاحظة / Note"], [12, 12, 12, 12, 12, 28, 48], 32)
    r += 1
    cyc_first = r
    cycles = [
        ("PC-001", 1, 30, date(2000, 1, 1), date(2026, 12, 31),
         "الشهر الميلادي الكامل — من 1 إلى آخر يوم في الشهر"),
        ("PC-002", 26, 25, date(2027, 1, 1), date(9999, 12, 31),
         "من 26 من الشهر السابق إلى 25 من الشهر الحالي"),
    ]
    for code, sd, ed, frm, to, note_txt in cycles:
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=sd)
        ws.cell(row=r, column=3, value=ed)
        ws.cell(row=r, column=4, value=frm).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=5, value=to).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=6, value=(f'=IF(D{r}>PAY_CYCLE_ANCHOR,"SCHEDULED / مجدول",'
                                        f'IF(E{r}<PAY_CYCLE_ANCHOR,"ENDED / منتهٍ","ACTIVE / ساري"))'))
        ws.cell(row=r, column=7, value=note_txt)
        for cc in range(1, 8):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc == 7),
                                       horizontal="center" if cc in (2, 3, 4, 5) else "left")
            if cc in (2, 3, 4, 5):
                cell.fill = INPUT_FILL
            if cc == 6:
                cell.fill = CALC_FILL
        r += 1
    cyc_last = r - 1
    make_table(ws, f"A{cyc_first-1}:G{cyc_last}", "tblPayCycle")
    for col, nm in (("A", "PayCycle_Code"), ("B", "PayCycle_Start"), ("C", "PayCycle_End"),
                    ("D", "PayCycle_From"), ("E", "PayCycle_To"), ("F", "PayCycle_State")):
        reg[nm] = f"'07_COMPANY'!${col}${cyc_first}:${col}${cyc_last}"
    cf_equal(ws, f"F{cyc_first}:F{cyc_last}", "ACTIVE / ساري", GREEN)
    cf_equal(ws, f"F{cyc_first}:F{cyc_last}", "SCHEDULED / مجدول", AMBER)
    cf_equal(ws, f"F{cyc_first}:F{cyc_last}", "ENDED / منتهٍ", GREY)
    dv_list(ws, f"B{cyc_first}:C{cyc_last}",
            '"1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,30,31"',
            "Cycle day", "Day of the month (1-31); 31 = last day of the month.")
    r += 1
    for label, f in (
        ("النسخ السارية في التاريخ المرجعي (يجب 1) / Active cycle versions at the reference date (must be 1)",
         f'=COUNTIF($F${cyc_first}:$F${cyc_last},"ACTIVE*")'),
        ("حكم الدورة / Cycle verdict",
         f'=IF(COUNTIF($F${cyc_first}:$F${cyc_last},"ACTIVE*")=1,"PASS / مطابق","FAIL / خلل")'),
    ):
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9, bold=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        c = ws.cell(row=r, column=6, value=f)
        c.font = Font(name=FONT_NAME, size=9, bold=True)
        c.fill = CALC_FILL
        c.alignment = Alignment(horizontal="center")
        for cc in range(1, 7):
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    note(ws, r + 1, 8,
         "دورة الرواتب سياسة شركة مؤرخة: كل نسخة لها يوم بداية ويوم نهاية وتاريخ سريان. التاريخ المرجعي في أعلى الشيت يختار "
         "النسخة السارية، ومنها تُشتق بداية الدورة ونهايتها في 01_CONTROL. مثال حي في البيانات: PC-001 (1 إلى 30) سارية حتى "
         "2026-12-31، وPC-002 (26 إلى 25) تبدأ 2027-01-01 — غيّر التاريخ المرجعي إلى 2027-01-15 فتصبح الدورة 2026-12-26 إلى 2027-01-25. "
         "أي دورة أخرى = صف جديد، والقديم يبقى للتاريخ. "
         "| The cycle is a dated company policy; the reference date selects the version and 01_CONTROL derives the period from it.")
    print_setup(ws)
    return ws


def sheet_org(wb, reg):
    ws = wb.create_sheet("08_ORG")
    title(ws, "الهيكل التنظيمي وتقييم الوظائف والدرجات — تخطيط القوى العاملة | Organisation, job evaluation and establishment control (ISO 30409)", 10)
    subtitle(ws, 2, "الوحدات والدرجات مُعرّفة مرة واحدة؛ عدد المشغول يُحتسب آلياً من التكليفات النشطة. | Units and grades defined once; filled headcount is calculated from active assignments.", 10)

    section(ws, 4, "أولاً: الوحدات التنظيمية ومراكز التكلفة | Organisational units & cost centres", 10)
    header_row(ws, 5, ["كود الوحدة / Unit", "العربية", "English", "الوحدة الأم / Parent", "مركز التكلفة / Cost centre",
                       "الموقع / Location", "الموازنة / Budgeted", "المشغول / Filled", "الشاغر / Vacancy", "نسبة الإشغال / Fill %"],
                [14, 34, 38, 14, 14, 22, 12, 12, 12, 12], 30)
    r = 6
    first_org = r
    for code, ar, en, parent, cc, loc in spec2.ORG_UNITS:
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        ws.cell(row=r, column=4, value=parent)
        ws.cell(row=r, column=5, value=cc)
        ws.cell(row=r, column=6, value=loc)
        ws.cell(row=r, column=7, value=2 if code in ("EXEC-01", "HR-01", "FIN-01", "OPS-01", "ENG-01") else 3)
        ws.cell(row=r, column=8, value=f'=COUNTIFS(Assignment_Org,A{r},Assignment_Active,1)')
        ws.cell(row=r, column=9, value=f'=MAX(0,G{r}-H{r})')
        ws.cell(row=r, column=10, value=f'=IFERROR(H{r}/G{r},0)')
        ws.cell(row=r, column=10).number_format = "0.0%"
        for cc_ in range(1, 11):
            cell = ws.cell(row=r, column=cc_)
            cell.font = Font(name=FONT_NAME, size=9)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc_ in (2, 3)))
        r += 1
    org_last = r - 1
    make_table(ws, f"A5:J{org_last}", "tblOrgUnits")
    reg["Org_Code"] = f"'08_ORG'!$A$6:$A${org_last}"
    reg["Org_AR"] = f"'08_ORG'!$B$6:$B${org_last}"
    reg["Org_EN"] = f"'08_ORG'!$C$6:$C${org_last}"
    reg["Org_CostCentre"] = f"'08_ORG'!$E$6:$E${org_last}"
    reg["Org_Budget"] = f"'08_ORG'!$G$6:$G${org_last}"
    reg["Org_Filled"] = f"'08_ORG'!$H$6:$H${org_last}"
    cf_formula(ws, f"I6:I{org_last}", f"I6>0", AMBER)
    cf_formula(ws, f"J6:J{org_last}", f"J6<1", RED)

    r = org_last + 2
    section(ws, r, "ثانياً: مصفوفة الدرجات وتقييم الوظائف (نقاط Hay/Mercer) | Grade matrix and job evaluation", 10)
    r += 1
    header_row(ws, r, ["الدرجة / Grade", "العربية", "English", "النقاط من / Points from", "النقاط إلى / Points to",
                       "الحد الأدنى للأجر / Salary min", "الحد الأعلى / Salary max", "نطاق الدرجة / Spread %",
                       "الموظفون / Employees", "متوسط الأجر / Average"],
                [10, 30, 34, 12, 12, 14, 14, 12, 12, 14], 30)
    r += 1
    first_grade = r
    for g in spec2.GRADES:
        code, ar, en, pfrom, pto, smin, smax = g
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        ws.cell(row=r, column=4, value=pfrom)
        ws.cell(row=r, column=5, value=pto)
        ws.cell(row=r, column=6, value=smin).number_format = "#,##0"
        ws.cell(row=r, column=7, value=smax).number_format = "#,##0"
        ws.cell(row=r, column=8, value=f'=IFERROR(G{r}/F{r}-1,0)').number_format = "0.0%"
        ws.cell(row=r, column=9, value=f'=COUNTIFS(Employee_Grade,A{r},Employee_Status,"Active")')
        ws.cell(row=r, column=10, value=f'=IFERROR(AVERAGEIFS(Pay_Total,Pay_Grade,A{r},Pay_Active,1),0)').number_format = "#,##0"
        for cc_ in range(1, 11):
            cell = ws.cell(row=r, column=cc_)
            cell.font = Font(name=FONT_NAME, size=9)
            cell.border = BOX
        r += 1
    grade_last = r - 1
    make_table(ws, f"A{first_grade-1}:J{grade_last}", "tblGrades")
    reg["Grade_Code"] = f"'08_ORG'!$A${first_grade}:$A${grade_last}"
    reg["Grade_AR"] = f"'08_ORG'!$B${first_grade}:$B${grade_last}"
    reg["Grade_Min"] = f"'08_ORG'!$F${first_grade}:$F${grade_last}"
    reg["Grade_Max"] = f"'08_ORG'!$G${first_grade}:$G${grade_last}"
    reg["Grade_Employees"] = f"'08_ORG'!$I${first_grade}:$I${grade_last}"

    r = grade_last + 2
    section(ws, r, "ثالثاً: الوظائف المعتمدة (الملاك الوظيفي) | Approved positions and establishment", 10)
    r += 1
    header_row(ws, r, ["كود الوظيفة / Position", "العربية", "English", "الوحدة / Unit", "الدرجة / Grade",
                       "عائلة وظيفية / Family", "الملاك / Approved", "المشغول / Filled", "الشاغر / Vacant", "حالة الملاك / Status"],
                [14, 30, 34, 12, 10, 12, 10, 10, 10, 22], 30)
    r += 1
    first_pos = r
    positions = [
        ("POS-001", "مدير العمليات", "Operations Director", "OPS-01", "G1", "OPS", 1),
        ("POS-002", "مدير الموارد البشرية", "HR Manager", "HR-01", "G2", "HR", 1),
        ("POS-003", "مدير مالي", "Finance Director", "FIN-01", "G1", "FIN", 1),
        ("POS-004", "مدير هندسة", "Engineering Manager", "ENG-01", "G2", "ENG", 1),
        ("POS-005", "مدير إنتاج", "Production Manager", "OPS-02", "G2", "OPS", 1),
        ("POS-006", "مدير الشئون الإدارية", "Administration Manager", "ADM-01", "G3", "ADM", 1),
        ("POS-007", "مدير مشتريات", "Procurement Manager", "FIN-02", "G3", "FIN", 1),
        ("POS-008", "محاسب أول", "Senior Accountant", "FIN-01", "G4", "FIN", 2),
        ("POS-009", "مهندس برمجيات", "Software Engineer", "IT-01", "G4", "IT", 3),
        ("POS-010", "مهندس صيانة", "Maintenance Engineer", "ENG-01", "G4", "ENG", 4),
        ("POS-011", "أخصائي موارد بشرية", "HR Specialist", "HR-01", "G4", "HR", 3),
        ("POS-012", "أخصائي مبيعات", "Sales Specialist", "SAL-01", "G5", "SAL", 3),
        ("POS-013", "فني", "Technician", "ENG-01", "G6", "ENG", 5),
        ("POS-014", "منسق إداري", "Administrative Coordinator", "ADM-01", "G6", "ADM", 2),
    ]
    for pcode, ar, en, unit, grade, fam, approved in positions:
        ws.cell(row=r, column=1, value=pcode)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        ws.cell(row=r, column=4, value=unit)
        ws.cell(row=r, column=5, value=grade)
        ws.cell(row=r, column=6, value=fam)
        ws.cell(row=r, column=7, value=approved)
        ws.cell(row=r, column=8, value=f'=IFERROR(INDEX(Org_Filled,MATCH(D{r},Org_Code,0)),0)')
        ws.cell(row=r, column=9, value=f'=MAX(0,G{r}-H{r})')
        ws.cell(row=r, column=10, value=f'=IF(I{r}=0,"STAFFED / مكتمل",IF(H{r}>G{r},"OVER / تجاوز الملاك","VACANT / شاغر"))')
        for cc_ in range(1, 11):
            cell = ws.cell(row=r, column=cc_)
            cell.font = Font(name=FONT_NAME, size=9)
            cell.border = BOX
        r += 1
    make_table(ws, f"A{first_pos-1}:J{r-1}", "tblPositions")
    cf_formula(ws, f"J{first_pos}:J{r-1}", f'J{first_pos}="VACANT / شاغر"', AMBER)
    cf_formula(ws, f"J{first_pos}:J{r-1}", f'J{first_pos}="OVER / تجاوز الملاك"', RED)
    note(ws, r + 1, 10, "ملاحظة هندسية: عمود «المشغول» في الوحدات يُحتسب من التكليفات النشطة (11_ASSIGNMENTS) وليس يدوياً؛ لذلك أي تعديل في التكليف يظهر فوراً في الملاك والشواغر. "
                        "الملاك الوظيفي هو أساس تخطيط القوى العاملة ومقارنة العرض بالطلب.")
    print_setup(ws)
    return ws


def sheet_employees(wb, reg):
    ws = wb.create_sheet("09_EMPLOYEES")
    title(ws, "السجل الرئيسي للأفراد — الهوية والرقم القومي والبيانات الأساسية | Person master: identity, 14-digit national ID, core attributes", 42)
    subtitle(ws, 2, "مصريون وأجانب في سجل واحد · الرقم القومي يُفحص آلياً (الطول، القرن، تاريخ الميلاد، المحافظة، تطابق النوع) · بيانات وهمية للاختبار. | Egyptians and expats in one register; NID validated structurally.", 42)

    headers = [
        "كود الموظف / Emp ID", "الاسم عربي / Name AR", "Name EN", "النوع / Sex", "تاريخ الميلاد / DOB",
        "الجنسية / Nationality", "الرقم القومي / NID (14)", "جواز السفر / Passport", "الحالة الاجتماعية / Marital",
        "إعاقة؟ / PWD (Y/N)", "عدد المُعالين / Dependents", "تاريخ التعيين / Hire date", "نوع العقد / Contract",
        "نهاية العقد / Contract end", "المسمى عربي / Job AR", "Job title EN", "العائلة الوظيفية / Family",
        "الدرجة / Grade", "الوحدة / Org unit", "الموقع / Location", "نمط العمل / Pattern",
        "الأساسي / Basic", "بدل السكن / Housing", "بدل الانتقال / Transport", "بدلات أخرى / Other",
        "أجر متغير / Variable", "المدير / Manager", "البريد / Email", "الهاتف / Phone", "الحالة / Status",
        "عمل خطر؟ / Hazard (Y/N)", "فحص الرقم القومي / NID check", "العمر / Age", "سنوات الخدمة / Service yrs",
        "نهاية الاختبار / Probation end", "مهلة الإخطار / Notice (days)", "أدنى أجر؟ / Min-wage check", "FTE",
        "ساعات أسبوعية / Weekly hours", "فحص أجر الساعة / Hourly check", "سجلات الترك / Separation records",
        "يوجد اختبار؟ / Probation agreed", "محل الإقامة / Residence (Art. 92)",
        "الدرجة عند الالتحاق / Join grade (Art. 92)",
        "صفوف التناوب الحية / Live roster rows",
    ]
    widths = [11, 26, 28, 7, 11, 8, 15, 13, 8, 8, 8, 11, 8, 11, 24, 26, 9, 8, 11, 20, 8,
              10, 10, 10, 10, 10, 11, 26, 14, 8, 8, 26, 7, 8, 11, 9, 18, 7, 11, 20, 14, 12, 30, 8, 12]
    header_row(ws, 4, headers, widths, 54)
    r = 5
    for e in spec2.EMPLOYEES:
        (eid, nar, nen, sex, dob, nat, gov, serial, mar, pwd, deps, hire, ctype, cend,
         jar, jen, fam, grade, org, loc, pat, basic, house, trans, other, var, mgr, email, phone, status, hazard) = e
        if nat == "EG":
            yymm = dob.strftime("%y%m%d")
            century = "2" if dob.year < 2000 else "3"
            gd = int(serial[3])
            if gd % 2 != (1 if sex == "M" else 0):
                gd = (gd + 1) % 10
            nid = f"{century}{yymm}{gov}{serial[:3]}{gd}{serial[0]}"
            passport = ""
        else:
            nid = ""
            passport = f"P{abs(hash(eid)) % 9000000 + 1000000}"
        vals = [eid, nar, nen, sex, dob, nat, nid, passport, mar, "Y" if pwd else "N", deps, hire,
                ctype, cend, jar, jen, fam, grade, org, loc, pat, basic, house, trans, other, var,
                mgr, email, phone, status, "Y" if hazard else "N"]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            if ci in (5, 12, 14):
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center")
            if ci in (22, 23, 24, 25, 26):
                c.number_format = "#,##0"
            if ci in (4, 6, 9, 10, 13, 17, 30, 31):
                c.alignment = Alignment(horizontal="center")
        # computed
        ws.cell(row=r, column=32, value=(
            f'=IF(F{r}<>"EG","N/A — non-Egyptian",'
            f'IF(LEN(G{r})<>P_NATIONAL_ID_LENGTH,"FAIL: length",'
            f'IF(ISERROR(--G{r}),"FAIL: not numeric",'
            f'IF(AND(VALUE(LEFT(G{r},1))<>2,VALUE(LEFT(G{r},1))<>3),"FAIL: century",'
            f'IF(OR(VALUE(MID(G{r},4,2))<1,VALUE(MID(G{r},4,2))>12),"FAIL: month",'
            f'IF(DAY(DATE(VALUE(MID(G{r},2,2))+IF(LEFT(G{r},1)="2",P_NID_CENTURY_1900,P_NID_CENTURY_2000),VALUE(MID(G{r},4,2)),VALUE(MID(G{r},6,2))))<>VALUE(MID(G{r},6,2)),"FAIL: invalid date",'
            f'IF(E{r}<>DATE(VALUE(MID(G{r},2,2))+IF(LEFT(G{r},1)="2",P_NID_CENTURY_1900,P_NID_CENTURY_2000),VALUE(MID(G{r},4,2)),VALUE(MID(G{r},6,2))),"FAIL: DOB mismatch",'
            f'IF(ISERROR(MATCH(MID(G{r},8,2),Gov_Code,0)),"FAIL: governorate",'
            f'IF(MID(G{r},11,4)="0000","FAIL: serial",'
            f'IF(MOD(VALUE(MID(G{r},P_NATIONAL_ID_LENGTH-1,1)),2)<>IF(D{r}="M",1,0),"FAIL: gender parity","PASS"))))))))))'))
        # Hire date after AS_OF (time travel to before hiring) must read 0, not
        # #VALUE!: DATEDIF(start,end) with start>end is an error in both engines.
        ws.cell(row=r, column=33, value=f'=IF(E{r}="",0,IF(E{r}>AS_OF,0,DATEDIF(E{r},AS_OF,"y")))')
        ws.cell(row=r, column=34, value=f'=IF(L{r}>AS_OF,0,DATEDIF(L{r},AS_OF,"y"))')
        # Probation is an OPTION, not a default (Arts. 90 + Decree 162/2026
        # Art. 21: "if any"). The end date exists only for the FIRST contract
        # AND only when the agreement flag says so; the old test (M="UNL")
        # hid probation from fixed-term staff and invented it for everyone
        # else. The flag is an input on this row, AP = Probation agreed.
        ws.cell(row=r, column=35, value=(
            f'=IF(OR(AP{r}<>1,EDATE(L{r},P_PROBATION_MAX_MONTHS)<=L{r}),"N/A",'
            f'EDATE(L{r},P_PROBATION_MAX_MONTHS))'))
        ws.cell(row=r, column=35).number_format = "yyyy-mm-dd"
        # Notice (Art. 156, indefinite only = 3 months x calendar days).
        # A fixed-term contract ends on expiry (Art. 154); the only statutory
        # 3-month notice in that family is the worker's right after 5 years,
        # so the column reads N/A instead of an invented 45 days.
        ws.cell(row=r, column=36, value=(
            f'=IF(M{r}="UNL",P_NOTICE_MONTHS*P_CALENDAR_DAYS_MONTH,"N/A")'))
        ws.cell(row=r, column=37, value=f'=IF(V{r}>=P_MIN_WAGE,"OK / مطابق","BREACH / أقل من الحد")')
        ws.cell(row=r, column=38, value=f'=IF(U{r}="PT4",0.5,1)')
        # Weekly scheduled hours are derived from the work pattern, never typed;
        # the statutory weekly ceiling is then read from P_WORK_HOURS_WEEK.
        ws.cell(row=r, column=39, value=(
            f'=IFERROR(INDEX(Pattern_Hours,MATCH(U{r},Pattern_Code,0))*'
            f'INDEX(Pattern_Days,MATCH(U{r},Pattern_Code,0)),0)'))
        # Part-time hourly floor (P_MIN_HOURLY_PARTTIME): applies only to a
        # part-time contract or the 4-hour pattern; full-timers are out of scope.
        # The divisor is the pattern's own daily hours: a 4-hour contract earns
        # its basic over half the hours, so dividing by a full-time day would
        # understate the hourly rate and raise a false breach. A part-time
        # contract whose pattern states no hours cannot be measured, and it is
        # flagged for review rather than passed.
        ws.cell(row=r, column=40, value=(
            f'=IF(OR(M{r}="PT",U{r}="PT4"),'
            f'IF(IFERROR(INDEX(Pattern_Hours,MATCH(U{r},Pattern_Code,0)),0)>0,'
            f'IF(V{r}/P_WORK_DAYS_MONTH/INDEX(Pattern_Hours,MATCH(U{r},Pattern_Code,0))<P_MIN_HOURLY_PARTTIME,'
            f'"BREACH / أقل من الحد","OK / مطابق"),'
            f'"REVIEW / ساعات غير محددة"),"N/A — full-time")'))
        # How many separation records name this employee. It is a scalar per row,
        # so the lifecycle control C-21 reads it with SUMPRODUCT and never needs
        # an array COUNTIF that the independent engine could reject.
        ws.cell(row=r, column=41, value=f'=COUNTIF(Separation_Emp,$A{r})')
        # Probation flag is EACH EMPLOYEE's own contract input (Art. 90 +
        # Decree 162/2026 Art. 21: probation exists only "if agreed").
        # Demo data: 1 only for early tenure whose end is still relevant
        # after AS_OF; everyone else 0 so the derived end reads N/A.
        ws.cell(row=r, column=42, value=(1 if hire.year >= 2026 else 0)).fill = INPUT_FILL
        for cc in range(32, 42):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.fill = CALC_FILL
            cell.alignment = Alignment(horizontal="center")
        # Art. 92 requires the worker's residence in the file. It had no field
        # at all, so the statutory data item could not be held anywhere.
        addr = ws.cell(row=r, column=43, value=f"{loc} — شارع 15، مبنى {3 + (r - 5)}")
        addr.font = Font(name=FONT_NAME, size=9)
        addr.border = BOX
        addr.fill = INPUT_FILL
        # Art. 92 requires the skill grade AT JOINING, not the current grade.
        # The current grade (col R) changes on promotion; this cell is seeded
        # once at hire and must never be updated afterwards (effective-dated).
        jg = ws.cell(row=r, column=44, value=grade)
        jg.font = Font(name=FONT_NAME, size=9)
        jg.border = BOX
        jg.fill = INPUT_FILL
        jg.alignment = Alignment(horizontal="center")
        # Helper column AS: how many roster rows cover AS_OF for this employee.
        # 36_SHIFTS counts everyone whose value is not 1 with COUNTIF, so the
        # check needs no array SUMPRODUCT over the roster names.
        live = ws.cell(row=r, column=45, value=(
            f'=COUNTIFS(Roster_Emp,$A{r},Roster_From,"<="&AS_OF,Roster_To,">="&AS_OF)'))
        live.font = Font(name=FONT_NAME, size=8)
        live.border = BOX
        live.fill = CALC_FILL
        live.alignment = Alignment(horizontal="center")
        r += 1
    last = r - 1
    make_table(ws, f"A4:AS{last}", "tblEmployees")
    dv_list(ws, f"D5:D{last}", '"M,F"', "Sex")
    dv_list(ws, f"F5:F{last}", "=Country_Code", "Nationality (ISO 3166-1)")
    dv_list(ws, f"I5:I{last}", "=Marital_Code", "Marital status")
    dv_list(ws, f"J5:J{last}", '"Y,N"', "Person with disability")
    dv_list(ws, f"M5:M{last}", "=Contract_Code", "Contract type")
    dv_list(ws, f"Q5:Q{last}", "=Family_Code", "Job family")
    dv_list(ws, f"R5:R{last}", "=Grade_Code", "Grade")
    dv_list(ws, f"AR5:AR{last}", "=Grade_Code", "Join grade (Art. 92)")
    dv_list(ws, f"S5:S{last}", "=Org_Code", "Org unit")
    dv_list(ws, f"U5:U{last}", "=Pattern_Code", "Work pattern")
    dv_list(ws, f"AD5:AD{last}", '"Active,On leave,Suspended,Terminated"', "Employment status")
    dv_list(ws, f"AE5:AE{last}", '"Y,N"', "Hazardous work")
    dv_list(ws, f"AP5:AP{last}", '"0,1"', "Probation agreed (1 = the contract contains a probation clause)")
    dv_whole(ws, f"V5:Z{last}", 0, 1000000, "Pay must be a positive monthly amount.")
    cf_formula(ws, f"AF5:AF{last}", f'AND(F5="EG",LEFT(AF5,4)<>"PASS")', RED)
    cf_equal(ws, f"AF5:AF{last}", "PASS", GREEN)
    cf_formula(ws, f"AK5:AK{last}", f'AK5="BREACH / أقل من الحد"', RED)
    cf_formula(ws, f"AN5:AN{last}", f'AN5="BREACH / أقل من الحد"', RED)
    cf_formula(ws, f"AD5:AD{last}", f'AD5<>"Active"', AMBER)
    reg.update({
        "Employee_ID": f"'09_EMPLOYEES'!$A$5:$A${last}",
        "Employee_NameAR": f"'09_EMPLOYEES'!$B$5:$B${last}",
        "Employee_NameEN": f"'09_EMPLOYEES'!$C$5:$C${last}",
        "Employee_Sex": f"'09_EMPLOYEES'!$D$5:$D${last}",
        "Employee_DOB": f"'09_EMPLOYEES'!$E$5:$E${last}",
        "Employee_Nationality": f"'09_EMPLOYEES'!$F$5:$F${last}",
        "Employee_Gender": f"'09_EMPLOYEES'!$D$5:$D${last}",
        "Employee_NID": f"'09_EMPLOYEES'!$G$5:$G${last}",
        "Employee_Marital": f"'09_EMPLOYEES'!$I$5:$I${last}",
        "Employee_PWD": f"'09_EMPLOYEES'!$J$5:$J${last}",
        "Employee_Dependents": f"'09_EMPLOYEES'!$K$5:$K${last}",
        "Employee_Hire": f"'09_EMPLOYEES'!$L$5:$L${last}",
        "Employee_ContractType": f"'09_EMPLOYEES'!$M$5:$M${last}",
        "Employee_JobAR": f"'09_EMPLOYEES'!$O$5:$O${last}",
        "Employee_JobEN": f"'09_EMPLOYEES'!$P$5:$P${last}",
        "Employee_Family": f"'09_EMPLOYEES'!$Q$5:$Q${last}",
        "Employee_Grade": f"'09_EMPLOYEES'!$R$5:$R${last}",
        "Employee_JoinGrade": f"'09_EMPLOYEES'!$AR$5:$AR${last}",
        "Employee_LiveRoster": f"'09_EMPLOYEES'!$AS$5:$AS${last}",
        "Employee_Org": f"'09_EMPLOYEES'!$S$5:$S${last}",
        "Employee_Location": f"'09_EMPLOYEES'!$T$5:$T${last}",
        "Employee_Pattern": f"'09_EMPLOYEES'!$U$5:$U${last}",
        "Employee_Status": f"'09_EMPLOYEES'!$AD$5:$AD${last}",
        "Employee_Hazard": f"'09_EMPLOYEES'!$AE$5:$AE${last}",
        "Employee_NIDCheck": f"'09_EMPLOYEES'!$AF$5:$AF${last}",
        "Employee_Age": f"'09_EMPLOYEES'!$AG$5:$AG${last}",
        "Employee_ServiceYears": f"'09_EMPLOYEES'!$AH$5:$AH${last}",
        "Employee_FTE": f"'09_EMPLOYEES'!$AL$5:$AL${last}",
        "Employee_WeeklyHours": f"'09_EMPLOYEES'!$AM$5:$AM${last}",
        "Employee_HourlyCheck": f"'09_EMPLOYEES'!$AN$5:$AN${last}",
        "Employee_SepCount": f"'09_EMPLOYEES'!$AO$5:$AO${last}",
        "Employee_BasicInput": f"'09_EMPLOYEES'!$V$5:$V${last}",
        "Employee_ProbationAgreed": f"'09_EMPLOYEES'!$AP$5:$AP${last}",
        "Employee_Address": f"'09_EMPLOYEES'!$AQ$5:$AQ${last}",
        "Employee_ProbationEnd": f"'09_EMPLOYEES'!$AI$5:$AI${last}",
        "Employee_NoticeDays": f"'09_EMPLOYEES'!$AJ$5:$AJ${last}",
    })
    note(ws, last + 2, 20, "الفحص البنيوي الكامل: 14 رقماً كلها أرقام · القرن (2=1900، 3=2000) · الشهر 1–12 · اليوم صحيح بالتقويم (لا يقبل 31 فبراير) · تطابق تاريخ الميلاد · كود المحافظة من قائمة العناوين الرسمية · تسلسل غير صفري · تطابق خانة النوع (فردي=ذكر). "
                           "لا يثبت هذا وجود الرقم في السجل القومي: الوجود (وخانة التحقق 14) يحتاج استعلاماً حكومياً وليس فحصاً بنيوياً؛ سُجل كتكامل حكومي في G-12.")
    print_setup(ws)
    ws.freeze_panes = "D5"
    return ws


def sheet_contracts(wb, reg):
    ws = wb.create_sheet("10_CONTRACTS")
    title(ws, "إصدارات العقود (SCD Type 2) — لا يُحذف تاريخ، بل يُغلق ويُضاف إصدار جديد | Contract versions (SCD2): close, never delete", 15)
    subtitle(ws, 2, "كل صف نسخة عقد سارية في نطاق زمني. عمود Active = 1 هو النسخة التي تحكم في تاريخ التقييم. | Each row is a contract version valid over a date range; Active = 1 governs at AS_OF.", 15)
    headers = ["كود العقد / Contract", "الموظف / Employee", "الإصدار / Version", "النوع / Type", "تاريخ البداية / Start",
               "تاريخ النهاية / End", "نهاية الاختبار / Probation end", "مهلة الإخطار / Notice days", "موقّع؟ / Signed",
               "مسجل بمكتب العمل؟ / MoL registered", "عدم منافسة؟ / Non-compete", "ساري من / Valid from",
               "ساري إلى / Valid to", "نشط؟ / Active", "يوجد اختبار؟ / Probation agreed"]
    header_row(ws, 4, headers, [14, 12, 8, 8, 12, 12, 12, 10, 8, 12, 10, 12, 12, 8, 12], 44)
    rows = []
    for i, e in enumerate(spec2.EMPLOYEES):
        eid, ctype, cend, hire = e[0], e[12], e[13], e[11]
        rows.append((f"CT-{i+1:03d}", eid, 1, ctype, hire, cend, "N/A" if ctype == "UNL" else hire, 90, "Y", "Y", "N",
                     hire, date(9999, 12, 31)))
    # a few renegotiated versions
    # Manual rows use 1xx codes: 0xx is generated one per employee, so a typed
    # CT-031 would have collided with the generated contract of employee 31.
    # The typed probation/notice cells stay as harmless placeholders: both
    # are overwritten by formulas below (cols G and H are CALC_FILL), so the
    # tuple only needs the right width (15, with the new flag at O).
    rows.append(("CT-101", "EMP-003", 2, "UNL", date(2025, 2, 1), None, "N/A", 90, "Y", "Y", "Y", date(2025, 2, 1), date(9999, 12, 31)))
    rows.append(("CT-102", "EMP-004", 2, "UNL", date(2026, 9, 1), None, "N/A", 90, "Y", "Y", "N", date(2026, 9, 1), date(9999, 12, 31)))
    # close original rows for those two
    rows[2] = ("CT-003", "EMP-003", 1, "UNL", date(2023, 2, 1), None, "N/A", 90, "Y", "Y", "N", date(2023, 2, 1), date(2025, 1, 31))
    rows[3] = ("CT-004", "EMP-004", 1, "UNL", date(2025, 9, 1), None, "N/A", 90, "Y", "Y", "N", date(2025, 9, 1), date(2026, 8, 31))
    # A fixed-term renewal is a new version, not an edit: employee 13's first year
    # ended on 2026-06-09 and the second year starts the next day. Without this
    # row the employee stays active on an expired contract, which is exactly the
    # state control C-20 now measures.
    rows.append(("CT-103", "EMP-013", 2, "FT1", date(2026, 6, 10), date(2027, 6, 9), "N/A", 90, "Y", "Y", "N",
                 date(2026, 6, 10), date(9999, 12, 31)))
    rows[12] = ("CT-013", "EMP-013", 1, "FT1", date(2024, 6, 10), date(2026, 6, 9), "N/A", 90, "Y", "Y", "N",
                date(2024, 6, 10), date(2026, 6, 9))
    r = 5
    for row in rows:
        for ci, v in enumerate(row, start=1):
            if v is None:
                v = ""
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            if ci in (5, 6, 7, 12, 13):
                c.number_format = "yyyy-mm-dd"
        # Probation end is FORMULA-driven, never typed, and OPTIONAL:
        # it exists only when version = 1 AND the agreement flag (col O) = 1.
        # Art. 90 sets the 3-month ceiling and bars repetition with the same
        # employer; Decree 162/2026 Art. 21 limits the clause to "if any".
        # The old typed value equalled the start date (zero-length probation).
        ws.cell(row=r, column=15, value=(1 if (row[2] == 1 and row[4].year >= 2026) else 0)).fill = INPUT_FILL
        ws.cell(row=r, column=7, value=(
            f'=IF(OR(C{r}<>1,O{r}<>1,EDATE(E{r},P_PROBATION_MAX_MONTHS)<=E{r}),"N/A",'
            f'EDATE(E{r},P_PROBATION_MAX_MONTHS))'))
        ws.cell(row=r, column=7).fill = CALC_FILL
        ws.cell(row=r, column=7).number_format = "yyyy-mm-dd"
        # Notice: Art. 156 (3 months) binds indefinite contracts only.
        # Fixed-term work ends on expiry (Art. 154); the worker's own
        # 3-month notice exists only at/after 5 years (handled by the FT5
        # type + EOSB months-per-year), so the statutory column reads N/A.
        ws.cell(row=r, column=8, value=(
            f'=IF(D{r}="UNL",P_NOTICE_MONTHS*P_CALENDAR_DAYS_MONTH,"N/A")'))
        ws.cell(row=r, column=8).fill = CALC_FILL
        ws.cell(row=r, column=14, value=f'=IF(AND(L{r}<=AS_OF,M{r}>=AS_OF),1,0)')
        ws.cell(row=r, column=14).fill = CALC_FILL
        ws.cell(row=r, column=14).alignment = Alignment(horizontal="center")
        r += 1
    last = r - 1
    make_table(ws, f"A4:O{last}", "tblContracts")
    dv_list(ws, f"O5:O{last}", '"0,1"', "Probation agreed (1 = the contract contains a probation clause)")
    dv_list(ws, f"D5:D{last}", "=Contract_Code", "Contract type")
    dv_list(ws, f"I5:I{last}", '"Y,N"', "Signed")
    dv_list(ws, f"J5:J{last}", '"Y,N"', "Registered with Ministry of Labour")
    cf_equal(ws, f"N5:N{last}", 1, GREEN)
    cf_formula(ws, f"N5:N{last}", f'AND(N5=0,N5<>"")', AMBER)
    reg.update({
        "Contract_ID": f"'10_CONTRACTS'!$A$5:$A${last}",
        "Contract_Emp": f"'10_CONTRACTS'!$B$5:$B${last}",
        "Contract_Type": f"'10_CONTRACTS'!$D$5:$D${last}",
        "Contract_Start": f"'10_CONTRACTS'!$E$5:$E${last}",
        "Contract_End": f"'10_CONTRACTS'!$F$5:$F${last}",
        "Contract_Active": f"'10_CONTRACTS'!$N$5:$N${last}",
        "Contract_Registered": f"'10_CONTRACTS'!$J$5:$J${last}",
        "Contract_ProbationEnd": f"'10_CONTRACTS'!$G$5:$G${last}",
        "Contract_NoticeDays": f"'10_CONTRACTS'!$H$5:$H${last}",
        "Contract_ProbationAgreed": f"'10_CONTRACTS'!$O$5:$O${last}",
    })
    note(ws, last + 2, 15, "قاعدة SCD2: عند تجديد العقد أو تعديل نوعه، أغلق الصف القديم بتاريخ (الجديد - 1 يوم) وأضف صفاً جديداً. لا تعدّل صفاً ساري الماضي حتى تظل التقارير التاريخية قابلة لإعادة الإنتاج. "
                           "اختبار: لا يُحسب إلا للإصدار الأول عند O=1 (م90 + قرار 162/2026 م21: الاختبار إن وُجد، ولا يتكرر). إخطار: سنة 90 يوماً لغير محدد المدة فقط (م156)؛ المحدد المدة ينتهي بانقضاء مدته (م154) فتظهر N/A — وحق العامل في إخطار 3 أشهر عند تجاوز 5 سنوات يُقرأ من نوع العقد FT5، لا من عمود مهلة عامة.")
    print_setup(ws)
    return ws


def sheet_assignments(wb, reg):
    ws = wb.create_sheet("11_ASSIGNMENTS")
    title(ws, "إصدارات التكليف الوظيفي (SCD Type 2) — الوحدة والدرجة والمدير والموقع ونمط العمل | Assignment versions (SCD Type 2): unit, grade, manager, location, pattern", 13)
    subtitle(ws, 2, "عمود Active يحدد التكليف الساري؛ عمود Overlap يكشف أخطاء الإدخال (تكليفان ساريان لنفس الموظف). | Active marks the current assignment; Overlap detects two live assignments for one employee.", 13)
    headers = ["كود التكليف / Assignment", "الموظف / Employee", "الإصدار / Version", "الوحدة / Org",
               "المسمى / Job title", "الدرجة / Grade", "المدير / Manager", "الموقع / Location",
               "نمط العمل / Pattern", "من / From", "إلى / To", "نشط؟ / Active", "تكرار؟ / Overlap"]
    header_row(ws, 4, headers, [14, 12, 8, 12, 30, 8, 11, 22, 8, 12, 12, 8, 30], 34)
    r = 5
    # SCD2: the day before a successor version starts, the previous version closes.
    close_on = {"EMP-003": date(2025, 1, 31)}
    for i, e in enumerate(spec2.EMPLOYEES):
        eid, jen, grade, org, loc, pat, hire, mgr = e[0], e[15], e[17], e[18], e[19], e[20], e[11], e[26]
        vals = [f"AS-{i+1:03d}", eid, 1, org, jen, grade, mgr or "—", loc, pat, hire,
                close_on.get(eid, date(9999, 12, 31))]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            if ci in (10, 11):
                c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=12, value=f'=IF(AND(J{r}<=AS_OF,K{r}>=AS_OF),1,0)')
        ws.cell(row=r, column=13, value=f'=IF(L{r}=1,IF(COUNTIFS($B$5:$B$500,B{r},$L$5:$L$500,1)>1,"OVERLAP / تكرار","OK"),"")')
        for cc in (12, 13):
            ws.cell(row=r, column=cc).fill = CALC_FILL
            ws.cell(row=r, column=cc).alignment = Alignment(horizontal="center")
        r += 1
    # promotion version for one employee
    vals = ["AS-031", "EMP-003", 2, "FIN-01", "Senior Accountant", "G4", "EMP-009", "Cairo HQ", "STD", date(2025, 2, 1), date(9999, 12, 31)]
    for ci, v in enumerate(vals, start=1):
        c = ws.cell(row=r, column=ci, value=v)
        c.font = Font(name=FONT_NAME, size=9)
        c.border = BOX
        if ci in (10, 11):
            c.number_format = "yyyy-mm-dd"
    ws.cell(row=r, column=12, value=f'=IF(AND(J{r}<=AS_OF,K{r}>=AS_OF),1,0)')
    ws.cell(row=r, column=13, value=f'=IF(L{r}=1,IF(COUNTIFS($B$5:$B$500,B{r},$L$5:$L$500,1)>1,"OVERLAP / تكرار","OK"),"")')
    for cc in (12, 13):
        ws.cell(row=r, column=cc).fill = CALC_FILL
        ws.cell(row=r, column=cc).alignment = Alignment(horizontal="center")
    r += 1
    last = r - 1
    make_table(ws, f"A4:M{last}", "tblAssignments")
    reg["Assignment_Overlap"] = f"'11_ASSIGNMENTS'!$M$5:$M${last}"
    cf_formula(ws, f"M5:M{last}", f'M5="OVERLAP / تكرار"', RED)
    cf_equal(ws, f"M5:M{last}", "OK", GREEN)
    reg.update({
        "Assignment_ID": f"'11_ASSIGNMENTS'!$A$5:$A${last}",
        "Assignment_Emp": f"'11_ASSIGNMENTS'!$B$5:$B${last}",
        "Assignment_Org": f"'11_ASSIGNMENTS'!$D$5:$D${last}",
        "Assignment_Grade": f"'11_ASSIGNMENTS'!$F$5:$F${last}",
        "Assignment_Active": f"'11_ASSIGNMENTS'!$L$5:$L${last}",
        "Assignment_Version": f"'11_ASSIGNMENTS'!$C$5:$C${last}",
    })
    note(ws, last + 2, 13, "قاعدة التحقق: لكل موظف تكليف نشط واحد فقط. إذا ظهر «OVERLAP» فراجع تواريخ الإصدار السابق — عادةً السبب عدم إغلاق الإصدار القديم.")
    print_setup(ws)
    return ws


def sheet_pay_history(wb, reg):
    ws = wb.create_sheet("12_PAY_HISTORY")
    title(ws, "تاريخ الأجور (SCD Type 2) — كل زيادة أو تعديل إصدار جديد بتاريخ سريان | Pay history (SCD Type 2): every increase or change is a new effective-dated version", 14)
    subtitle(ws, 2, "الأساسي والبدلات تُقرأ «كما في تاريخ التقييم» عبر Pay_Key، فلا يمكن أن يحتسب النظام أجراً غير ساري. | Pay is read as-of the evaluation date through Pay_Key, so a future or expired pay can never be used.", 14)
    headers = ["كود الأجر / Pay ID", "الموظف / Employee", "الإصدار / Version", "من / From", "إلى / To",
               "الأساسي / Basic", "السكن / Housing", "الانتقال / Transport", "بدلات أخرى / Other",
               "متغير / Variable", "عمولة / Commission", "حافز / Incentive", "منحة / Grant",
               "وهبة / Tip", "نصيب أرباح / Profit", "مقابل خدمة / Service", "مزايا عينية / InKind",
               "بدل سفر / Travel", "بدل ملبس / Clothing", "بدل سيارة / Car", "بدل ندب / Secondment",
               "أعباء خارج البلاد / Abroad", "حضور جلسات / Session", "الإجمالي / Total", "سبب التغيير / Reason", "اعتماد / Approved by",
               "نشط؟ / Active", "مفتاح البحث (مساعد) / Lookup key (helper)",
               "الدرجة (مساعد) / Grade (helper)",
               "أحدث إصدار؟ (مساعد) / Latest version flag (helper)"]
    header_row(ws, 4, headers, [12, 12, 8, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 14, 26, 16, 8,
                                16, 12, 18], 34)
    r = 5
    n = 0
    for e in spec2.EMPLOYEES:
        eid = e[0]
        hire = e[11]
        basic, house, trans, other, var = e[21], e[22], e[23], e[24], e[25]
        # prior version for anyone hired before 2026: 85% of current basic, closed 2025-12-31
        if hire < date(2026, 1, 1):
            old_basic = round(basic * 0.85 / 100) * 100
            vals = [f"PAY-{n+1:03d}", eid, 1, hire, date(2025, 12, 31), old_basic,
                    round(house * 0.85, 0), trans, other, var] + [0]*13 + ["", "Initial / pre-increment", "HR", ""]
            n += 1
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(row=r, column=ci, value=v)
                c.font = Font(name=FONT_NAME, size=9)
                c.border = BOX
                if ci in (4, 5):
                    c.number_format = "yyyy-mm-dd"
                if ci in range(6, 24):
                    c.number_format = "#,##0.00"
            ws.cell(row=r, column=24, value=f'=SUM(F{r}:W{r})').number_format = "#,##0.00"
            ws.cell(row=r, column=27, value=f'=IF(AND(D{r}<=AS_OF,E{r}>=AS_OF),1,0)')
            for cc in (24, 27):
                ws.cell(row=r, column=cc).fill = CALC_FILL
            r += 1
        # annual increment (Art. 12) posting: when the anniversary has passed
        # the active pay version, close that version on the day before the
        # anniversary and add a posted version from the anniversary date.
        _post = False
        _anniv = None
        if hire < date(2026, 1, 1) and eid != "EMP-001":
            _yrs = spec.AS_OF.year - hire.year - ((spec.AS_OF.month, spec.AS_OF.day) < (hire.month, hire.day))
            try:
                _anniv = date(hire.year + _yrs, hire.month, hire.day)
            except ValueError:
                _anniv = date(hire.year + _yrs, 2, 28)
            _post = _anniv > date(2026, 1, 1) and _anniv <= spec.AS_OF
        if _post:
            from decimal import Decimal, ROUND_HALF_UP as _HU
            _weighted = Decimal(basic) + Decimal(other) + Decimal(var)
            _excluded = Decimal(house) + Decimal(trans)
            _base = Decimal(basic) + Decimal(house) + Decimal(trans) + Decimal(other) + Decimal(var)
            _cap = Decimal("0.3") * _base
            _ins = _weighted + max(Decimal(0), _excluded - _cap)
            _ins = min(max(_ins, Decimal(2700)), Decimal(16700))
            _inc_amt = (Decimal("0.10") * _ins).quantize(Decimal("0.01"), rounding=_HU)
            _new_basic = basic + float(_inc_amt)
            _cur_to = _anniv - timedelta(days=1)
        else:
            _cur_to = date(9999, 12, 31)
        vals = [f"PAY-{n+1:03d}", eid, 2 if hire < date(2026, 1, 1) else 1,
                date(2026, 1, 1) if hire < date(2026, 1, 1) else hire,
                _cur_to, basic, house, trans, other, var] + [0]*13 + ["", "Annual increment 3% / hire", "HR", ""]
        n += 1
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            if ci in (4, 5):
                c.number_format = "yyyy-mm-dd"
            if ci in range(6, 24):
                c.number_format = "#,##0.00"
        ws.cell(row=r, column=24, value=f'=SUM(F{r}:W{r})').number_format = "#,##0.00"
        ws.cell(row=r, column=27, value=f'=IF(AND(D{r}<=AS_OF,E{r}>=AS_OF),1,0)')
        for cc in (24, 27):
            ws.cell(row=r, column=cc).fill = CALC_FILL
        r += 1
        if _post:
            vals = [f"PAY-{n+1:03d}", eid, 3, _anniv, date(9999, 12, 31), _new_basic, house, trans, other, var] + [0]*13 + ["", "Annual increment posted / Art. 12", "HR", ""]
            n += 1
            for ci, v in enumerate(vals, start=1):
                c = ws.cell(row=r, column=ci, value=v)
                c.font = Font(name=FONT_NAME, size=9)
                c.border = BOX
                if ci in (4, 5):
                    c.number_format = "yyyy-mm-dd"
                if ci in range(6, 24):
                    c.number_format = "#,##0.00"
            ws.cell(row=r, column=24, value=f'=SUM(F{r}:W{r})').number_format = "#,##0.00"
            ws.cell(row=r, column=27, value=f'=IF(AND(D{r}<=AS_OF,E{r}>=AS_OF),1,0)')
            for cc in (24, 27):
                ws.cell(row=r, column=cc).fill = CALC_FILL
            r += 1
    last = r - 1
    make_table(ws, f"A4:AD{last}", "tblPayHistory")
    cf_equal(ws, f"AA5:AA{last}", 1, GREEN)
    reg.update({
        "Pay_ID": f"'12_PAY_HISTORY'!$A$5:$A${last}",
        "Pay_Emp": f"'12_PAY_HISTORY'!$B$5:$B${last}",
        "Pay_From": f"'12_PAY_HISTORY'!$D$5:$D${last}",
        "Pay_To": f"'12_PAY_HISTORY'!$E$5:$E${last}",
        "Pay_Basic": f"'12_PAY_HISTORY'!$F$5:$F${last}",
        "Pay_House": f"'12_PAY_HISTORY'!$G$5:$G${last}",
        "Pay_Trans": f"'12_PAY_HISTORY'!$H$5:$H${last}",
        "Pay_Other": f"'12_PAY_HISTORY'!$I$5:$I${last}",
        "Pay_Var": f"'12_PAY_HISTORY'!$J$5:$J${last}",
        "Pay_Total": f"'12_PAY_HISTORY'!$X$5:$X${last}",
        "Pay_Version": f"'12_PAY_HISTORY'!$C$5:$C${last}",
        "Pay_Active": f"'12_PAY_HISTORY'!$AA$5:$AA${last}",
        "Pay_Key": f"'12_PAY_HISTORY'!$AB$5:$AB${last}",
        "Pay_Grade": f"'12_PAY_HISTORY'!$AC$5:$AC${last}",
        "Pay_Comm": f"'12_PAY_HISTORY'!$K$5:$K${last}",
        "Pay_Incent": f"'12_PAY_HISTORY'!$L$5:$L${last}",
        "Pay_Grant": f"'12_PAY_HISTORY'!$M$5:$M${last}",
        "Pay_Tip": f"'12_PAY_HISTORY'!$N$5:$N${last}",
        "Pay_Profit": f"'12_PAY_HISTORY'!$O$5:$O${last}",
        "Pay_Service": f"'12_PAY_HISTORY'!$P$5:$P${last}",
        "Pay_InKind": f"'12_PAY_HISTORY'!$Q$5:$Q${last}",
        "Pay_Travel": f"'12_PAY_HISTORY'!$R$5:$R${last}",
        "Pay_Cloth": f"'12_PAY_HISTORY'!$S$5:$S${last}",
        "Pay_Car": f"'12_PAY_HISTORY'!$T$5:$T${last}",
        "Pay_Second": f"'12_PAY_HISTORY'!$U$5:$U${last}",
        "Pay_Abroad": f"'12_PAY_HISTORY'!$V$5:$V${last}",
        "Pay_Session": f"'12_PAY_HISTORY'!$W$5:$W${last}",
    })
    # lookup key column AB
    for rr in range(5, last + 1):
        c = ws.cell(row=rr, column=28, value=f'=B{rr}&"|"&AA{rr}')
        c.font = Font(name=FONT_NAME, size=8)
        c.fill = CALC_FILL
        c.border = BOX
    # Helper column AC: the grade each pay row belongs to.
    for rr in range(5, last + 1):
        c = ws.cell(row=rr, column=29, value=f'=IFERROR(INDEX(Employee_Grade,MATCH($B{rr},Employee_ID,0)),"")')
        c.font = Font(name=FONT_NAME, size=8)
        c.fill = CALC_FILL
        c.border = BOX
    # Helper column AD: 1 on the newest pay version of its employee. The
    # increment block reads it with SUMIFS, so no array formula is needed and
    # Gnumeric returns the same version number as Excel and LibreOffice.
    for rr in range(5, last + 1):
        c = ws.cell(row=rr, column=30, value=(
            f'=IF($B{rr}="","",IF(COUNTIFS(Pay_Emp,$B{rr},Pay_Version,">"&$C{rr})=0,1,0))'))
        c.font = Font(name=FONT_NAME, size=8)
        c.fill = CALC_FILL
        c.border = BOX
    reg["Pay_Latest"] = f"'12_PAY_HISTORY'!$AD$5:$AD${last}"
    note(ws, last + 2, 14, "لا يُسمح بتعديل أجر ساري في مكانه: أغلق الصف بتاريخ أمس وأضف صفاً جديداً. هذا يحفظ القدرة على إعادة احتساب أي شهر سابق وحساب الفروق بأثر رجعي.")

    # ---- annual periodic increment entitlement (Art. 12) ----
    # Art. 12 gives every worker an annual increment on the anniversary of
    # service. The rate and cash floor come from 01_CONTROL, so the company
    # policy POL-001 reaches the amount. Posting stays versioned: the register
    # names the next version number to add to this same sheet on the due date.
    r = last + 3
    section(ws, r, "ثانياً: استحقاق العلاوة الدورية السنوية لكل موظف (م12) — المبلغ محسوب من الأجر التأميني الساري ونسبة السياسة | "
                   "Annual periodic increment entitlement per employee (Art. 12) — amount from the live insurable wage and the policy rate", 10)
    r += 1
    header_row(ws, r, ["كود الموظف / Emp", "تاريخ التعيين / Hire", "سنوات الخدمة المكتملة / Completed years",
                       "آخر استحقاق / Last anniversary", "الاستحقاق القادم / Next due",
                       "الأجر التأميني / Insurable wage", "العلاوة السنوية / Annual increment",
                       "أيام للاستحقاق القادم / Days to next", "الحالة / Status",
                       "رقم الإصدار التالي / Next pay version", "سريان الأجر الحالي / Current pay from"],
               [12, 12, 12, 13, 13, 14, 14, 12, 30, 11, 13], 44)
    r += 1
    inc_first = r
    for e in spec2.EMPLOYEES:
        vals = {1: e[0],
                2: f'=IFERROR(INDEX(Employee_Hire,MATCH(A{r},Employee_ID,0)),"")',
                3: f'=IF(A{r}="","",DATEDIF(B{r},AS_OF,"y"))',
                4: f'=IF(A{r}="","",EDATE(B{r},C{r}*12))',
                5: f'=IF(A{r}="","",EDATE(B{r},(C{r}+1)*12))',
                6: f'=IFERROR(INDEX(Payroll_Insurable,MATCH(A{r},Payroll_Emp,0)),"")',
                7: f'=IF(F{r}="","",ROUND(MAX(P_ANNUAL_INCREMENT_MIN,P_ANNUAL_INCREMENT_RATE*F{r}),2))',
                8: f'=IF(A{r}="","",E{r}-AS_OF)',
                9: (f'=IF(A{r}="","",IF(IFERROR(INDEX(Employee_Status,MATCH(A{r},Employee_ID,0)),"")<>"Active",'
                    f'"INACTIVE — غير نشط",IF(D{r}>K{r},"OVERDUE — مستحقة ولم تُصرف",'
                    f'IF(H{r}<=30,"DUE ≤30d — خلال 30 يوماً","CURRENT — سارية"))))'),
                10: f'=IF(A{r}="","",SUMIFS(Pay_Version,Pay_Emp,A{r},Pay_Latest,1)+1)',
                11: f'=IF(A{r}="","",IFERROR(INDEX(Pay_From,MATCH(A{r}&"|1",Pay_Key,0)),""))'}
        for ci, v in vals.items():
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci == 9))
            if ci in (2, 4, 5, 11):
                c.number_format = "yyyy-mm-dd"
            if ci in (6, 7):
                c.number_format = "#,##0.00"
            if ci not in (1, 2):
                c.fill = CALC_FILL
        r += 1
    make_table(ws, f"A{inc_first-1}:K{r-1}", "tblIncrement")
    reg["Increment_Emp"] = f"'12_PAY_HISTORY'!$A${inc_first}:$A${r-1}"
    reg["Increment_Amount"] = f"'12_PAY_HISTORY'!$G${inc_first}:$G${r-1}"
    reg["Increment_Insurable"] = f"'12_PAY_HISTORY'!$F${inc_first}:$F${r-1}"
    reg["Increment_NextDue"] = f"'12_PAY_HISTORY'!$E${inc_first}:$E${r-1}"
    reg["Increment_Status"] = f"'12_PAY_HISTORY'!$I${inc_first}:$I${r-1}"
    note(ws, r + 1, 10, "العلاوة مستحقة في ذكرى التعيين كل سنة (م12): المبلغ = الأكبر بين الحد النقدي والنسبة × الأجر التأميني، والنسبة تأتي من سياسة الشركة POL-001 عبر 01_CONTROL. إذا جاء آخر استحقاق (العمود D) بعد تاريخ سريان الأجر الحالي (العمود K) فالحالة OVERDUE: مستحقة ولم تُصرف. الصرف لا يعدّل الأجر الساري في مكانه: أضف إصداراً جديداً برقم العمود J بتاريخ الاستحقاق.")
    print_setup(ws)
    return ws


def sheet_timesheet(wb, reg):
    ws = wb.create_sheet("13_TIMESHEET")
    title(ws, "سجل الحضور والإضافي اليومي — محرك الوقت | Daily time, overtime and absence ledger", 14)
    subtitle(ws, 2, f"{len(spec2.WORKDAYS)} يوم عمل × {len(spec2.EMPLOYEES)} موظفاً · تُجمع آلياً في كشف الرواتب · نسبة الإضافي النهاري 35% والليلي 70% (قانون العمل م121).", 14)
    headers = ["الموظف / Employee", "التاريخ / Date", "نوع اليوم / Day type", "ساعات مقررة / Scheduled",
               "ساعات فعلية / Worked", "إضافي نهار / OT day", "إضافي ليل / OT night", "تأخير (دقيقة) / Late",
               "غياب (ساعة) / Absent", "إجازة / Leave", "أجر الساعة / Hourly", "تكلفة الإضافي / OT cost",
               "تكلفة الغياب / Absence cost", "حالة / Flag", "الوردية / Shift",
               "ليلية؟ / Night shift", "مقررة من السجل / Roster hours", "سلسلة غياب / Absence run",
               "تخفيض م54 / Art.54 cut", "ساعات اليوم المخفضة / Payable hours",
               "أقصى سلسلة غياب حتى الصف / Max absence run so far", "آخر صف للموظف / Last row for employee"]
    header_row(ws, 4, headers, [12, 11, 9, 10, 10, 10, 10, 10, 10, 8, 12, 12, 12, 24, 9, 9, 12, 10, 10, 12, 12, 10], 40)
    # Ordered by employee then date so the consecutive-absence run can be derived
    # row by row (Art. 166 deemed resignation); aggregates elsewhere are order-free.
    rows = sorted(spec2.timesheet(), key=lambda x: (x[0], x[1]))
    r = 5
    for emp, d, day_type, sched, worked, otd, otn, late, absent, leave in rows:
        vals = [emp, d, day_type, sched, worked, otd, otn, late, absent, leave]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci == 2:
                c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=11, value=f'=IFERROR(INDEX(Pay_Basic,MATCH(A{r}&"|1",Pay_Key,0)),0)/(P_WORK_DAYS_MONTH*P_WORK_HOURS_DAY)').number_format = "#,##0.00"
        ws.cell(row=r, column=12, value=(f'=IF(T_MOD_OVERTIME=1,K{r}*'
                                         f'IF(C{r}="Rest",P_OT_RESTDAY_MULTIPLIER*E{r},'
                                         f'(1+P_OT_DAY_PREMIUM)*F{r}+(1+P_OT_NIGHT_PREMIUM)*G{r}),0)')).number_format = "#,##0.00"
        ws.cell(row=r, column=13, value=f'=IF(T_MOD_ABSENCE_DEDUCTION=1,K{r}*I{r},0)').number_format = "#,##0.00"
        ws.cell(row=r, column=14, value=f'=IF(C{r}="Rest","REST DAY",IF(I{r}>0,"ABSENT",IF(J{r}<>"","LEAVE","NORMAL")))')
        # the shift and its scheduled hours come from the roster (36_SHIFTS);
        # an empty result means "no roster row" and the typed schedule stands.
        ws.cell(row=r, column=15, value=(
            f'=IF(T_MOD_SHIFTS=0,"",IFERROR(INDEX(Roster_Shift,'
            f'SUMPRODUCT((Roster_Emp=$A{r})*(Roster_From<=$B{r})*(Roster_To>=$B{r})*Roster_Idx)),""))'))
        ws.cell(row=r, column=16, value=(
            f'=IF($O{r}="","",IFERROR(INDEX(Shift_NightFlag,MATCH($O{r},Shift_Code,0)),""))'))
        ws.cell(row=r, column=17, value=(
            f'=IF($O{r}="","",IF($C{r}="Rest",0,IFERROR(INDEX(Shift_Sched,MATCH($O{r},Shift_Code,0)),"")))'))
        ws.cell(row=r, column=18, value=(
            f'=IF($I{r}>0,IF(ROW()=5,1,IF(AND($A{r}=$A{r-1},$B{r}-$B{r-1}<=3),$R{r-1}+1,1)),0)'))
        # Art. 54: the reduced daily hour comes from the dated pregnancy window
        # in 14_LEAVE, one row per day, so the ledger itself shows the shorter
        # day instead of leaving it in a note. A day outside the window, or a
        # woman with no pregnancy row, keeps the full scheduled hours.
        ws.cell(row=r, column=19, value=(
            f'=IF(T_MOD_MATERNITY<>1,0,SUMPRODUCT((MAT_RED_EMP=$A{r})*(MAT_RED_FROM<>"")'
            f'*(MAT_RED_FROM<=$B{r})*(($B{r}<=MAT_RED_TO)+(MAT_RED_TO=""))*MAT_RED_CUT))'))
        ws.cell(row=r, column=20, value=(
            f'=IF($C{r}="Rest",0,MAX(0,$D{r}-$S{r}))'))
        # Row-by-row maximum absence run per employee (the sheet is sorted by
        # employee then date), and a flag on each employee's last row. The
        # Art. 166 watch sums the last-row value with SUMIFS; no array MAX is
        # needed and every engine returns the same longest run.
        ws.cell(row=r, column=21, value=(
            f'=IF($A{r}="","",IF($A{r}=$A{r-1},MAX($R{r},$U{r-1}),$R{r}))'))
        ws.cell(row=r, column=22, value=(
            f'=IF($A{r}="","",IF($A{r+1}<>$A{r},1,0))'))
        for cc in (11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22):
            ws.cell(row=r, column=cc).fill = CALC_FILL
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=8)
            ws.cell(row=r, column=cc).border = BOX
        ws.cell(row=r, column=15).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=16).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=17).number_format = "0.00"
        ws.cell(row=r, column=19).number_format = "0.00"
        ws.cell(row=r, column=20).number_format = "0.00"
        ws.cell(row=r, column=21).number_format = "0"
        ws.cell(row=r, column=22).number_format = "0"
        r += 1
    last = r - 1
    make_table(ws, f"A4:V{last}", "tblTimesheet", style="TableStyleMedium4")
    dv_list(ws, f"J5:J{last}", "=Leave_Code", "Leave type (blank = worked)")
    cf_formula(ws, f"N5:N{last}", f'N5="ABSENT"', RED)
    cf_formula(ws, f"N5:N{last}", f'N5="LEAVE"', AMBER)
    cf_formula(ws, f"S5:S{last}", f'S5>0', AMBER)
    reg.update({
        "TS_Emp": f"'13_TIMESHEET'!$A$5:$A${last}",
        "TS_Date": f"'13_TIMESHEET'!$B$5:$B${last}",
        "TS_OTDay": f"'13_TIMESHEET'!$F$5:$F${last}",
        "TS_OTNight": f"'13_TIMESHEET'!$G$5:$G${last}",
        "TS_Absent": f"'13_TIMESHEET'!$I$5:$I${last}",
        "TS_Leave": f"'13_TIMESHEET'!$J$5:$J${last}",
        "TS_OTCost": f"'13_TIMESHEET'!$L$5:$L${last}",
        "TS_AbsenceCost": f"'13_TIMESHEET'!$M$5:$M${last}",
        "TS_Scheduled": f"'13_TIMESHEET'!$D$5:$D${last}",
        "TS_Worked": f"'13_TIMESHEET'!$E$5:$E${last}",
        "TS_ShiftCode": f"'13_TIMESHEET'!$O$5:$O${last}",
        "TS_RosterSched": f"'13_TIMESHEET'!$Q$5:$Q${last}",
        "TS_AbsRun": f"'13_TIMESHEET'!$R$5:$R${last}",
        "TS_Flag": f"'13_TIMESHEET'!$N$5:$N${last}",
        "TS_Cut": f"'13_TIMESHEET'!$S$5:$S${last}",
        "TS_PaySched": f"'13_TIMESHEET'!$T$5:$T${last}",
        "TS_AbsMax": f"'13_TIMESHEET'!$U$5:$U${last}",
        "TS_LastRow": f"'13_TIMESHEET'!$V$5:$V${last}",
    })
    print_setup(ws)
    ws.freeze_panes = "C5"
    return ws


def sheet_leave(wb, reg):
    ws = wb.create_sheet("14_LEAVE")
    title(ws, "محرك الإجازات — الاستحقاق القانوني والرصيد والبدل النقدي | Leave engine: statutory entitlement, balance and encashment", 22)
    subtitle(ws, 2, "الاستحقاق يُحتسب من قانون العمل 14/2025 م124: 15/21/30/45 يوماً حسب الخدمة والسن والإعاقة، مع 7 أيام إضافية للأعمال الخطرة. | Entitlement derived from Art. 124 with service, age, disability and hazardous-work rules.", 19)
    headers = ["الموظف / Employee", "الاسم / Name", "التعيين / Hire", "أشهر الخدمة / Months", "سنوات / Years",
               "العمر / Age", "إعاقة / PWD", "عمل خطر / Hazard", "استحقاق أساسي / Base", "إضافي خطر / Hazard +",
               "الإجمالي / Total", "مأخوذ سنوي / AL taken", "مأخوذ مرضي / SL taken", "أخرى / Other",
               "الرصيد / Balance", "أجر يومي / Daily", "قيمة البدل / Encashment", "المستحق حتى الآن / Accrued", "الحالة / Status",
               "استحقاق مرضي (أيام) / Sick entitlement", "المتبقي مرضي / Sick remaining", "حالة المرضي / Sick status",
               "استحقاق وضع (يوم) / Maternity entitlement", "مأخوذ وضع / Maternity taken",
               "مرات الوضع / Maternity occurrences", "حالة الوضع / Maternity status",
               "استحقاق وضع العامل / Paternity entitlement", "مأخوذ وضع العامل / Paternity taken", "المتبقي وضع عامل / Paternity remaining",
               "استحقاق عارضة / Casual entitlement", "مأخوذ عارضة / Casual taken", "المتبقي عارضة / Casual remaining",
               "بداية دورة المرضي / Sick cycle start", "أيام الدورة الحالية / Days in cycle",
               "حالة الدورة / Cycle state"]
    header_row(ws, 4, headers, [12, 26, 11, 10, 8, 7, 7, 9, 10, 10, 10, 10, 10, 8, 10, 11, 12, 12, 24, 14, 12, 22, 15, 12, 12, 24, 14, 12, 10, 14, 12, 10, 14, 12, 22], 42)
    r = 5
    taken = {
        "EMP-001": (12, 0, 0), "EMP-002": (9, 2, 1), "EMP-003": (6, 0, 0), "EMP-004": (3, 0, 0),
        "EMP-005": (0, 0, 0), "EMP-006": (8, 1, 2), "EMP-007": (10, 0, 0), "EMP-008": (14, 0, 1),
        "EMP-009": (15, 3, 0), "EMP-010": (4, 0, 0), "EMP-011": (7, 0, 0), "EMP-012": (12, 1, 0),
        "EMP-013": (5, 0, 0), "EMP-014": (16, 0, 0), "EMP-015": (4, 1, 0), "EMP-016": (9, 0, 0),
        "EMP-017": (1, 0, 0), "EMP-018": (8, 0, 0), "EMP-019": (2, 0, 0), "EMP-020": (11, 2, 0),
        "EMP-021": (13, 0, 0), "EMP-022": (3, 0, 0), "EMP-023": (0, 0, 0), "EMP-024": (10, 0, 0),
        "EMP-025": (7, 1, 0), "EMP-026": (4, 0, 0), "EMP-027": (12, 0, 0), "EMP-028": (5, 0, 0),
        "EMP-029": (2, 0, 0), "EMP-030": (9, 0, 0),
    }
    # Demo: EMP-009 has used 120 sick days in the cycle, so 30 fall in tier 2
    # (85%) and the payroll adjustment must be 15% x 30 x daily basic.
    taken["EMP-009"] = (15, 120, 0)
    # Art. 54 demo: one completed 120-day leave and one in progress (30 days).
    maternity = {"EMP-002": (120, 1), "EMP-004": (30, 1)}
    paternity = {"EMP-001": 1}
    casual = {"EMP-003": 3, "EMP-005": 7}
    # G-27 closure: the sick-leave cycle start is a recorded input per employee.
    # EMP-002 is beyond SICK_CYCLE_MONTHS, so its cycle resets to zero days;
    # EMP-009 is inside the cycle, so its 120 recorded days still count.
    sick_cycle = {"EMP-002": __import__("datetime").date(2021, 1, 1),
                  "EMP-009": __import__("datetime").date(2025, 10, 1)}
    for e in spec2.EMPLOYEES:
        eid, name, hire, pwd, hazard = e[0], e[2], e[11], e[9], e[30]
        ws.cell(row=r, column=1, value=eid)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=hire).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=4, value=f'=IF(C{r}="",0,IF(C{r}>AS_OF,0,DATEDIF(C{r},AS_OF,"m")))')
        ws.cell(row=r, column=5, value=f'=IF(C{r}="",0,IF(C{r}>AS_OF,0,DATEDIF(C{r},AS_OF,"y")))')
        ws.cell(row=r, column=6, value=f'=IF(INDEX(Employee_DOB,MATCH(A{r},Employee_ID,0))>AS_OF,0,DATEDIF(INDEX(Employee_DOB,MATCH(A{r},Employee_ID,0)),AS_OF,"y"))')
        ws.cell(row=r, column=7, value=pwd)
        ws.cell(row=r, column=8, value="Y" if hazard else "N")
        ws.cell(row=r, column=9, value=(f'=IF(G{r}=1,P_LEAVE_DISABILITY,'
                                        f'IF(OR(E{r}>=C_LEAVE_SENIOR_YEARS,F{r}>C_LEAVE_AGE_10),P_LEAVE_YEAR10,'
                                        f'IF(E{r}>=1,P_LEAVE_YEAR2,'
                                        f'IF(D{r}>=P_LEAVE_MIN_SERVICE_MONTHS,ROUNDDOWN(P_LEAVE_YEAR1*D{r}/12,0),0))))'))
        ws.cell(row=r, column=10, value=f'=IF(AND(H{r}="Y",T_MOD_HAZARD_LEAVE=1),P_LEAVE_HAZARD_EXTRA,0)')
        ws.cell(row=r, column=11, value=f'=I{r}+J{r}')
        t = taken.get(eid, (0, 0, 0))
        ws.cell(row=r, column=12, value=t[0]).fill = INPUT_FILL
        ws.cell(row=r, column=13, value=t[1]).fill = INPUT_FILL
        ws.cell(row=r, column=14, value=t[2]).fill = INPUT_FILL
        ws.cell(row=r, column=15, value=f'=K{r}-L{r}')
        ws.cell(row=r, column=16, value=f'=IFERROR(INDEX(Pay_Basic,MATCH(A{r}&"|1",Pay_Key,0)),0)/P_WORK_DAYS_MONTH').number_format = "#,##0.00"
        ws.cell(row=r, column=17, value=f'=IF(T_MOD_LEAVE_ENCASH=1,O{r}*P{r},0)').number_format = "#,##0.00"
        ws.cell(row=r, column=18, value=f'=ROUND(K{r}*IF(C{r}>DATE(YEAR(AS_OF),1,1),MIN(1,D{r}/12),MONTH(AS_OF)/12),2)')
        ws.cell(row=r, column=19, value=f'=IF(O{r}<0,"NEGATIVE / رصيد سالب",IF(O{r}=0,"USED / مستنفد",IF(O{r}>K{r},"ABOVE / تجاوز الاستحقاق","OK / سليم")))')
        # statutory sick regime (Arts. 131) — fully gated by MOD_SICK_INDUSTRIAL
        ws.cell(row=r, column=20, value=(f'=IF(T_MOD_SICK_INDUSTRIAL=1,'
                                         f'(P_SICK_TIER1_MONTHS+P_SICK_TIER2_MONTHS+P_SICK_TIER3_MONTHS)*P_WORK_DAYS_MONTH,0)'))
        ws.cell(row=r, column=21, value=f'=MAX(0,T{r}-AH{r})')
        ws.cell(row=r, column=22, value=(f'=IF(T_MOD_SICK_INDUSTRIAL<>1,"OUT OF CYCLE / خارج الدورة",'
                                         f'IF(AH{r}>T{r},"EXCESS / تجاوز الاستحقاق","OK / سليم"))'))
        # Art. 54: four months (120 days) paid, at most three times in service.
        ws.cell(row=r, column=23, value=(f'=IF(T_MOD_MATERNITY=1,'
                                         f'IF(INDEX(Employee_Gender,MATCH(A{r},Employee_ID,0))="F",'
                                         f'P_MATERNITY_DAYS,0),0)'))
        mat_taken, mat_times = maternity.get(eid, (0, 0))
        ws.cell(row=r, column=24, value=mat_taken).fill = INPUT_FILL
        ws.cell(row=r, column=25, value=mat_times).fill = INPUT_FILL
        ws.cell(row=r, column=26, value=(
            f'=IF(T_MOD_MATERNITY<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF(W{r}=0,"N/A / لا ينطبق",'
            f'IF(Y{r}>P_MATERNITY_MAX_TIMES,"EXCEEDED / تجاوز المرات",'
            f'IF(X{r}>W{r},"EXCESS / تجاوز الاستحقاق",IF(X{r}=0,"AVAILABLE / متاح","OK / سليم")))))'))
        # Arts. 128: one paid day for the father and seven casual days a year.
        ws.cell(row=r, column=27, value=(f'=IF(T_MOD_PATERNITY=1,'
                                         f'IF(INDEX(Employee_Gender,MATCH(A{r},Employee_ID,0))="M",'
                                         f'P_PATERNITY_DAYS,0),0)'))
        ws.cell(row=r, column=28, value=paternity.get(eid, 0)).fill = INPUT_FILL
        ws.cell(row=r, column=29, value=f'=MAX(0,AA{r}-AB{r})')
        ws.cell(row=r, column=30, value=f'=IF(T_MOD_CASUAL_LEAVE=1,P_CASUAL_LEAVE_DAYS,0)')
        ws.cell(row=r, column=31, value=casual.get(eid, 0)).fill = INPUT_FILL
        ws.cell(row=r, column=32, value=f'=MAX(0,AD{r}-AE{r})')
        # G-27: cycle start (input) -> days counted inside the current cycle.
        cyc = sick_cycle.get(eid)
        if cyc:
            ws.cell(row=r, column=33, value=cyc).number_format = "yyyy-mm-dd"
            ws.cell(row=r, column=33).fill = INPUT_FILL
        ws.cell(row=r, column=34, value=(
            f'=IF(T_MOD_SICK_INDUSTRIAL<>1,0,'
            f'IF(AG{r}="",M{r},IF(AS_OF>=EDATE(AG{r},P_SICK_CYCLE_MONTHS),0,M{r})))'))
        ws.cell(row=r, column=35, value=(
            f'=IF(T_MOD_SICK_INDUSTRIAL<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF(AG{r}="","NOT TRACKED / غير متتبع",'
            f'IF(AS_OF>=EDATE(AG{r},P_SICK_CYCLE_MONTHS),"NEW CYCLE / دورة جديدة","IN CYCLE / داخل الدورة")))'))
        for cc in range(1, 36):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc in (9, 10, 11, 15, 16, 17, 18, 19, 20, 21, 22, 23, 26, 27, 29, 30, 32, 34, 35):
                cell.fill = CALC_FILL
        r += 1
    last = r - 1
    make_table(ws, f"A4:AI{last}", "tblLeave")
    cf_equal(ws, f"AI5:AI{last}", "NEW CYCLE / دورة جديدة", AMBER)
    cf_equal(ws, f"AI5:AI{last}", "IN CYCLE / داخل الدورة", GREEN)
    cf_formula(ws, f"S5:S{last}", f'LEFT(S5,8)="NEGATIVE"', RED)
    cf_formula(ws, f"S5:S{last}", f'LEFT(S5,5)="ABOVE"', AMBER)
    cf_equal(ws, f"S5:S{last}", "OK / سليم", GREEN)
    cf_formula(ws, f"V5:V{last}", f'LEFT(V5,6)="EXCESS"', RED)
    cf_equal(ws, f"V5:V{last}", "OK / سليم", GREEN)
    # Art. 54 caps maternity at three times in service: the count cell refuses a
    # fourth entry instead of only flagging it afterwards. The ceiling is the
    # dated parameter, never a literal 3.
    dv_custom(ws, f"Y5:Y{last}", "Y5<=P_MATERNITY_MAX_TIMES",
              "The law allows at most P_MATERNITY_MAX_TIMES maternity leaves in service (Art. 54). "
              "The fourth request cannot be recorded here. / القانون يجيز ثلاث مرات وضع على الأكثر (م54)؛ "
              "لا يمكن تسجيل طلب رابع في هذا العمود.")
    cf_formula(ws, f"Z5:Z{last}", 'LEFT(Z5,9)="EXCEEDED"', RED)
    cf_formula(ws, f"Z5:Z{last}", 'LEFT(Z5,6)="EXCESS"', RED)
    cf_equal(ws, f"Z5:Z{last}", "OK / سليم", GREEN)
    cf_equal(ws, f"Z5:Z{last}", "AVAILABLE / متاح", AMBER)
    reg.update({
        "Leave_Emp": f"'14_LEAVE'!$A$5:$A${last}",
        "Leave_Entitlement": f"'14_LEAVE'!$K$5:$K${last}",
        "Leave_Balance": f"'14_LEAVE'!$O$5:$O${last}",
        "Leave_Encash": f"'14_LEAVE'!$Q$5:$Q${last}",
        "Leave_Daily": f"'14_LEAVE'!$P$5:$P${last}",
        "Leave_SickEntitlement": f"'14_LEAVE'!$T$5:$T${last}",
        "Leave_SickRemaining": f"'14_LEAVE'!$U$5:$U${last}",
        "Leave_SickStatus": f"'14_LEAVE'!$V$5:$V${last}",
        "Leave_SLTaken": f"'14_LEAVE'!$M$5:$M${last}",
        "Leave_SickCycleStart": f"'14_LEAVE'!$AG$5:$AG${last}",
        "Leave_SickCycleDays": f"'14_LEAVE'!$AH$5:$AH${last}",
        "Leave_SickCycleState": f"'14_LEAVE'!$AI$5:$AI${last}",
    })
    note(ws, last + 2, 19, "ملاحظات قانونية: (1) 15 يوماً في السنة الأولى و21 من الثانية و30 بعد 10 سنوات أو تجاوز 50 سنة و45 لذوي الإعاقة (م124). "
                           "(2) 7 أيام إضافية للأعمال الخطرة بقرار الوزير. (3) لا يجوز النزول عن الإجازة، وتُسوّى الأرصدة لثلاث سنوات على الأكثر (م125).")

    # ---- monthly leave-liability ledger ---------------------------------
    # A roll-forward from a zero opening at 1 January: every month adds the
    # accrued share (entitlement / LEAVE_ACCRUAL_MONTHS) and removes the days
    # actually taken, so the closing balance at December is the same statutory
    # balance this sheet already computes (Art. 124) — reached by a second, independent
    # route. The liability is that balance valued at the employee's daily wage.
    r = last + 4
    section(ws, r, "دفتر التزام الإجازات الشهري — ترحيل رصيد من صفر في 1 يناير إلى 31 ديسمبر | "
                   "Monthly leave-liability ledger — roll-forward from zero on 1 January to 31 December", 19)
    head = ["الموظف / Employee", "الاسم / Name", "استحقاق شهري / Monthly accrual"]
    for month in ("يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو",
                  "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"):
        head += [f"{month} مأخوذ / taken", f"{month} رصيد / closing"]
    head += ["أجر يومي / Daily wage", "قيمة الالتزام / Liability EGP", "الحالة / Status"]
    r += 1
    header_row(ws, r, head, [12, 26] + [9] * 24 + [11, 14, 24], 60)
    r += 1
    liab_first = r
    for e in spec2.EMPLOYEES:
        eid = e[0]
        annual = taken.get(eid, (0, 0, 0))[0]
        split = [annual // 12] * 12
        for i in range(annual - sum(split)):
            split[i] += 1
        ws.cell(row=r, column=1, value=eid)
        ws.cell(row=r, column=2, value=f'=IFERROR(INDEX(Employee_NameAR,MATCH($A{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=3, value=(
            f'=IF(T_MOD_LEAVE_LIABILITY=1,ROUND(INDEX(Leave_Entitlement,MATCH($A{r},Leave_Emp,0))'
            f'/P_LEAVE_ACCRUAL_MONTHS,2),0)'))
        for m in range(12):
            taken_col, closing_col = 4 + 2 * m, 5 + 2 * m
            c = ws.cell(row=r, column=taken_col, value=split[m])
            c.fill = INPUT_FILL
            opening = "0" if m == 0 else f"{get_column_letter(closing_col - 2)}{r}"
            ws.cell(row=r, column=closing_col, value=f'=IF(T_MOD_LEAVE_LIABILITY=1,{opening}+$C{r}-{get_column_letter(taken_col)}{r},0)')
        ws.cell(row=r, column=28, value=(
            f'=IF(T_MOD_LEAVE_LIABILITY=1,IFERROR(INDEX(Leave_Daily,MATCH($A{r},Leave_Emp,0)),0),0)'))
        ws.cell(row=r, column=29, value=f'=IF(T_MOD_LEAVE_LIABILITY=1,ROUND(AA{r}*AB{r},2),0)')
        ws.cell(row=r, column=30, value=(
            f'=IF(T_MOD_LEAVE_LIABILITY<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF(AA{r}<0,"NEGATIVE / رصيد سالب",'
            f'IF(ABS(AA{r}-INDEX(Leave_Balance,MATCH($A{r},Leave_Emp,0)))<=P_LEAVE_LIABILITY_TOLERANCE_DAYS,'
            f'"RECONCILED / مطابق","DIFFERENT / مخالف")))'))
        for cc in range(1, 31):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc in (3, 28, 29, 30):
                cell.fill = CALC_FILL
            if cc == 3 or cc >= 4:
                cell.number_format = "0.00"
        ws.cell(row=r, column=29).number_format = "#,##0.00"
        ws.cell(row=r, column=28).number_format = "#,##0.00"
        r += 1
    liab_last = r - 1
    make_table(ws, f"A{liab_first-1}:AD{liab_last}", "tblLeaveLiability")
    cf_equal(ws, f"AD{liab_first}:AD{liab_last}", "RECONCILED / مطابق", GREEN)
    cf_equal(ws, f"AD{liab_first}:AD{liab_last}", "DIFFERENT / مخالف", RED)
    reg.update({
        "LeaveLiab_Emp": f"'14_LEAVE'!$A${liab_first}:$A${liab_last}",
        "LeaveLiab_Days": f"'14_LEAVE'!$AA${liab_first}:$AA${liab_last}",
        "LeaveLiab_Value": f"'14_LEAVE'!$AC${liab_first}:$AC${liab_last}",
        "LeaveLiab_Status": f"'14_LEAVE'!$AD${liab_first}:$AD${liab_last}",
    })

    r = liab_last + 3
    section(ws, r, "مطابقة الالتزام — دفتر الإجازات ↔ حساب الالتزام في الأستاذ | "
                   "Liability tie-out: the leave ledger against the accrual balance in the ledger", 19)
    r += 1
    totals = [
        ("إجمالي الأيام المرحّلة / Closing days", '=SUM(LeaveLiab_Days)', "days", False),
        ("إجمالي التزام الإجازات / Total leave liability", '=SUM(LeaveLiab_Value)', "EGP", False),
    ]
    at = {}
    for label, formula, unit, _ in totals:
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9, bold=True)
        c = ws.cell(row=r, column=2, value=formula)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        c.fill = CALC_FILL
        c.number_format = "#,##0.00"
        ws.cell(row=r, column=3, value=unit).font = Font(name=FONT_NAME, size=8)
        for cc in (1, 2, 3):
            ws.cell(row=r, column=cc).border = BOX
        at[unit] = r
        r += 1
    gl_row = r
    ws.cell(row=r, column=1, value="رصيد حساب التزام الإجازات (أستاذ) / Leave accrual per general ledger").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=LEAVE_GL_ACCRUAL)
    c.number_format = "#,##0.00"
    c.fill = INPUT_FILL
    for cc in (1, 2, 3):
        ws.cell(row=r, column=cc).border = BOX
    r += 1
    ws.cell(row=r, column=1, value="فرق الالتزام / Liability variance").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=f'=ROUND(B{at["EGP"]}-B{gl_row},4)')
    c.number_format = "#,##0.0000"
    c.fill = CALC_FILL
    ws.cell(row=r, column=3, value="EGP").font = Font(name=FONT_NAME, size=8)
    for cc in (1, 2, 3):
        ws.cell(row=r, column=cc).border = BOX
    var_row = r
    r += 1
    ws.cell(row=r, column=1, value="حالة الالتزام / Liability status").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=(
        f'=IF(T_MOD_LEAVE_LIABILITY<>1,"OUT OF CYCLE / خارج الدورة",'
        f'IF(AND(COUNTIF(LeaveLiab_Status,"RECONCILED*")=COUNTA(LeaveLiab_Emp),'
        f'ABS(B{var_row})<=P_LEAVE_LIABILITY_TOLERANCE_EGP),"RECONCILED / مطابق","OPEN ITEM / فرق مفتوح"))'))
    c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
    c.fill = CALC_FILL
    for cc in (1, 2, 3):
        ws.cell(row=r, column=cc).border = BOX
    reg["LeaveLiab_State"] = f"'14_LEAVE'!$B${r}"
    reg["LeaveLiab_GL"] = f"'14_LEAVE'!$B${gl_row}"
    reg["LeaveLiab_Variance"] = f"'14_LEAVE'!$B${var_row}"

    # ---- IAS 19 actuarial liability (G-26 closure) --------------------------
    r = r + 4
    section(ws, r, "الالتزام الاكتواري (IAS 19) — تعديل الرصيد البسيط لزيادات الأجر والخصم والدوران | "
                   "Actuarial liability (IAS 19) — adjusting the simple balance for growth, discount and turnover", 19)
    r += 1
    ws.cell(row=r, column=1, value="الالتزام البسيط (من الدفتر) / Simple liability (from ledger)").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value="=SUM(LeaveLiab_Value)")
    c.number_format = "#,##0.00"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    simple_row = r; r += 1
    ws.cell(row=r, column=1, value="معدل نمو الأجر (IAS19_SALARY_GROWTH) / Salary growth").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value="=P_IAS19_SALARY_GROWTH"); c.number_format = "0.00%"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    growth_row = r; r += 1
    ws.cell(row=r, column=1, value="معدل خصم (IAS19_DISCOUNT_RATE) / Discount rate").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value="=P_IAS19_DISCOUNT_RATE"); c.number_format = "0.00%"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    disc_row = r; r += 1
    ws.cell(row=r, column=1, value="معدل دوران (IAS19_TURNOVER_RATE) / Turnover").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value="=P_IAS19_TURNOVER_RATE"); c.number_format = "0.00%"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    turn_row = r; r += 1
    ws.cell(row=r, column=1, value="متوسط الخدمة المتبقية (سنوات) / Avg remaining service").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value="=P_IAS19_AVG_REMAINING_SERVICE"); c.number_format = "0.00"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    svc_row = r; r += 1
    ws.cell(row=r, column=1, value="معامل تعديل (1+g)^t/(1+d)^t × (1-دوران) / Adjustment factor").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=(
        f'=IF(T_MOD_LEAVE_LIABILITY<>1,0,'
        f'IF(OR(P_IAS19_DISCOUNT_RATE<=-1,P_IAS19_SALARY_GROWTH<=-1,'
        f'P_IAS19_TURNOVER_RATE<0,P_IAS19_TURNOVER_RATE>1,P_IAS19_AVG_REMAINING_SERVICE<0),'
        f'"INVALID INPUTS / مدخلات غير صالحة",'
        f'(1+P_IAS19_SALARY_GROWTH)^P_IAS19_AVG_REMAINING_SERVICE/'
        f'(1+P_IAS19_DISCOUNT_RATE)^P_IAS19_AVG_REMAINING_SERVICE*'
        f'(1-P_IAS19_TURNOVER_RATE)))'))
    c.number_format = "0.0000"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    factor_row = r; r += 1
    ws.cell(row=r, column=1, value="الالتزام الاكتواري / Actuarial liability").font = Font(name=FONT_NAME, size=9, bold=True, color="1F3864")
    c = ws.cell(row=r, column=2, value=f'=ROUND(B{simple_row}*B{factor_row},2)')
    c.number_format = "#,##0.00"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    act_row = r; r += 1
    ws.cell(row=r, column=1, value="فرق (اكتواري − بسيط) / Variance").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=f'=ROUND(B{act_row}-B{simple_row},2)')
    c.number_format = "#,##0.00"; c.fill = CALC_FILL
    for cc in (1, 2, 3): ws.cell(row=r, column=cc).border = BOX
    r += 1
    note(ws, r, 30,
         "تقدير IAS 19 مبسط (proxy): الالتزام الاكتواري = الالتزام البسيط × معامل (1+g)^t/(1+d)^t × (1-دوران). "
         "الافتراضات (نمو الأجر، خصم، دوران، خدمة متبقية) معاملات مؤرخة، وليست أرقاماً مكتوبة في المعادلة. "
         "هذا proxy لتقدير الالتزام المالي للنشر؛ التقييم الاكتواري (مقيم) يبقى مطلوباً للنشر (G-26). | "
         "Simplified IAS 19 proxy: actuarial liability = simple liability × (1+g)^t/(1+d)^t × (1-turnover). "
         "Assumptions are dated parameters, not literals. A full actuarial valuation (G-26) is still required for reporting.")
    r += 2

    note(ws, r + 2, 30,
         "الدفتر يبدأ من صفر في 1 يناير ويضيف كل شهر استحقاقه (الاستحقاق السنوي ÷ LEAVE_ACCRUAL_MONTHS) ويخصم المأخوذ، "
         "فيكون رصيد ديسمبر هو نفس الرصيد الذي يحسبه المحرك من طريق آخر (م124)، والالتزام = الرصيد × الأجر اليومي. "
         "حد التسامح في الأيام وفي الجنيه معاملان مؤرخان، والأيام المأخوذة مدخلات شهرية تُثبت من سجلات الإجازات. "
         "الالتزام الاكتواري محسوب من القسم أعلاه: التزام بسيط × معامل (1+g)^t/(1+d)^t × (1-دوران) مع المعاملات المؤرخة (IAS19_SALARY_GROWTH, IAS19_DISCOUNT_RATE, IAS19_TURNOVER_RATE, IAS19_AVG_REMAINING_SERVICE)؛ هذا proxy لتقدير الالتزام المالي للنشر، والتقييم الاكتواري الكامل (مقيم) يبقى مطلوباً للنشر. | "
         "The ledger opens at zero on 1 January, adds each month's accrual (annual entitlement / LEAVE_ACCRUAL_MONTHS) "
         "and removes days taken, so December closes at the same statutory balance the engine reaches by another route; "
         "the liability is that balance at the daily wage. Both tolerances are dated parameters and monthly days taken are "
         "inputs evidenced by leave records. The actuarial liability is computed by the section above: simple liability × factor (1+g)^t/(1+d)^t × (1-turnover) with the dated parameters (IAS19_SALARY_GROWTH, IAS19_DISCOUNT_RATE, IAS19_TURNOVER_RATE, IAS19_AVG_REMAINING_SERVICE); this proxy estimates the reporting liability, and a full actuarial valuation is still required for reporting. "
         "the current balance at today's wage.")

    # ---- Art. 54 working-hour reduction (G-28) ------------------------------
    r += 4
    section(ws, r, "تخفيض ساعة العمل اليومية للحمل والوضع (م54): من الشهر السادس للحمل حتى ستة أشهر بعد الوضع | "
                   "Daily working-hour reduction for pregnancy and maternity (Art. 54): from the sixth month of pregnancy to six months after delivery", 19)
    r += 1
    head = ["الموظف / Employee", "الاسم / Name", "بدء الحمل / Pregnancy start",
            "تاريخ الوضع / Delivery date", "بداية التخفيض / Reduction from",
            "نهاية التخفيض / Reduction to", "تخفيض ساعة/يوم / Hours cut",
            "ساعات اليوم / Daily hours", "الحالة / Status"]
    header_row(ws, r, head, [12, 26, 14, 14, 14, 14, 12, 13, 24], 30)
    r += 1
    red_first = r
    demo_red = [(spec2.D(2026, 6, 1), spec2.D(2026, 12, 1)),
                (spec2.D(2026, 9, 1), None),
                (spec2.D(2025, 1, 5), spec2.D(2025, 6, 5))]
    females = [e for e in spec2.EMPLOYEES if e[3] == "F"][:3]
    for e, (preg, deliv) in zip(females, demo_red):
        ws.cell(row=r, column=1, value=e[0])
        ws.cell(row=r, column=2, value=f'=IFERROR(INDEX(Employee_NameAR,MATCH($A{r},Employee_ID,0)),"")')
        c = ws.cell(row=r, column=3, value=preg)
        c.number_format = "yyyy-mm-dd"
        c.fill = INPUT_FILL
        c = ws.cell(row=r, column=4, value=deliv)
        c.number_format = "yyyy-mm-dd"
        c.fill = INPUT_FILL
        ws.cell(row=r, column=5, value=f'=IF($C{r}="","",EDATE($C{r},5))').number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=6, value=f'=IF($D{r}="","",EDATE($D{r},P_MATERNITY_REDUCE_POST_MONTHS))').number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=7, value=(
            f'=IF(OR($C{r}="",T_MOD_MATERNITY<>1),0,P_MATERNITY_REDUCE_HOURS)')).number_format = "0.00"
        ws.cell(row=r, column=8, value=f'=P_WORK_HOURS_DAY-$G{r}').number_format = "0.00"
        ws.cell(row=r, column=9, value=(
            f'=IF(T_MOD_MATERNITY<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF($C{r}="","NO DATA / بلا تاريخ حمل",'
            f'IF(AS_OF<$E{r},"SCHEDULED / مجدول",'
            f'IF($F{r}="","ONGOING / جارٍ",'
            f'IF(AS_OF<=$F{r},"ACTIVE / ساري","ENDED / منتهي")))))'))
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc >= 5:
                cell.fill = CALC_FILL
        r += 1
    red_last = r - 1
    # The daily ledger reads the window from these ranges, so the reduction is a
    # data row per woman, never a number typed into 13_TIMESHEET.
    reg.update({
        "MAT_RED_EMP": f"'14_LEAVE'!$A${red_first}:$A${red_last}",
        "MAT_RED_FROM": f"'14_LEAVE'!$E${red_first}:$E${red_last}",
        "MAT_RED_TO": f"'14_LEAVE'!$F${red_first}:$F${red_last}",
        "MAT_RED_CUT": f"'14_LEAVE'!$G${red_first}:$G${red_last}",
    })
    cf_equal(ws, f"I{red_first}:I{red_last}", "ACTIVE / ساري", GREEN)
    cf_equal(ws, f"I{red_first}:I{red_last}", "SCHEDULED / مجدول", AMBER)
    cf_equal(ws, f"I{red_first}:I{red_last}", "NO DATA / بلا تاريخ حمل", RED)
    r += 1
    note(ws, r, 30,
         "المادة 54 تخفض ساعة عمل يومية من الشهر السادس للحمل حتى ستة أشهر بعد الوضع. "
         "الجدول يقرأ تاريخ بدء الحمل وتاريخ الوضع لكل عاملة (مدخلات)، ويحسب بداية التخفيض EDATE(بدء الحمل, 5) "
         "ونهايته EDATE(تاريخ الوضع, MATERNITY_REDUCE_POST_MONTHS)، وقيمة التخفيض من المعامل MATERNITY_REDUCE_HOURS، "
         "فتصير ساعات اليوم = WORK_HOURS_DAY − التخفيض. الحالة تقارن تاريخ اليوم AS_OF بالنافذة، "
         "وسطر بلا تاريخ حمل يُعرض NO DATA ولا يُعد سليماً. الصفوف الثلاثة بيانات تجريبية للاختبار. | "
         "Art. 54 reduces the working day by one hour from the sixth month of pregnancy until six months after delivery. "
         "The table reads each employee's pregnancy start and delivery date as inputs, computes the window from "
         "EDATE(pregnancy,5) to EDATE(delivery, MATERNITY_REDUCE_POST_MONTHS), and takes the reduction from "
         "MATERNITY_REDUCE_HOURS, so daily hours = WORK_HOURS_DAY minus the cut. Status compares AS_OF with the window; "
         "a row with no pregnancy date shows NO DATA and is never counted as sound. The three rows are test data.")

    print_setup(ws)
    return ws
