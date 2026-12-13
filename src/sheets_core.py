"""Core layer sheets: read-me, control, labels, toggles, parameters, tax, reference, index."""
from datetime import date
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from xlsxkit import *  # noqa
import citations
import spec
import spec2

FONT_NAME = "Calibri"

PARAM_SNAPSHOT = [
    "MIN_WAGE", "MIN_HOURLY_PARTTIME", "NOSI_EE_RATE", "NOSI_ER_RATE",
    "NOSI_MIN_WAGE", "NOSI_MAX_WAGE", "TAX_PERSONAL_EXEMPTION",
    "TAX_ROUNDING_UNIT", "TAX_TIER1_MAX", "TAX_TIER2_MAX", "TAX_TIER3_MAX",
    "TAX_TIER4_MAX", "TAX_TIER5_MAX", "TAX_TIER6_MAX", "TAX_TOP_RATE", "WORK_HOURS_DAY",
    "WORK_DAYS_MONTH", "MINUTES_PER_DAY", "DAYS_PER_YEAR", "NATIONAL_ID_LENGTH",
    "L14_BOOK1_MAX", "L14_BOOK2_MAX", "L14_BOOK3_MAX", "L14_BOOK4_MAX",
    "PROBATION_MAX_MONTHS", "NOTICE_MONTHS", "CALENDAR_DAYS_MONTH", "NOTICE_FIXED_FACTOR",
    "LEAVE_YEAR1", "LEAVE_YEAR2", "LEAVE_YEAR10", "LEAVE_DISABILITY",
    "LEAVE_HAZARD_EXTRA", "LEAVE_MIN_SERVICE_MONTHS", "MATERNITY_DAYS", "MATERNITY_MAX_TIMES",
    "MATERNITY_REDUCE_HOURS", "MATERNITY_REDUCE_POST_MONTHS",
    "PATERNITY_DAYS", "CASUAL_LEAVE_DAYS",
    "TAX_RETURN_MONTHLY_DAY", "NOSI_PAYMENT_GRACE_DAYS",
    "WORK_REGS_DAYS", "INJURY_POLICE_HOURS", "INJURY_STATS_MONTHS",
    "OT_DAY_PREMIUM", "OT_NIGHT_PREMIUM", "OT_RESTDAY_MULTIPLIER",
    "ANNUAL_INCREMENT_RATE", "TRAINING_FUND_RATE", "TRAINING_FUND_MIN",
    "TRAINING_FUND_MAX", "TRAINING_FUND_THRESHOLD", "EMERGENCY_FUND_RATE",
    "EMERGENCY_FUND_THRESHOLD", "MARTYRS_FUND_RATE", "DISABILITY_QUOTA",
    "DISABILITY_THRESHOLD", "WORK_REGS_THRESHOLD", "NURSERY_THRESHOLD_FEMALES",
    "UNION_THRESHOLD", "EXPAT_QUOTA_STANDARD", "EXPAT_QUOTA_FREEZONE",
    "EOSB_MONTHS_PER_YEAR", "EOSB_MIN_SERVICE_YEARS", "EOSB_UNLAWFUL_MONTHS_PER_YEAR",
    "EOSB_ECON_FIRST_YEARS", "EOSB_ECON_FIRST5_MONTHS", "EOSB_ECON_AFTER5_MONTHS",
    "RESIGNATION_DECISION_DAYS", "RESIGNATION_WITHDRAW_DAYS",
    "DEEMED_RESIGN_CONSEC_DAYS", "DEEMED_RESIGN_TOTAL_DAYS", "WORK_HOURS_WEEK",
    "FILE_RETENTION_YEARS", "INJURY_NOTICE_HOURS",
    "SICK_TIER1_MONTHS", "SICK_TIER2_MONTHS", "SICK_TIER3_MONTHS", "SICK_PAY_RATE_T2", "SICK_PAY_RATE_T3",
    "EXPAT_RENEWAL_LEAD_DAYS", "EXPAT_CARD_FEE", "EXPAT_CARD_REPLACE_FEE",
    "EXPAT_SHORT_ASSIGN_RATE", "EXPAT_SHORT_ASSIGN_MIN", "EXPAT_SHORT_ASSIGN_MAX",
    "RECON_TOLERANCE_EGP", "PDPL_BREACH_NOTICE_HOURS", "PDPL_BREACH_SUBJECT_WORKDAYS",
    "PDPL_DSR_RESPONSE_WORKDAYS", "PDPL_ROPA_REVIEW_MONTHS",
    "LEAVE_ACCRUAL_MONTHS", "LEAVE_LIABILITY_TOLERANCE_DAYS", "LEAVE_LIABILITY_TOLERANCE_EGP",
    "IAS19_DISCOUNT_RATE", "IAS19_SALARY_GROWTH", "IAS19_TURNOVER_RATE", "IAS19_AVG_REMAINING_SERVICE",
    "SIM_SCENARIO_UP", "SIM_SCENARIO_DOWN",
    "EGP_MINOR_UNIT", "NID_CENTURY_1900", "NID_CENTURY_2000",
    "ATTENDANCE_TIME_TOLERANCE_HOURS",
]

# The control panel mirrors the full registry, so nothing can be hidden there.
CONTROL_TOGGLES = [t[0] for t in spec.TOGGLES]


def sheet_readme(wb, reg):
    ws = wb.create_sheet("00_READ_ME")
    ws.sheet_view.showGridLines = False
    # 34 points of Arabic in column B were too narrow: the justified Arabic run
    # spilled across the column edge and printed on top of the English text in
    # column C. 52 gives each language its own room.
    widths = [3, 52, 86, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    title(ws, "نظام إدارة رأس المال البشري المتكامل — مصر | Integrated Human Capital Management System — Egypt", 4)
    subtitle(ws, 2, f"الإصدار {spec.WB_VERSION} · مبني بالكامل على Excel 365 بدون أي VBA · بيانات تجريبية للتحقق · "
                    f"Workbook {spec.WB_VERSION} · 100% formula-driven · No VBA · Demo data for verification", 4, 34)

    rows = [
        ("SECTION", "1. ما هذا الملف؟ | What this workbook is"),
        ("ROW", "قاعدة بيانات موارد بشرية كاملة لشركة واحدة في القطاع الخاص المصري، تُستخدم لشركة واحدة في المرة ثم تُفرّغ وتُشحن لشركة أخرى. "
                "كل معامل تشريعي وكل مفتاح تفعيل وكل تسمية موجود في جداول بيانات قابلة للتعديل — لا توجد قيمة تشريعية مكتوبة داخل أي معادلة.",
         "A complete HR/HCM database for one Egyptian private-sector company at a time, designed to be wiped and reloaded for the next company. "
         "Every statutory value, toggle and label lives in an editable data table; no legal value is hard-coded inside a formula."),
        ("SECTION", "2. المعمارية بخمس طبقات | Five-layer architecture"),
        ("ROW", "الطبقة 1 — المرجعيات والقوانين (00–06): الأكواد الدولية، الأعياد، المعاملات المؤرخة، الشرائح الضريبية، القوائم المرجعية. لا تُمسح أبداً.",
         "Layer 1 — Reference & law (00–06): international codes, holidays, effective-dated parameters, tax brackets, reference lists. Never wiped."),
        ("ROW", "الطبقة 2 — الشركة (07–08): الملف القانوني، الفروع، الهيكل التنظيمي، تقييم الوظائف. تُفرّغ وتُملأ مرة واحدة لكل شركة.",
         "Layer 2 — Company (07–08): legal profile, branches, org structure, job evaluation. Wiped and reloaded once per company."),
        ("ROW", "الطبقة 3 — الأفراد والعلاقة التعاقدية (09–12): الهوية، العقود، التكليفات، تاريخ الأجور — كلها بنظام SCD Type 2.",
         "Layer 3 — People & contract (09–12): identity, contracts, assignments, pay history — all SCD Type 2 versioned."),
        ("ROW", "الطبقة 4 — التشغيل (13–16): الحضور، الإجازات، الرواتب، القسيمة. تُفرّغ للشركة الجديدة.",
         "Layer 4 — Operations (13–16): time, leave, payroll, payslip. Wiped for a new company."),
        ("ROW", "الطبقة 5 — الحوكمة والتحليل (17–31): الامتثال، المكتبة القانونية، معايير ISO، التحليلات، التدقيق، الشهادة.",
         "Layer 5 — Governance & analytics (17–31): compliance, legal library, ISO mapping, analytics, audit, certificate."),
        ("SECTION", "3. مفهوم «كل بند يمكن تفعيله أو إيقافه» | The 'every element can be switched on/off' concept"),
        ("ROW", "الاسم المعتمد عالمياً: Feature Flags وتُسمى أيضاً Feature Toggles (مفاتيح الميزات). وفي السياق التشريعي تُقابل: Applicability Rules / Scoping Rules "
                "(قواعد الانطباق والنطاق) — أي أن البند موجود في مكانه ومُعرّف، لكنه لا يدخل دورة التشغيل إلا إذا كان مفتاحه = Y.",
         "The standard name is Feature Flags / Feature Toggles. In a statutory context the equivalent is Applicability (Scoping) Rules: the element is fully defined "
         "and sits in its place, but only enters the operating cycle when its toggle = Y."),
        ("ROW", "التنفيذ: ورقة 03_TOGGLES تحمل مفتاحاً لكل وحدة ولكل بند أجر؛ والبوابة الفعلية = مفتاح البند × مفتاح الاعتمادية (مثلاً الإضافي لا يعمل إذا أُوقف محرك الرواتب). "
                "كل وحدة تحتوي معادلة تقرأ بوابتها، فيبقى البند معرّفاً وقابلاً للتقرير لكنه خارج الدورة عند الإيقاف.",
         "Implementation: 03_TOGGLES holds one flag per module and per pay element; the effective gate = the element flag AND its dependency flags. "
         "Every module contains formulas that read its gate, so a switched-off element stays defined and reportable but leaves the operating cycle."),
        ("SECTION", "4. الإصدارات والتقييم الزمني | Versioning and time travel"),
        ("ROW", "كل معامل قانوني صفٌّ مستقل بتاريخ سريان (من/إلى) ورقم إصدار. غيّر AS_OF_DATE في 01_CONTROL إلى أي تاريخ (مثلاً 2027-01-15) "
                "فتتحدث تلقائياً: الحد الأدنى للأجر، حدود التأمين، شرائح الضريبة، مدة الإجازة، نهاية الاختبار، مهلة الإخطار.",
         "Each statutory parameter is its own row with effective-from/to and a version number. Change AS_OF_DATE on 01_CONTROL (e.g. 2027-01-15) and the minimum wage, "
         "insurance limits, tax bands, leave entitlement, probation and notice all re-resolve automatically."),
        ("ROW", "السجلات الشخصية (عقود، تكليفات، أجور) بنظام SCD Type 2: لا يُحذف تاريخ، بل يُغلق بنهاية سريان ثم يُضاف إصدار جديد. عمود Active = 1 هو النسخة السارية في تاريخ التقييم.",
         "Person records (contracts, assignments, pay) use SCD Type 2: history is closed, never deleted, and a new version is appended. Active = 1 marks the version in force at AS_OF."),
        ("SECTION", "5. ثلاث لغات عرض | Three display views"),
        ("ROW", "غيّر VIEW_MODE بين AR / EN / BILINGUAL. ورقة 02_LABELS تحمل القاموس الكامل (مصطلح، عربي، إنجليزي، مختصر، مرجع المعيار) "
                "وعمود DISPLAY يتبدل تلقائياً؛ وقسيمة الراتب ولوحة التحكم والشهادة تتبع نفس الوضع.",
         "Switch VIEW_MODE between AR / EN / BILINGUAL. 02_LABELS holds the full dictionary (key, Arabic, English, abbreviation, standard reference) with a live DISPLAY column; "
         "the payslip, dashboard and certificate follow the same mode."),
        ("SECTION", "6. ما تم التحقق منه فعلياً | What was actually verified"),
                 ("ROW", "أُعيد حساب المصنف بمحركين مستقلين: LibreOffice 26.8.3.1 (فتح فعلي وإعادة حساب وتصدير) ومحرك معادلات Excel في Python ('formulas')، ثم قُورنت كل الخلايا التي أنتجها الاثنان. وكل ناتج رئيسي يقابله حساب Python مستقل: الضريبة، التأمينات، الإضافي، الغياب، الإجازات، نهاية الخدمة، صندوق التدريب، نسب الامتثال. تسويات الأثر الرجعي في ورقة 32_RETRO_PAY. تفاصيل الاختبارات في 29_TEST_CERT.",
         "The workbook is recalculated by two independent engines — LibreOffice 26.8.3.1 (real open, recalc and export) and the Python 'formulas' engine — and every cell both produced is compared. Each key output is also recomputed in plain Python: tax, social insurance, overtime, absence, leave, end-of-service, training fund and compliance ratios. Retroactive settlements are on 32_RETRO_PAY. Test evidence is on 29_TEST_CERT."),
        ("ROW", "حدود التحقق: Excel 365 نفسه غير متاح في بيئة البناء بلا واجهة، لذلك لم يُفتح الملف داخل Excel. فُتح وأُعيد حسابه فعلياً في LibreOffice 26.8.3.1 "
                "(0 خلية خطأ، وتصدير PDF)، مع محرك معادلات ثانٍ وفحص بنيوي لكل جدول واسم معرف وقائمة تحقق وتنسيق شرطي، وفحص بصري للشكل. راجع 31_GAP_REGISTER للحدود المتبقية.",
         "Verification limits: Excel 365 itself is not available headless, so the file was not opened inside Excel. It was really opened and recalculated in LibreOffice 26.8.3.1 "
         "(0 error cells, PDF exported), with a second formula engine, structural checks of every table, defined name, validation and conditional format, and a presentation audit. Remaining limits are listed on 31_GAP_REGISTER."),
        ("SECTION", "7. إخلاء مسئولية | Disclaimer"),
        ("ROW", "هذا نظام تشغيلي وليس استشارة قانونية. المعاملات المؤرخة مأخوذة من مصادر منشورة ومُعلَّم عليها بحالة التحقق (تمت مراجعة النص الرسمي / مصدر ثانوي / يحتاج مراجعة قانونية). "
                "قبل الاستخدام في نزاع أو تدقيق حكومي، راجع النص في الجريدة الرسمية مع مستشارك القانوني. جميع بيانات الموظفين هنا وهمية للاختبار.",
         "This is an operating system, not legal advice. Parameters carry a verification status (official text reviewed / secondary source / needs legal review). "
         "Before use in a dispute or government audit, confirm the Official Gazette text with your legal counsel. All employee data here is fictitious test data."),
        ("SECTION", "8. أين أبدأ؟ | Where to start"),
        ("ROW", "1) 01_CONTROL لتاريخ التقييم وبيانات الشركة. 2) 07_COMPANY و08_ORG للهيكل. 3) 09_EMPLOYEES ثم 10–12 للعقود والتكليفات والأجور. "
                "4) 13_TIMESHEET و14_LEAVE. 5) 15_PAYROLL ثم 16_PAYSLIP. 6) 17_COMPLIANCE و28_QA_AUDIT قبل أي قرار. 7) 31_GAP_REGISTER لخطة الإغلاق.",
         "1) 01_CONTROL for date and company. 2) 07_COMPANY and 08_ORG. 3) 09_EMPLOYEES then 10–12 for contracts, assignments, pay. 4) 13_TIMESHEET and 14_LEAVE. "
         "5) 15_PAYROLL then 16_PAYSLIP. 6) 17_COMPLIANCE and 28_QA_AUDIT before deciding. 7) 31_GAP_REGISTER for the closure plan."),
    ]
    r = 4
    for item in rows:
        if item[0] == "SECTION":
            section(ws, r, item[1], 4)
            r += 1
        else:
            c = ws.cell(row=r, column=2, value=item[1])
            c.font = Font(name=FONT_NAME, bold=True, size=9, color="1F3864")
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c2 = ws.cell(row=r, column=3, value=item[2])
            c2.font = Font(name=FONT_NAME, size=9)
            c2.alignment = Alignment(vertical="top", wrap_text=True)
            ws.row_dimensions[r].height = max(30, 12 * (1 + len(item[2]) // 95))
            r += 1
    print_setup(ws)
    return ws


def sheet_control(wb, reg):
    ws = wb.create_sheet("01_CONTROL")
    ws.sheet_view.showGridLines = False
    widths = [26, 34, 18, 16, 30, 26, 26, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    title(ws, "مركز القيادة — التاريخ والشركة واللغة والمعاملات المؤرخة | Control Tower — date, company, language, effective-dated parameters", 8)
    subtitle(ws, 2, "كل قيمة في هذا القسم مدخل واحد فقط؛ تتفرع منه كل الأوراق عبر الأسماء المعرفة. | Single source of truth. Every downstream sheet reads these through defined names.", 8)

    controls = [
        ("AS_OF_DATE", "تاريخ التقييم الزمني (Time travel)", "Evaluation date — drives every effective-dated law", spec.AS_OF, "AS_OF", "date",
         "Change to 2027-01-15 and minimum wage becomes 8,500 and NOSI limits 3,200/19,300."),
        ("PAYROLL_PERIOD_START", "بداية دورة الرواتب", "Payroll period start", spec.PAY_START, "PAY_START", "date", ""),
        ("PAYROLL_PERIOD_END", "نهاية دورة الرواتب", "Payroll period end", spec.PAY_END, "PAY_END", "date", "Attendance and overtime are aggregated for this window."),
        ("VIEW_MODE", "وضع العرض (AR / EN / BILINGUAL)", "Display mode", "BILINGUAL", "VIEW_MODE", "text", "Drives 02_LABELS display column, payslip and dashboard."),
        ("ACTIVE_COMPANY_ID", "كود الشركة النشطة", "Active company ID", spec.COMPANY_ID, "COMPANY", "text", "One company at a time. Archive before wipe."),
        ("FISCAL_YEAR", "السنة المالية", "Fiscal year", spec.FISCAL_YEAR, "FY", "int", ""),
        ("CURRENCY", "العملة", "Currency", "EGP", "CURRENCY", "text", "ISO 4217."),
        ("WORKBOOK_VERSION", "إصدار المصنف", "Workbook version", spec.WB_VERSION, "WB_VER", "text", "Semantic versioning; see 30_CHANGELOG."),
        ("LAST_VERIFIED_UTC", "آخر تحقق (UTC)", "Last verification (UTC)", "2026-12-09T12:45Z", "LAST_VER", "text", "Populated by the build/verify pipeline."),
    ]
    r = 4
    for code, ar, en, val, name, kind, note_txt in controls:
        c = ws.cell(row=r, column=1, value=code)
        c.font = Font(name=FONT_NAME, bold=True, size=9, color="1F3864")
        c.fill = PatternFill("solid", fgColor=PALE)
        c.border = BOX
        c2 = ws.cell(row=r, column=2, value=f"{ar} / {en}")
        c2.font = Font(name=FONT_NAME, size=9)
        c2.alignment = Alignment(wrap_text=True, vertical="center")
        c2.border = BOX
        v = ws.cell(row=r, column=3, value=val)
        v.font = Font(name=FONT_NAME, bold=True, size=10, color="9C0006")
        v.fill = INPUT_FILL
        v.border = BOX
        v.alignment = Alignment(horizontal="center", vertical="center")
        if kind == "date":
            v.number_format = "yyyy-mm-dd"
        if kind == "int":
            v.number_format = "0"
        if code == "VIEW_MODE":
            dv_list(ws, f"C{r}", '"AR,EN,BILINGUAL"', "Display mode")
        n = ws.cell(row=r, column=5, value=note_txt)
        n.font = Font(name=FONT_NAME, size=8, italic=True, color="595959")
        n.alignment = Alignment(wrap_text=True, vertical="center")
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        reg[name] = f"'01_CONTROL'!$C${r}"
        r += 1

    # ---- statutory snapshot ------------------------------------------------
    r = 15
    section(ws, r, "لقطة المعاملات التشريعية في تاريخ التقييم — القيمة تتغير تلقائياً بتغير AS_OF_DATE | Statutory snapshot as of AS_OF_DATE (auto-resolved from 04_PARAMS)", 8)
    r += 1
    header_row(ws, r, ["كود المعامل / Code", "الوصف / Description", "القيمة / Value", "الوحدة / Unit",
                       "السند القانوني / Legal basis", "المصدر / Source", "الإصدار / Version", "الحالة / Status"], None, 34)
    r += 1
    by_code = {}
    for p in spec.P:
        by_code.setdefault(p[0], []).append(p)
    first_param_row = r
    for code in PARAM_SNAPSHOT:
        versions = by_code.get(code)
        if not versions:
            continue
        ar, en = versions[-1][1], versions[-1][2]
        unit = versions[-1][4]
        ws.cell(row=r, column=1, value=code).font = Font(name=FONT_NAME, bold=True, size=9)
        ws.cell(row=r, column=2, value=f"{ar} / {en}").font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="center")
        f = ws.cell(row=r, column=3, value=(
            f'=IF(AND(T_SYS_TIME_TRAVEL=1,T_SYS_VERSIONING=1),'
            f'IFERROR(INDEX(Param_Value,MATCH("{code}|1",Param_Key,0)),0),'
            f'IFERROR(INDEX(Param_Value,MATCH("LATEST|{code}|"&SUMPRODUCT(MAX((Param_Code="{code}")*Param_Version)),Param_LatestKey,0)),0))'))
        f.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        f.fill = CALC_FILL
        f.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=4, value=unit).font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=5, value=versions[-1][5]).font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=5).alignment = Alignment(wrap_text=True, vertical="center")
        src = ws.cell(row=r, column=6, value=versions[-1][6])
        src.font = Font(name=FONT_NAME, size=7, color="0563C1", underline="single")
        src.hyperlink = versions[-1][6]
        vv = ws.cell(row=r, column=7, value=f'=IFERROR(SUMPRODUCT((Param_Code="{code}")*(Param_Active=1)*Param_Version),0)')
        vv.font = Font(name=FONT_NAME, size=8)
        st = ws.cell(row=r, column=8, value=f'=IF(C{r}=0,"UNRESOLVED / غير محدد","RESOLVED / محدد")')
        st.font = Font(name=FONT_NAME, size=8)
        for cc in range(1, 9):
            ws.cell(row=r, column=cc).border = BOX
            if (r - first_param_row) % 2 == 1:
                ws.cell(row=r, column=cc).fill = PatternFill("solid", fgColor=GREY) if cc != 3 else CALC_FILL
        reg["P_" + code] = f"'01_CONTROL'!$C${r}"
        r += 1
    # Registered ranges: the QA check must read the snapshot by name. A typed
    # H17:H72 broke silently the moment a parameter was appended.
    reg["Param_Snapshot_Code"] = f"'01_CONTROL'!$A${first_param_row}:$A${r-1}"
    reg["Param_Snapshot_Status"] = f"'01_CONTROL'!$H${first_param_row}:$H${r-1}"
    cf_formula(ws, f"H{first_param_row}:H{r-1}", f'H{first_param_row}="UNRESOLVED / غير محدد"', RED)
    r += 1

    # ---- toggles -----------------------------------------------------------
    section(ws, r, "مفاتيح التفعيل النشطة (Feature Flags) — كل بند يمكن إدخاله أو إخراجه من الدورة | Active feature flags (full registry on 03_TOGGLES)", 8)
    r += 1
    header_row(ws, r, ["كود المفتاح / Toggle", "الوصف / Description", "مفعّل؟ / Enabled", "الوحدة / Owner module",
                       "الاعتمادية / Depends on", "إلزامي قانوناً / Legal", "الأثر عند الإيقاف / Effect when off", "الحالة / State"], None, 30)
    r += 1
    toggle_first = r
    toggle_by_code = {t[0]: t for t in spec.TOGGLES}
    for code in CONTROL_TOGGLES:
        t = toggle_by_code.get(code)
        if not t:
            continue
        ws.cell(row=r, column=1, value=code).font = Font(name=FONT_NAME, bold=True, size=8)
        ws.cell(row=r, column=2, value=f"{t[1]} / {t[2]}").font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="center")
        f = ws.cell(row=r, column=3, value=f'=IFERROR(INDEX(Toggle_Flag,MATCH(A{r},Toggle_Code,0)),0)')
        f.fill = CALC_FILL
        f.alignment = Alignment(horizontal="center")
        f.font = Font(name=FONT_NAME, bold=True, size=10)
        ws.cell(row=r, column=4, value=t[3]).font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=5, value=t[5] or "—").font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=6, value="YES" if t[6] else "No").font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=7, value=t[8]).font = Font(name=FONT_NAME, size=7)
        ws.cell(row=r, column=7).alignment = Alignment(wrap_text=True, vertical="center")
        st = ws.cell(row=r, column=8, value=f'=IF(C{r}=1,"IN CYCLE / داخل الدورة","DEFINED, OUT / معرف خارج الدورة")')
        st.font = Font(name=FONT_NAME, size=7)
        for cc in range(1, 9):
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    cf_equal(ws, f"C{toggle_first}:C{r-1}", 0, AMBER)
    cf_equal(ws, f"C{toggle_first}:C{r-1}", 1, GREEN)
    r += 1

    # ---- KPIs --------------------------------------------------------------
    section(ws, r, "مؤشرات لحظية | Live KPIs (recalculated from the data layer)", 8)
    r += 1
    header_row(ws, r, ["المؤشر / KPI", "القيمة / Value", "الوحدة / Unit", "طريقة الاحتساب / Calculation", "", "", "", ""], None, 24)
    r += 1
    kpi_start = r
    kpis = [
        ("عدد الموظفين النشطين", "Active headcount", f'=COUNTIF(Employee_Status,"Active")', "headcount", "COUNTIF on 09_EMPLOYEES status"),
        ("إجمالي الأجر الإجمالي الشهري", "Total monthly gross", "=SUM(Payroll_Gross)", "EGP", "SUM of 15_PAYROLL gross"),
        ("إجمالي تكلفة صاحب العمل", "Total employer cost", "=SUM(Payroll_EmployerCost)", "EGP", "Gross + employer NOSI + statutory funds"),
        ("إجمالي الصافي المستحق", "Total net pay", "=SUM(Payroll_Net)", "EGP", "Sum of net pay"),
        ("إجمالي التأمينات (حصة العامل)", "Total employee NOSI", "=SUM(Payroll_NosiEE)", "EGP", ""),
        ("إجمالي التأمينات (حصة صاحب العمل)", "Total employer NOSI", "=SUM(Payroll_NosiER)", "EGP", ""),
        ("إجمالي الضريبة المستقطعة", "Total tax withheld", "=SUM(Payroll_Tax)", "EGP", ""),
        ("مؤشرات الامتثال المستوفاة", "Compliance controls met", '=COUNTIF(Compliance_Status,"COMPLIANT")&" / "&COUNTA(Compliance_Indicator)', "ratio", "17_COMPLIANCE"),
        ("مفتاح تفعيل = نعم", "Enabled toggles", '=COUNTIF(Toggle_Flag,1)&" / "&COUNTA(Toggle_Code)', "ratio", "03_TOGGLES"),
        ("فحوص الجودة الناجحة", "QA checks passed", '=COUNTIF(QA_Result,"PASS")&" / "&COUNTA(QA_Check)', "ratio", "28_QA_AUDIT"),
        ("اختبارات التحقق الناجحة", "Verification tests passed", '=COUNTIF(Test_Result,"PASS")&" / "&COUNTA(Test_ID)', "ratio", "29_TEST_CERT"),
        ("مخالفات الحد الأدنى للأجر", "Minimum-wage breaches", '=COUNTIF(Payroll_MinWageFlag,"BREACH")', "employees", "As of AS_OF_DATE"),
        ("نسبة العمالة الأجنبية", "Expat ratio", '=IFERROR(COUNTIF(Employee_Nationality,"<>EG")/COUNTIF(Employee_Status,"Active"),0)', "%", "Quota check on 17_COMPLIANCE"),
        ("وضع التقييم الزمني", "Temporal mode", '=IF(AND(T_SYS_TIME_TRAVEL=1,T_SYS_VERSIONING=1),"EFFECTIVE-DATED / مؤرخ","LATEST-ONLY / الأحدث فقط")', "mode", "SYS_TIME_TRAVEL + SYS_VERSIONING"),
        ("حماية المعادلات", "Formula protection", '=IF(T_SYS_LOCK_FORMULAS=1,"LOCKED / مقفول","OPEN / مفتوح")', "mode", "SYS_LOCK_FORMULAS"),
    ]
    for ar, en, formula, unit, calc in kpis:
        ws.cell(row=r, column=1, value=f"{ar} / {en}").font = Font(name=FONT_NAME, size=9)
        ws.cell(row=r, column=2, value=formula).font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        ws.cell(row=r, column=2).fill = CALC_FILL
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=unit).font = Font(name=FONT_NAME, size=8)
        ws.cell(row=r, column=4, value=calc).font = Font(name=FONT_NAME, size=8, italic=True, color="595959")
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        for cc in range(1, 9):
            ws.cell(row=r, column=cc).border = BOX
        if unit == "%":
            ws.cell(row=r, column=2).number_format = "0.0%"
        elif unit in ("EGP", "headcount"):
            ws.cell(row=r, column=2).number_format = "#,##0.00"
        r += 1
    note(ws, r + 1, 8, "ملاحظة: قيم الخلايا أعلاه معادلات حقيقية؛ بعد أي تعديل في البيانات أعد الحساب بـ F9. | All KPI cells are live formulas; press F9 after editing data.")
    print_setup(ws)
    ws.freeze_panes = "A4"
    return ws


def sheet_labels(wb, reg):
    ws = wb.create_sheet("02_LABELS")
    title(ws, "قاموس المصطلحات ثلاثي الأوجه — عربي / إنجليزي / ثنائي | Terminology dictionary with three display views", 7)
    subtitle(ws, 2, "المفتاح ثابت (يُستخدم في المعادلات) والوصف يتبدل حسب VIEW_MODE في 01_CONTROL. | The key is stable for formulas; the display text follows VIEW_MODE.", 7)

    # preview block
    section(ws, 4, "معاينة فورية للوضع المختار | Live preview of the selected view", 7)
    ws.cell(row=5, column=1, value="VIEW_MODE =").font = Font(name=FONT_NAME, bold=True, size=9)
    ws.cell(row=5, column=2, value="=VIEW_MODE").font = Font(name=FONT_NAME, bold=True, size=11, color="9C0006")
    ws.cell(row=5, column=2).fill = INPUT_FILL
    ws.cell(row=7, column=1, value="العنوان المعروض | Displayed title:").font = Font(name=FONT_NAME, bold=True, size=9)
    ws.cell(row=7, column=2, value='=IF(VIEW_MODE="AR","نظام إدارة الموارد البشرية المتكامل",IF(VIEW_MODE="EN","Integrated Human Capital Management System","نظام إدارة الموارد البشرية المتكامل / Integrated Human Capital Management System"))').font = Font(name=FONT_NAME, size=10, color="1F3864")

    hdr = ["المفتاح / Key", "العربية / Arabic", "English", "ثنائي / Bilingual", "الاختصار / Abbreviation",
           "المرجع المعياري / Standard reference", "العرض الحالي / Current display"]
    header_row(ws, 9, hdr, [26, 40, 44, 60, 14, 26, 60], 36)
    r = 10
    for key, ar, en, abbr, std in spec.LABELS:
        ws.cell(row=r, column=1, value=key)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        ws.cell(row=r, column=4, value=f'=B{r}&" / "&C{r}')
        ws.cell(row=r, column=5, value=abbr)
        ws.cell(row=r, column=6, value=std)
        ws.cell(row=r, column=7, value=f'=IF(VIEW_MODE="AR",B{r},IF(VIEW_MODE="EN",C{r},D{r}))')
        for cc in range(1, 8):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=9)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 3, 4, 6, 7)))
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r].height = 20
        r += 1
    make_table(ws, f"A9:G{r-1}", "tblLabels")
    reg["Label_Key"] = "'02_LABELS'!$A$10:$A$200"
    reg["Label_Display"] = f"'02_LABELS'!$G$10:$G${r-1}"
    note(ws, r + 1, 7, "ثلاثة أوجه: AR يعرض العربية فقط، EN يعرض الإنجليزية فقط، BILINGUAL يعرض «عربي / English». القاموس هو المرجع الوحيد للتسميات؛ لا تُكتب تسمية داخل معادلة.")
    print_setup(ws)
    ws.freeze_panes = "A10"
    return ws


def sheet_toggles(wb, reg):
    """Feature-toggle registry: one row per module AND one row per pay element.
    Every module contains formulas that read its gate, so a switched-off element
    stays defined and reportable but leaves the operating cycle. The effective
    gate = element flag AND its dependency flags (e.g. overtime does not run if
    MOD_PAYROLL is off).
    """
    ws = wb.create_sheet("03_TOGGLES")
    title(ws, "سجل مفاتيح التفعيل (Feature Flags / Feature Toggles) — كل بند معرّف ويمكن إدخاله أو إخراجه من الدورة | Feature-flag registry: every element defined and switchable in or out of the cycle", 12)
    subtitle(ws, 2, "Enabled = Y يُدخل البند في الدورة التشغيلية؛ N يُبقيه معرّفاً ومُبلغاً عنه بأثر صفر. البوابة الفعلية = المفتاح × مفاتيح الاعتمادية. | Feature-flag registry; the effective gate = own switch AND every dependency switch.", 12)
    hdr = ["كود المفتاح / Toggle code", "العربية", "English", "الوحدة / Module", "مفعّل؟ / Enabled",
           "الاعتمادية / Depends on", "إلزامي قانوناً / Legal requirement", "النطاق / Scope",
           "ملاحظة / Note", "Flag (1/0)", "أين يُقرأ / Consumed by", "البوابة الفعلية / Effective gate"]
    header_row(ws, 4, hdr, [30, 40, 50, 14, 12, 24, 12, 14, 40, 10, 40, 14], 40)
    last = 4 + len(spec.TOGGLES)
    r = 5
    for code, ar, en, module, default, dep, legal, scope, note_txt in spec.TOGGLES:
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        ws.cell(row=r, column=4, value=module)
        e = ws.cell(row=r, column=5, value="Y" if default else "N")
        e.fill = INPUT_FILL
        e.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=6, value=dep)
        ws.cell(row=r, column=7, value="YES" if legal else "No")
        ws.cell(row=r, column=8, value=scope)
        ws.cell(row=r, column=9, value=note_txt)
        f = ws.cell(row=r, column=10, value=f'=IF(E{r}="Y",1,0)')
        f.fill = CALC_FILL
        f.alignment = Alignment(horizontal="center")
        # Truthful consumption map: the build fills this from the real formulas.
        ws.cell(row=r, column=11, value="")
        # Effective gate = own switch AND every dependency switch (Applicability Rules).
        g = ws.cell(row=r, column=12, value=(
            f'=IF(E{r}<>"Y",0,IF(F{r}="",1,'
            f'IFERROR(INDEX($J$5:$J${last},MATCH(F{r},$A$5:$A${last},0)),0)))'))
        g.fill = CALC_FILL
        g.alignment = Alignment(horizontal="center")
        for cc in range(1, 13):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 3, 9, 11)))
        r += 1
    make_table(ws, f"A4:L{r-1}", "tblToggles")
    dv_list(ws, f"E5:E{r-1}", '"Y,N"', "Feature toggle", "Y = in the cycle, N = defined but out of the cycle.")
    cf_equal(ws, f"E5:E{r-1}", "N", AMBER)
    cf_equal(ws, f"E5:E{r-1}", "Y", GREEN)
    cf_equal(ws, f"L5:L{r-1}", 0, AMBER)
    cf_equal(ws, f"L5:L{r-1}", 1, GREEN)
    reg["Toggle_Code"] = f"'03_TOGGLES'!$A$5:$A${r-1}"
    reg["Toggle_Flag"] = f"'03_TOGGLES'!$L$5:$L${r-1}"
    reg["Toggle_Gate"] = f"'03_TOGGLES'!$L$5:$L${r-1}"
    reg["Toggle_Consumed"] = f"'03_TOGGLES'!$K$5:$K${r-1}"
    reg["Toggle_Enabled"] = f"'03_TOGGLES'!$E$5:$E${r-1}"
    # flag names consumed by formulas resolve to the effective (dependency-aware) gate
    for i, t in enumerate(spec.TOGGLES):
        reg["T_" + t[0]] = f"'03_TOGGLES'!$L${5+i}"
    note(ws, r + 1, 12, "الاسم المعتمد عالمياً لهذه الفكرة: Feature Flags / Feature Toggles. وفي السياق التشريعي: Applicability (Scoping) Rules. "
                        "الفارق المهم: الإيقاف لا يحذف البند ولا يمنع التقرير عنه، بل يُخرجه من دورة الاحتساب فقط.")
    print_setup(ws)
    ws.freeze_panes = "A5"
    return ws


def sheet_params(wb, reg):
    ws = wb.create_sheet("04_PARAMS")
    title(ws, "الموسوعة الرقمية المؤرخة للمعاملات التشريعية — كل قيمة بصف مستقل وتاريخ سريان وإصدار وسند | Effective-dated statutory parameter encyclopaedia: value, window, version, legal basis", 16)
    subtitle(ws, 2, f"{len(spec.P)} صفاً مؤرخاً · لا hardcoding: كل معادلة تقرأ من هنا عبر Param_Value/Param_Key · تنبيه: لا تُحذف الصفوف القديمة، أضف إصداراً جديداً وأغلق القديم.", 14)
    hdr = ["كود المعامل / Parameter", "العربية", "English", "القيمة / Value", "الوحدة / Unit",
           "السند القانوني / Legal basis", "المصدر / Source URL", "ساري من / From", "ساري إلى / To",
           "الإصدار / Version", "المفتاح المرتبط / Toggle", "نشط؟ / Active", "مفتاح البحث / Lookup key", "الحالة / Status",
           "مفتاح الأحدث / Latest key", "الاستشهاد المرتبط / Bound citation"]
    header_row(ws, 4, hdr, [30, 42, 46, 14, 22, 42, 46, 12, 12, 8, 26, 8, 34, 12, 30, 22], 42)
    r = 5
    for p in spec.P:
        code, ar, en, val, unit, basis, url, frm, to, ver, tog = p
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        v = ws.cell(row=r, column=4, value=val)
        if isinstance(val, float) and val < 1:
            v.number_format = "0.0000"
        else:
            v.number_format = "#,##0.00"
        ws.cell(row=r, column=5, value=unit)
        ws.cell(row=r, column=6, value=basis)
        u = ws.cell(row=r, column=7, value=url)
        u.hyperlink = url
        u.font = Font(name=FONT_NAME, size=7, color="0563C1", underline="single")
        f = ws.cell(row=r, column=8, value=frm)
        f.number_format = "yyyy-mm-dd"
        t = ws.cell(row=r, column=9, value=to)
        t.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=10, value=ver)
        ws.cell(row=r, column=11, value=tog)
        a = ws.cell(row=r, column=12, value=f'=IF(AND(H{r}<=AS_OF,I{r}>=AS_OF),1,0)')
        a.fill = CALC_FILL
        a.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=13, value=f'=A{r}&"|"&L{r}')
        s = ws.cell(row=r, column=14, value=f'=IF(L{r}=1,"ACTIVE / ساري","HISTORICAL / تاريخي")')
        # Latest-version lookup key: used when SYS_TIME_TRAVEL is switched off.
        ws.cell(row=r, column=15, value=(
            f'="LATEST|"&A{r}&"|"&J{r}'))  # per-row version: MATCH then hits the newest row, not the first
        # Instrument-scoped citation: the ids this row relies on, resolved against
        # 18_LEGAL by the auditor. Empty means the basis is not a statutory article.
        ws.cell(row=r, column=16, value=", ".join(citations.CITES.get((code, ver), ())) or None)
        for cc in range(1, 17):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 3, 6, 16)))
        if ver > 1:
            for cc in range(1, 17):
                ws.cell(row=r, column=cc).fill = PatternFill("solid", fgColor="F2F2F2")
        r += 1
    last = r - 1
    make_table(ws, f"A4:P{last}", "tblParams")
    cf_equal(ws, f"L5:L{last}", 1, GREEN)
    reg["Param_Code"] = f"'04_PARAMS'!$A$5:$A${last}"
    reg["Param_AR"] = f"'04_PARAMS'!$B$5:$B${last}"
    reg["Param_Value"] = f"'04_PARAMS'!$D$5:$D${last}"
    reg["Param_Unit"] = f"'04_PARAMS'!$E$5:$E${last}"
    reg["Param_From"] = f"'04_PARAMS'!$H$5:$H${last}"
    reg["Param_To"] = f"'04_PARAMS'!$I$5:$I${last}"
    reg["Param_Version"] = f"'04_PARAMS'!$J$5:$J${last}"
    reg["Param_Active"] = f"'04_PARAMS'!$L$5:$L${last}"
    reg["Param_Key"] = f"'04_PARAMS'!$M$5:$M${last}"
    reg["Param_LatestKey"] = f"'04_PARAMS'!$O$5:$O${last}"
    reg["Param_Citation"] = f"'04_PARAMS'!$P$5:$P${last}"
    # Policy knobs resolved by name (and therefore fully versioned/effective-dated), never as literals.
    for _code in ("PERF_GOALS_WEIGHT", "PERF_COMP_WEIGHT", "PERF_RATING_A", "PERF_RATING_B", "PERF_RATING_C",
                  "DOSSIER_COMPLETE", "DOSSIER_PARTIAL", "LEAVE_SENIOR_YEARS", "LEAVE_AGE_10", "ISO_LTI_BASE_HOURS"):
        reg["C_" + _code] = f'SUMPRODUCT((Param_Code="{_code}")*(Param_Active=1)*Param_Value)'
    note(ws, last + 2, 15, "قاعدة الإضافة: عند صدور تشريع جديد لا تعدّل صفاً قديماً؛ أضف صفاً بنفس الكود وتاريخ سريان جديد ورقم إصدار +1، وأغلق الصف السابق بتاريخ سريان ينتهي قبل الجديد. "
                          "هكذا يظل النظام قادراً على إعادة إنتاج أي شهر سابق (reproducibility).")
    print_setup(ws)
    ws.freeze_panes = "A5"
    return ws


def sheet_tax(wb, reg):
    ws = wb.create_sheet("05_TAX")
    title(ws, "شرائح ضريبة الدخل على المرتبات — جداول مؤرخة بست شرائح | Personal income tax brackets (Law 91/2005 Art. 8, as amended by Law 7/2024)", 8)
    subtitle(ws, 2, "تُطبَّق على الوعاء السنوي الصافي بعد الإعفاء الشخصي 20,000 ج والخصم التأميني، ويُقرَّب لأسفل لأقرب 10 جنيهات. القاعدة: يُختار العمود بالوعاء نفسه، وفوق 600,000 ج تسقط الشريحة الصفرية من كامل الدخل لا من الزيادة فقط، ثم تسقط 10% فوق 700,000 و15% فوق 800,000 و20% فوق 900,000، وفوق 1,200,000 يُفرض 25% على أول 1,200,000 و27.5% على ما زاد. | Applied to annual net taxable income after the EGP 20,000 exemption and employee NOSI, rounded down to EGP 10. Falling-bracket rule: the column is chosen by the income itself; above 600,000 the nil band is withdrawn from the whole income (not just the excess), 10% falls above 700,000, 15% above 800,000, 20% above 900,000, and above 1,200,000 the first 1,200,000 is taxed at 25% with 27.5% on the excess.", 8)

    section(ws, 4, "أولاً: جدول الشرائح (يُختار آلياً حسب الوعاء السنوي) | Tier selection table", 8)
    header_row(ws, 5, ["Tier / الشريحة", "From / من", "To / إلى", "التسمية / Label", "ملاحظة / Note"], [10, 16, 18, 30, 60], 26)
    r = 6
    for tier, frm, to, label in spec.TAX_TIERS:
        ws.cell(row=r, column=1, value=tier)
        # The tier ceilings live in 04_PARAMS only. This table reads them, so a
        # change to the law is made once and cannot drift between two copies.
        frm_cell = 0 if tier == 1 else f'=C{r-1}+P_EGP_MINOR_UNIT'
        to_cell = f'=P_TAX_TIER{tier}_MAX'
        ws.cell(row=r, column=2, value=frm_cell).number_format = "#,##0.00"
        ws.cell(row=r, column=3, value=to_cell).number_format = "#,##0"
        ws.cell(row=r, column=4, value=label)
        ws.cell(row=r, column=5, value="أعلى شريحة تفقد كل الشرائح الأدنى تدريجياً" if tier == 6 else ("الجدول الأساسي" if tier == 1 else "تُسحب أدنى الشرائح تدريجياً"))
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=9)
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    tier_last = r - 1
    make_table(ws, f"A5:E{tier_last}", "tblTaxTiers")
    reg["TaxTier_Tier"] = f"'05_TAX'!$A$6:$A${tier_last}"
    reg["TaxTier_From"] = f"'05_TAX'!$B$6:$B${tier_last}"
    reg["TaxTier_To"] = f"'05_TAX'!$C$6:$C${tier_last}"

    section(ws, tier_last + 2, "ثانياً: حدود الشرائح ونسبها لكل جدول | Brackets per tier", 8)
    hr = tier_last + 3
    header_row(ws, hr, ["Tier / الشريحة", "Lower / من", "Upper / إلى", "Rate / النسبة", "الوصف / Description"], [10, 18, 18, 12, 50], 24)
    r = hr + 1
    for tier, lo, hi, rate in spec.TAX_BRACKETS:
        ws.cell(row=r, column=1, value=tier)
        ws.cell(row=r, column=2, value=lo).number_format = "#,##0"
        ws.cell(row=r, column=3,
                value=(hi if hi < 1e11 else '=P_TAX_TIER6_MAX')).number_format = "#,##0"
        ws.cell(row=r, column=4, value=rate).number_format = "0.0%"
        ws.cell(row=r, column=5, value=f"شريحة {int(rate*1000)/10}% للجزء من {lo:,.0f} إلى {hi:,.0f}" if hi < 1e11 else f"شريحة {int(rate*1000)/10}% لما زاد على {lo:,.0f}")
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=9)
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    b_last = r - 1
    make_table(ws, f"A{hr}:E{b_last}", "tblTaxBrackets")
    reg["TaxB_Tier"] = f"'05_TAX'!$A${hr+1}:$A${b_last}"
    reg["TaxB_Lower"] = f"'05_TAX'!$B${hr+1}:$B${b_last}"
    reg["TaxB_Upper"] = f"'05_TAX'!$C${hr+1}:$C${b_last}"
    reg["TaxB_Rate"] = f"'05_TAX'!$D${hr+1}:$D${b_last}"

    # self-test block proving the engine
    r = b_last + 2
    section(ws, r, "ثالثاً: برهان المحرك — أمثلة محسوبة داخل الورقة | Engine proof: worked examples computed in-sheet", 8)
    r += 1
    header_row(ws, r, ["الوعاء السنوي الصافي / Net annual", "الشريحة / Tier", "الضريبة السنوية / Annual tax",
                       "الشهرية / Monthly", "إعادة حساب مستقلة / Independent recomputation",
                       "الفحص / Check", "ملاحظة / Note"], [22, 12, 20, 16, 26, 12, 56], 34)
    r += 1
    examples = [240000, 480000, 600000, 650000, 750000, 850000, 1000000, 1500000]
    for amt in examples:
        ws.cell(row=r, column=1, value=amt).number_format = "#,##0"
        ws.cell(row=r, column=2, value=f'=SUMPRODUCT((A{r}>=TaxTier_From)*(A{r}<=TaxTier_To)*TaxTier_Tier)')
        ws.cell(row=r, column=3, value=f'=SUMPRODUCT((TaxB_Tier=B{r})*(A{r}>TaxB_Lower)*((A{r}<TaxB_Upper)*(A{r}-TaxB_Lower)+(A{r}>=TaxB_Upper)*(TaxB_Upper-TaxB_Lower))*TaxB_Rate)').number_format = "#,##0.00"
        ws.cell(row=r, column=4, value=f'=ROUND(C{r}/12,2)').number_format = "#,##0.00"
        # Second, algebraically different path to the same statutory tax: the
        # cumulative tax of every bracket below, plus rate x slice inside the
        # containing bracket. Two paths agree only if the bracket table has no
        # gap, no overlap and the right rate on the right band.
        ws.cell(row=r, column=5, value=(
            f'=SUMPRODUCT((TaxB_Tier=B{r})*(TaxB_Upper<A{r})*(TaxB_Upper-TaxB_Lower)*TaxB_Rate)'
            f'+SUMPRODUCT((TaxB_Tier=B{r})*(A{r}>=TaxB_Lower)*(A{r}<=TaxB_Upper)*TaxB_Rate)'
            f'*(A{r}-SUMPRODUCT((TaxB_Tier=B{r})*(A{r}>=TaxB_Lower)*(A{r}<=TaxB_Upper)*TaxB_Lower))')).number_format = "#,##0.00"
        ws.cell(row=r, column=6, value=f'=IF(AND(ABS(C{r}-E{r})<1,B{r}>0),"OK","FAIL")')
        ws.cell(row=r, column=7, value="مساران مختلفان لنفس الشرائح: مجموع الشرائح المقصوصة (C) مقابل التراكم حتى الشريحة + شريحة الجزء (E); أي فجوة أو تداخل أو نسبة في غير موضعها تُظهر FAIL")
        for cc in range(1, 8):
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=9)
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    ws.cell(row=r + 1, column=1, value="أعلى نسبة / Top rate")
    ws.cell(row=r + 1, column=2, value='=IF(MAX(TaxB_Rate)=P_TAX_TOP_RATE,"OK","FAIL")')
    ws.cell(row=r + 2, column=1, value="حدود الشرائح / Tier ceilings")
    ws.cell(row=r + 2, column=2, value=(
        '=IF(AND(C6=P_TAX_TIER1_MAX,C7=P_TAX_TIER2_MAX,C8=P_TAX_TIER3_MAX,'
        'C9=P_TAX_TIER4_MAX,C10=P_TAX_TIER5_MAX),"OK","FAIL")'))
    note(ws, r + 4, 8, "مصدر الشرائح: قانون الضريبة على الدخل 91/2005 المادة 8 كما استُبدلت بالقانون 7/2024، وأكد القانون 151/2026 عدم تعديلها. "
                       "الإعفاء الشخصي 20,000 جنيه (المادة 13). المصدر: PwC Worldwide Tax Summaries — Egypt (تحديث 2026).")
    print_setup(ws)
    return ws


def _add_block(ws, row, title_txt, headers, data, prefix, reg, colnames, widths=None, ncols=None):
    section(ws, row, title_txt, ncols or len(headers))
    r = row + 1
    header_row(ws, r, headers, widths, 30)
    r += 1
    first = r
    for item in data:
        for ci, val in enumerate(item, start=1):
            c = ws.cell(row=r, column=ci, value=val)
            c.font = Font(name=FONT_NAME, size=9)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci == 2 and isinstance(val, str) and len(val) > 18))
        r += 1
    last = r - 1
    if prefix:
        for ci, cname in enumerate(colnames, start=1):
            reg[f"{prefix}_{cname}"] = f"'{ws.title}'!${get_column_letter(ci)}${first}:${get_column_letter(ci)}${last}"
    return r + 1, first, last


def sheet_ref(wb, reg):
    ws = wb.create_sheet("06_REF")
    title(ws, "القوائم المرجعية المعتمدة — أكواد دولية وتصنيفات وقوائم منسدلة | Controlled reference lists (ISO codes, classifications, drop-down sources)", 11)
    subtitle(ws, 2, "كل قائمة منسدلة في المصنف تقرأ من هنا؛ لا توجد قائمة مكتوبة داخل خلية. | Every drop-down in the workbook reads from these ranges.", 11)

    r = 4
    r, _, _ = _add_block(ws, r, "الدول والجنسيات | Countries & nationalities (ISO 3166-1 alpha-2 / alpha-3)",
                         ["Code", "العربية", "English", "Alpha-3", "Region", "Currency", "Local?"],
                         spec2.COUNTRIES, "Country", reg, ["Code", "AR", "EN", "Alpha3", "Region", "Currency", "Local"],
                         [10, 22, 28, 10, 16, 12, 8], 7)

    r, _, _ = _add_block(ws, r, "المحافظات المصرية | Egyptian governorates (NID digits 9-10)",
                         ["Code", "العربية", "English", "Classification"],
                         spec2.GOVERNORATES, "Gov", reg, ["Code", "AR", "EN", "Class"],
                         [10, 22, 26, 16], 4)

    r, _, _ = _add_block(ws, r, "الحالة الاجتماعية | Marital status",
                         ["Code", "العربية", "English"], spec2.MARITAL, "Marital", reg, ["Code", "AR", "EN"],
                         [10, 20, 20], 3)

    r, _, _ = _add_block(ws, r, "أنواع العقود | Contract types (Law 14/2025)",
                         ["Code", "العربية", "English", "EOSB eligible (1/0)"],
                         spec2.CONTRACT_TYPES, "Contract", reg, ["Code", "AR", "EN", "EOSB"],
                         [10, 30, 30, 10], 4)

    r, _, _ = _add_block(ws, r, "أنماط العمل | Work patterns (Law 14/2025 Art. 117)",
                         ["Code", "العربية", "English", "Hours/day", "Days/week"],
                         spec2.WORK_PATTERNS, "Pattern", reg, ["Code", "AR", "EN", "Hours", "Days"],
                         [10, 28, 24, 10, 10], 5)

    r, _, _ = _add_block(ws, r, "الدرجات وتقييم الوظائف | Grades & job evaluation (Hay/Mercer points)",
                         ["Code", "العربية", "English", "Points from", "Points to", "Salary min", "Salary max"],
                         spec2.GRADES, "Grade", reg, ["Code", "AR", "EN", "PFrom", "PTo", "Min", "Max"],
                         [10, 32, 32, 10, 10, 12, 12], 7)

    r, _, _ = _add_block(ws, r, "العائلات الوظيفية | Job families (ISCO-08 aligned)",
                         ["Code", "العربية", "English", "ISCO major group"],
                         spec2.JOB_FAMILIES, "Family", reg, ["Code", "AR", "EN", "ISCO"],
                         [10, 26, 30, 12], 4)

    r, _, _ = _add_block(ws, r, "أنواع الإجازات | Leave types",
                         ["Code", "العربية", "English", "Paid (1/0)", "Counts from annual (1/0)"],
                         spec2.LEAVE_TYPES, "Leave", reg, ["Code", "AR", "EN", "Paid", "FromAnnual"],
                         [10, 24, 24, 10, 14], 5)

    r, _, _ = _add_block(ws, r, "عناصر الأجر ومعالجتها الضريبية والتأمينية | Pay elements: tax & insurance treatment",
                         ["Code", "العربية", "English", "Taxable (1/0)", "Insurable (1/0)", "Statutory (1/0)"],
                         spec2.PAY_ELEMENTS, "PayEl", reg, ["Code", "AR", "EN", "Taxable", "Insurable", "Statutory"],
                         [10, 26, 24, 10, 10, 10], 6)

    r, _, _ = _add_block(ws, r, "أسباب انتهاء الخدمة | Separation reasons",
                         ["Code", "العربية", "English", "Category"],
                         spec2.SEPARATION_REASONS, "Sep", reg, ["Code", "AR", "EN", "Category"],
                         [10, 28, 30, 14], 4)

    r, _, _ = _add_block(ws, r, "أنواع مستندات الملف | Employee dossier document types",
                         ["Code", "العربية", "English", "Mandatory (1/0)", "Legal basis"],
                         spec2.DOC_TYPES, "Doc", reg, ["Code", "AR", "EN", "Mandatory", "Basis"],
                         [10, 36, 40, 10, 20], 5)

    # holidays block
    holidays = [
        ("2026-01-07", "عيد الميلاد المجيد", "Coptic Christmas", "Official"),
        ("2026-01-25", "عيد الشرطة", "Police Day", "Official"),
        ("2026-03-20", "عيد الفطر (تقديري)", "Eid Al Fitr (approx.)", "Official"),
        ("2026-04-13", "شم النسيم", "Sham El Nessim", "Official"),
        ("2026-04-25", "عيد تحرير سيناء", "Sinai Liberation Day", "Official"),
        ("2026-05-01", "عيد العمال", "Labour Day", "Official"),
        ("2026-05-27", "عيد الأضحى (تقديري)", "Eid Al Adha (approx.)", "Official"),
        ("2026-06-16", "رأس السنة الهجرية (تقديري)", "Islamic New Year (approx.)", "Official"),
        ("2026-06-30", "ثورة 30 يونيو", "June 30 Revolution", "Official"),
        ("2026-07-23", "ثورة 23 يوليو", "July 23 Revolution", "Official"),
        ("2026-08-25", "المولد النبوي (تقديري)", "Prophet's Birthday (approx.)", "Official"),
        ("2026-10-06", "عيد القوات المسلحة", "Armed Forces Day", "Official"),
    ]
    r, _, _ = _add_block(ws, r, "الأعياد الرسمية 2026 (تقديرية للتواريخ الهجرية) | Official holidays 2026 (lunar dates approximate)",
                         ["Date", "العربية", "English", "Type"],
                         holidays, "Holiday", reg, ["Date", "AR", "EN", "Type"],
                         [12, 32, 34, 12], 4)
    # Hijri decree records (G-20 closure)
    decrees = [
        ("2025-06-26", "رأس السنة الهجرية (قرار كابتنالي)", "Islamic New Year (Cabinet decree)", "Decree"),
        ("2026-06-18", "رأس السنة الهجرية (قرار رئيس الوزراء)", "Islamic New Year (Prime Minister decree)", "Decree"),
    ]
    r, _, _ = _add_block(ws, r, "سجلات قرارات الهجرية | Hijri decree records",
                         ["Date", "العربية", "English", "Type"],
                         decrees, "Decree", reg, ["Date", "AR", "EN", "Type"],
                         [12, 32, 34, 12], 4)
    note(ws, r, 11, "التواريخ الهجرية في جدول الأعياد تقديرية، أما تواريخ رأس السنة الهجرية فموثقة بسجلات القرارات الهجرية (قرار كابتنالي وقرار رئيس الوزراء). الأعياد تُستخدم في حساب أيام العمل والإجازة.")
    print_setup(ws)
    return ws


def sheet_index(wb, reg):
    ws = wb.create_sheet("99_INDEX")
    title(ws, f"فهرس التنقل — {len(wb.sheetnames)} ورقة عمل | Navigation index — {len(wb.sheetnames)} worksheets", 5)
    subtitle(ws, 2, "اضغط اسم الورقة للانتقال إليها. ارجع إلى 00_READ_ME بعد تفريغ الملف أو تحميله لشركة أخرى. | Click a sheet name to jump to it. Return to 00_READ_ME after wiping or loading another company.", 5)
    header_row(ws, 4, ["#", "الورقة / Sheet", "الطبقة / Layer", "الغرض / Purpose", "عدد الصفوف / Rows"], [6, 30, 14, 90, 14], 26)
    r = 5
    for i, name in enumerate(wb.sheetnames, start=1):
        # The index lists itself last: a map that omits its own sheet is not a map.
        ws.cell(row=r, column=1, value=i)
        c = ws.cell(row=r, column=2, value=name)
        c.hyperlink = f"#'{name}'!A1"
        c.font = Font(name=FONT_NAME, size=9, color="0563C1", underline="single")
        ws.cell(row=r, column=3, value=name[:2] if name[:2].isdigit() else "—")
        purposes = {
            "00_READ_ME": "الدليل والمنهجية وإخلاء المسئولية | Guide, method, disclaimer",
            "01_CONTROL": "التاريخ والشركة واللغة ولقطة المعاملات والمؤشرات | Date, company, language, snapshot, KPIs",
            "02_LABELS": "قاموس المصطلحات ثلاثي الأوجه — كل مصطلح له Display حي يتبدل AR / EN / BILINGUAL | Three-view terminology dictionary, live DISPLAY per term",
            "03_TOGGLES": "مفاتيح التفعيل — كل ذرة يمكن إدخالها أو إخراجها من الدورة | Feature toggles — every atom switchable in or out of the cycle",
            "04_PARAMS": "المعاملات التشريعية المؤرخة — كل ذرة بمن/إلى وإصدار | Effective-dated statutory parameters, every atom with from/to & version",
            "05_TAX": "شرائح الضريبة والجداول التصاعدية | Tax brackets and tier tables",
            "06_REF": "القوائم المرجعية والأكواد الدولية | Reference lists and ISO codes",
            "07_COMPANY": "الملف القانوني للشركة والفروع | Company legal profile and branches",
            "08_ORG": "الهيكل التنظيمي وتقييم الوظائف | Org structure and job evaluation",
            "09_EMPLOYEES": "السجل الرئيسي للأفراد والهوية | Person master and identity",
            "10_CONTRACTS": "إصدارات العقود SCD2 | Contract versions (SCD2)",
            "11_ASSIGNMENTS": "إصدارات التكليف الوظيفي SCD2 | Assignment versions (SCD2)",
            "12_PAY_HISTORY": "تاريخ الأجور SCD2 | Pay history (SCD2)",
            "13_TIMESHEET": "الحضور والانصراف والإضافي اليومي | Daily time, overtime, absence",
            "14_LEAVE": "أرصدة الإجازات والاستحقاق | Leave entitlement and balances",
            "15_PAYROLL": "محرك الرواتب الشهري الكامل | Full monthly payroll engine",
            "16_PAYSLIP": "قسيمة الراتب الفردية | Individual payslip",
            "17_COMPLIANCE": "سجل الامتثال والنصاب القانوني | Statutory compliance register",
            "18_LEGAL": "المكتبة القانونية مادة بمادة | Article-level legal library",
            "19_STANDARDS": "خريطة معايير ISO والممارسات | ISO and practice mapping",
            "20_ISO30414": "مؤشرات رأس المال البشري | Human capital metrics",
            "21_RECRUITMENT": "التوظيف وقياساته | Recruitment and metrics",
            "22_PERFORMANCE": "الأداء ومصفوفة 9-Box | Performance and 9-box",
            "23_TRAINING": "التدريب والعائد على الاستثمار | Training and ROI",
            "24_RELATIONS": "الجزاءات والتظلمات والسلامة | Discipline, grievances, OSH",
            "25_OFFBOARDING": "إنهاء الخدمة والمستحقات | Offboarding and settlement",
            "26_EXPATS": "الأجانب والتراخيص والسقف | Expats, permits, quota",
            "27_DOCS": "اكتمال الملف وانتهاء المستندات | Dossier completeness and expiry",
            "28_QA_AUDIT": "التدقيق الآلي لجودة البيانات | Automated data-quality audit",
            "29_TEST_CERT": "اختبارات التحقق والشهادة | Verification tests and certificate",
            "30_CHANGELOG": "سجل إصدارات المصنف | Workbook release history",
            "31_GAP_REGISTER": "سجل الفجوات وخطة الإغلاق | Gap register and closure plan",
            "40_COMPANY_RESET": "خريطة تفريغ الشركة — ما يُمسح وما يبقى عند إعادة الاستخدام لشركة أخرى | Company reset map: what to clear and what to keep",
            "36_SHIFTS": "تعريف الورديات وسجل التناوب وفحوص التغطية | Shift catalogue, roster and coverage checks",
            "32_RETRO_PAY": "تسويات الأجر بأثر رجعي | Retroactive pay settlements",
            "33_PAY_RUNS": "سجل الرواتب الشهرية (لكل موظف/شهر) | Monthly payroll runs register (per employee/month)",
            "34_PAY_RECON": "مطابقة الدفع والتوريد عبر الأطراف | Payment and remittance reconciliation",
            "35_PDPL": "سجلات حماية البيانات الشخصية (RoPA/اختراق/طلبات/DPO) | PDPL operational records (RoPA, breach, requests, DPO)",
            "37_CUSTODY_LOANS": "العهد والأصول والسلف والقروض كدورة حياة ومطابقة الاستقطاع | Asset custody, loans, instalments and the payroll tie-out",
            "38_ATTENDANCE": "بصمات الأجهزة — استيراد، وردية مشتقة، ومطابقة مع سجل الوقت والورديات | Device punches — import, derived shift, tie-out to the time ledger and roster",
            "02A_VIEW_AR": "عرض عربي كامل لكل عمود في كل جدول (مرجع تحقق للترجمة) | Full Arabic view of every table column (translation check reference)",
            "02B_VIEW_EN": "عرض إنجليزي كامل لكل عمود في كل جدول (مرجع تحقق للترجمة) | Full English view of every table column (translation check reference)",
            "99_INDEX": "فهرس التنقل هذا — خريطة كل ورقة وطبقتها وغرضها | This navigation index — every sheet, its layer and purpose",
        }
        # A blank purpose is a phantom structure. Refuse to build instead.
        if name not in purposes:
            raise RuntimeError(f"99_INDEX: no purpose declared for sheet {name}")
        purpose = purposes[name]
        ws.cell(row=r, column=4, value=purpose)
        try:
            target_last = max(int(wb[name].max_row), 50) + 200
        except Exception:
            target_last = 500
        ws.cell(row=r, column=5, value=f"=COUNTA('{name}'!A1:A{target_last})")
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=9)
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    print_setup(ws)
    return ws
