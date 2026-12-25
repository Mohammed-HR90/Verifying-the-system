"""Operational modules: recruitment, performance, training, relations, offboarding, expats, documents."""
from datetime import date, datetime
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from xlsxkit import *  # noqa
import spec
import spec2

FONT_NAME = "Calibri"


def _table(ws, start_row, headers, widths, rows, name, fmts=None, height=32):
    header_row(ws, start_row, headers, widths, height)
    r = start_row + 1
    for row in rows:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci in (2, 3) and isinstance(v, str)))
            if fmts and ci in fmts:
                c.number_format = fmts[ci]
        r += 1
    last = r - 1
    make_table(ws, f"A{start_row}:{get_column_letter(len(headers))}{last}", name)
    return r, last


def sheet_recruitment(wb, reg):
    ws = wb.create_sheet("21_RECRUITMENT")
    title(ws, "التوظيف وتتبع المتقدمين — قياس زمن الشغل وتكلفة التوظيف ومصادر الاستقطاب | Recruitment / ATS: time-to-fill, cost-per-hire, source effectiveness (ISO 30405)", 14)
    subtitle(ws, 2, "كل وظيفة لها طلب موظف مسجل بميزانية ودرجة؛ والمرشحون يمرون بمراحل محددة. المؤشرات تُحسب من الجدولين. | Every vacancy has a requisition with budget and grade; candidates move through defined stages.", 14)

    section(ws, 3, "أولاً: طلبات التوظيف | Requisitions", 14)
    headers = ["كود الطلب / Req", "الوظيفة / Position", "الوحدة / Org", "الدرجة / Grade", "الميزانية / Budget EGP",
               "تاريخ الفتح / Opened", "تاريخ الإغلاق / Closed", "الحالة / Status", "عدد المعينين / Hires",
               "تكلفة التوظيف / Cost EGP", "المصدر / Source", "داخلي؟ / Internal", "زمن الشغل / Days", "ملاحظة / Note"]
    header_row(ws, 4, headers, [11, 30, 11, 8, 14, 11, 11, 12, 10, 12, 16, 9, 10, 24], 40)
    rows = [
        ("REQ-001", "Senior Accountant", "FIN-01", "G4", 18000, date(2026, 1, 10), date(2026, 3, 1), "Closed", 1, 12000, "LinkedIn", "N", "", ""),
        ("REQ-002", "Software Engineer", "IT-01", "G4", 38000, date(2026, 2, 1), date(2026, 4, 15), "Closed", 1, 18000, "Referral", "N", "", ""),
        ("REQ-003", "HR Specialist", "HR-01", "G4", 16000, date(2026, 3, 5), date(2026, 5, 20), "Closed", 1, 9000, "Wuzzuf", "N", "", ""),
        ("REQ-004", "Production Supervisor", "OPS-02", "G5", 14000, date(2026, 4, 1), date(2026, 6, 10), "Closed", 1, 7500, "Internal", "Y", "", ""),
        ("REQ-005", "Data Analyst", "IT-01", "G4", 17000, date(2026, 5, 15), date(2026, 7, 30), "Closed", 1, 11000, "LinkedIn", "N", "", ""),
        ("REQ-006", "HSE Specialist", "HSE-01", "G4", 18000, date(2026, 6, 1), date(2026, 8, 12), "Closed", 1, 13500, "Bayt", "N", "", ""),
        ("REQ-007", "Maintenance Engineer", "ENG-01", "G4", 22000, date(2026, 7, 1), date(2026, 9, 25), "Closed", 1, 16000, "Referral", "N", "", ""),
        ("REQ-008", "Sales Specialist", "SAL-01", "G5", 12000, date(2026, 8, 1), date(2026, 10, 5), "Closed", 1, 8000, "Wuzzuf", "N", "", ""),
        ("REQ-009", "Payroll Specialist", "HR-02", "G4", 20000, date(2026, 9, 1), date(2026, 11, 1), "Closed", 1, 10500, "Internal", "Y", "", ""),
        ("REQ-010", "Quality Engineer", "ENG-01", "G4", 19500, date(2026, 9, 15), date(2026, 11, 20), "Closed", 1, 12500, "LinkedIn", "N", "", ""),
        ("REQ-011", "Marketing Specialist", "SAL-03", "G5", 14000, date(2026, 10, 1), None, "Open", 0, 6000, "Wuzzuf", "N", "", "قيد البحث"),
        ("REQ-012", "IT Support Specialist", "IT-01", "G5", 15000, date(2026, 10, 10), None, "Open", 0, 4000, "Referral", "N", "", ""),
        ("REQ-013", "Operations Coordinator", "OPS-01", "G5", 13000, date(2026, 11, 1), None, "Open", 0, 2500, "LinkedIn", "N", "", ""),
        ("REQ-014", "Finance Manager", "FIN-01", "G2", 42000, date(2026, 11, 5), None, "On hold", 0, 0, "Executive search", "N", "", "بانتظار الموافقة"),
    ]
    r = 5
    for row in rows:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci in (6, 7):
                c.number_format = "yyyy-mm-dd"
            if ci in (5, 10):
                c.number_format = "#,##0"
        ws.cell(row=r, column=13, value=f'=IF(G{r}="","OPEN",G{r}-F{r})')
        ws.cell(row=r, column=13).fill = CALC_FILL
        ws.cell(row=r, column=13).alignment = Alignment(horizontal="center")
        r += 1
    last = r - 1
    make_table(ws, f"A4:M{last}", "tblRequisitions")
    cf_equal(ws, f"H5:H{last}", "Open", AMBER)
    cf_equal(ws, f"H5:H{last}", "Closed", GREEN)
    reg.update({
        "Req_ID": f"'21_RECRUITMENT'!$A$5:$A${last}",
        "Req_Status": f"'21_RECRUITMENT'!$H$5:$H${last}",
        "Req_Hires": f"'21_RECRUITMENT'!$I$5:$I${last}",
        "Req_Cost": f"'21_RECRUITMENT'!$J$5:$J${last}",
        "Req_TimeToFill": f"'21_RECRUITMENT'!$M$5:$M${last}",
        "Req_Source": f"'21_RECRUITMENT'!$K$5:$K${last}",
    })

    r = last + 3
    section(ws, r, "ثانياً: مسار المرشحين | Candidate pipeline", 14)
    r += 1
    headers2 = ["كود المرشح / Candidate", "الطلب / Req", "الاسم / Name", "المصدر / Source", "تاريخ التقديم / Applied",
                "مرحلة / Stage", "المقابلة / Interview score", "العرض / Offer EGP", "الحالة / Status", "أيام منذ التقديم / Days"]
    header_row(ws, r, headers2, [12, 10, 26, 14, 11, 12, 12, 12, 10, 12], 32)
    r += 1
    rows2 = []
    names = ["محمد حسن", "سارة علي", "أحمد فتحي", "نورهان يوسف", "كريم سمير", "هالة محمود", "عمرو خالد",
             "رانيا إبراهيم", "طارق منصور", "دعاء صابر", "ياسمين فؤاد", "حسام الدين", "شريف عادل", "منال حسن", "أيمن رشاد"]
    stages = ["Screening", "Interview", "Technical", "Offer", "Hired", "Rejected"]
    for i, nm in enumerate(names):
        req = f"REQ-{(i % 14) + 1:03d}"
        rows2.append((f"CAN-{i+1:03d}", req, nm, ["LinkedIn", "Referral", "Wuzzuf", "Bayt", "Direct"][i % 5],
                      date(2026, 10, 1 + i), stages[i % 6], 60 + (i * 7) % 35,
                      [12000, 17000, 22000, 15000, 38000][i % 5], ["Active", "Active", "Hired", "Rejected", "Active"][i % 5], ""))
    r0 = r
    for row in rows2:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci == 5:
                c.number_format = "yyyy-mm-dd"
            if ci in (8,):
                c.number_format = "#,##0"
        ws.cell(row=r, column=10, value=f'=AS_OF-E{r}')
        ws.cell(row=r, column=10).fill = CALC_FILL
        r += 1
    make_table(ws, f"A{r0-1}:J{r-1}", "tblCandidates")
    note(ws, r + 1, 14, "مؤشرات: زمن الشغل = تاريخ الإغلاق − تاريخ الفتح؛ تكلفة التوظيف لكل معين؛ نسبة الإشغال الداخلي = الطلبات الداخلية / الإجمالي. "
                        "هذه هي مؤشرات ISO 30414 A.8 المرتبطة بالتوظيف.")
    print_setup(ws)
    return ws


def sheet_performance(wb, reg):
    ws = wb.create_sheet("22_PERFORMANCE")
    title(ws, "إدارة الأداء ومصفوفة المواهب 9-Box والتعاقب الوظيفي | Performance, 9-box calibration and succession", 16)
    subtitle(ws, 2, "النتيجة المرجحة = 60% أهداف + 40% كفاءات؛ والمربع يُحدد آلياً من الأداء × الإمكانات. | Weighted score = 60% goals + 40% competencies; the 9-box cell is derived automatically.", 16)
    headers = ["الموظف / Emp", "الاسم / Name", "الدرجة / Grade", "الوحدة / Org", "أهداف / Goals %",
               "كفاءات / Competencies %", "النتيجة / Weighted %", "التقييم / Rating", "الإمكانات / Potential",
               "المربع / 9-Box", "التصنيف / Label", "خليفة جاهز؟ / Ready successor", "ملاحظة / Note"]
    header_row(ws, 4, headers, [12, 26, 8, 11, 8, 8, 9, 10, 10, 10, 26, 10, 30], 44)
    r = 5
    vals_goals = [88, 92, 78, 85, 70, 95, 90, 82, 96, 74, 80, 86, 76, 91, 84, 79, 68, 87, 81, 72, 89, 83, 71, 90, 86, 77, 93, 85, 80, 73]
    vals_pot = ["High", "High", "Medium", "High", "Medium", "High", "High", "Medium", "High", "Low",
                "Medium", "Medium", "Medium", "High", "Medium", "Medium", "Low", "High", "Medium", "Medium",
                "High", "Medium", "Low", "High", "Medium", "Medium", "High", "Medium", "Medium", "Low"]
    potentials = ["High", "Medium", "Low"]
    ready = ["Y", "N", "N", "Y", "N", "Y", "Y", "N", "Y", "N", "N", "N", "N", "Y", "N", "N", "N", "Y", "N", "N", "Y", "N", "N", "Y", "N", "N", "Y", "N", "N", "N"]
    for i, e in enumerate(spec2.EMPLOYEES):
        ws.cell(row=r, column=1, value=e[0])
        ws.cell(row=r, column=2, value=e[2])
        ws.cell(row=r, column=3, value=e[17])
        ws.cell(row=r, column=4, value=e[18])
        # Cycle the demo scales instead of indexing them by position: a new
        # employee must never crash the build or shift every other score.
        g = vals_goals[i % len(vals_goals)]
        c = vals_goals[(i + 1) % len(vals_goals)]
        # The header says "%": show the percent sign, not a bare 88.0.
        ws.cell(row=r, column=5, value=g).number_format = '0.0"%"'
        ws.cell(row=r, column=6, value=c).number_format = '0.0"%"'
        ws.cell(row=r, column=7,
                value=f'=ROUND(E{r}*C_PERF_GOALS_WEIGHT+F{r}*C_PERF_COMP_WEIGHT,1)').number_format = '0.0"%"'
        ws.cell(row=r, column=8, value=f'=IF(G{r}>=C_PERF_RATING_A,"A — Outstanding",IF(G{r}>=C_PERF_RATING_B,"B — Exceeds",IF(G{r}>=C_PERF_RATING_C,"C — Meets","D — Below")))')
        ws.cell(row=r, column=9, value=vals_pot[i % len(vals_pot)])
        ws.cell(row=r, column=10, value=f'=IF(AND(LEFT(H{r},1)="A",I{r}="High"),"9 — Star",IF(AND(LEFT(H{r},1)="A",I{r}="Medium"),"8 — High potential",IF(AND(LEFT(H{r},1)="A",I{r}="Low"),"7 — Expert",IF(AND(LEFT(H{r},1)="B",I{r}="High"),"6 — Growth",IF(AND(LEFT(H{r},1)="B",I{r}="Medium"),"5 — Core",IF(AND(LEFT(H{r},1)="B",I{r}="Low"),"4 — Solid",IF(AND(LEFT(H{r},1)="C",I{r}="High"),"3 — Enigma",IF(AND(LEFT(H{r},1)="C",I{r}="Medium"),"2 — Average","1 — Risk"))))))))')
        ws.cell(row=r, column=11, value=f'=IF(LEFT(J{r},1)="9","نجم — احتفظ ورقّي",IF(LEFT(J{r},1)="8","إمكانات عالية — طوّر",IF(LEFT(J{r},1)="6","نمو — وسّع المسئولية",IF(LEFT(J{r},1)="5","أساسي — حافظ",IF(LEFT(J{r},1)="1","خطر — خطة تحسين","مراجعة")))))')
        ws.cell(row=r, column=12, value=ready[i % len(ready)])
        # A declared note column left blank in every row is an empty structure;
        # the note now follows the row's own 9-box result and successor answer.
        ws.cell(row=r, column=13, value=(
            f'=IF(LEFT($J{r},1)="1","خطة تحسين أداء خلال 30 يوماً / PIP within 30 days",'
            f'IF(AND(LEFT($H{r},1)="A",$L{r}="Y"),"مرشح للترقية / promotion candidate",'
            f'IF($L{r}="Y","خليفة جاهز — يراجع مع الإدارة / successor ready","لا إجراء / no action")))'))
        for cc in range(1, 14):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc in (5, 6):
                cell.number_format = '0.0"%"'
                cell.fill = INPUT_FILL
            if cc in (7, 8, 10, 11):
                cell.fill = CALC_FILL
        r += 1
    last = r - 1
    make_table(ws, f"A4:M{last}", "tblPerformance")
    dv_list(ws, f"I5:I{last}", '"High,Medium,Low"', "Potential rating")
    dv_list(ws, f"L5:L{last}", '"Y,N"', "Ready now successor")
    cf_equal(ws, f"I5:I{last}", "High", GREEN)
    cf_equal(ws, f"I5:I{last}", "Low", AMBER)
    reg.update({
        "Perf_Emp": f"'22_PERFORMANCE'!$A$5:$A${last}",
        "Perf_Score": f"'22_PERFORMANCE'!$G$5:$G${last}",
        "Perf_Box": f"'22_PERFORMANCE'!$J$5:$J${last}",
        "Succession_Ready": f"'22_PERFORMANCE'!$L$5:$L${last}",
    })
    reg["Succession_Role"] = f"'22_PERFORMANCE'!$A$5:$A${last}"

    r = last + 3
    section(ws, r, "مصفوفة 9-Box — عدّ الموظفين في كل مربع | 9-box distribution", 16)
    r += 1
    header_row(ws, r, ["الأداء ↓ / الإمكانات →", "High", "Medium", "Low", "الإجمالي"], [26, 16, 16, 16, 14], 26)
    r += 1
    grades = [("A — Outstanding", "9 — Star", "8 — High potential", "7 — Expert"),
              ("B — Exceeds", "6 — Growth", "5 — Core", "4 — Solid"),
              ("C — Meets", "3 — Enigma", "2 — Average", "1 — Risk")]
    for gname, c1, c2, c3 in grades:
        ws.cell(row=r, column=1, value=gname).font = Font(name=FONT_NAME, size=9, bold=True)
        ws.cell(row=r, column=2, value=f'=COUNTIF(Perf_Box,"{c1}")')
        ws.cell(row=r, column=3, value=f'=COUNTIF(Perf_Box,"{c2}")')
        ws.cell(row=r, column=4, value=f'=COUNTIF(Perf_Box,"{c3}")')
        ws.cell(row=r, column=5, value=f'=SUM(B{r}:D{r})')
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).border = BOX
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=9)
        r += 1
    note(ws, r + 1, 16, "ملاحظة: 9-Box أداة معايرة بشرية وليست قراراً آلياً؛ المعادلة تُصنّف فقط ولا تستبدل لجنة المواهب. "
                        "التغطية في التعاقب = عدد الوظائف الحرجة التي لها خليفة جاهز / إجمالي الوظائف الحرجة (ISO 30414 A.9).")

    # ---- G-18: more than one cycle a year --------------------------------
    # One annual score cannot show a trend, and a mid-year goal reset has nowhere
    # to live. Two dated half-year cycles per employee, each with its own weighted
    # score, its calibration adjustment (the part a human committee owns) and a
    # derived band. The adjustment is the only typed number; everything else is a
    # formula, and the calibration log records why the adjustment was made.
    r = r + 4
    section(ws, r, "دورات الأداء النصف سنوية والمعايرة | Half-year performance cycles and calibration", 16)
    r += 1
    header_row(ws, r, ["الدورة / Cycle", "من / From", "إلى / To", "الأوزان / Weights",
                       "لجنة المعايرة / Calibration panel", "الحالة / Status"],
               [14, 12, 12, 22, 34, 18], 30)
    r += 1
    cyc_first = r
    cycles = [("2026-H1", date(2026, 1, 1), date(2026, 6, 30), "Goals " + "60% / Competencies 40%", "HR + Line + Executive"),
              ("2026-H2", date(2026, 7, 1), date(2026, 12, 31), "Goals 60% / Competencies 40%", "HR + Line + Executive")]
    for cid, start, end, weights, panel in cycles:
        ws.cell(row=r, column=1, value=cid)
        c = ws.cell(row=r, column=2, value=start); c.number_format = "yyyy-mm-dd"
        c = ws.cell(row=r, column=3, value=end); c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=4, value=weights)
        ws.cell(row=r, column=5, value=panel)
        ws.cell(row=r, column=6, value=f'=IF(T_MOD_SUCCESSION<>1,"OUT OF CYCLE / خارج الدورة",IF(AS_OF<B{r},"NOT STARTED / لم تبدأ",IF(AS_OF>C{r},"CLOSED / مغلقة","OPEN / مفتوحة")))')
        for cc in range(1, 7):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8); cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (4, 5)))
            if cc == 6: cell.fill = CALC_FILL
        r += 1
    cyc_last = r - 1
    make_table(ws, f"A{cyc_first-1}:F{cyc_last}", "tblPerfCycles")
    reg["PerfCycle_ID"] = f"'22_PERFORMANCE'!$A${cyc_first}:$A${cyc_last}"
    reg["PerfCycle_State"] = f"'22_PERFORMANCE'!$F${cyc_first}:$F${cyc_last}"

    r = cyc_last + 3
    header_row(ws, r, ["الموظف / Emp", "الدورة / Cycle", "أهداف / Goals %", "كفاءات / Competencies %",
                       "النتيجة / Weighted %", "تعديل المعايرة / Calibration ±", "النهائي / Final %",
                       "التقييم / Band", "سبب التعديل / Calibration reason",
                       "في السجل الرئيسي؟ / In employee master"],
               [11, 12, 9, 9, 9, 10, 9, 14, 40, 10], 40)
    r += 1
    cyc_row_first = r
    for ci, (cid, *_rest) in enumerate(cycles):
        for i, e in enumerate(spec2.EMPLOYEES):
            goals = vals_goals[(i + ci * 5) % len(vals_goals)]
            comp = vals_goals[(i + ci * 5 + 3) % len(vals_goals)]
            adj = 3 if (i + ci) % 7 == 0 else (-2 if (i + ci) % 11 == 0 else 0)
            ws.cell(row=r, column=1, value=e[0])
            ws.cell(row=r, column=2, value=cid)
            ws.cell(row=r, column=3, value=goals).number_format = '0.0"%"'
            ws.cell(row=r, column=4, value=comp).number_format = '0.0"%"'
            ws.cell(row=r, column=5,
                    value=f'=ROUND(C{r}*C_PERF_GOALS_WEIGHT+D{r}*C_PERF_COMP_WEIGHT,1)').number_format = '0.0"%"'
            ws.cell(row=r, column=6, value=adj)
            ws.cell(row=r, column=7, value=f'=ROUND(E{r}+F{r},1)').number_format = '0.0"%"'
            ws.cell(row=r, column=8, value=f'=IF(G{r}>=C_PERF_RATING_A,"A",IF(G{r}>=C_PERF_RATING_B,"B",IF(G{r}>=C_PERF_RATING_C,"C","D")))')
            ws.cell(row=r, column=9, value="" if adj == 0 else "معايرة عبر المديرين — توحيد التوزيع / cross-manager calibration")
            # Helper column J: 1 when the scored employee exists in the master.
            # LC-03 counts it with COUNTIFS instead of an array SUMPRODUCT.
            ws.cell(row=r, column=10, value=(
                f'=IF($A{r}="","",IF(COUNTIF(Employee_ID,$A{r})>0,1,0))'))
            for cc in range(1, 11):
                cell = ws.cell(row=r, column=cc)
                cell.font = Font(name=FONT_NAME, size=8); cell.border = BOX
                if cc in (3, 4, 6): cell.fill = INPUT_FILL
                if cc in (5, 7, 8, 10): cell.fill = CALC_FILL
            r += 1
    cyc_row_last = r - 1
    make_table(ws, f"A{cyc_row_first-1}:J{cyc_row_last}", "tblPerfScores")
    dv_list(ws, f"F{cyc_row_first}:F{cyc_row_last}", '"-5,-2,0,2,3,5"', "Calibration adjustment")
    cf_equal(ws, f"H{cyc_row_first}:H{cyc_row_last}", "A", GREEN)
    cf_equal(ws, f"H{cyc_row_first}:H{cyc_row_last}", "D", RED)
    reg["PerfCycle_Emp"] = f"'22_PERFORMANCE'!$A${cyc_row_first}:$A${cyc_row_last}"
    reg["PerfScore_Cycle"] = f"'22_PERFORMANCE'!$B${cyc_row_first}:$B${cyc_row_last}"
    reg["PerfCycle_Final"] = f"'22_PERFORMANCE'!$G${cyc_row_first}:$G${cyc_row_last}"
    reg["PerfCycle_Band"] = f"'22_PERFORMANCE'!$H${cyc_row_first}:$H${cyc_row_last}"
    reg["PerfCycle_InMaster"] = f"'22_PERFORMANCE'!$J${cyc_row_first}:$J${cyc_row_last}"

    r = cyc_row_last + 2
    section(ws, r, "ملخص الدورات — المتوسط والاتجاه | Cycle summary: average and trend", 16)
    r += 1
    for cid, *_ in cycles:
        ws.cell(row=r, column=1, value=cid).font = Font(name=FONT_NAME, size=9, bold=True)
        ws.cell(row=r, column=2, value=f'=IFERROR(ROUND(AVERAGEIF(PerfScore_Cycle,$A{r},PerfCycle_Final),1),0)').number_format = "0.0"
        ws.cell(row=r, column=3, value=f'=COUNTIFS(PerfScore_Cycle,$A{r},PerfCycle_Band,"A")')
        ws.cell(row=r, column=4, value=f'=COUNTIFS(PerfScore_Cycle,$A{r},PerfCycle_Band,"D")')
        for cc in range(1, 5):
            cell = ws.cell(row=r, column=cc); cell.border = BOX; cell.font = Font(name=FONT_NAME, size=9)
            if cc > 1: cell.fill = CALC_FILL
        r += 1
    ws.cell(row=r, column=1, value="الاتجاه (دورة − سابقة) / Trend").font = Font(name=FONT_NAME, size=9, bold=True)
    ws.cell(row=r, column=2, value=f'=ROUND(B{r-1}-B{r-2},1)').number_format = "0.0"
    ws.cell(row=r, column=2).fill = CALC_FILL
    reg["PerfCycle_Trend"] = f"'22_PERFORMANCE'!$B${r}"
    r += 1

    # ---- G-19: succession readiness matrix -------------------------------
    # "Ready successor Y/N" on the master row answered half the question: it did
    # not say which positions are critical, who the second successor is, how ready
    # each one is, or what would happen to the position if the incumbent left
    # tomorrow. This matrix answers all four, and derives the single-point-of-
    # failure flag and the ISO 30414 A.9 coverage ratio from the rows themselves.
    r = r + 3
    section(ws, r, "مصفوفة التعاقب — الوظائف الحرجة والخلفاء والجاهزية | Succession matrix: critical roles, successors and readiness", 16)
    r += 1
    header_row(ws, r, ["الوظيفة الحرجة / Critical role", "شاغلها / Incumbent", "الخليفة الأول / Successor 1",
                       "جاهزية 1 / Readiness 1", "الخليفة الثاني / Successor 2", "جاهزية 2 / Readiness 2",
                       "خطر الفراغ / Vacancy risk", "خطة التطوير / Development action", "الحالة / Coverage"],
               [26, 12, 12, 14, 12, 14, 12, 40, 20], 44)
    r += 1
    succ_first = r
    succ_rows = [
        ("مدير الهندسة / Engineering Manager", "EMP-007", "EMP-016", "1-2 years", "EMP-028", "3+ years", "High", "خطة إحلال: مسار قيادي + تكليف مؤقت بمشروع كامل"),
        ("مدير الموارد البشرية / HR Manager", "EMP-001", "EMP-006", "Ready now", "EMP-011", "1-2 years", "High", "تدوير على وحدتين + شهادة CIPD"),
        ("مدير المالية / Finance Manager", "EMP-002", "EMP-010", "1-2 years", "EMP-021", "3+ years", "High", "إشراف على الإقفال الشهري لمدة ستة أشهر"),
        ("مدير التشغيل / Operations Manager", "EMP-003", "EMP-012", "Ready now", "EMP-019", "1-2 years", "Medium", "قيادة مشروع تحسين إنتاجية"),
        ("مدير الجودة / Quality Manager", "EMP-004", "EMP-022", "1-2 years", "—", "Not assessed", "High", "تعيين خليفة ثانٍ أو ترشيح داخلي قبل 2027-Q2"),
        ("رئيس الحسابات / Chief Accountant", "EMP-009", "EMP-015", "Ready now", "EMP-024", "1-2 years", "Medium", "توسيع الصلاحيات المالية تدريجياً"),
        ("مدير السلامة / HSE Manager", "EMP-014", "EMP-020", "1-2 years", "EMP-030", "3+ years", "High", "دبلوم سلامة + تدريب ميداني"),
        ("مدير تقنية المعلومات / IT Manager", "EMP-018", "EMP-027", "Ready now", "—", "Not assessed", "Medium", "خطة استقطاب احتياطية للمنصب"),
    ]
    for role, inc, s1, r1, s2, r2, risk, plan in succ_rows:
        ws.cell(row=r, column=1, value=role)
        ws.cell(row=r, column=2, value=inc)
        ws.cell(row=r, column=3, value=s1)
        ws.cell(row=r, column=4, value=r1)
        ws.cell(row=r, column=5, value=s2)
        ws.cell(row=r, column=6, value=r2)
        ws.cell(row=r, column=7, value=risk)
        ws.cell(row=r, column=8, value=plan)
        ws.cell(row=r, column=9, value=(
            f'=IF(T_MOD_SUCCESSION<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF(COUNTIF(C{r}:E{r},"—")=2,"NO SUCCESSOR / بلا خليفة",'
            f'IF(OR(D{r}="Ready now",F{r}="Ready now"),"READY NOW / جاهز الآن","DEVELOPING / قيد التطوير")))'))
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8); cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (1, 8, 9)))
            if cc in (9, 7): cell.fill = CALC_FILL
        r += 1
    succ_last = r - 1
    make_table(ws, f"A{succ_first-1}:I{succ_last}", "tblSuccession")
    dv_list(ws, f"D{succ_first}:D{succ_last}", '"Ready now,1-2 years,3+ years,Not assessed"', "Successor 1 readiness")
    dv_list(ws, f"F{succ_first}:F{succ_last}", '"Ready now,1-2 years,3+ years,Not assessed"', "Successor 2 readiness")
    dv_list(ws, f"G{succ_first}:G{succ_last}", '"High,Medium,Low"', "Vacancy risk")
    cf_equal(ws, f"I{succ_first}:I{succ_last}", "READY NOW / جاهز الآن", GREEN)
    cf_equal(ws, f"I{succ_first}:I{succ_last}", "NO SUCCESSOR / بلا خليفة", RED)
    reg["Succ_Position"] = f"'22_PERFORMANCE'!$A${succ_first}:$A${succ_last}"
    reg["Succ_Readiness"] = f"'22_PERFORMANCE'!$I${succ_first}:$I${succ_last}"
    reg["Succ_Risk"] = f"'22_PERFORMANCE'!$G${succ_first}:$G${succ_last}"

    r = succ_last + 2
    ws.cell(row=r, column=1, value="الوظائف الحرجة / Critical roles").font = Font(name=FONT_NAME, size=9, bold=True)
    ws.cell(row=r, column=2, value=f"=COUNTA(Succ_Position)")
    ws.cell(row=r, column=2).fill = CALC_FILL
    reg["Succ_Total"] = f"'22_PERFORMANCE'!$B${r}"
    r += 1
    ws.cell(row=r, column=1, value="لها خليفة جاهز الآن / With a ready-now successor").font = Font(name=FONT_NAME, size=9, bold=True)
    ws.cell(row=r, column=2, value=f'=COUNTIF(Succ_Readiness,"READY NOW*")')
    ws.cell(row=r, column=2).fill = CALC_FILL
    reg["Succ_ReadyNow"] = f"'22_PERFORMANCE'!$B${r}"
    r += 1
    ws.cell(row=r, column=1, value="التغطية / Coverage (ISO 30414 A.9)").font = Font(name=FONT_NAME, size=9, bold=True)
    ws.cell(row=r, column=2, value=f'=IFERROR(COUNTIF(Succ_Readiness,"READY NOW*")/COUNTA(Succ_Position),0)').number_format = "0.0%"
    ws.cell(row=r, column=2).fill = CALC_FILL
    reg["Succ_Coverage"] = f"'22_PERFORMANCE'!$B${r}"
    r += 1
    ws.cell(row=r, column=1, value="نقاط فشل أحادية / Single points of failure").font = Font(name=FONT_NAME, size=9, bold=True)
    c = ws.cell(row=r, column=2, value=f'=COUNTIF(Succ_Readiness,"NO SUCCESSOR*")')
    c.fill = CALC_FILL
    reg["Succ_Gaps"] = f"'22_PERFORMANCE'!$B${r}"

    print_setup(ws)
    return ws


def sheet_training(wb, reg):
    ws = wb.create_sheet("23_TRAINING")
    title(ws, "التدريب والتطوير — الخطة والتكلفة والساعات والعائد (Kirkpatrick / Phillips) | L&D: plan, cost, hours and ROI (ISO 30422)", 13)
    subtitle(ws, 2, "العائد = (المنفعة المقدرة − التكلفة) / التكلفة. المنفعة تقدير مُوثّق وليست رقماً مخترعاً؛ مصدرها مذكور. | ROI = (documented benefit − cost) / cost; the benefit source is stated.", 13)

    section(ws, 3, "أولاً: خطة التدريب | Training plan", 13)
    headers = ["كود الدورة / Course", "العنوان عربي / Title AR", "Title EN", "المزود / Provider", "الساعات / Hours",
               "التكلفة / Cost EGP", "عدد المشاركين / Attendees", "الحالة / Status", "المنفعة المقدرة / Benefit EGP",
               "العائد / ROI %", "المستوى / Kirkpatrick", "الجهة المستفيدة / Beneficiary", "ملاحظة / Note"]
    header_row(ws, 4, headers, [11, 28, 30, 14, 9, 12, 11, 12, 14, 10, 10, 12, 26], 40)
    rows = [
        ("TRN-001", "السلامة والصحة المهنية", "Occupational Safety & Health", "Nile Safety", 16, 45000, 12, "Completed", 90000, "", "L3", "OPS", "خفض الإصابات"),
        ("TRN-002", "قانون العمل الجديد 14/2025", "New Labour Law 14/2025", "Legal House", 8, 30000, 10, "Completed", 60000, "", "L2", "HR", "تقليل المخالفات"),
        ("TRN-003", "برنامج القيادة للدرجات العليا", "Leadership for senior grades", "Mercer", 24, 120000, 8, "Completed", 200000, "", "L4", "EXEC", "احتفاظ بالمواهب"),
        ("TRN-004", "الإسعافات الأولية", "First aid & CPR", "Red Crescent", 8, 18000, 20, "Completed", 30000, "", "L2", "HSE", "نصاب 25%"),
        ("TRN-005", "التحليل المالي لغير الماليين", "Finance for non-finance", "PwC Academy", 16, 60000, 9, "Completed", 85000, "", "L3", "FIN", ""),
        ("TRN-006", "أمن المعلومات وحماية البيانات", "Info security & data privacy", "SecureTech", 8, 25000, 30, "Completed", 50000, "", "L2", "IT", "قانون 151/2020"),
        ("TRN-007", "إدارة المشروعات PMP", "Project management (PMP)", "PMI", 40, 95000, 6, "In progress", 150000, "", "L4", "OPS", ""),
        ("TRN-008", "مهارات التفاوض", "Negotiation skills", "CIPD", 12, 40000, 10, "Planned", 60000, "", "L3", "HR", ""),
        ("TRN-009", "Excel 365 المتقدم", "Advanced Excel 365", "Microsoft Partner", 24, 35000, 15, "In progress", 70000, "", "L3", "FIN", ""),
        ("TRN-010", "مكافحة التحرش", "Anti-harassment", "Legal House", 4, 15000, 30, "Completed", 40000, "", "L1", "HR", "قانون 141/2021"),
        ("TRN-011", "الجودة ISO 9001", "ISO 9001 quality", "TUV", 16, 50000, 8, "Planned", 75000, "", "L3", "ENG", ""),
        ("TRN-012", "التوعية الضريبية للمرتبات", "Payroll tax awareness", "ETA workshop", 6, 12000, 5, "Completed", 35000, "", "L2", "FIN", ""),
    ]
    r = 5
    for row in rows:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci in (6, 9):
                c.number_format = "#,##0"
        ws.cell(row=r, column=10, value=f'=IFERROR((I{r}-F{r})/F{r},0)').number_format = "0.0%"
        ws.cell(row=r, column=10).fill = CALC_FILL
        r += 1
    last = r - 1
    make_table(ws, f"A4:M{last}", "tblTrainingPlan")
    cf_equal(ws, f"H5:H{last}", "Completed", GREEN)
    cf_equal(ws, f"H5:H{last}", "Planned", AMBER)
    reg.update({
        "Training_Course": f"'23_TRAINING'!$A$5:$A${last}",
        "Training_Cost": f"'23_TRAINING'!$F$5:$F${last}",
        "Training_Status": f"'23_TRAINING'!$H$5:$H${last}",
        "Training_Benefit": f"'23_TRAINING'!$I$5:$I${last}",
    })

    r = last + 3
    section(ws, r, "ثانياً: حضور الموظفين وساعات التدريب | Attendance and training hours per employee", 13)
    r += 1
    header_row(ws, r, ["الموظف / Emp", "الدورة / Course", "حضر؟ / Attended", "الساعات / Hours", "التقييم / Reaction L1", "ملاحظة / Note"],
               [12, 14, 10, 10, 12, 40], 24)
    r += 1
    first = r
    course_hours = {c[0]: c[4] for c in rows}
    n = 0
    for i, e in enumerate(spec2.EMPLOYEES):
        for j in range(2):
            course = f"TRN-{(i + j * 3) % 12 + 1:03d}"
            attended = "Y" if (i + j) % 4 != 0 else "N"
            ws.cell(row=r, column=1, value=e[0])
            ws.cell(row=r, column=2, value=course)
            ws.cell(row=r, column=3, value=attended)
            ws.cell(row=r, column=4, value=course_hours.get(course, 8))
            ws.cell(row=r, column=5, value=4 if (i + j) % 3 else 5)
            ws.cell(row=r, column=6, value=(
                f'=IF($C{r}="N","لم يحضر — إعادة جدولة / not attended, reschedule",'
                f'IF($E{r}>=5,"ممتاز — يرشح لدورة تالية / excellent, nominate for next course",'
                f'"مقبول — متابعة أثر التدريب / accepted, follow up on impact"))'))
            for cc in range(1, 7):
                ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=8)
                ws.cell(row=r, column=cc).border = BOX
            r += 1
            n += 1
    make_table(ws, f"A{first-1}:F{r-1}", "tblTrainingAttendance")
    reg.update({
        "Training_Attended": f"'23_TRAINING'!$C${first}:$C${r-1}",
        "Training_Hours": f"'23_TRAINING'!$D${first}:$D${r-1}",
    })
    dv_list(ws, f"C{first}:C{r-1}", '"Y,N"', "Attended")
    note(ws, r + 1, 13, "ساعات التدريب لكل FTE تُحسب من جدول الحضور (ساعات الدورة × الحضور)، وتكلفة التدريب من الخطة. لا تُخلط ساعات الخطة بساعات الحضور الفعلي.")
    print_setup(ws)
    return ws


def sheet_relations(wb, reg):
    ws = wb.create_sheet("24_RELATIONS")
    title(ws, "علاقات العمل: الجزاءات والتظلمات والتحقيقات وإصابات العمل | Employee relations: discipline, grievances, investigations and OSH incidents", 12)
    subtitle(ws, 2, "كل جزاء مرتبط بمادة قانونية وبسابقة إنذار، وكل إصابة مرتبطة بمهلة إبلاغ الجهة الإدارية 24 ساعة وإبلاغ الشرطة 48 ساعة. | Each penalty cites a legal article and warning history; each injury tracks the 24-hour labour-authority duty and the 48-hour police duty.", 12)

    section(ws, 3, "أولاً: الجزاءات والتحقيقات | Discipline & investigations", 12)
    headers = ["كود الحالة / Case", "الموظف / Emp", "النوع / Type", "تاريخ / Date", "الوصف / Description",
               "الجزاء / Penalty", "السند / Article", "الإنذار السابق / Prior warning", "الحالة / Status", "تظلم؟ / Appeal", "نتيجة التظلم / Appeal outcome"]
    header_row(ws, 4, headers, [11, 12, 24, 11, 34, 26, 16, 12, 18, 9, 22], 40)
    rows = [
        ("DSC-001", "EMP-010", "تأخير متكرر", date(2026, 3, 12), "تأخر 4 مرات خلال الشهر", "إنذار كتابي", "م148", "لا", "Closed", "N", ""),
        ("DSC-002", "EMP-020", "غياب بدون إذن", date(2026, 4, 5), "غياب يومين متتاليين", "خصم أجر يومين + إنذار", "م148/166", "نعم", "Closed", "Y", "تأييد الجزاء"),
        ("DSC-003", "EMP-012", "مخالفة سلامة", date(2026, 5, 18), "عدم ارتداء مهمات الوقاية", "إنذار + تدريب إلزامي", "م148", "لا", "Closed", "N", ""),
        ("DSC-004", "EMP-030", "إهمال في العهدة", date(2026, 6, 22), "تلف معدة بسبب الإهمال", "خصم قيمة الإصلاح", "م148 + مدني 341", "لا", "Under investigation", "N", ""),
        ("DSC-005", "EMP-026", "سلوك غير لائق", date(2026, 7, 9), "مشادة مع زميل", "إنذار نهائي", "م148", "نعم", "Closed", "Y", "تخفيف الجزاء"),
        ("DSC-006", "EMP-016", "مخالفة إجراءات", date(2026, 8, 14), "تجاوز إجراء صيانة", "لفت نظر", "م148", "لا", "Closed", "N", ""),
        ("DSC-007", "EMP-023", "انقطاع", date(2026, 9, 2), "انقطاع 3 أيام", "خصم + إنذار", "م148/166", "لا", "Closed", "N", ""),
        ("DSC-008", "EMP-013", "إفشاء معلومات", date(2026, 10, 11), "مشاركة بيانات عملاء", "تحقيق جارٍ", "م148 + عقد السرية", "لا", "Under investigation", "N", ""),
    ]
    r = 5
    for row in rows:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci == 4:
                c.number_format = "yyyy-mm-dd"
        r += 1
    last = r - 1
    make_table(ws, f"A4:K{last}", "tblDiscipline")
    cf_equal(ws, f"I5:I{last}", "Closed", GREEN)
    cf_equal(ws, f"I5:I{last}", "Under investigation", AMBER)
    reg["Discipline_Case"] = f"'24_RELATIONS'!$A$5:$A${last}"

    r = last + 3
    section(ws, r, "ثانياً: التظلمات | Grievances", 12)
    r += 1
    header_row(ws, r, ["كود التظلم / Grievance", "الموظف / Emp", "الموضوع / Subject", "تاريخ / Date", "الحالة / Status",
                       "أيام الحسم / Days to close", "النتيجة / Outcome", "السند / Article"], [12, 12, 34, 11, 14, 12, 30, 12], 24)
    r += 1
    first = r
    grievances = [
        ("GRV-001", "EMP-019", "تقييم أداء غير عادل", date(2026, 2, 10), "Closed", 9, "إعادة تقييم", "م149"),
        ("GRV-002", "EMP-011", "عمولة مبيعات", date(2026, 3, 15), "Closed", 7, "صرف الفرق", "م149"),
        ("GRV-003", "EMP-025", "تسهيلات إعاقة", date(2026, 4, 20), "Closed", 5, "تعديل مكان العمل", "ق10/2018"),
        ("GRV-004", "EMP-028", "نقل غير مبرر", date(2026, 6, 1), "Closed", 12, "إلغاء النقل", "م149"),
        ("GRV-005", "EMP-017", "تأخر اعتماد إجازة", date(2026, 8, 8), "Open", 0, "قيد البحث", "م125"),
        ("GRV-006", "EMP-022", "خصم غير مفسر", date(2026, 10, 3), "Open", 0, "قيد البحث", "م115"),
    ]
    for row in grievances:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci == 4:
                c.number_format = "yyyy-mm-dd"
        r += 1
    make_table(ws, f"A{first-1}:H{r-1}", "tblGrievances")
    reg["Grievance_ID"] = f"'24_RELATIONS'!$A${first}:$A${r-1}"
    reg["Grievance_Subject"] = f"'24_RELATIONS'!$C${first}:$C${r-1}"

    r += 2
    section(ws, r, "ثالثاً: إصابات العمل والحوادث | Work injuries and incidents (48-hour duty)", 12)
    r += 1
    header_row(ws, r, ["كود الحادث / Incident", "الموظف / Emp", "التاريخ / Date", "النوع / Type", "الوصف / Description",
                       "أيام مفقودة / Lost days", "أُبلغ خلال 48 ساعة / Reported ≤48h", "وفاة / Fatality", "الإجراء التصحيحي / CAPA",
                       "مهلة إبلاغ الشرطة / Police deadline", "الإحصاء التالي / Next OSH statistics"],
               [12, 12, 11, 14, 40, 12, 16, 10, 40, 22, 18], 30)
    r += 1
    first = r
    incidents = [
        ("INC-001", "EMP-020", date(2026, 2, 3), "إصابة", "جرح سطحي أثناء العمل", 2, "Y", "N", "تدريب + مراجعة إجراء"),
        ("INC-002", "EMP-016", date(2026, 4, 12), "إصابة", "التواء أثناء الصيانة", 5, "Y", "N", "تعديل معدات"),
        ("INC-003", "EMP-012", date(2026, 6, 7), "حادث قريب", "سقوط جسم بدون إصابة", 0, "Y", "N", "تأمين الأحمال"),
        ("INC-004", "EMP-030", date(2026, 7, 19), "إصابة", "إصابة يد", 8, "Y", "Y", "تحقيق + إعادة تدريب"),
        ("INC-005", "EMP-018", date(2026, 9, 5), "حادث قريب", "تسرب كيميائي محدود", 0, "Y", "N", "تحديث MSDS"),
        ("INC-006", "EMP-014", date(2026, 10, 22), "إصابة", "إصابة أثناء المناولة", 3, "Y", "N", "معدات رفع"),
    ]
    for row in incidents:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci == 3:
                c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=10, value=(
            f'=IF($C{r}="","",TEXT($C{r}+P_INJURY_POLICE_HOURS/24,"yyyy-mm-dd hh:mm"))'))
        ws.cell(row=r, column=11, value=(
            f'=IF($C{r}="","",TEXT(EDATE($C{r},P_INJURY_STATS_MONTHS),"yyyy-mm-dd"))'))
        for cc in (10, 11):
            ws.cell(row=r, column=cc).font = Font(name=FONT_NAME, size=8)
            ws.cell(row=r, column=cc).border = BOX
            ws.cell(row=r, column=cc).fill = CALC_FILL
        r += 1
    make_table(ws, f"A{first-1}:K{r-1}", "tblIncidents")
    cf_equal(ws, f"G{first}:G{r-1}", "N", RED)
    reg.update({
        "Incident_ID": f"'24_RELATIONS'!$A${first}:$A${r-1}",
        "Injury_Count": f"'24_RELATIONS'!$F${first}:$F${r-1}",
        "Injury_ReportedInTime": f"'24_RELATIONS'!$G${first}:$G${r-1}",
        "Fatality_Count": f"'24_RELATIONS'!$H${first}:$H${r-1}",
    })
    note(ws, r + 1, 12, "السند: المواد 148–153 للجزاءات والتظلمات، والمادة 260 للإبلاغ عن إصابات العمل خلال 48 ساعة، وقانون 10/2018 للتسهيلات المعقولة لذوي الإعاقة. "
                        "الجزاء المالي لا يجوز أن يخصم أكثر من أجر العامل، ولا يُوقّع أكثر من جزاء على الفعل الواحد.")
    # Policy layer (POL-004/POL-005): discipline and remote-work caps now feed
    # a live check instead of staying as text.
    prow = r + 2
    ws.cell(row=prow, column=1, value="أقصى إنذارات قبل الفصل (سياسة) / Max warnings (policy)").font = Font(name=FONT_NAME, size=8, bold=True)
    ws.cell(row=prow, column=2, value="=P_DISCIPLINE_MAX_WARNINGS").fill = CALC_FILL
    ws.cell(row=prow, column=3, value="أقصى أيام العمل عن بُعد شهرياً (سياسة) / Remote cap (policy)").font = Font(name=FONT_NAME, size=8, bold=True)
    ws.cell(row=prow, column=4, value="=P_REMOTE_MAX_DAYS_PER_MONTH").fill = CALC_FILL
    ws.cell(row=prow, column=5, value=f'=IF(COUNTIF($H$5:$H${r-1},"نعم")>B{prow},"EXCEEDS POLICY","WITHIN POLICY")').fill = CALC_FILL
    print_setup(ws)
    return ws


def sheet_offboarding(wb, reg):
    ws = wb.create_sheet("25_OFFBOARDING")
    title(ws, "إنهاء الخدمة والاستقالة والمستحقات ومكافأة نهاية الخدمة | Offboarding: resignation, termination, EOSB and final settlement", 16)
    subtitle(ws, 2, "مكافأة نهاية الخدمة للعقد المحدد المدة عند الإنهاء من صاحب العمل: شهر عن كل سنة خدمة (م154) بحد أدنى 5 سنوات خدمة. | EOSB: one month per year where the employer terminates a fixed-term contract (Art. 154), with the 5-year threshold.", 16)
    headers = ["كود الترك / Separation", "الموظف / Emp", "السبب / Reason", "آخر يوم / Last day", "سنوات الخدمة / Years",
               "الأساسي / Basic", "استحقاق المكافأة؟ / EOSB eligible", "أشهر/سنة / Months per year", "المكافأة / EOSB",
               "رصيد الإجازات / Leave days", "قيمة الإجازات / Leave encashment", "بدل إخطار / Notice pay",
               "قروض متبقية / Loans", "تسوية نهائية / Net settlement", "إخلاء طرف / Clearance", "ملاحظة / Note",
               "تاريخ تقديم الاستقالة / Resignation submitted", "آخر يوم للبت / Decision due",
               "آخر يوم للعدول / Withdrawal due", "حالة الموظف / Employee status", "حالة الترك / Lifecycle state"]
    header_row(ws, 4, headers, [14, 12, 10, 11, 10, 11, 12, 9, 12, 11, 13, 12, 11, 13, 14, 26, 14, 12, 12, 14, 20], 44)
    rows = [
        ("SEP-001", "EMP-013", "EOC", date(2027, 6, 9), 3.0, 16000, "N", 1, "", 5, "", 0, 0, "", "N", "انتهاء العقد المجدد (<5 سنوات) — لم يُخطر بعد", None),
        ("SEP-002", "EMP-023", "RES", date(2026, 12, 31), 0.5, 7800, "N", 1, "", 0, "", 0, 0, "", "N", "استقالة — مهلة إخطار تنتهي 2026-12-31", date(2026, 10, 2)),
        ("SEP-003", "EMP-017", "RES", date(2027, 1, 11), 1.0, 8500, "N", 1, "", 0, "", 0, 0, "", "N", "قيد الإخطار", date(2026, 12, 20)),
        ("SEP-004", "EMP-005", "TRM", date(2027, 10, 14), 1.0, 7000, "N", 1, "", 0, "", 0, 0, "", "N", "عقد محدد المدة — إنهاء من صاحب العمل قبل 5 سنوات", None),
        ("SEP-005", "EMP-024", "RES", date(2026, 12, 31), 8.75, 27000, "N", 1, "", 14, "", 40500, 12000, "", "N", "استقالة مع إخطار — تسوية عند آخر يوم", date(2026, 10, 2)),
        ("SEP-006", "EMP-019", "MUT", date(2027, 1, 31), 3.4, 12500, "N", 1, "", 8, "", 0, 0, "", "N", "اتفاق متبادل — ينفذ 2027-01-31", None),
        ("SEP-007", "EMP-008", "EOC", date(2028, 8, 14), 6.0, 40000, "Y", 1, "", 10, "", 0, 0, "", "N", "عقد 6 سنوات — إنهاء من صاحب العمل يستوجب مكافأة", None),
        ("SEP-008", "EMP-021", "RET", date(2027, 3, 19), 13.5, 26000, "N", 1, "", 20, "", 0, 0, "", "N", "بلوغ سن المعاش", None),
    ]
    r = 5
    for row in rows:
        for ci, v in enumerate(row, start=1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            if ci in (4, 17):
                c.number_format = "yyyy-mm-dd"
            if ci in (5,):
                c.number_format = "0.0"
        # Column G (EOSB eligible) is now FORMULA-driven, not typed: it reads the
        # employee's contract type from 09_EMPLOYEES and looks up the EOSB flag
        # in 06_REF (Contract_EOSB). This closes G-39: no manual Y/N that can
        # disagree with the contract type. m165 (unlawful dismissal) and m241
        # (economic termination) keep their own multipliers in the alternative
        # liability calculator and do not read this column.
        # G-09: resignation yields zero EOSB (m154 requires employer termination).
        # Only employer-initiated endings (EOC, EOW, TRM) may inherit the
        # contract-type EOSB flag; worker resignation, mutual agreement,
        # retirement, death, deemed resignation and court dismissal do not.
        ws.cell(row=r, column=7, value=(
            f'=IF(OR($C{r}="RES",$C{r}="MUT",$C{r}="RET",$C{r}="DEA",$C{r}="ABS",$C{r}="DIS"),"N",'
            f'IFERROR(IF(INDEX(Contract_EOSB,MATCH(INDEX(Employee_ContractType,'
            f'MATCH($B{r},Employee_ID,0)),Contract_Code,0))=1,"Y","N"),"N"))'))
        ws.cell(row=r, column=7).fill = CALC_FILL
        ws.cell(row=r, column=8, value="=P_EOSB_MONTHS_PER_YEAR")
        ws.cell(row=r, column=9, value=f'=IF(G{r}="Y",H{r}*E{r}*F{r},0)')
        ws.cell(row=r, column=11, value=f'=J{r}*(F{r}/P_WORK_DAYS_MONTH)')
        ws.cell(row=r, column=14, value=f'=I{r}+K{r}+L{r}-M{r}')
        # Art. 167 windows are counted from the date the resignation was filed.
        ws.cell(row=r, column=18, value=f'=IF(Q{r}="","",Q{r}+P_RESIGNATION_DECISION_DAYS)')
        ws.cell(row=r, column=19, value=f'=IF(Q{r}="","",Q{r}+P_RESIGNATION_WITHDRAW_DAYS)')
        ws.cell(row=r, column=18).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=19).number_format = "yyyy-mm-dd"
        # The employee's own status, and the lifecycle state of the record: a
        # separation is EFFECTIVE only when its last day has passed and the
        # clearance is signed. Anything else is still a plan, and a plan must not
        # sit next to a leaver's payroll. Control C-21 reads these two columns.
        ws.cell(row=r, column=20, value=f'=IFERROR(INDEX(Employee_Status,MATCH($B{r},Employee_ID,0)),"")')
        ws.cell(row=r, column=21, value=(f'=IF($O{r}<>"Y","PENDING / معلق",'
                                         f'IF($D{r}<=AS_OF,"EFFECTIVE / نافذ","PENDING / معلق"))'))
        for cc in (8, 9, 11, 14, 18, 19, 20, 21):
            ws.cell(row=r, column=cc).fill = CALC_FILL
        r += 1
    last = r - 1
    make_table(ws, f"A4:U{last}", "tblSeparations")
    dv_list(ws, f"C5:C{last}", "=Sep_Code", "Separation reason")
    # Column G is now formula-driven (G-39 closed): no manual Y/N data validation.
    cf_equal(ws, f"G5:G{last}", "Y", GREEN)
    reg.update({
        "Separation_ID": f"'25_OFFBOARDING'!$A$5:$A${last}",
        "Separation_Emp": f"'25_OFFBOARDING'!$B$5:$B${last}",
        "Separation_Reason": f"'25_OFFBOARDING'!$C$5:$C${last}",
        "Separation_EOSB": f"'25_OFFBOARDING'!$I$5:$I${last}",
        "Separation_LastDay": f"'25_OFFBOARDING'!$D$5:$D${last}",
        "Separation_Clearance": f"'25_OFFBOARDING'!$O$5:$O${last}",
        "Separation_EmpStatus": f"'25_OFFBOARDING'!$T$5:$T${last}",
        "Separation_Effective": f"'25_OFFBOARDING'!$U$5:$U${last}",
    })
    note(ws, last + 2, 16, "السند: م154 — إذا أنهى صاحب العمل عقداً محدد المدة استحق العامل مكافأة شهر عن كل سنة خدمة. م156 — إخطار ثلاثة أشهر للعقد غير محدد المدة. "
                           "م167 — استقالة كتابية معتمدة وقرار قبول خلال 10 أيام. م175 — شهادة خبرة خلال 15 يوماً. "
                           "تنبيه: للعقد غير محدد المدة لا توجد مكافأة نهاية خدمة قانونية بنفس الصيغة؛ ما يظهر هنا للعقود المحددة المدة فقط، وهذا مُعلَّم كفجوة تحتاج قراراً قانونياً.")

    # Three statutory liability bases side by side: Art. 154 (fixed-term), Art. 165
    # (unlawful dismissal) and Art. 241 (economic termination). Every multiplier is
    # read from 04_PARAMS, so a new law is a new version row, not an edit here.
    cr = last + 4
    section(ws, cr, "حاسبة الالتزام القانوني البديل — م154 / م165 / م241 | Alternative statutory liability: Arts. 154 / 165 / 241", 16)
    for ci, h in enumerate(["البند / Item", "القيمة / Value EGP", "الأساس / Basis"], 1):
        c = ws.cell(row=cr + 1, column=ci, value=h)
        c.font = Font(name=FONT_NAME, bold=True, size=9, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
        c.border = BOX
    calc_rows = [
        ("سنوات الخدمة / Years of service", 6, "0.0", "مدخل / input", True),
        ("الأجر الشهري / Monthly wage", 40000, "#,##0.00", "مدخل / input", True),
        ("م154 — عقد محدد المدة تجاوز 5 سنوات",
         f"=IF(B{cr+2}>=P_EOSB_MIN_SERVICE_YEARS,P_EOSB_MONTHS_PER_YEAR*B{cr+2}*B{cr+3}*T_MOD_EOSB,0)",
         "#,##0.00", "م154", False),
        ("م165 — تعويض الفصل التعسفي",
         f"=P_EOSB_UNLAWFUL_MONTHS_PER_YEAR*B{cr+2}*B{cr+3}", "#,##0.00", "م165", False),
        ("م241 — الإنهاء الاقتصادي",
         f"=(P_EOSB_ECON_FIRST5_MONTHS*MIN(B{cr+2},P_EOSB_ECON_FIRST_YEARS)+P_EOSB_ECON_AFTER5_MONTHS*MAX(0,B{cr+2}-P_EOSB_ECON_FIRST_YEARS))*B{cr+3}",
         "#,##0.00", "م241", False),
    ]
    r = cr + 2
    for label, val, fmt, basis, is_input in calc_rows:
        a = ws.cell(row=r, column=1, value=label)
        a.font = Font(name=FONT_NAME, size=9)
        b = ws.cell(row=r, column=2, value=val)
        b.font = Font(name=FONT_NAME, size=10, bold=True, color="1F3864")
        b.number_format = fmt
        b.fill = INPUT_FILL if is_input else CALC_FILL
        c3 = ws.cell(row=r, column=3, value=basis)
        c3.font = Font(name=FONT_NAME, size=9)
        for cc in (1, 2, 3):
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    note(ws, r + 1, 16,
         "الفرق بين الأسس مقصود: م154 لا يُطبق إلا على عقد محدد المدة ينهيه صاحب العمل بعد 5 سنوات؛ م165 تعويض عن الفصل التعسفي وليس مستحقاً تلقائياً عند الإنهاء المشروع؛ م241 للإنهاء الاقتصادي. كل المعاملات تُقرأ من 04_PARAMS.")

    # Art. 166 deemed resignation: the ledger gives both counts, the two legal
    # ceilings come from 04_PARAMS, and the status is derived — nothing typed.
    wr = r + 3
    section(ws, wr, "مراقبة الاستقالة الحكمية — م166: الغياب المتصل والمتقطع | Deemed-resignation watch (Art. 166)", 16)
    header_row(ws, wr + 1, ["الموظف / Emp", "أيام الغياب المتقطع / Interrupted days",
                            "أطول غياب متصل / Longest run", "حد المتصل / Consecutive cap",
                            "حد المتقطع / Total cap", "الحالة / Status",
                            "سجل الترك / Separation record"],
               [12, 20, 18, 14, 14, 26, 24], 40)
    rr = wr + 2
    for e in spec2.EMPLOYEES:
        ws.cell(row=rr, column=1, value=e[0]).font = Font(name=FONT_NAME, size=8)
        ws.cell(row=rr, column=2, value=f'=COUNTIFS(TS_Emp,$A{rr},TS_Flag,"ABSENT")')
        # The longest run comes from the last-row helper in 13_TIMESHEET, summed
        # with SUMIFS. No array MAX and no MAXIFS (_xlfn) call is used, so Excel,
        # LibreOffice and Gnumeric return the same number.
        ws.cell(row=rr, column=3, value=(
            f'=IFERROR(SUMIFS(TS_AbsMax,TS_Emp,$A{rr},TS_LastRow,1),0)'))
        ws.cell(row=rr, column=4, value="=P_DEEMED_RESIGN_CONSEC_DAYS")
        ws.cell(row=rr, column=5, value="=P_DEEMED_RESIGN_TOTAL_DAYS")
        ws.cell(row=rr, column=6, value=(f'=IF(OR($C{rr}>=$D{rr},$B{rr}>=$E{rr}),'
                                         f'"DEEMED / استقالة حكمية","WITHIN / داخل الحد")'))
        # A deemed resignation is a legal state, not a settlement: the record that
        # ends the relationship is separate. This column shows whether one exists,
        # so the gap is visible on the row it belongs to instead of in a note.
        ws.cell(row=rr, column=7, value=(f'=IFERROR(INDEX(Separation_Effective,'
                                         f'MATCH($A{rr},Separation_Emp,0)),"NONE / لا يوجد")'))
        for cc in range(1, 8):
            cell = ws.cell(row=rr, column=cc)
            cell.border = BOX
            cell.font = Font(name=FONT_NAME, size=8)
            if cc >= 2:
                cell.fill = CALC_FILL
                cell.alignment = Alignment(horizontal="center")
        rr += 1
    last_watch = rr - 1
    cf_formula(ws, f"F{wr+2}:F{last_watch}", f'F{wr+2}="DEEMED / استقالة حكمية"', RED)
    note(ws, last_watch + 2, 16, "م166: تُعد استقالة حكمية إذا غاب العامل متصلاً مدة الحد المسجل أو متقطعاً مدة الحد الإجمالي. "
                                 "الغياب المتصل يُشتق صفاً بصف في 13_TIMESHEET (سلسلة الغياب)، والمتقطع يُجمع من حالة الغياب؛ "
                                 "الحدّان P_DEEMED_RESIGN_CONSEC_DAYS وP_DEEMED_RESIGN_TOTAL_DAYS من 04_PARAMS، والحالة مشتقة لا مكتوبة.")
    print_setup(ws)
    return ws


def sheet_expats(wb, reg):
    ws = wb.create_sheet("26_EXPATS")
    title(ws, "العمالة الأجنبية — التراخيص والإقامات وسقف النسبة | Expatriate workforce: permits, residency and quota control", 12)
    subtitle(ws, 2, "السقف 10% للشركات العادية و20% للمناطق الحرة/الاستثمارية (ق72/2017 وقرار 279/2025) — يُقرأ من 04_PARAMS. | Quota 10% standard / 20% free zone, resolved from 04_PARAMS.", 12)
    headers = ["الموظف / Emp", "الاسم / Name", "الجنسية / Nationality", "رقم التصريح / Permit no.",
               "تاريخ الإصدار / Issued", "تاريخ الانتهاء / Expiry", "أيام حتى الانتهاء / Days left",
               "الرسوم / Fee EGP", "حالة التصريح / Permit status", "الإقامة / Residency expiry", "ملاحظة / Note",
               "سنة التصريح / Permit year"]
    header_row(ws, 4, headers, [12, 26, 10, 14, 11, 11, 12, 11, 16, 12, 34, 12], 40)
    expats = [e for e in spec2.EMPLOYEES if e[5] != "EG"]
    r = 5
    for i, e in enumerate(expats):
        ws.cell(row=r, column=1, value=e[0])
        ws.cell(row=r, column=2, value=e[2])
        ws.cell(row=r, column=3, value=e[5])
        ws.cell(row=r, column=4, value=f"WP-2026-{i+1:03d}")
        ws.cell(row=r, column=5, value=date(2026, 3, 1))
        ws.cell(row=r, column=6, value=date(2027, 2, 28))
        # Fee is looked up in the 279/2025 ladder by permit year; the year is
        # derived from the issue date and the hire date, never typed.
        ws.cell(row=r, column=8, value=(
            f'=IF(T_MOD_EXPAT_PERMIT=1,IFERROR(INDEX(Permit_Fee_Amount,MATCH(L{r},Permit_Fee_Year,0)),"NO FEE ROW"),0)'))
        ws.cell(row=r, column=10, value=date(2027, 2, 28))
        ws.cell(row=r, column=11, value=(
            '="يُقدم طلب التجديد قبل "&P_EXPAT_RENEWAL_LEAD_DAYS&" يوماً من الانتهاء (قرار 279/2025 م24)"'))
        ws.cell(row=r, column=12, value=(
            f'=MAX(1,YEAR(E{r})-YEAR(INDEX(Employee_Hire,MATCH(A{r},Employee_ID,0)))+1)'))
        for ci in (5, 6, 10):
            ws.cell(row=r, column=ci).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=8).number_format = "#,##0"
        for ci in range(1, 13):
            ws.cell(row=r, column=ci).font = Font(name=FONT_NAME, size=8)
            ws.cell(row=r, column=ci).border = BOX
        r += 1
    last = r - 1
    ws.cell(row=5, column=7, value=f'=F5-AS_OF')
    for rr in range(5, last + 1):
        ws.cell(row=rr, column=7, value=f'=F{rr}-AS_OF')
        ws.cell(row=rr, column=9, value=f'=IF(G{rr}<0,"EXPIRED / منتهي",IF(G{rr}<=30,"RENEW NOW / جدد فوراً","VALID / ساري"))')
        ws.cell(row=rr, column=7).fill = CALC_FILL
        ws.cell(row=rr, column=9).fill = CALC_FILL
    make_table(ws, f"A4:L{last}", "tblExpats")
    cf_formula(ws, f"I5:I{last}", f'LEFT(I5,7)="EXPIRED"', RED)
    cf_formula(ws, f"I5:I{last}", f'LEFT(I5,9)="RENEW NOW"', AMBER)
    cf_equal(ws, f"I5:I{last}", "VALID / ساري", GREEN)

    r = last + 3
    section(ws, r, "حساب السقف | Quota calculation", 12)
    r += 1
    calcs = [
        ("عدد العاملين النشطين / Active headcount", '=COUNTIF(Employee_Status,"Active")', "0"),
        ("عدد الأجانب النشطين / Active expats", '=COUNTIFS(Employee_Nationality,"<>EG",Employee_Status,"Active")', "0"),
        ("النسبة الفعلية / Actual ratio", '=IFERROR(B' + str(r + 2) + '/B' + str(r + 1) + ',0)', "0.00%"),
        ("السقف المطبق / Applicable quota", "=P_EXPAT_QUOTA_STANDARD", "0.00%"),
        ("الحد الأقصى المسموح / Maximum allowed", '=ROUNDDOWN(B' + str(r + 1) + '*B' + str(r + 4) + ',0)', "0"),
        ("الفائض / Excess", '=MAX(0,B' + str(r + 2) + '-B' + str(r + 5) + ')', "0"),
        ("الحالة / Status", '=IF(B' + str(r + 6) + '>0,"BREACH — تجاوز السقف","COMPLIANT — مطابق")', "@"),
    ]
    rr = r + 1
    for label, formula, fmt in calcs:
        ws.cell(row=rr, column=1, value=label).font = Font(name=FONT_NAME, size=9, bold=True)
        c = ws.cell(row=rr, column=2, value=formula)
        c.font = Font(name=FONT_NAME, size=10, bold=True, color="1F3864")
        c.fill = CALC_FILL
        c.number_format = fmt
        for cc in (1, 2):
            ws.cell(row=rr, column=cc).border = BOX
        rr += 1
    # fix self references
    ws.cell(row=r + 3, column=2, value=f'=IFERROR(B{r+2}/B{r+1},0)')
    ws.cell(row=r + 5, column=2, value=f'=ROUNDDOWN(B{r+1}*B{r+4},0)')
    ws.cell(row=r + 6, column=2, value=f'=MAX(0,B{r+2}-B{r+5})')
    ws.cell(row=r + 7, column=2, value=f'=IF(B{r+6}>0,"BREACH — تجاوز السقف","COMPLIANT — مطابق")')
    cf_formula(ws, f"B{r+7}", f'LEFT(B{r+7},6)="BREACH"', RED)
    reg["Expat_Count"] = f"'26_EXPATS'!$B${r+2}"
    reg["Expat_Ratio"] = f"'26_EXPATS'!$B${r+3}"

    # ---- annual permit-fee ladder: Decree 279/2025 art. 18 ---------------
    fr = rr + 2
    section(ws, fr, "رسوم التصريح السنوي وفق المادة 18 من قرار 279/2025 — عمود الرسوم أعلاه يقرأ من هذا الجدول ولا يحمل رقماً | Annual permit-fee ladder (art. 18); the fee column above reads from here and carries no number", 12)
    header_row(ws, fr + 1, ["سنة التصريح / Permit year", "رسم التصريح / Annual permit fee (EGP)",
                            "رسم استثناء الحصة / Quota-exception fee (EGP)", "السند / Basis"],
               [16, 24, 28, 62], 34)
    basis = ("قرار 279/2025 م18: 6,000 للسنة الأولى ثم 7,500 و9,000؛ ومن الرابعة 12,000 +1,000 حتى السادسة؛ "
             "ومن السابعة 17,000 +1,000 حتى العاشرة؛ ومن الحادية عشرة 23,000 +2,000 سنوياً بحد أقصى 100,000. "
             "استثناء الحصة: 10,000 أول سنة +3,000 سنوياً بحد 100,000 (بعد موافقة لجنة الاستثناءات).")
    r2 = fr + 2
    fee_first = r2
    for year, fee, qfee in spec2.PERMIT_FEE_SCHEDULE:
        ws.cell(row=r2, column=1, value=year)
        ws.cell(row=r2, column=2, value=fee).number_format = "#,##0"
        ws.cell(row=r2, column=3, value=qfee).number_format = "#,##0"
        ws.cell(row=r2, column=4, value=basis)
        for cc in range(1, 5):
            cell = ws.cell(row=r2, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc == 4:
                cell.alignment = Alignment(wrap_text=True, vertical="center")
        r2 += 1
    fee_last = r2 - 1
    make_table(ws, f"A{fr+1}:D{fee_last}", "tblPermitFees")
    reg["Permit_Fee_Year"] = f"'26_EXPATS'!$A${fee_first}:$A${fee_last}"
    reg["Permit_Fee_Amount"] = f"'26_EXPATS'!$B${fee_first}:$B${fee_last}"
    reg["Permit_Quota_Fee"] = f"'26_EXPATS'!$C${fee_first}:$C${fee_last}"

    # ---- other charges and deadlines, all resolved from 04_PARAMS ---------
    r2 += 2
    section(ws, r2, "رسوم ومهل أخرى منشأة بالقرار — تُقرأ من 04_PARAMS لا من نص ثابت | Other charges and deadlines fixed by the decree, resolved from 04_PARAMS", 12)
    r2 += 1
    charges = [
        ("بطاقة التصريح / Permit card", "=P_EXPAT_CARD_FEE", "#,##0"),
        ("بدل فاقد أو تالف للبطاقة / Replacement card", "=P_EXPAT_CARD_REPLACE_FEE", "#,##0"),
        ("مهمة قصيرة حتى 14 يوماً — حد أدنى / Short assignment minimum", "=P_EXPAT_SHORT_ASSIGN_MIN", "#,##0"),
        ("مهمة قصيرة حتى 14 يوماً — حد أقصى / Short assignment maximum", "=P_EXPAT_SHORT_ASSIGN_MAX", "#,##0"),
        ("نسبة المهمة القصيرة من أجر العمل / Short-assignment rate", "=P_EXPAT_SHORT_ASSIGN_RATE", "0.0%"),
        ("مهلة تقديم طلب التجديد قبل الانتهاء (يوم) / Renewal lead time", "=P_EXPAT_RENEWAL_LEAD_DAYS", "0"),
    ]
    for label, formula, fmt in charges:
        ws.cell(row=r2, column=1, value=label).font = Font(name=FONT_NAME, size=9)
        c = ws.cell(row=r2, column=2, value=formula)
        c.number_format = fmt
        c.font = Font(name=FONT_NAME, size=10, bold=True, color="1F3864")
        c.fill = CALC_FILL
        for cc in (1, 2):
            ws.cell(row=r2, column=cc).border = BOX
        r2 += 1
    note(ws, r2 + 1, 12,
         "سنة التصريح = سنة الإصدار − سنة التعيين + 1، لأن الأجنبي لا يعمل قانوناً قبل التصريح فالتعيين هو أول سنة تصريح. "
         "الرسوم تُقرأ بالبحث في الجدول أعلاه (م18)، وتُحسب كسور السنة سنة كاملة. م24 يوجب تقديم التجديد قبل شهرين. "
         "م19 يعفي على أساس المعاملة بالمثل: السوداني، الفلسطيني بإقامة غير سياحية مؤقتة، اللبناني، الإيطالي المقيم 5 سنوات متصلة، اليوناني، التونسي — "
         "لم تُطبَّق آلياً: سجّل الإعفاء في عمود الملاحظة وأرفق السند. سقف 10% لا يُطبَّق على المناطق الحرة (ق72/2017) ولا على حالات لجنة الاستثناءات.")
    print_setup(ws)
    return ws


def sheet_docs(wb, reg):
    """The worker file required by Art. 92/2025: the documents, the DATA items the
    article names, the retention clock and the release log. The document list is
    read from the catalogue in 06_REF, so adding a document type there puts it in
    every employee's matrix and in the required-count formula automatically."""
    ws = wb.create_sheet("27_DOCS")
    docs = spec2.DOC_TYPES
    n = len(docs)
    doc_end = get_column_letter(2 + n)
    req_c = 3 + n
    done_c, miss_c, blank_c, pct_c, stat_c = req_c + 1, req_c + 2, req_c + 3, req_c + 4, req_c + 5
    req_l, done_l, miss_l, blank_l, pct_l = (get_column_letter(c) for c in (req_c, done_c, miss_c, blank_c, pct_c))
    title(ws, ("ملف العامل وفق المادة 92 — المستندات وحقول البيانات والاحتفاظ والإتاحة | "
               "Worker file under Art. 92: documents, data items, retention and release"), stat_c)
    subtitle(ws, 2, ("م92/2025: الملف أوراق وحقول بيانات معاً؛ الأعمدة من كتالوج 06_REF والواجب يُحسب لكل موظف ويُحفظ 5 سنوات بعد الانتهاء. | "
                     "Art. 92 file: documents plus data items, driven by the 06_REF catalogue."), stat_c)
    headers = ["الموظف / Emp", "الاسم / Name"] + [f"{d[0]} — {d[1]}" for d in docs] + [
        "الواجب / Required", "المكتمل / Done", "الناقص / Missing", "لم يُملأ / Blank",
        "نسبة الاكتمال / Completeness", "الحالة / Status"]
    widths = [11, 24] + [9] * n + [9, 9, 9, 9, 11, 20]
    # row 3 = mandatory flag per document column, read live from the 06_REF
    # catalogue. Done/Missing/Blank count MANDATORY documents only, so an
    # optional paper on file (Y) never hides a missing required one.
    ws.cell(row=3, column=1, value="إلزامي؟ (من 06_REF) / Mandatory?").font = Font(name=FONT_NAME, size=8, bold=True)
    for j, d in enumerate(docs):
        ws.cell(row=3, column=3 + j,
                value=f'=IFERROR(INDEX(Doc_Mandatory,MATCH("{d[0]}",Doc_Code,0)),0)').font = Font(name=FONT_NAME, size=8)
        ws.cell(row=3, column=3 + j).alignment = Alignment(horizontal="center")
    header_row(ws, 4, headers, widths, 64)
    r = 5
    for e in spec2.EMPLOYEES:
        eid, nar, nat, pwd = e[0], e[2], e[5], bool(e[9])
        ws.cell(row=r, column=1, value=eid)
        ws.cell(row=r, column=2, value=nar)
        for j, d in enumerate(docs):
            applies = d[5]
            na = ((applies == "EG" and nat != "EG")
                  or (applies == "EXPAT" and nat == "EG")
                  or (applies == "PWD" and not pwd))
            c = ws.cell(row=r, column=3 + j, value=("N/A" if na else "Y"))
            c.fill = INPUT_FILL
            c.alignment = Alignment(horizontal="center")
        rng = f"C{r}:{doc_end}{r}"
        # Required = every mandatory document whose applicability matches THIS
        # employee: ALL always, EG or EXPAT by nationality, PWD only if disabled.
        ws.cell(row=r, column=req_c, value=(
            '=SUMIFS(Doc_Mandatory,Doc_Applies,"ALL")'
            f'+IF(INDEX(Employee_Nationality,MATCH($A{r},Employee_ID,0))="EG",'
            'SUMIFS(Doc_Mandatory,Doc_Applies,"EG"),SUMIFS(Doc_Mandatory,Doc_Applies,"EXPAT"))'
            f'+IF(INDEX(Employee_PWD,MATCH($A{r},Employee_ID,0))="Y",'
            'SUMIFS(Doc_Mandatory,Doc_Applies,"PWD"),0)'))
        ws.cell(row=r, column=done_c, value=f'=SUMPRODUCT(($C$3:${doc_end}$3=1)*({rng}="Y"))')
        ws.cell(row=r, column=miss_c, value=f'=MAX(0,{req_l}{r}-{done_l}{r})')
        ws.cell(row=r, column=blank_c,
                value=f'=MAX(0,{req_l}{r}-{done_l}{r}-SUMPRODUCT(($C$3:${doc_end}$3=1)*({rng}="N/A")))')
        ws.cell(row=r, column=pct_c,
                value=f'=IF(T_MOD_ONBOARDING=1,IFERROR({done_l}{r}/{req_l}{r},1),0)').number_format = "0%"
        ws.cell(row=r, column=stat_c, value=(
            f'=IF({miss_l}{r}+{blank_l}{r}=0,"COMPLETE / مكتمل",'
            f'IF({pct_l}{r}>=C_DOSSIER_COMPLETE,"ALMOST / شبه مكتمل",'
            f'IF({pct_l}{r}>=C_DOSSIER_PARTIAL,"PARTIAL / جزئي","INCOMPLETE / ناقص")))'))
        for cc in range(1, stat_c + 1):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc >= req_c:
                cell.fill = CALC_FILL
                cell.alignment = Alignment(horizontal="center")
        r += 1
    last = r - 1
    make_table(ws, f"A4:{get_column_letter(stat_c)}{last}", "tblDossier")
    dv_list(ws, f"C5:{doc_end}{last}", '"Y,N,N/A"', "Document on file (Y / N / not applicable)")
    cf_equal(ws, f"{get_column_letter(stat_c)}5:{get_column_letter(stat_c)}{last}", "COMPLETE / مكتمل", GREEN)
    cf_equal(ws, f"{get_column_letter(stat_c)}5:{get_column_letter(stat_c)}{last}", "INCOMPLETE / ناقص", RED)
    cf_equal(ws, f"{get_column_letter(stat_c)}5:{get_column_letter(stat_c)}{last}", "PARTIAL / جزئي", AMBER)
    cf_formula(ws, f"{get_column_letter(blank_c)}5:{get_column_letter(blank_c)}{last}",
               f"{get_column_letter(blank_c)}5>0", AMBER)
    reg["Dossier_Completeness"] = f"'27_DOCS'!${pct_l}$5:${pct_l}${last}"
    reg["Dossier_Status"] = f"'27_DOCS'!${get_column_letter(stat_c)}$5:${get_column_letter(stat_c)}${last}"
    reg["Dossier_Missing"] = f"'27_DOCS'!${miss_l}$5:${miss_l}${last}"
    reg["Dossier_Blank"] = f"'27_DOCS'!${blank_l}$5:${blank_l}${last}"

    # ---------------- expiry register ----------------
    r = last + 3
    section(ws, r, "ثانياً: سجل المستندات ذات تاريخ انتهاء | Documents that expire", stat_c)
    r += 1
    header_row(ws, r, ["الموظف / Emp", "نوع المستند / Document", "رقم / Number", "تاريخ الإصدار / Issued",
                       "تاريخ الانتهاء / Expiry", "أيام متبقية / Days left", "الحالة / Status", "الإجراء / Action"],
               [12, 30, 16, 12, 12, 11, 20, 34], 30)
    r += 1
    first = r
    doc_rows = [
        ("EMP-001", "بطاقة الرقم القومي", "ID-001", date(2018, 5, 1), date(2026, 12, 20)),
        ("EMP-002", "بطاقة الرقم القومي", "ID-002", date(2019, 2, 1), date(2028, 2, 1)),
        ("EMP-007", "جواز السفر", "GB1234567", date(2020, 1, 15), date(2027, 1, 15)),
        ("EMP-007", "تصريح العمل", "WP-2026-001", date(2026, 3, 1), date(2027, 2, 28)),
        ("EMP-008", "جواز السفر", "IN7654321", date(2021, 6, 10), date(2026, 12, 10)),
        ("EMP-008", "تصريح العمل", "WP-2026-002", date(2026, 3, 1), date(2027, 2, 28)),
        ("EMP-018", "شهادة السلامة", "OSH-118", date(2024, 9, 1), date(2027, 9, 1)),
        ("EMP-020", "رخصة قيادة", "DL-220", date(2022, 4, 1), date(2027, 4, 1)),
        ("EMP-012", "شهادة الإسعافات الأولية", "FA-012", date(2025, 11, 1), date(2027, 11, 1)),
    ]
    for emp, doc, num, issued, expiry in doc_rows:
        ws.cell(row=r, column=1, value=emp)
        ws.cell(row=r, column=2, value=doc)
        ws.cell(row=r, column=3, value=num)
        ws.cell(row=r, column=4, value=issued).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=5, value=expiry).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=6, value=f'=E{r}-AS_OF')
        ws.cell(row=r, column=7, value=(
            f'=IF(T_MOD_DOCUMENTS<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF(F{r}<0,"EXPIRED / منتهي",IF(F{r}<=30,"RENEW / جدد","VALID / ساري")))'))
        ws.cell(row=r, column=8, value=(
            f'=IF(T_MOD_DOCUMENTS<>1,"—",IF(F{r}<0,"إيقاف العمل بالمستند وتصحيحه فوراً",'
            f'IF(F{r}<=30,"بدء التجديد الآن","لا إجراء")))'))
        for cc in range(1, 9):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            if cc in (6, 7):
                cell.fill = CALC_FILL
        r += 1
    make_table(ws, f"A{first-1}:H{r-1}", "tblDocExpiry")
    cf_formula(ws, f"G{first}:G{r-1}", f'LEFT(G{first},7)="EXPIRED"', RED)
    cf_formula(ws, f"G{first}:G{r-1}", f'LEFT(G{first},5)="RENEW"', AMBER)
    cf_equal(ws, f"G{first}:G{r-1}", "VALID / ساري", GREEN)
    reg["Expiry_Status"] = f"'27_DOCS'!$G${first}:$G${r-1}"

    # ---------------- Art. 92 data items ----------------
    r += 2
    section(ws, r, "ثالثاً: حقول البيانات التي توجبها المادة 92 داخل الملف (ليست أوراقاً) | The Art. 92 data items, read live from their own sheets", stat_c)
    r += 1
    header_row(ws, r, ["حقل المادة 92 / Art. 92 item", "مصدره الحي / Live source",
                       "التغطية / Coverage", "الحالة / Status"], [44, 30, 14, 22], 30)
    r += 1
    field_first = r
    fields = [
        ("الاسم والكود / Name and code", "09_EMPLOYEES — Employee_NameAR", '=COUNTA(Employee_NameAR)', "emp"),
        ("المهنة / Occupation", "09_EMPLOYEES — Employee_JobAR", '=COUNTA(Employee_JobAR)', "emp"),
        ("درجة المهارة عند الالتحاق / Skill grade at joining (Art. 92)", "09_EMPLOYEES — Employee_JoinGrade", '=COUNTA(Employee_JoinGrade)', "emp"),
        ("محل الإقامة / Residence", "09_EMPLOYEES — Employee_Address", '=COUNTA(Employee_Address)', "emp"),
        ("الحالة الاجتماعية / Marital status", "09_EMPLOYEES — Employee_Marital", '=COUNTA(Employee_Marital)', "emp"),
        ("تاريخ بدء الخدمة / Service start", "09_EMPLOYEES — Employee_Hire", '=COUNTA(Employee_Hire)', "emp"),
        ("الأجر / Wage", "09_EMPLOYEES — Employee_BasicInput", '=COUNTA(Employee_BasicInput)', "emp"),
        ("تطورات الأجر / Wage changes", "12_PAY_HISTORY — rows", "=COUNTA(Pay_ID)", "tbl"),
        ("الجزاءات / Penalties", "24_RELATIONS — Discipline_Case", "=COUNTA(Discipline_Case)", "tbl"),
        ("الإجازات / Leave taken", "14_LEAVE — Leave_Emp", "=COUNTA(Leave_Emp)", "tbl"),
        ("تقارير الرؤساء / Supervisors' reports", "22_PERFORMANCE — Perf_Emp", "=COUNTA(Perf_Emp)", "tbl"),
    ]
    for label, src, formula, kind in fields:
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=src)
        ws.cell(row=r, column=3, value=formula).fill = CALC_FILL
        if kind == "emp":
            ws.cell(row=r, column=4, value=(
                f'=IF(C{r}>=COUNTA(Employee_ID),"COMPLETE / مكتمل","INCOMPLETE / ناقص")'))
        else:
            ws.cell(row=r, column=4, value=f'=IF(C{r}>0,"COMPLETE / مكتمل","INCOMPLETE / ناقص")')
        ws.cell(row=r, column=4).fill = CALC_FILL
        for cc in range(1, 5):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
        r += 1
    cf_equal(ws, f"D{field_first}:D{r-1}", "COMPLETE / مكتمل", GREEN)
    cf_equal(ws, f"D{field_first}:D{r-1}", "INCOMPLETE / ناقص", RED)
    reg["Dossier_FieldStatus"] = f"'27_DOCS'!$D${field_first}:$D${r-1}"

    # ---------------- retention and release ----------------
    r += 2
    section(ws, r, "رابعاً: الاحتفاظ والإتاحة (م92) | Retention and release", stat_c)
    r += 1
    header_row(ws, r, ["البند / Item", "القيمة / Value", "السند / Basis"], [44, 22, 40], 26)
    r += 1
    ret_first = r
    ws.cell(row=r, column=1, value="مدة الاحتفاظ بعد انتهاء العلاقة (سنة) / Retention after the relationship ends (years)")
    ws.cell(row=r, column=2, value="=P_FILE_RETENTION_YEARS").fill = CALC_FILL
    ws.cell(row=r, column=3, value="م92 — 5 سنوات على الأقل")
    last_ret_row = r
    r += 1
    ws.cell(row=r, column=1, value="آخر يوم خدمة مسجل / Latest recorded last day")
    ws.cell(row=r, column=2, value='=IFERROR(MAX(Separation_LastDay),AS_OF)').fill = CALC_FILL
    ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    ws.cell(row=r, column=3, value="25_OFFBOARDING — Separation_LastDay")
    lastday_row = r
    r += 1
    ws.cell(row=r, column=1, value="تاريخ انتهاء الالتزام بالاحتفاظ / Retention end date")
    ws.cell(row=r, column=2, value=f'=IF(ISNUMBER(B{lastday_row}),EDATE(B{lastday_row},P_FILE_RETENTION_YEARS*12),"N/A")').fill = CALC_FILL
    ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    ws.cell(row=r, column=3, value="م92 — حتى حكم بات عند وجود نزاع")
    end_row = r
    r += 1
    ws.cell(row=r, column=1, value="حالة الاحتفاظ اليوم / Retention state today")
    ws.cell(row=r, column=2, value=f'=IF(ISNUMBER(B{end_row}),IF(AS_OF<=B{end_row},"WITHIN / داخل المدة","EXPIRED / انتهت"),"N/A")').fill = CALC_FILL
    ws.cell(row=r, column=3, value="مقارنة AS_OF بنهاية الالتزام")
    state_row = r
    r += 1
    ws.cell(row=r, column=1, value="الإتاحة للجهة الإدارية أو المحكمة / Release to the authority or court")
    ws.cell(row=r, column=2, value='=IF(T_MOD_DOCUMENTS=1,"AVAILABLE ON REQUEST / متاح عند الطلب","OUT OF CYCLE / خارج الدورة")').fill = CALC_FILL
    ws.cell(row=r, column=3, value="م92 — يقدم الملف عند الطلب")
    r += 1
    ws.cell(row=r, column=1, value="الاطلاع مقيد بمن رخص له قانوناً / Access limited to authorised persons")
    ws.cell(row=r, column=2, value='=IF(T_MOD_DOCUMENTS=1,"RESTRICTED / مقيد","OUT OF CYCLE / خارج الدورة")').fill = CALC_FILL
    ws.cell(row=r, column=3, value="م92 + قانون 151/2026")
    for rr in range(ret_first, r + 1):
        for cc in range(1, 4):
            cell = ws.cell(row=rr, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
    reg["Dossier_RetentionState"] = f"'27_DOCS'!$B${state_row}"

    # ---------------- release log ----------------
    r += 2
    section(ws, r, "خامساً: سجل تسليم الملف للجهة الطالبة | Release log (Art. 92: the file is produced on request)", stat_c)
    r += 1
    header_row(ws, r, ["التاريخ / Date", "الموظف / Emp", "الجهة الطالبة / Requester", "المرجع / Reference",
                       "السند / Basis", "سلّم بواسطة / Released by", "أُعيد في / Returned"],
               [12, 12, 26, 16, 26, 18, 12], 30)
    r += 1
    rel_first = r
    rel_rows = [
        (date(2026, 9, 14), "EMP-001", "مكتب العمل — تفتيش دوري / Labour office inspection", "MOL-2026-118",
         "م92 — تقديم الملف عند الطلب", "HR Officer", date(2026, 9, 14)),
        (date(2026, 10, 6), "EMP-013", "المحكمة العمالية / Labour court", "CASE-2026-441",
         "م92 — حتى الفصل بحكم بات", "HR Manager", date(2026, 10, 8)),
        (date(2026, 11, 2), "EMP-007", "التأمينات الاجتماعية / NOSI", "NOSI-2026-77",
         "قانون 148/2019 — ملف الاشتراك", "Payroll Officer", date(2026, 11, 2)),
    ]
    for d0, emp, who, ref0, basis, by, back in rel_rows:
        ws.cell(row=r, column=1, value=d0).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=2, value=emp)
        ws.cell(row=r, column=3, value=who)
        ws.cell(row=r, column=4, value=ref0)
        ws.cell(row=r, column=5, value=basis)
        ws.cell(row=r, column=6, value=by)
        ws.cell(row=r, column=7, value=back).number_format = "yyyy-mm-dd"
        for cc in range(1, 8):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
        r += 1
    make_table(ws, f"A{rel_first-1}:G{r-1}", "tblDocRelease")
    reg["Dossier_ReleaseCount"] = f"'27_DOCS'!$C${rel_first}:$C${r-1}"

    # ---------------- archive folder links (G-33): live HYPERLINK formulas ----
    r += 2
    section(ws, r, "سادساً: مجلد أرشيف المستندات الممسوحة | Archive folder link per employee (Art. 92, G-33)", stat_c)
    r += 1
    header_row(ws, r, ["الموظف / Emp", "رابط مجلد الأرشيف / Archive folder link", "الحالة / Status"],
               [12, 62, 26], 34)
    r += 1
    ar_first = r
    for e0 in spec2.EMPLOYEES:
        eid = e0[0]
        ws.cell(row=r, column=1, value=eid)
        link = ws.cell(row=r, column=2,
                       value=f'=IFERROR(HYPERLINK(P_DOC_ARCHIVE_ROOT&$A{r}&"/","افتح مجلد مستندات "&$A{r}&" / Open document folder"),"افتح مجلد مستندات "&$A{r}&" / Open document folder")')
        link.font = Font(name=FONT_NAME, size=8, color="0563C1", underline="single")
        link.alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r, column=3,
                value=f'=IF(P_DOC_ARCHIVE_ROOT="","ARCHIVE PATH REQUIRED / حدد مسار الأرشيف","LINKED / مرتبط")')
        for cc in range(1, 4):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8, color=("0563C1" if cc == 2 else "000000"),
                             underline=("single" if cc == 2 else None))
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", horizontal=("left" if cc == 2 else "center"))
            if cc == 3:
                cell.fill = CALC_FILL
        r += 1
    make_table(ws, f"A{ar_first-1}:C{r-1}", "tblDocArchive")
    cf_equal(ws, f"C{ar_first}:C{r-1}", "LINKED / مرتبط", GREEN)
    reg["DocArchive_Link"] = f"'27_DOCS'!$B${ar_first}:$B${r-1}"
    note(ws, r + 1, 8, (
        "روابط الأرشيف في tblDocArchive معادلات HYPERLINK حية تقرأ جذر المجلد من المعامل المؤرخ DOC_ARCHIVE_ROOT في 04_PARAMS؛ لا VBA ولا إرفاق صور داخل الخلايا. "
        "غيّر المعامل إلى مسار SharePoint أو الأرشيف الشبكي الفعلي فيفتح كل موظف مجلده. | "
        "Archive links are live HYPERLINK formulas driven by DOC_ARCHIVE_ROOT; no VBA and no embedded images."))
    note(ws, r + 3, 8, (
        "قائمة المستندات ليست ثابتة في هذا الشيت: تُقرأ من كتالوج 06_REF (29 نوعاً بأسانيدها ونطاق تطبيقها وسنوات الاحتفاظ). "
        "إضافة نوع مستند هناك تدخله تلقائياً في مصفوفة كل موظف وفي صيغة «الواجب». "
        "الاكتمال يقيس الإلزامي فقط، ويستثني غير المنطبق (الأجنبي مقابل التجنيد، وغير المعاق مقابل بطاقة الخدمات المتكاملة). "
        "تكرار قديم أُزيل: إقرار التجنيد للإناث كان نسخة من شهادة التجنيد/الإعفاء نفسها، فبقي نوع واحد. "
        "| The document list is data in 06_REF, not eight typed columns: add a type there and it enters every matrix."))
    print_setup(ws)
    return ws


# ------------------------------------------------------- 32 retro pay --------
# (retro id, employee, due from, paid from, reason)
RETRO_ROWS = [
    ("RET-001", "EMP-001", date(2025, 11, 1), date(2026, 1, 1),
     "زيادة مستحقة من نوفمبر وصُرفت في يناير | Due Nov, applied Jan"),
    ("RET-002", "EMP-004", date(2025, 10, 15), date(2026, 1, 1),
     "زيادة مستحقة من منتصف أكتوبر | Due mid-October"),
    ("RET-003", "EMP-002", date(2025, 12, 1), date(2026, 1, 1),
     "زيادة ديسمبر | December increment"),
    ("RET-004", "EMP-003", date(2026, 3, 1), date(2026, 4, 1),
     "لا يوجد إصدار أجر يبدأ في هذا التاريخ — حالة حراسة | no pay version on that date (guard)"),
]


def sheet_retro_pay(wb, reg):
    """Retroactive pay: the difference between a change when it was due and when
    it was actually paid, derived from the pay versions themselves."""
    ws = wb.create_sheet("32_RETRO_PAY")
    title(ws, "تسويات الأجر بأثر رجعي — فروق الإصدارات | Retroactive pay — version differences", 18)
    subtitle(ws, 2, "لكل تعديل: التاريخ الذي كان يستحق منه (Due) والتاريخ الذي صُرف منه فعلاً (Paid). الفرق = (إصدار يبدأ في Paid − إصدار ينتهي في Paid−1) × المدة بين Due و Paid، وكسر الشهر بالأيام. | For each change: the date it was due and the date it was actually paid. The difference is the version starting at Paid minus the version ending at Paid−1, times the time between Due and Paid, with the partial month prorated by days.", 18, 52)
    section(ws, 3, "سجل التسويات | Retro register", 18)
    headers = ["كود / Retro ID", "الموظف / Emp", "الاسم / Name", "مستحق من / Due from",
               "صُرف من / Paid from", "إصدار جديد / New ver", "إصدار سابق / Prior ver",
               "فرق الأساسي / Delta basic", "فرق السكن / Delta housing", "فرق الانتقال / Delta transport",
               "فرق البدلات / Delta other", "فرق المتغير / Delta variable", "فرق شهري / Delta monthly",
               "فرق الضريبة / Delta tax", "فرق التأمينات / Delta NOSI", "فرق صافي الشهر / Delta net monthly",
               "أشهر / Months", "أيام كسر / Rem. days", "أيام الشهر / Month days",
               "تسوية إجمالي / Retro gross", "تسوية صافي / Retro net", "الحالة / Status",
               "السبب / Reason"]
    header_row(ws, 5, headers, [12, 11, 22, 12, 12, 11, 11, 12, 12, 12, 12, 12, 11,
                                12, 12, 12, 9, 10, 10, 13, 13, 28, 40], 44)
    r = 6
    for rid, emp, due, paid, reason in RETRO_ROWS:

        # The new and the prior monthly figures, read from the pay versions the
        # same way 15_PAYROLL reads the live one (the fringe switch is applied
        # to "other allowances", never to basic/transport).
        def monthly(component):
            return (f'SUMPRODUCT((Pay_Emp=$B{r})*(Pay_From=$E{r})*({component}))'
                    f'-SUMPRODUCT((Pay_Emp=$B{r})*(Pay_To=$E{r}-1)*({component}))')

        gross_new = (f'SUMPRODUCT((Pay_Emp=$B{r})*(Pay_From=$E{r})*'
                     f'(Pay_Basic+Pay_House+Pay_Trans+T_MOD_FRINGE_BENEFIT*Pay_Other+Pay_Var))')
        gross_prior = (f'SUMPRODUCT((Pay_Emp=$B{r})*(Pay_To=$E{r}-1)*'
                       f'(Pay_Basic+Pay_House+Pay_Trans+T_MOD_FRINGE_BENEFIT*Pay_Other+Pay_Var))')
        # قيد بيانات موثق: إصدارات 12_PAY_HISTORY (F..J) لا تخزن إضافيًا تاريخيًا،
        # فالفرق التأميني الرجعي لا يقدر يضيف إضافي الماضي؛ يُحسب على البنود المخزنة
        # فقط بنفس علم Insurable الحي ونفس سقف 30%، والإضافي المستقبلي يدخل
        # 15_PAYROLL بنفس العلم. كل مكوّن يُجمع كمقياس عددي مستقل (SUMPRODUCT لكل
        # بند) ثم تُركّب أسعار الأعلام وسقف الاستبعاد خارجها، حتى لا يعمل MAX على مصفوفة.
        _insf = 'IFERROR(INDEX(PayEl_Insurable,MATCH("{}",PayEl_Code,0)),1)'

        def _sp(component, which):
            if which == "new":
                return f'SUMPRODUCT((Pay_Emp=$B{r})*(Pay_From=$E{r})*({component}))'
            return f'SUMPRODUCT((Pay_Emp=$B{r})*(Pay_To=$E{r}-1)*({component}))'

        def _ins_base(which):
            core = (f'({_insf.format("BASIC")}*{_sp("Pay_Basic",which)}'
                    f'+{_insf.format("HOUSE")}*{_sp("Pay_House",which)}'
                    f'+{_insf.format("TRANS")}*{_sp("Pay_Trans",which)}'
                    f'+{_insf.format("OTH")}*T_MOD_FRINGE_BENEFIT*{_sp("Pay_Other",which)}'
                    f'+{_insf.format("VAR")}*{_sp("Pay_Var",which)})')
            excl = (f'((1-{_insf.format("HOUSE")})*{_sp("Pay_House",which)}'
                    f'+(1-{_insf.format("TRANS")})*{_sp("Pay_Trans",which)})')
            total = (f'({_sp("Pay_Basic",which)}+{_sp("Pay_House",which)}'
                     f'+{_sp("Pay_Trans",which)}+T_MOD_FRINGE_BENEFIT*{_sp("Pay_Other",which)}'
                     f'+{_sp("Pay_Var",which)})')
            return f'({core}+MAX(0,{excl}-P_NOSI_ALLOW_EXCL_CAP*{total}))'

        base_new = _ins_base("new")
        base_prior = _ins_base("prior")

        def tax_annual(gross):
            """The same annual-tax ladder 15_PAYROLL builds, applied to a gross."""
            annual = (f'MAX(0,ROUNDDOWN(({gross}*12-P_TAX_PERSONAL_EXEMPTION)'
                      f'/P_TAX_ROUNDING_UNIT,0)*P_TAX_ROUNDING_UNIT)')
            tier = f'SUMPRODUCT(({annual}>=TaxTier_From)*({annual}<=TaxTier_To)*TaxTier_Tier)'
            return (f'SUMPRODUCT((TaxB_Tier={tier})*({annual}>TaxB_Lower)*'
                    f'(({annual}<TaxB_Upper)*({annual}-TaxB_Lower)'
                    f'+({annual}>=TaxB_Upper)*(TaxB_Upper-TaxB_Lower))*TaxB_Rate)')

        ins_new = f'MIN(MAX({base_new},P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)'
        ins_prior = f'MIN(MAX({base_prior},P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE)'

        vals = {
            1: rid, 2: emp, 4: due, 5: paid,
            3: f'=IFERROR(INDEX(Employee_NameAR,MATCH($B{r},Employee_ID,0)),"")',
            6: f'=SUMPRODUCT((Pay_Emp=$B{r})*(Pay_From=$E{r})*Pay_Version)',
            7: f'=SUMPRODUCT((Pay_Emp=$B{r})*(Pay_To=$E{r}-1)*Pay_Version)',
            8: "=" + monthly("Pay_Basic"),
            9: "=" + monthly("Pay_House"),
            10: "=" + monthly("Pay_Trans"),
            11: f'=IF(T_MOD_FRINGE_BENEFIT=1,{monthly("Pay_Other")},0)',
            12: "=" + monthly("Pay_Var"),
            13: f"=H{r}+I{r}+J{r}+K{r}+L{r}",
            # Delta tax: the monthly tax of the new version less the monthly tax of
            # the version it replaced — the same ladder, no new constants.
            14: (f'=IF(T_MOD_PAYROLL=1,ROUND({tax_annual(gross_new)}/12,2)'
                 f'-ROUND({tax_annual(gross_prior)}/12,2),0)'),
            # Delta NOSI: the employee share on the insurable base of each version.
            15: f'=IF(T_MOD_PAYROLL=1,({ins_new}-{ins_prior})*P_NOSI_EE_RATE,0)',
            16: f'=M{r}-N{r}-O{r}',
            # whole months that have actually elapsed: a due date on the 15th is
            # only N months old when the 15th of the anchor month has passed.
            17: (f"=MAX(0,(YEAR($E{r})-YEAR($D{r}))*12+MONTH($E{r})-MONTH($D{r})"
                 f"-IF(DAY($E{r})<MIN(DAY($D{r}),DAY(DATE(YEAR($E{r}),MONTH($E{r})+1,0))),1,0))"),
            18: (f"=MAX(0,$E{r}-DATE(YEAR($D{r}),MONTH($D{r})+Q{r},"
                 f"MIN(DAY($D{r}),DAY(DATE(YEAR($D{r}),MONTH($D{r})+Q{r}+1,0)))))"),
            19: f"=DAY(DATE(YEAR($D{r}),MONTH($D{r})+Q{r}+1,0))",
            20: f'=IF(T_MOD_RETRO_PAY=1,ROUND(M{r}*(Q{r}+IF(S{r}>0,R{r}/S{r},0)),2),0)',
            21: f'=IF(T_MOD_RETRO_PAY=1,ROUND(P{r}*(Q{r}+IF(S{r}>0,R{r}/S{r},0)),2),0)',
            22: (f'=IF(T_MOD_PAYROLL=0,"PAYROLL OFF / الرواتب موقوفة",'
                 f'IF(T_MOD_RETRO_PAY=0,"RETRO OFF / خارج الدورة",'
                 f'IF(F{r}=0,"NO NEW VERSION / لا إصدار جديد",'
                 f'IF(ABS(T{r})<0.5,"NONE DUE / لا فروق","DUE / مستحق"))))'),
        }
        for ci in range(1, 23):
            c = ws.cell(row=r, column=ci, value=vals.get(ci))
            c.font = Font(name=FONT_NAME, size=8)
            c.border = BOX
            c.alignment = Alignment(vertical="center", wrap_text=(ci in (2, 3, 22)))
            if ci in (1, 2, 4, 5):
                c.fill = INPUT_FILL
            if ci in (4, 5):
                c.number_format = "yyyy-mm-dd"
            if ci in (8, 9, 10, 11, 12, 13, 14, 15, 16, 20, 21):
                c.number_format = "#,##0.00"
        c = ws.cell(row=r, column=23, value=reason)
        c.font = Font(name=FONT_NAME, size=8, italic=True)
        c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical="center")
        r += 1
    last = r - 1
    make_table(ws, f"A5:W{last}", "tblRetro")
    cf_formula(ws, f"T6:T{last}", f"T6>0", GREEN)
    cf_equal(ws, f"F6:F{last}", 0, AMBER)

    r = last + 2
    section(ws, r, "الملخص | Summary", 6)
    r += 1
    summary = [
        ("إجمالي التسويات المستحقة / Total retro due", '=IF(T_MOD_RETRO_PAY=1,SUM(Retro_Gross),0)', "EGP"),
        ("إجمالي فروق الضريبة / Total Delta tax", '=IF(T_MOD_RETRO_PAY=1,SUM(Retro_Tax),0)', "EGP"),
        ("إجمالي فروق التأمينات / Total Delta NOSI", '=IF(T_MOD_RETRO_PAY=1,SUM(Retro_NOSI),0)', "EGP"),
        ("إجمالي صافي التسوية / Total retro net", '=IF(T_MOD_RETRO_PAY=1,SUM(Retro_Net),0)', "EGP"),
        ("عدد التسويات المستحقة / Adjustments owing", '=COUNTIF(T6:T' + str(last) + ',">0")', "count"),
        ("تسويات بلا إصدار أجر / Rows without a pay version", '=COUNTIF(F6:F' + str(last) + ',0)', "count"),
        ("بوابة التسويات / Retro gate", '=IF(T_MOD_RETRO_PAY=1,"IN CYCLE / داخل الدورة","DEFINED, OUT / معرّف خارج الدورة")', "mode"),
        ("إجمالي الأجر الإجمالي الشهري / Payroll gross", "=SUM(Payroll_Gross)", "EGP"),
        ("نسبة التسويات من الأجر / Retro as % of payroll", '=IFERROR(SUM(Retro_Gross)/SUM(Payroll_Gross),0)', "%"),
    ]
    for label, formula, unit in summary:
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9)
        c = ws.cell(row=r, column=4, value=formula)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        c.fill = CALC_FILL
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=5, value=unit).font = Font(name=FONT_NAME, size=8)
        for cc in range(1, 6):
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    # The percentage is the last summary row (retro as % of payroll), not the
    # gross row two lines above it.
    ws.cell(row=r - 1, column=4).number_format = "0.00%"
    note(ws, r + 1, 18, "الحدود: المصنف لا يحتفظ بسجل كشوف رواتب مُصرَّفة، فالتسوية تُشتق من إصدارات الأجر نفسها (Due مقابل Paid) ولا تُقارن بما صُرف فعلاً في كل شهر. "
                        "الفرق الضريبي والتأميني محسوب هنا شهريًا: نفس سلّم الضريبة ونفس أساس التأمين مطبقان على الإصدار الجديد وعلى الإصدار السابق، والفرق بينهما هو ما يُسوّى؛ تصحيح الإقرار الرسمي نفسه يبقى خارج المصنف. الحد الأدنى للأجر مفعول عبر 17_COMPLIANCE. | "
                        "Limits: the workbook keeps no posted-payroll log, so a settlement is derived from the pay versions themselves (due vs paid) rather than from what was actually paid each month. "
                        "The tax and social-insurance difference is settled here month by month: the same tax ladder and the same insurable base are applied to the new version and to the version it replaced, and the difference between them is what is settled; correcting the official filing itself stays outside the workbook.")
    reg.update({
        "Retro_ID": f"'32_RETRO_PAY'!$A$6:$A${last}",
        "Retro_Gross": f"'32_RETRO_PAY'!$T$6:$T${last}",
        "Retro_Net": f"'32_RETRO_PAY'!$U$6:$U${last}",
        "Retro_Tax": f"'32_RETRO_PAY'!$N$6:$N${last}",
        "Retro_NOSI": f"'32_RETRO_PAY'!$O$6:$O${last}",
        "Retro_Amount": f"'32_RETRO_PAY'!$T$6:$T${last}",
    })
    print_setup(ws)
    return ws


def sheet_pay_runs(wb, reg):
    """33_PAY_RUNS: monthly payroll register with per-employee breakdown.
    Records every monthly payroll run for every employee: period, gross,
    deductions, net, employer cost, paid date, and status.  Feeds
    32_RETRO_PAY (Due-vs-Paid differences) to close gap G-07.  Every value
    is versioned / effective-dated and every element is toggle-gated."""
    ws = wb.create_sheet("33_PAY_RUNS")
    title(ws, "سجل الرواتب الشهرية — register of monthly payroll runs | Monthly Payroll Runs Register", 23)
    subtitle(ws, 2, "كل سطر = دفعة راتب واحدة للموظف في شهر ما. period يُقرأ من 15_PAYROLL، والفروقات (Due vs Paid) تُستخدم في 32_RETRO_PAY لإغلاق gap G-07. | One row = one payroll payment for one employee in one month. Period pulled from 15_PAYROLL; Due-vs-Paid differences feed 32_RETRO_PAY to close G-07.", 23, 52)

    headers = [
        "الشهر / Month", "الموظف / Emp", "الاسم عربي / Name AR", "اسم إنجليزي / Name EN",
        "الجنسية / Nat", "تعيين / Hire Date", "نوع العقد / Contract",
        "الأساسي / Basic", "السكن / Housing", "الانتقال / Transport",
        "بدلات أخرى / Other", "متغير / Variable", "إضافي / Overtime", "خصم غياب / Absence",
        "الإجمالي / Gross", "الأجر التأميني / Insurable", "تأمينات عامل / NOSI EE",
        "تأمينات صاحب العمل / NOSI ER", "وعاء ضريبي / Taxable", "ضريبة الدخل / Tax",
        "إجمالي الاستقطاعات / Total Ded", "الصافي / Net", "تكلفة صاحب العمل / Employer Cost",
        "تاريخ الدفع / Paid Date", "الحالة / Status", "مركز التكلفة / Cost centre",
    ]
    widths = [16, 11, 24, 26, 8, 11, 12, 10, 10, 10, 10, 10, 10, 10, 12, 12, 11, 12, 12, 12, 12, 12, 13, 12, 20, 12]
    header_row(ws, 4, headers, widths, 56)

    # Period labels follow the company's payroll cycle anchor, not a typed list:
    # change PAY_CYCLE_ANCHOR and the three periods move with it.
    months = [f'=TEXT(EDATE(PAY_CYCLE_ANCHOR,{k}),"yyyy-mm")' for k in (-1, 0, 1)]
    r = 5
    for month_label in months:
        for e in spec2.EMPLOYEES:
            eid = e[0]
            ws.cell(row=r, column=1, value=month_label)
            ws.cell(row=r, column=2, value=eid)
            ws.cell(row=r, column=3, value=f'=IFERROR(INDEX(Employee_NameAR,MATCH($B{r},Employee_ID,0)),"")')
            ws.cell(row=r, column=4, value=f'=IFERROR(INDEX(Employee_NameEN,MATCH($B{r},Employee_ID,0)),"")')
            ws.cell(row=r, column=5, value=f'=IFERROR(INDEX(Employee_Nationality,MATCH($B{r},Employee_ID,0)),"")')
            ws.cell(row=r, column=6, value=f'=IFERROR(INDEX(Employee_Hire,MATCH($B{r},Employee_ID,0)),"")')
            ws.cell(row=r, column=6).number_format = "yyyy-mm-dd"
            ws.cell(row=r, column=7, value=f'=IFERROR(INDEX(Employee_ContractType,MATCH($B{r},Employee_ID,0)),"")')
            # Pull payroll values from 15_PAYROLL (current period)
            ws.cell(row=r, column=8, value=f'=IFERROR(INDEX(Pay_Basic,MATCH($B{r}&"|1",Pay_Key,0)),0)')
            ws.cell(row=r, column=9, value=f'=IFERROR(INDEX(Pay_House,MATCH($B{r}&"|1",Pay_Key,0)),0)')
            ws.cell(row=r, column=10, value=f'=IFERROR(INDEX(Pay_Trans,MATCH($B{r}&"|1",Pay_Key,0)),0)')
            ws.cell(row=r, column=11, value=f'=IFERROR(INDEX(Pay_Other,MATCH($B{r}&"|1",Pay_Key,0)),0)')
            ws.cell(row=r, column=12, value=f'=IFERROR(INDEX(Pay_Var,MATCH($B{r}&"|1",Pay_Key,0)),0)')
            ws.cell(row=r, column=13, value=f'=IFERROR(INDEX(Payroll_OT,MATCH($B{r},Payroll_Emp,0)),0)')
            ws.cell(row=r, column=14, value=f'=IFERROR(INDEX(Payroll_Absence,MATCH($B{r},Payroll_Emp,0)),0)')
            ws.cell(row=r, column=15, value=(f'=MAX(0,H{r}+I{r}+J{r}+K{r}+L{r}+M{r}-N{r}'
                                             f'-INDEX(Payroll_SickAdj,MATCH($B{r},Payroll_Emp,0)))'))
            # الأجر التأميني يُقرأ من 15_PAYROLL (مصدر واحد لسقف الـ30%) لا يُعاد بناؤه هنا.
            ws.cell(row=r, column=16, value=(f'=IFERROR(INDEX(Payroll_Insurable,'
                                             f'MATCH($B{r},Payroll_Emp,0)),'
                                             f'MIN(MAX(H{r}+K{r}+L{r}+M{r},P_NOSI_MIN_WAGE),P_NOSI_MAX_WAGE))'))
            # حصتا التأمين تُقرآن من 15_PAYROLL (مصدر واحد، على الأجر التأميني) لا من
            # الإجمالي هنا: كانا يُحسبان O*rate أي على الإجمالي فتتضخم تكلفة صاحب
            # العمل وتقارير التوريد، بينما 34_PAY_RECON كان يُصدّق الطرف الخارجي
            # المكتوب بنفس الأساس الخاطئ فمرّت المطابقة على رقم غلط. الاحتياطي عند
            # غياب السطر يضرب الأجر التأميني (عمود P هنا) لا الإجمالي.
            ws.cell(row=r, column=17, value=(f'=IF(T_MOD_PAYROLL=1,IFERROR(INDEX(Payroll_NosiEE,'
                                             f'MATCH($B{r},Payroll_Emp,0)),'
                                             f'P{r}*P_NOSI_EE_RATE),0)'))
            ws.cell(row=r, column=18, value=(f'=IF(T_MOD_PAYROLL=1,IFERROR(INDEX(Payroll_NosiER,'
                                             f'MATCH($B{r},Payroll_Emp,0)),'
                                             f'P{r}*P_NOSI_ER_RATE),0)'))
            # الوعاء الضريبي يقرأ من 15_PAYROLL نفسه (مصدر واحد) لا يُعاد حسابه هنا.
            ws.cell(row=r, column=19, value=(f'=IFERROR(INDEX(Payroll_TaxableMonthly,'
                                             f'MATCH($B{r},Payroll_Emp,0)),MAX(0,O{r}-Q{r}))'))
            ws.cell(row=r, column=20, value=f'=IFERROR(INDEX(Payroll_Tax,MATCH($B{r},Payroll_Emp,0)),0)')
            ws.cell(row=r, column=21, value=f'=IFERROR(INDEX(Payroll_Deductions,MATCH($B{r},Payroll_Emp,0)),0)')
            ws.cell(row=r, column=22, value=f'=MAX(0,O{r}-U{r})')
            ws.cell(row=r, column=23, value=(f'=O{r}+R{r}'
                                             f'+IF(AND(COUNTIF(Employee_Status,"Active")>=P_TRAINING_FUND_THRESHOLD,T_MOD_TRAINING_FUND=1),'
                                             f'MIN(P_TRAINING_FUND_MAX,MAX(P_TRAINING_FUND_MIN,P_TRAINING_FUND_RATE*P_NOSI_MIN_WAGE))/12,0)'
                                             f'+IF(AND(COUNTIF(Employee_Status,"Active")>=P_EMERGENCY_FUND_THRESHOLD,T_MOD_EMERGENCY_FUND=1),H{r}*P_EMERGENCY_FUND_RATE,0)'))
            ws.cell(row=r, column=24, value=f'=PAY_START')
            ws.cell(row=r, column=24).number_format = "yyyy-mm-dd"
            ws.cell(row=r, column=25, value=f'=IF(T_MOD_PAYROLL=1,"PENDING / معلق","COMPLETED / مكتمل")')
            ws.cell(row=r, column=26, value=f'=IFERROR(INDEX(Org_CostCentre,MATCH(INDEX(Assignment_Org,MATCH($B{r},Assignment_Emp,0)),Org_Code,0)),"")')
            for cc in range(1, 27):
                cell = ws.cell(row=r, column=cc)
                cell.font = Font(name=FONT_NAME, size=8)
                cell.border = BOX
                if cc in (8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23):
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="center")
            r += 1
    last = r - 1
    make_table(ws, f"A4:Z{last}", "tblPayRuns", style="TableStyleMedium2")
    cf_formula(ws, f"V5:V{last}", f'V5<0', RED)
    cf_equal(ws, f"Y5:Y{last}", "COMPLETED / مكتمل", GREEN)
    cf_equal(ws, f"Y5:Y{last}", "PENDING / معلق", AMBER)

    reg.update({
        "PayRuns_Month": f"'33_PAY_RUNS'!$A$5:$A${last}",
        "PayRuns_Emp": f"'33_PAY_RUNS'!$B$5:$B${last}",
        "PayRuns_Gross": f"'33_PAY_RUNS'!$O$5:$O${last}",
        "PayRuns_Net": f"'33_PAY_RUNS'!$V$5:$V${last}",
        "PayRuns_EmployerCost": f"'33_PAY_RUNS'!$W$5:$W${last}",
        # Remittance bases for 34_PAY_RECON: the tax and the two NOSI shares are
        # read from the register itself, never retyped.
        "PayRuns_Tax": f"'33_PAY_RUNS'!$T$5:$T${last}",
        "PayRuns_Nosi": f"'33_PAY_RUNS'!$Q$5:$Q${last}",
        "PayRuns_NosiER": f"'33_PAY_RUNS'!$R$5:$R${last}",
        "PayRuns_Status": f"'33_PAY_RUNS'!$Y$5:$Y${last}",
        "PayRuns_CostCentre": f"'33_PAY_RUNS'!$Z$5:$Z${last}",
    })

    r = last + 2
    section(ws, r, "الملخص | Summary", 23)
    r += 1
    summary = [
        ("إجمالي الأجر الإجمالي / Total gross", "=IF(T_MOD_PAYROLL=1,SUM(PayRuns_Gross),0)", "EGP"),
        ("إجمالي الصافي / Total net", "=IF(T_MOD_PAYROLL=1,SUM(PayRuns_Net),0)", "EGP"),
        ("إجمالي تكلفة صاحب العمل / Total employer cost", "=IF(T_MOD_PAYROLL=1,SUM(PayRuns_EmployerCost),0)", "EGP"),
        ("عدد الدفعات / Payments", "=COUNTA(PayRuns_Emp)", "count"),
        ("دفعات معلقة / Pending", '=COUNTIF(PayRuns_Status,"PENDING / معلق")', "count"),
        ("دفعات مكتملة / Completed", '=COUNTIF(PayRuns_Status,"COMPLETED / مكتمل")', "count"),
        ("بوابة الرواتب / Payroll gate", '=IF(T_MOD_PAYROLL=1,"IN CYCLE / داخل الدورة","DEFINED, OUT / معرّف خارج الدورة")', "mode"),
        # Two statutory-free simulation paths: the same run under an up/down wage
        # shock. Both multipliers are dated parameters, never literals.
        ("صافي الأجور في سيناريو الارتفاع / Net under up-shock",
         "=IF(T_MOD_PAYROLL=1,ROUND(SUM(PayRuns_Net)*P_SIM_SCENARIO_UP,2),0)", "EGP"),
        ("صافي الأجور في سيناريو الانخفاض / Net under down-shock",
         "=IF(T_MOD_PAYROLL=1,ROUND(SUM(PayRuns_Net)*P_SIM_SCENARIO_DOWN,2),0)", "EGP"),
    ]
    for label, formula, unit in summary:
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9)
        c = ws.cell(row=r, column=2, value=formula)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        c.fill = CALC_FILL
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=unit).font = Font(name=FONT_NAME, size=8)
        for cc in range(1, 4):
            ws.cell(row=r, column=cc).border = BOX
        r += 1
    # No summary row here is a percentage; the old line formatted the "completed
    # payments" count as 300.00% instead of 3.

    note(ws, r + 1, 23,
         "السند: م121 (الإضافي) · قانون 148/2019 (التأمينات 11%/18.75%) · قانون 91/2005 م8 وم13 (الضريبة) · قانون 14/2025 (الحد الأدنى للأجر). "
         "السجل يُقرأ من 15_PAYROLL (المحرك) و 04_PARAMS (التشريعات) — لا hardcoding تشريعي. "
         "فروق Due vs Paid تُغذى من 32_RETRO_PAY لغلق gap G-07. "
         "كل قيمة يمكن تفعيلها أو إيقافها عبر مفاتيح MOD_PAYROLL و MOD_EMERGENCY_FUND وغيرها.")
    print_setup(ws)
    ws.freeze_panes = "C5"
    return ws


# --------------------------------------------------------------------------
# 36_SHIFTS — shift definitions + effective-dated roster (G-08)
# --------------------------------------------------------------------------
SHIFT_DEFS = [
    # code, ar, en, start hour, end hour, unpaid break minutes, rest days, note
    ("A", "صباحي", "Morning", 8, 16, 0, "Fri, Sat",
     "وردية نهارية 8 ساعات | 8-hour day shift"),
    ("B", "مسائي", "Evening", 16, 24, 0, "Fri, Sat",
     "وردية مسائية تنتهي منتصف الليل (ساعتان ليل) | Evening shift ending at midnight (2 night hours)"),
    ("C", "ليلي", "Night", 0, 8, 0, "Fri, Sat",
     "وردية ليلية تعبر منتصف الليل (6 ساعات ليل) | Overnight shift (6 night hours)"),
    # Part-time day: the roster must be able to state four scheduled hours.
    # Without it a part-time contract cannot be rostered at all, and the
    # roster-versus-ledger check would fail on every part-time row.
    ("D", "دوام جزئي", "Part-time", 8, 12, 0, "Fri, Sat",
     "وردية جزئية 4 ساعات (نمط PT4) | 4-hour part-time shift (PT4 pattern)"),
]

FULL_DAY_SHIFT_CODES = ["A", "B", "C"]


def roster_shift(emp_id, pattern, index):
    """The one place that decides which shift an employee works (G-08).

    The roster, the attendance import and the time ledger must never disagree:
    a 4-hour pattern takes the part-time shift, everyone else rotates over the
    full-day catalogue. Before this helper the attendance sample computed its
    own shift from a different modulo, so a change in the catalogue moved the
    punch clock away from the rosted shift.
    """
    if pattern == "PT4":
        return "D"
    return FULL_DAY_SHIFT_CODES[index % len(FULL_DAY_SHIFT_CODES)]


def sheet_shifts(wb, reg):
    ws = wb.create_sheet("36_SHIFTS")
    title(ws, "جدولة الورديات — تعريف الوردية وتناوب الأفراد والفجوات | Shift scheduling: shift catalogue, roster and coverage gaps", 13)
    subtitle(ws, 2, "كل وردية معرّفة بساعات بدء/انتهاء؛ ساعات العمل والليل تُحسب من الساعة لا تُكتب يدوياً. السجل يربط كل موظف بوردية ومدة سريان، و13_TIMESHEET يقرأ منه. | Each shift is defined by clock times; scheduled and night hours are derived, never typed. The roster binds each employee to a shift for a dated window, and 13_TIMESHEET reads it.", 13, 44)

    section(ws, 3, "أولاً: تعريف الورديات | Shift catalogue", 13)
    headers = ["كود / Code", "عربي / AR", "English", "بداية / Start", "نهاية / End",
               "راحة (دقيقة) / Break", "ساعات مقررة / Scheduled", "ساعات ليل / Night hours",
               "ليلية؟ / Night", "أيام الراحة / Rest days", "سريان من / From", "سريان إلى / To",
               "السند / Basis"]
    header_row(ws, 4, headers, [10, 14, 14, 9, 9, 11, 12, 12, 9, 16, 11, 11, 40], 44)
    r = 5
    for code, ar, en, start, end, brk, rest, note_txt in SHIFT_DEFS:
        ws.cell(row=r, column=1, value=code)
        ws.cell(row=r, column=2, value=ar)
        ws.cell(row=r, column=3, value=en)
        c = ws.cell(row=r, column=4, value=start)
        c.fill = INPUT_FILL
        c = ws.cell(row=r, column=5, value=end)
        c.fill = INPUT_FILL
        c = ws.cell(row=r, column=6, value=brk)
        c.fill = INPUT_FILL
        ws.cell(row=r, column=7, value=f"=ROUND(MOD($E{r}-$D{r},24)-$F{r}/60,2)")
        # night hours = overlap of [start, end) with the policy night window,
        # measured on the clock and wrapping past midnight.
        ws.cell(row=r, column=8, value=(
            f"=ROUND((MAX(0,MIN($E{r}/24,1)-MAX($D{r}/24,Shift_NightFrom/24))"
            f"+MAX(0,MIN($E{r}/24,1+Shift_NightTo/24)-MAX($D{r}/24,1))"
            f"+IF($D{r}/24<Shift_NightTo/24,MAX(0,MIN($E{r}/24,Shift_NightTo/24)-$D{r}/24),0))*24,2)"))
        ws.cell(row=r, column=9, value=f'=IF(H{r}>0,"Y","N")')
        ws.cell(row=r, column=10, value=rest)
        ws.cell(row=r, column=11, value=date(2026, 1, 1)).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=12, value=date(2099, 12, 31)).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=13, value="قانون العمل 14/2025 م117 (ساعات العمل) وم121 (أجر الإضافي ويوم الراحة) | Arts. 117 and 121")
        for cc in range(1, 14):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (10, 13)))
            if cc in (7, 8):
                cell.fill = CALC_FILL
                cell.number_format = "0.00"
            if cc == 9:
                cell.fill = CALC_FILL
        r += 1
    last_shift = r - 1
    make_table(ws, f"A4:M{last_shift}", "tblShifts")

    # policy window for the night premium (company policy layer, editable)
    ws.cell(row=last_shift + 2, column=1, value="نافذة العمل الليلي — سياسة الشركة (عدّلها لتطابق القرار المعتمد) | Night window — company policy, align to the applicable decree").font = Font(name=FONT_NAME, size=8, italic=True)
    a = ws.cell(row=last_shift + 3, column=1, value="من ساعة / From hour")
    a.font = Font(name=FONT_NAME, size=8)
    from_hour = ws.cell(row=last_shift + 3, column=2, value=22)
    from_hour.fill = INPUT_FILL
    b = ws.cell(row=last_shift + 4, column=1, value="إلى ساعة / To hour")
    b.font = Font(name=FONT_NAME, size=8)
    to_hour = ws.cell(row=last_shift + 4, column=2, value=6)
    to_hour.fill = INPUT_FILL
    reg["Shift_NightFrom"] = f"'36_SHIFTS'!$B${last_shift + 3}"
    reg["Shift_NightTo"] = f"'36_SHIFTS'!$B${last_shift + 4}"

    roster_head = last_shift + 6
    section(ws, roster_head, "ثانياً: سجل التناوب — من يعمل أي وردية ومتى | Roster: who works which shift, for which dated window", 13)
    rhead = roster_head + 1
    header_row(ws, rhead, ["الموظف / Employee", "الوردية / Shift", "من / From", "إلى / To",
                           "التناوب / Rotation", "أيام الراحة / Rest", "تعارض؟ / Overlap",
                           "تسلسل / Idx", "ملاحظة / Note"],
               [12, 10, 11, 11, 12, 12, 10, 8, 34], 40)
    r = rhead + 1
    first_roster = r
    emps = [e[0] for e in spec2.EMPLOYEES]
    patterns = {e[0]: e[20] for e in spec2.EMPLOYEES}
    for i, emp in enumerate(emps):
        code = roster_shift(emp, patterns[emp], i)
        ws.cell(row=r, column=1, value=emp).fill = INPUT_FILL
        ws.cell(row=r, column=2, value=code).fill = INPUT_FILL
        ws.cell(row=r, column=3, value=date(2026, 1, 1)).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=4, value=date(2099, 12, 31)).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=5, value="Fixed / ثابت")
        ws.cell(row=r, column=6, value="Fri, Sat")
        # overlap with any other roster row of the same employee
        ws.cell(row=r, column=7, value=(
            f'=MAX(0,SUMPRODUCT((Roster_Emp=$A{r})*(Roster_From<=$D{r})*(Roster_To>=$C{r}))-1)'))
        ws.cell(row=r, column=8, value=f"=ROW()-ROW($H${rhead})")
        # A declared note column that is blank in every row is an empty
        # structure; the note now follows the row's own overlap result.
        ws.cell(row=r, column=9, value=(
            f'=IF($G{r}>0,"تعارض تناوب — راجع التواريخ / roster overlap, fix the dates",'
            f'IF($B{r}="","لا وردية / no shift","لا تعارض / no overlap"))'))
        for cc in range(1, 10):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc == 9))
            if cc == 7:
                cell.fill = CALC_FILL
                cell.alignment = Alignment(horizontal="center")
            if cc == 8:
                cell.fill = CALC_FILL
                cell.alignment = Alignment(horizontal="center")
        r += 1
    last_roster = r - 1
    make_table(ws, f"A{rhead}:I{last_roster}", "tblRoster")
    dv_list(ws, f"B{first_roster}:B{last_roster}", "=Shift_Code", "Shift / الوردية")

    # ---- checks -----------------------------------------------------------
    chk = last_roster + 2
    section(ws, chk, "ثالثاً: فحوص الجدولة | Scheduling checks", 13)
    checks = [
        ("تعارضات في السجل (يجب 0) / Overlapping assignments (must be 0)",
         "=SUMPRODUCT(--(Roster_Overlap>0))", "count"),
        ("موظفون بلا وردية سارية في AS_OF (يجب 0) / Active employees without one live roster row",
         '=COUNTIF(Employee_LiveRoster,"<>1")', "count"),
        ("صفوف حضور بلا وردية (يجب 0) / Timesheet rows without a shift",
         '=SUMPRODUCT(--(TS_ShiftCode=""))', "count"),
        ("تطابق الساعات المقررة بين السجل والحضور (يجب 0 اختلاف) / Scheduled mismatch vs roster",
         "=SUMPRODUCT(--(TS_ShiftCode<>\"\"),--(TS_RosterSched<>TS_Scheduled))", "count"),
        ("ساعات ليلية محسوبة من الساعة / Night hours derived from clock times",
         f"=SUM(Shift_Night)", "hours"),
        # Art. 117 weekly ceiling: the longest shift times the maximum 6-day
        # week must not exceed the statutory maximum from 04_PARAMS.
        ("أقصى أسبوع مشتق من الورديات مقابل الحد القانوني / Longest shift x 6 days vs weekly cap",
         "=IF(MAX(Shift_Sched)*6>P_WORK_HOURS_WEEK,\"BREACH / تجاوز\",\"OK / مطابق\")", "status"),
    ]
    cr = chk + 1
    for label, formula, unit in checks:
        ws.cell(row=cr, column=1, value=label).font = Font(name=FONT_NAME, size=8)
        ws.merge_cells(start_row=cr, start_column=1, end_row=cr, end_column=5)
        c = ws.cell(row=cr, column=6, value=formula)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        c.fill = CALC_FILL
        c.alignment = Alignment(horizontal="center")
        ws.cell(row=cr, column=7, value=unit).font = Font(name=FONT_NAME, size=8)
        cr += 1
    cf_equal(ws, f"F{chk + 1}:F{chk + 3}", 0, GREEN)
    cf_formula(ws, f"F{chk + 1}:F{chk + 3}", f"F{chk + 1}>0", RED)

    note(ws, cr + 1, 9, "الوردية تُعرَّف بساعتي البدء والانتهاء؛ ساعاتها المقررة وساعاتها الليلية تُحسب منهما (مع نافذة ليل سياسة الشركة أعلاه). الحضور اليومي في 13_TIMESHEET يقرأ الوردية والساعات المقررة من السجل، وأجر الإضافي الليلي يظل من ساعات العمل الفعلية المُدخلة. | A shift is defined by its start and end clock times; scheduled and night hours are derived from them (with the policy night window above). The daily ledger reads the shift and its scheduled hours from the roster; the night premium is still paid on the actual hours entered.")

    reg.update({
        "Shift_Code": f"'36_SHIFTS'!$A$5:$A${last_shift}",
        "Shift_AR": f"'36_SHIFTS'!$B$5:$B${last_shift}",
        "Shift_Start": f"'36_SHIFTS'!$D$5:$D${last_shift}",
        "Shift_End": f"'36_SHIFTS'!$E$5:$E${last_shift}",
        "Shift_Sched": f"'36_SHIFTS'!$G$5:$G${last_shift}",
        "Shift_Night": f"'36_SHIFTS'!$H$5:$H${last_shift}",
        "Shift_NightFlag": f"'36_SHIFTS'!$I$5:$I${last_shift}",
        "Roster_Emp": f"'36_SHIFTS'!$A${first_roster}:$A${last_roster}",
        "Roster_Shift": f"'36_SHIFTS'!$B${first_roster}:$B${last_roster}",
        "Roster_From": f"'36_SHIFTS'!$C${first_roster}:$C${last_roster}",
        "Roster_To": f"'36_SHIFTS'!$D${first_roster}:$D${last_roster}",
        "Roster_Overlap": f"'36_SHIFTS'!$G${first_roster}:$G${last_roster}",
        "Roster_Idx": f"'36_SHIFTS'!$H${first_roster}:$H${last_roster}",
        "Roster_Count": f"'36_SHIFTS'!$A${first_roster}:$A${last_roster}",
    })
    print_setup(ws)
    ws.freeze_panes = "A5"
    return ws


# 37_CUSTODY_LOANS — asset custody and loans as lifecycles, not deduction columns (G-17)
def sheet_custody_loans(wb, reg):
    ws = wb.create_sheet("37_CUSTODY_LOANS")
    title(ws, "العهد والأصول والسلف والقروض — دورة حياة كاملة لا عمود استقطاع | Asset custody and loans: full lifecycle, not a deduction column", 14)
    subtitle(ws, 2, "م154/م114: العامل مسئول عما أُتلف من أدوات ومهمات، والاستقطاع من الأجر له حدود. كل أصل له حالة مشتقة من تاريخ الاستحقاق وتاريخ AS_OF، وكل قرض له أصل ومتبقٍ وأقساط تُغذي استقطاع 15_PAYROLL بمعادلة لا بكتابة.", 14)

    # ---- custody register -------------------------------------------------
    section(ws, 4, "أولاً: سجل العهد والأصول | Asset custody register", 14)
    header_row(ws, 5, ["كود الأصل / Asset", "النوع / Type", "التصنيف / Class", "الموظف / Holder",
                       "الاسم / Name", "تاريخ التسليم / Issued", "القيمة / Value EGP",
                       "الاستحقاق / Expected return", "تاريخ الإرجاع / Returned", "أيام الحيازة / Days held",
                       "الحالة / Status", "الشرط / Condition", "ملاحظة / Note"],
               [12, 22, 12, 11, 22, 11, 12, 12, 11, 10, 22, 12, 30], 46)
    assets = [
        ("AST-001", "حاسب محمول / Laptop", "IT", "EMP-001", date(2025, 6, 1), 45000, date(2028, 6, 1), None, "Good"),
        ("AST-002", "حاسب محمول / Laptop", "IT", "EMP-007", date(2024, 4, 15), 60000, date(2027, 4, 15), None, "Good"),
        ("AST-003", "سيارة / Vehicle", "Vehicle", "EMP-016", date(2023, 1, 10), 850000, date(2028, 1, 10), None, "Good"),
        ("AST-004", "هاتف / Mobile", "IT", "EMP-020", date(2026, 1, 5), 18000, date(2027, 1, 5), date(2026, 11, 1), "Good"),
        ("AST-005", "مهمات وقاية / PPE kit", "PPE", "EMP-030", date(2026, 2, 1), 3500, date(2026, 9, 30), None, "Replaced"),
        ("AST-006", "طقم عدة / Tool set", "Tool", "EMP-016", date(2024, 9, 1), 25000, date(2029, 9, 1), None, "Good"),
        ("AST-007", "حاسب محمول / Laptop", "IT", "EMP-028", date(2025, 11, 20), 52000, date(2028, 11, 20), None, "Good"),
        ("AST-008", "جهاز عرض / Projector", "IT", "EMP-010", date(2025, 3, 15), 22000, date(2027, 3, 15), None, "Fair"),
        ("AST-009", "سيارة / Vehicle", "Vehicle", "EMP-012", date(2022, 5, 1), 600000, date(2027, 5, 1), None, "Good"),
        ("AST-010", "بطاقة دخول / Access card", "Access", "EMP-004", date(2026, 1, 1), 200, date(2026, 12, 31), None, "Good"),
        ("AST-011", "حاسب محمول / Laptop", "IT", "EMP-022", date(2023, 8, 1), 48000, date(2026, 8, 1), None, "Fair"),
    ]
    r = 6
    ast_first = r
    for aid, kind, klass, emp, issued, value, due, returned, cond in assets:
        ws.cell(row=r, column=1, value=aid)
        ws.cell(row=r, column=2, value=kind)
        ws.cell(row=r, column=3, value=klass)
        ws.cell(row=r, column=4, value=emp)
        ws.cell(row=r, column=5, value=f'=IFERROR(INDEX(Employee_NameEN,MATCH($D{r},Employee_ID,0)),"NOT AN EMPLOYEE / غير موجود")')
        c = ws.cell(row=r, column=6, value=issued); c.number_format = "yyyy-mm-dd"
        c = ws.cell(row=r, column=7, value=value); c.number_format = "#,##0"
        c = ws.cell(row=r, column=8, value=due); c.number_format = "yyyy-mm-dd"
        c = ws.cell(row=r, column=9, value=returned); c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=10, value=f'=IF($I{r}<>"",$I{r}-$F{r},AS_OF-$F{r})')
        ws.cell(row=r, column=11, value=(
            f'=IF(T_MOD_CUSTODY<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF($I{r}<>"","RETURNED / مُرجع",'
            f'IF($H{r}<AS_OF,"OVERDUE / متأخر","IN CUSTODY / في العهدة")))'))
        ws.cell(row=r, column=12, value=cond)
        ws.cell(row=r, column=13, value=(
            f'=IF($K{r}="OVERDUE / متأخر","متابعة استرداد العهدة / chase the return",'
            f'IF($L{r}="Damaged","تقييم تلف / assess the damage",'
            f'IF($K{r}="RETURNED / مُرجع","لا إجراء / no action","عهدة قائمة / in custody")))'))
        for cc in range(1, 14):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8); cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (2, 11, 13)))
            if cc in (4, 6, 7, 8, 9, 12): cell.fill = INPUT_FILL
            if cc in (5, 10, 11): cell.fill = CALC_FILL
        r += 1
    ast_last = r - 1
    make_table(ws, f"A5:M{ast_last}", "tblAssets")
    dv_list(ws, f"C6:C{ast_last}", '"IT,Vehicle,Tool,PPE,Access,Other"', "Asset class")
    dv_list(ws, f"L6:L{ast_last}", '"Good,Fair,Replaced,Damaged,Lost"', "Asset condition")
    cf_equal(ws, f"K6:K{ast_last}", "OVERDUE / متأخر", RED)
    cf_equal(ws, f"K6:K{ast_last}", "IN CUSTODY / في العهدة", GREEN)
    cf_equal(ws, f"L6:L{ast_last}", "Damaged", AMBER)
    reg.update({
        "Custody_Asset": f"'37_CUSTODY_LOANS'!$A$6:$A${ast_last}",
        "Custody_Status": f"'37_CUSTODY_LOANS'!$K$6:$K${ast_last}",
        "Custody_Value": f"'37_CUSTODY_LOANS'!$G$6:$G${ast_last}",
        "Custody_Condition": f"'37_CUSTODY_LOANS'!$L$6:$L${ast_last}",
        "Custody_Holder": f"'37_CUSTODY_LOANS'!$D$6:$D${ast_last}",
    })
    note(ws, ast_last + 2, 14,
         "الحالة مشتقة من التاريخين لا مكتوبة: الفرع الأول يُغلق الأصل عند وجود تاريخ إرجاع، والثاني يُعلنه متأخراً إذا تجاوز تاريخ الاستحقاق تاريخ التقييم AS_OF. "
         "تغيير AS_OF_DATE إلى 2027 يحرّك الحالات تلقائياً. إتلاف الأصل يُسجل في الشرط، وقيمته أساس محتمل للاستقطاع وفق م114 لا استقطاعاً تلقائياً. | "
         "Status is derived from the two dates, never typed, so moving AS_OF_DATE moves the whole register.")

    # ---- loans register ---------------------------------------------------
    r = ast_last + 3
    section(ws, r, "ثانياً: سجل السلف والقروض والأقساط | Loans, advances and instalment schedule", 14)
    r += 1
    header_row(ws, r, ["كود القرض / Loan", "الموظف / Emp", "الاسم / Name", "النوع / Type",
                       "أصل القرض / Principal", "القسط الشهري / Instalment", "عدد الأقساط / Count",
                       "البداية / Start", "أقساط مدفوعة / Paid", "المتبقي / Outstanding",
                       "أقساط متبقية / Remaining", "آخر قسط / Final instalment", "الحالة / Status", "ملاحظة / Note"],
               [11, 11, 22, 16, 12, 12, 10, 11, 10, 12, 10, 12, 16, 28], 44)
    r += 1
    loan_first = r
    loans = [
        ("LN-001", "EMP-008", "قرض سكن / Housing loan", 120000, 10000, 12, date(2026, 1, 1), 11),
        ("LN-002", "EMP-016", "سلفة / Advance", 60000, 5000, 12, date(2025, 1, 1), 12),
        ("LN-003", "EMP-022", "قرض شخصي / Personal loan", 30000, 2500, 12, date(2026, 6, 1), 6),
        ("LN-004", "EMP-011", "سلفة / Advance", 15000, 1500, 10, date(2025, 6, 1), 10),
        ("LN-005", "EMP-012", "قرض سيارة / Car loan", 200000, 8000, 25, date(2026, 3, 1), 5),
    ]
    for lid, emp, kind, principal, inst, count, start, paid in loans:
        ws.cell(row=r, column=1, value=lid)
        ws.cell(row=r, column=2, value=emp)
        ws.cell(row=r, column=3, value=f'=IFERROR(INDEX(Employee_NameEN,MATCH($B{r},Employee_ID,0)),"NOT AN EMPLOYEE / غير موجود")')
        ws.cell(row=r, column=4, value=kind)
        c = ws.cell(row=r, column=5, value=principal); c.number_format = "#,##0"
        c = ws.cell(row=r, column=6, value=inst); c.number_format = "#,##0"
        ws.cell(row=r, column=7, value=count)
        c = ws.cell(row=r, column=8, value=start); c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=9, value=paid)
        ws.cell(row=r, column=10, value=f'=MAX(0,$E{r}-$I{r}*$F{r})')
        ws.cell(row=r, column=11, value=f'=MAX(0,$G{r}-$I{r})')
        ws.cell(row=r, column=12, value=f'=IF($K{r}>0,EDATE($H{r},$G{r}-1),"—")')
        ws.cell(row=r, column=12).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=13, value=(
            f'=IF(T_MOD_LOANS<>1,"OUT OF CYCLE / خارج الدورة",'
            f'IF($J{r}<=0,"CLOSED / مُغلق",'
            f'IF($I{r}>=$G{r},"CLOSED / مُغلق","ACTIVE / نشط")))'))
        ws.cell(row=r, column=14, value=(
            f'=IF($M{r}="CLOSED / مُغلق","لا إجراء / no action",'
            f'IF($J{r}<=0,"قرض مسدد — يُغلق / settled, close it",'
            f'IF($I{r}>=$G{r},"انتهى جدول الأقساط — يُغلق / schedule finished, close it",'
            f'"قسط شهري مستمر / monthly instalment running")))'))
        for cc in range(1, 15):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8); cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (3, 4, 13, 14)))
            if cc in (2, 4, 5, 6, 7, 8, 9, 14): cell.fill = INPUT_FILL
            if cc in (3, 10, 11, 12, 13): cell.fill = CALC_FILL
        r += 1
    loan_last = r - 1
    make_table(ws, f"A{loan_first-1}:N{loan_last}", "tblLoans")
    dv_list(ws, f"D{loan_first}:D{loan_last}", '"قرض شخصي / Personal loan,قرض سكن / Housing loan,قرض سيارة / Car loan,سلفة / Advance"', "Loan type")
    cf_equal(ws, f"M{loan_first}:M{loan_last}", "ACTIVE / نشط", GREEN)
    cf_equal(ws, f"M{loan_first}:M{loan_last}", "CLOSED / مُغلق", "F2F2F2")
    reg.update({
        "Loan_ID": f"'37_CUSTODY_LOANS'!$A${loan_first}:$A${loan_last}",
        "Loan_Emp": f"'37_CUSTODY_LOANS'!$B${loan_first}:$B${loan_last}",
        "Loan_Principal": f"'37_CUSTODY_LOANS'!$E${loan_first}:$E${loan_last}",
        "Loan_Installment": f"'37_CUSTODY_LOANS'!$F${loan_first}:$F${loan_last}",
        "Loan_Paid": f"'37_CUSTODY_LOANS'!$I${loan_first}:$I${loan_last}",
        "Loan_Count": f"'37_CUSTODY_LOANS'!$G${loan_first}:$G${loan_last}",
        "Loan_Outstanding": f"'37_CUSTODY_LOANS'!$J${loan_first}:$J${loan_last}",
        "Loan_Status": f"'37_CUSTODY_LOANS'!$M${loan_first}:$M${loan_last}",
    })

    # ---- control totals and the tie-out to payroll -------------------------
    r = loan_last + 3
    section(ws, r, "ثالثاً: إجماليات الرقابة وربط الاستقطاع بالراتب | Control totals and the tie-out to payroll", 14)
    r += 1
    totals = [
        ("عدد الأصول المسجلة / Assets registered", f"=COUNTA(Custody_Asset)", "0"),
        ("أصول في العهدة / Assets in custody", '=COUNTIF(Custody_Status,"IN CUSTODY*")', "0"),
        ("أصول متأخرة / Overdue assets", '=COUNTIF(Custody_Status,"OVERDUE*")', "0"),
        ("قيمة العهد القائمة / Value in custody (EGP)", '=SUMIF(Custody_Status,"IN CUSTODY*",Custody_Value)+SUMIF(Custody_Status,"OVERDUE*",Custody_Value)', "#,##0"),
        ("قروض نشطة / Active loans", '=COUNTIF(Loan_Status,"ACTIVE*")', "0"),
        ("أصل القروض النشطة / Principal of active loans", '=SUMIF(Loan_Status,"ACTIVE*",Loan_Principal)', "#,##0"),
        ("المتبقي من القروض / Outstanding (EGP)", '=SUMIF(Loan_Status,"ACTIVE*",Loan_Outstanding)', "#,##0"),
        ("الأقساط الشهرية المستحقة / Monthly instalments due", '=SUMIF(Loan_Status,"ACTIVE*",Loan_Installment)', "#,##0"),
        ("إجمالي استقطاع القرض في 15_PAYROLL", "=SUM(Payroll_Loan)", "#,##0"),
    ]
    for label, formula, fmt in totals:
        ws.cell(row=r, column=1, value=label).font = Font(name=FONT_NAME, size=9, bold=True)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws.cell(row=r, column=4, value=formula)
        c.font = Font(name=FONT_NAME, size=10, bold=True); c.fill = CALC_FILL; c.number_format = fmt
        c.alignment = Alignment(horizontal="center")
        r += 1
    inst_row = r - 2
    pay_row = r - 1
    ws.cell(row=r, column=1, value="فرق المطابقة / Tie-out variance").font = Font(name=FONT_NAME, size=9, bold=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=4, value=f"=ROUND(D{inst_row}-D{pay_row},2)")
    c.font = Font(name=FONT_NAME, size=10, bold=True); c.fill = CALC_FILL; c.number_format = "#,##0.00"
    c.alignment = Alignment(horizontal="center")
    var_row = r
    r += 1
    ws.cell(row=r, column=1, value="حالة المطابقة / Tie-out state").font = Font(name=FONT_NAME, size=9, bold=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=4, value=(
        f'=IF(T_MOD_LOANS<>1,"OUT OF CYCLE / خارج الدورة",'
        f'IF(ABS(D{var_row})<P_EGP_MINOR_UNIT,"RECONCILED / مطابق","OPEN ITEM / فرق مفتوح"))'))
    c.font = Font(name=FONT_NAME, size=10, bold=True); c.fill = CALC_FILL
    c.alignment = Alignment(horizontal="center")
    reg["Custody_LoanTieOut"] = f"'37_CUSTODY_LOANS'!$D${r}"
    reg["Custody_LoanVariance"] = f"'37_CUSTODY_LOANS'!$D${var_row}"
    note(ws, r + 2, 14,
         "الاستقطاع في 15_PAYROLL عمود Y صار SUMIFS من هذا السجل للأقساط النشطة، فلم يبق قرض يُدخل يدوياً في الراتب: إضافة قرض هنا تنعكس هناك، وأي استقطاع مكتوب بغير السجل يظهر كفرق في صف المطابقة. | "
         "The payroll loan deduction is now a SUMIFS over this register, so a loan is entered once, and a hand-typed deduction shows up as a tie-out variance here.")
    print_setup(ws)
    ws.freeze_panes = "A6"
    return ws


# 38_ATTENDANCE — device punch import, shift match and ledger reconciliation (G-08)
def sheet_attendance(wb, reg):
    """Fingerprint/clock import staging: raw punches in, matched hours out.

    Power Query cannot be stored in an openpyxl-created xlsx (G-04), so the
    import is column-wise: paste the device CSV under these headers (or open
    the CSV and copy B:F). Every derived figure is a formula over the punch,
    the dated roster and the shift catalogue — never a typed hour.
    """
    from datetime import time, timedelta

    ws = wb.create_sheet("38_ATTENDANCE")
    title(ws, "استيراد بصمة الأجهزة ومطابقتها بالوردية وسجل الحضور | Device punch import: match to the roster and reconcile with the time ledger", 18)
    subtitle(ws, 2, "ألصق ملف البصمة (CSV) في الأعمدة B–F: الموظف، التاريخ، الحضور، الانصراف، الجهاز. الساعات والليل والتأخير والانصراف المبكر والإضافي كلها معادلات من الوقت ومن سجل الورديات 36_SHIFTS. | Paste the device CSV into columns B–F; every hour is derived from the clock times and the dated roster.", 18, 44)

    section(ws, 4, "أولاً: البصمات المستوردة | Imported punches (paste the device file here)", 18)
    headers = ["كود البصمة / Punch", "الموظف / Employee", "التاريخ / Date", "الحضور / In", "الانصراف / Out",
               "الجهاز / Device", "الوردية / Shift", "بداية الوردية / Shift start", "ساعات مقررة / Scheduled",
               "ساعات العمل / Worked", "ساعات ليل / Night", "تأخير (دقيقة) / Late", "انصراف مبكر (دقيقة) / Early",
               "إضافي (ساعة) / OT", "الحالة / Status", "سجل الحضور / Ledger hours", "الفرق / Variance", "ملاحظة / Note"]
    header_row(ws, 5, headers, [12, 11, 11, 9, 9, 12, 8, 9, 10, 10, 9, 10, 12, 9, 26, 11, 9, 30], 48)

    # Deterministic sample: two workdays of real ledger rows with hours > 0.
    ledger = spec2.timesheet()
    dates = []
    for row in ledger:
        if row[1] not in dates:
            dates.append(row[1])
    sample = [row for row in ledger if row[1] in dates[:2] and row[4] > 0]
    emp_idx = {e[0]: i for i, e in enumerate(spec2.EMPLOYEES)}

    def clock(hours):
        hours = hours % 24
        hh = int(hours)
        mm = int(round((hours - hh) * 60))
        if mm == 60:
            hh = (hh + 1) % 24
            mm = 0
        return time(hh, mm)

    r = 6
    first = r
    for k, row in enumerate(sample, start=1):
        emp, d, _day, _sched, worked, _otd, _otn, late, _absent, _leave = row
        _pattern = next(e[20] for e in spec2.EMPLOYEES if e[0] == emp)
        _code = roster_shift(emp, _pattern, emp_idx[emp])
        start = {s[0]: s for s in SHIFT_DEFS}[_code][3]
        clock_in = clock(start + late / 60)
        clock_out = clock(start + late / 60 + worked)
        ws.cell(row=r, column=1, value=f"P-{k:04d}")
        ws.cell(row=r, column=2, value=emp)
        c = ws.cell(row=r, column=3, value=d)
        c.number_format = "yyyy-mm-dd"
        c = ws.cell(row=r, column=4, value=clock_in)
        c.number_format = "hh:mm"
        c = ws.cell(row=r, column=5, value=clock_out)
        c.number_format = "hh:mm"
        ws.cell(row=r, column=6, value="DEV-01" if k % 2 else "DEV-02")
        # G-08 binding: the shift is looked up from the dated roster, never typed.
        ws.cell(row=r, column=7, value=(
            f'=IF(T_MOD_SHIFTS=0,"",IFERROR(INDEX(Roster_Shift,'
            f'SUMPRODUCT((Roster_Emp=$B{r})*(Roster_From<=$C{r})*(Roster_To>=$C{r})*Roster_Idx)),""))'))
        ws.cell(row=r, column=8, value=(
            f'=IF($G{r}="","",IFERROR(INDEX(Shift_Start,MATCH($G{r},Shift_Code,0)),""))'))
        ws.cell(row=r, column=9, value=(
            f'=IF($G{r}="","",IFERROR(INDEX(Shift_Sched,MATCH($G{r},Shift_Code,0)),""))'))
        ws.cell(row=r, column=10, value=f'=IF(OR($D{r}="",$E{r}=""),"",ROUND(MOD($E{r}-$D{r},1)*24,2))')
        ws.cell(row=r, column=11, value=(
            f'=IF($J{r}="","",ROUND(24*(MAX(0,MIN($E{r}+IF($E{r}<=$D{r},1,0),1)-MAX($D{r},Shift_NightFrom/24))'
            f'+MAX(0,MIN($E{r}+IF($E{r}<=$D{r},1,0),1+Shift_NightTo/24)-MAX($D{r},1))'
            f'+IF($D{r}<Shift_NightTo/24,MAX(0,MIN($E{r}+IF($E{r}<=$D{r},1,0),Shift_NightTo/24)-$D{r}),0)),2))'))
        ws.cell(row=r, column=12, value=f'=IF($H{r}="",0,MAX(0,ROUND(($D{r}-$H{r}/24)*P_MINUTES_PER_DAY,0)))')
        ws.cell(row=r, column=13, value=(
            f'=IF($H{r}="","",MAX(0,ROUND((($D{r}+$I{r}/24)-($E{r}+IF($E{r}<$D{r},1,0)))*P_MINUTES_PER_DAY,0)))'))
        ws.cell(row=r, column=14, value=f'=IF($J{r}="","",MAX(0,ROUND($J{r}-$I{r},2)))')
        ws.cell(row=r, column=15, value=(
            f'=IF($G{r}="","NO ROSTER / بلا وردية",'
            f'IF($J{r}="","NO PUNCH / بلا بصمة",'
            f'IF($P{r}="","NOT IN LEDGER / خارج السجل",'
            f'IF(ABS($J{r}-$P{r})>P_ATTENDANCE_TIME_TOLERANCE_HOURS,"VARIANCE / فرق",'
            f'IF(AND($L{r}>0,$M{r}>0),"LATE+EARLY",'
            f'IF($L{r}>0,"LATE / تأخير",IF($M{r}>0,"EARLY / انصراف مبكر","MATCH / مطابق")))))))'))
        ws.cell(row=r, column=16, value=(
            f'=IFERROR(SUMIFS(TS_Worked,TS_Emp,$B{r},TS_Date,$C{r}),"")'))
        ws.cell(row=r, column=17, value=f'=IF(OR($J{r}="",$P{r}=""),"",ROUND($J{r}-$P{r},2))')
        ws.cell(row=r, column=18, value=(
            f'=IF($O{r}="","لا بصمة / no punch",'
            f'IF($O{r}="MATCH / مطابق","لا إجراء / no action",'
            f'"راجع الفرق مع المشرف / review the variance with the supervisor"))'))
        for cc in range(1, 19):
            cell = ws.cell(row=r, column=cc)
            cell.font = Font(name=FONT_NAME, size=8)
            cell.border = BOX
            cell.alignment = Alignment(vertical="center", wrap_text=(cc in (15, 18)))
            if cc in (1, 2, 3, 4, 5, 6):
                cell.fill = INPUT_FILL
            if cc in (9, 10, 11, 12, 13, 14, 16, 17):
                cell.number_format = "0.00"
            if cc in (7, 8):
                cell.alignment = Alignment(horizontal="center")
            if cc in (9, 10, 11, 12, 13, 14, 15, 16, 17):
                cell.fill = CALC_FILL
        r += 1
    last = r - 1
    make_table(ws, f"A5:R{last}", "tblAttendance")
    dv_list(ws, f"F6:F{last}", '"DEV-01,DEV-02"', "Punch device")
    cf_formula(ws, f"O6:O{last}", f'O6="VARIANCE / فرق"', RED)
    cf_formula(ws, f"O6:O{last}", f'O6="NO ROSTER / بلا وردية"', RED)
    cf_formula(ws, f"O6:O{last}", f'O6="NOT IN LEDGER / خارج السجل"', AMBER)
    cf_equal(ws, f"O6:O{last}", "MATCH / مطابق", GREEN)
    cf_equal(ws, f"O6:O{last}", "LATE / تأخير", AMBER)
    reg.update({
        "Attendance_Emp": f"'38_ATTENDANCE'!$B$6:$B${last}",
        "Attendance_Status": f"'38_ATTENDANCE'!$O$6:$O${last}",
        "Attendance_Worked": f"'38_ATTENDANCE'!$J$6:$J${last}",
        "Attendance_Ledger": f"'38_ATTENDANCE'!$P$6:$P${last}",
        "Attendance_Shift": f"'38_ATTENDANCE'!$G$6:$G${last}",
        "Attendance_Variance": f"'38_ATTENDANCE'!$Q$6:$Q${last}",
    })

    chk = last + 2
    section(ws, chk, "ثانياً: مطابقة الاستيراد | Import reconciliation", 18)
    checks = [
        ("بصمات مستوردة / Punches imported", f"=COUNTA($A$6:$A${last})", "0"),
        ("بصمات بلا وردية (يجب 0) / No roster row", f'=COUNTIF($O$6:$O${last},"NO ROSTER*")', "0"),
        ("بصمات خارج سجل الحضور (يجب 0) / Not in the time ledger", f'=COUNTIF($O$6:$O${last},"NOT IN LEDGER*")', "0"),
        ("بصمات بفرق ساعات (يجب 0) / Hour variance", f'=COUNTIF($O$6:$O${last},"VARIANCE*")', "0"),
        ("بصمات متأخرة / Late punches", f'=COUNTIF($O$6:$O${last},"LATE*")', "0"),
        ("بصمات بانصراف مبكر / Early punches", f'=COUNTIF($O$6:$O${last},"EARLY*")', "0"),
        ("إجمالي الساعات المستوردة / Imported hours", f"=ROUND(SUM($J$6:$J${last}),2)", "0.00"),
        ("إجمالي ساعات السجل / Ledger hours", f"=ROUND(SUM($P$6:$P${last}),2)", "0.00"),
        ("فرق الإجمالي (يجب 0) / Total variance", f"=ROUND(SUM($Q$6:$Q${last}),2)", "0.00"),
        ("ساعات ليلية مستوردة / Imported night hours", f"=ROUND(SUM($K$6:$K${last}),2)", "0.00"),
        ("إضافي مستورد / Imported overtime", f"=ROUND(SUM($N$6:$N${last}),2)", "0.00"),
    ]
    cr = chk + 1
    for label, formula, fmt in checks:
        ws.cell(row=cr, column=1, value=label).font = Font(name=FONT_NAME, size=8)
        ws.merge_cells(start_row=cr, start_column=1, end_row=cr, end_column=5)
        c = ws.cell(row=cr, column=6, value=formula)
        c.font = Font(name=FONT_NAME, bold=True, size=10, color="1F3864")
        c.fill = CALC_FILL
        c.number_format = fmt
        c.alignment = Alignment(horizontal="center")
        cr += 1
    cf_equal(ws, f"F{chk+2}:F{chk+5}", 0, GREEN)
    cf_formula(ws, f"F{chk+2}:F{chk+5}", f"F{chk+2}>0", RED)
    reg["Attendance_State"] = f"'38_ATTENDANCE'!$F${chk+9}"

    note(ws, cr + 1, 18,
         "طريقة الاستيراد: افتح ملف الجهاز (CSV) وانسخ الأعمدة المقابلة تحت B–F ثم أعد الحساب؛ البصمة والتاريخ والوقت مدخلات، وكل ما بعدها معادلات. "
         "الوردية تُقرأ من سجل التناوب المؤرخ في 36_SHIFTS، والساعات المقررة من كتالوج الورديات، وساعات السجل من 13_TIMESHEET بنفس الموظف والتاريخ. "
         "Power Query لا يمكن تضمينه في ملف xlsx مُنشأ برمجياً (G-04)، لذلك الاستيراد لصق أعمدة وليس اتصالاً حياً. "
         "الأساس القانوني: قانون العمل 14/2025 م117 (ساعات العمل) وم121 (الإضافي ويوم الراحة) — لا تُكتب ساعة يدوياً.")
    print_setup(ws)
    ws.freeze_panes = "C6"
    return ws
