"""Demo dataset, legal library and standards catalogue for the HRIS workbook.

All personal data is FICTIONAL test data generated for verification purposes.
"""
from datetime import date, timedelta

from spec import (COUNTRIES, GOVERNORATES, MARITAL, CONTRACT_TYPES, WORK_PATTERNS,
                  GRADES, JOB_FAMILIES, LEAVE_TYPES, PAY_ELEMENTS,
                  SEPARATION_REASONS, DOC_TYPES)

D = date

# id, name_ar, name_en, sex, dob, nationality, gov, serial, marital, disability,
# dependents, hire, ctype, contract_end, job_ar, job_en, family, grade, org,
# location, pattern, basic, housing, transport, other, variable, manager, email,
# phone, status, hazard
EMPLOYEES = [
    ("EMP-001", "أحمد مصطفى عبد الرحمن", "Ahmed Mostafa Abdelrahman", "M", D(1980, 4, 12), "EG", "01", "1234", "M", 0, 3, D(2015, 3, 1), "UNL", None, "مدير العمليات", "Operations Director", "OPS", "G1", "OPS-01", "القاهرة — المقر الرئيسي", "STD", 45000, 9000, 2500, 2000, 5000, "", "ahmed.mostafa@example.com", "01001234567", "Active", 0),
    ("EMP-002", "منى كامل السيد", "Mona Kamel Elsayed", "F", D(1985, 9, 3), "EG", "21", "2345", "M", 0, 2, D(2018, 7, 15), "UNL", None, "مدير الموارد البشرية", "HR Manager", "HR", "G2", "HR-01", "القاهرة — المقر الرئيسي", "HYB", 32000, 6000, 2000, 1500, 3000, "EMP-001", "mona.kamel@example.com", "01112345678", "Active", 0),
    ("EMP-003", "يوسف عادل حسن", "Youssef Adel Hassan", "M", D(1992, 1, 25), "EG", "01", "3456", "S", 0, 0, D(2023, 2, 1), "UNL", None, "محاسب أول", "Senior Accountant", "FIN", "G4", "FIN-01", "القاهرة — المقر الرئيسي", "STD", 14000, 2500, 1200, 800, 1000, "EMP-009", "youssef.adel@example.com", "01223456789", "Active", 0),
    ("EMP-004", "سلمى حسن محمود", "Salma Hassan Mahmoud", "F", D(1996, 6, 18), "EG", "12", "4567", "S", 0, 0, D(2025, 9, 1), "UNL", None, "أخصائي توظيف", "Recruitment Specialist", "HR", "G5", "HR-01", "القاهرة — المقر الرئيسي", "STD", 9500, 1500, 900, 500, 0, "EMP-002", "salma.hassan@example.com", "01034567890", "Active", 0),
    ("EMP-005", "كريم نبيل فؤاد", "Karim Nabil Fouad", "M", D(1999, 11, 30), "EG", "13", "5678", "S", 0, 0, D(2026, 10, 15), "FT1", D(2027, 10, 14), "مهندس مبتدئ", "Junior Engineer", "ENG", "G6", "ENG-01", "العاشر من رمضان", "STD", 7000, 1000, 800, 0, 0, "EMP-007", "karim.nabil@example.com", "01145678901", "Active", 1),
    ("EMP-006", "نورهان سامي عبد الله", "Nourhan Sami Abdullah", "F", D(1990, 3, 8), "EG", "01", "6789", "M", 1, 1, D(2019, 5, 5), "UNL", None, "أخصائي موارد بشرية", "HR Specialist (PWD)", "HR", "G4", "HR-01", "القاهرة — المقر الرئيسي", "STD", 18000, 3000, 1500, 1000, 0, "EMP-002", "nourhan.sami@example.com", "01256789012", "Active", 0),
    ("EMP-007", "جون سميث", "John Smith", "M", D(1982, 7, 21), "GB", "", "7788", "M", 0, 2, D(2024, 4, 1), "UNL", None, "مدير الهندسة", "Engineering Manager", "ENG", "G2", "ENG-01", "العاشر من رمضان", "STD", 95000, 15000, 4000, 3000, 8000, "EMP-001", "john.smith@example.com", "01567890123", "Active", 0),
    ("EMP-008", "رافي كومار", "Ravi Kumar", "M", D(1991, 12, 2), "IN", "", "8899", "M", 0, 1, D(2022, 8, 15), "FT5", D(2028, 8, 14), "مهندس برمجيات", "Software Engineer", "IT", "G4", "IT-01", "القاهرة — المقر الرئيسي", "REM", 40000, 7000, 2000, 1500, 2000, "EMP-007", "ravi.kumar@example.com", "01078901234", "Active", 0),
    ("EMP-009", "مريم فؤاد شكري", "Mariam Fouad Shoukry", "F", D(1974, 2, 14), "EG", "01", "9900", "M", 0, 2, D(2012, 1, 10), "UNL", None, "المدير المالي", "Finance Director", "FIN", "G1", "FIN-01", "القاهرة — المقر الرئيسي", "STD", 65000, 12000, 3000, 2500, 6000, "EMP-001", "mariam.fouad@example.com", "01189012345", "Active", 0),
    ("EMP-010", "عمر طارق إبراهيم", "Omar Tarek Ibrahim", "M", D(1988, 10, 9), "EG", "16", "1011", "M", 0, 3, D(2026, 2, 1), "UNL", None, "سائق", "Driver", "ADM", "G6", "ADM-01", "القاهرة — المقر الرئيسي", "STD", 7500, 1000, 1000, 0, 0, "EMP-002", "omar.tarek@example.com", "01290123456", "Active", 0),
    ("EMP-011", "هبة الله إبراهيم", "Heba Allah Ibrahim", "F", D(1994, 5, 27), "EG", "14", "1122", "M", 0, 1, D(2021, 3, 20), "UNL", None, "أخصائي مبيعات", "Sales Specialist", "SAL", "G5", "SAL-01", "الإسكندرية", "STD", 11000, 2000, 1500, 0, 4000, "EMP-001", "heba.ibrahim@example.com", "01012345098", "Active", 0),
    ("EMP-012", "مصطفى سعيد علي", "Mostafa Said Aly", "M", D(1987, 8, 13), "EG", "23", "1234", "M", 0, 2, D(2020, 9, 1), "UNL", None, "مشرف عمليات", "Operations Supervisor", "OPS", "G5", "OPS-02", "العاشر من رمضان", "SHF", 13000, 2200, 1200, 700, 1500, "EMP-001", "mostafa.said@example.com", "01123450987", "Active", 1),
    ("EMP-013", "فاطمة الزهراء محمد", "Fatma Elzahraa Mohamed", "F", D(1997, 12, 20), "EG", "01", "2345", "S", 0, 0, D(2024, 6, 10), "FT1", D(2027, 6, 9), "محللة بيانات", "Data Analyst", "IT", "G4", "IT-01", "القاهرة — المقر الرئيسي", "HYB", 16000, 3000, 1200, 800, 1000, "EMP-008", "fatma.mohamed@example.com", "01234560988", "Active", 0),
    ("EMP-014", "حسام الدين عادل", "Hossam Eldin Adel", "M", D(1979, 1, 5), "EG", "21", "3456", "M", 0, 4, D(2010, 4, 1), "UNL", None, "مدير الإنتاج", "Production Manager", "OPS", "G2", "OPS-02", "العاشر من رمضان", "STD", 38000, 7000, 2500, 2000, 4000, "EMP-001", "hossam.adel@example.com", "01045670989", "Active", 1),
    ("EMP-015", "دينا وليد سمير", "Dina Walid Samir", "F", D(1993, 7, 30), "EG", "01", "4567", "M", 0, 1, D(2022, 11, 1), "UNL", None, "أخصائي تدريب", "Training Specialist", "HR", "G5", "HR-01", "القاهرة — المقر الرئيسي", "STD", 12000, 2000, 1200, 700, 0, "EMP-002", "dina.walid@example.com", "01156789012", "Active", 0),
    ("EMP-016", "طارق عبد العزيز", "Tarek Abdelaziz", "M", D(1984, 9, 17), "EG", "12", "5678", "M", 0, 2, D(2017, 5, 15), "UNL", None, "مهندس صيانة", "Maintenance Engineer", "ENG", "G4", "ENG-01", "العاشر من رمضان", "SHF", 22000, 4500, 1800, 1200, 2500, "EMP-007", "tarek.abdelaziz@example.com", "01245670123", "Active", 1),
    ("EMP-017", "مي عبد الرحمن", "Mai Abdelrahman", "F", D(1998, 2, 11), "EG", "01", "6789", "S", 0, 0, D(2026, 1, 12), "FT1", D(2027, 1, 11), "منسق إداري", "Administrative Coordinator", "ADM", "G6", "ADM-01", "القاهرة — المقر الرئيسي", "STD", 8500, 1200, 800, 0, 0, "EMP-002", "mai.abdelrahman@example.com", "01067890124", "Active", 0),
    ("EMP-018", "محمد صلاح الدين", "Mohamed Salah Eldin", "M", D(1989, 6, 6), "EG", "13", "7890", "M", 0, 2, D(2021, 8, 1), "UNL", None, "أخصائي سلامة", "HSE Specialist", "HSE", "G4", "HSE-01", "العاشر من رمضان", "STD", 17500, 3000, 1500, 1000, 1500, "EMP-014", "mohamed.salah@example.com", "01167890213", "Active", 1),
    ("EMP-019", "سارة ياسر فتحي", "Sara Yasser Fathy", "F", D(1995, 4, 22), "EG", "01", "8901", "M", 0, 1, D(2023, 9, 15), "UNL", None, "محاسبة", "Accountant", "FIN", "G5", "FIN-01", "القاهرة — المقر الرئيسي", "HYB", 12500, 2200, 1200, 600, 800, "EMP-009", "sara.yasser@example.com", "01278901324", "Active", 0),
    ("EMP-020", "عبد الله رمضان", "Abdullah Ramadan", "M", D(1990, 11, 3), "EG", "24", "9012", "M", 0, 3, D(2019, 2, 1), "UNL", None, "فني كهرباء", "Electrical Technician", "ENG", "G6", "ENG-01", "العاشر من رمضان", "SHF", 9500, 1500, 900, 500, 1200, "EMP-016", "abdullah.ramadan@example.com", "01089012435", "Active", 1),
    ("EMP-021", "نادية حمدي", "Nadia Hamdy", "F", D(1977, 3, 19), "EG", "01", "0123", "W", 0, 1, D(2013, 10, 1), "UNL", None, "مدير الشئون الإدارية", "Administration Manager", "ADM", "G3", "ADM-01", "القاهرة — المقر الرئيسي", "STD", 26000, 5000, 2000, 1500, 2000, "EMP-001", "nadia.hamdy@example.com", "01190123456", "Active", 0),
    ("EMP-022", "كريم حسين", "Karim Hussein", "M", D(1993, 8, 8), "EG", "01", "1234", "M", 0, 1, D(2024, 1, 2), "UNL", None, "مطور تطبيقات", "Application Developer", "IT", "G4", "IT-01", "القاهرة — المقر الرئيسي", "REM", 21000, 4000, 1500, 1000, 2000, "EMP-008", "karim.hussein@example.com", "01090123467", "Active", 0),
    ("EMP-023", "أسماء مصطفى", "Asmaa Mostafa", "F", D(1999, 5, 14), "EG", "21", "2345", "S", 0, 0, D(2026, 7, 1), "FT1", D(2027, 6, 30), "أخصائي مبيعات", "Sales Specialist", "SAL", "G6", "SAL-01", "الإسكندرية", "STD", 7800, 1200, 900, 0, 2000, "EMP-011", "asmaa.mostafa@example.com", "01201234578", "Active", 0),
    ("EMP-024", "وليد شريف", "Walid Sherif", "M", D(1986, 12, 1), "EG", "01", "3456", "M", 0, 2, D(2018, 3, 12), "UNL", None, "مدير مشتريات", "Procurement Manager", "FIN", "G3", "FIN-02", "القاهرة — المقر الرئيسي", "STD", 27000, 5000, 2000, 1500, 3000, "EMP-009", "walid.sherif@example.com", "01112340987", "Active", 0),
    ("EMP-025", "ليلى إبراهيم", "Laila Ibrahim", "F", D(1991, 10, 26), "EG", "01", "4567", "M", 1, 0, D(2020, 12, 1), "UNL", None, "أخصائي دعم فني", "IT Support Specialist (PWD)", "IT", "G5", "IT-01", "القاهرة — المقر الرئيسي", "HYB", 14000, 2500, 1200, 800, 0, "EMP-008", "laila.ibrahim@example.com", "01023451789", "Active", 0),
    ("EMP-026", "عمر خالد", "Omar Khaled", "M", D(1997, 1, 9), "EG", "01", "5678", "S", 0, 0, D(2025, 4, 1), "UNL", None, "ممثل خدمة عملاء", "Customer Service Representative", "SAL", "G6", "SAL-02", "القاهرة — المقر الرئيسي", "STD", 8200, 1200, 800, 0, 1500, "EMP-011", "omar.khaled@example.com", "01234567801", "Active", 0),
    ("EMP-027", "مروة عاطف", "Marwa Atef", "F", D(1988, 7, 7), "EG", "14", "6789", "M", 0, 2, D(2016, 6, 1), "UNL", None, "رئيس قسم الرواتب", "Payroll Section Head", "HR", "G4", "HR-02", "القاهرة — المقر الرئيسي", "STD", 24000, 4500, 1800, 1200, 2500, "EMP-002", "marwa.atef@example.com", "01145678903", "Active", 0),
    ("EMP-028", "إسلام جمال", "Islam Gamal", "M", D(1994, 2, 28), "EG", "01", "7890", "M", 0, 1, D(2023, 5, 20), "UNL", None, "مهندس جودة", "Quality Engineer", "ENG", "G4", "ENG-01", "العاشر من رمضان", "STD", 19500, 3500, 1500, 1000, 1500, "EMP-007", "islam.gamal@example.com", "01056789034", "Active", 0),
    ("EMP-029", "هند مجدي", "Hend Magdy", "F", D(1996, 9, 12), "EG", "01", "8901", "S", 0, 0, D(2024, 10, 1), "UNL", None, "أخصائي تسويق", "Marketing Specialist", "SAL", "G5", "SAL-03", "القاهرة — المقر الرئيسي", "HYB", 13500, 2500, 1200, 800, 2000, "EMP-011", "hend.magdy@example.com", "01267890145", "Active", 0),
    ("EMP-030", "محمود عبد الفتاح", "Mahmoud Abdelfattah", "M", D(1983, 6, 4), "EG", "01", "9012", "M", 0, 3, D(2017, 9, 1), "UNL", None, "فني صيانة", "Maintenance Technician", "ENG", "G6", "ENG-01", "العاشر من رمضان", "SHF", 6800, 1000, 800, 0, 1000, "EMP-016", "mahmoud.abdelfattah@example.com", "01178901256", "Active", 1),
    # Part-time contract (PT + 4-hour pattern). It exists so the part-time hourly
    # floor (compliance control C-19) runs on a real record, not only in a test.
    ("EMP-031", "هشام فتحي السيد", "Hesham Fathy Elsayed", "M", D(2002, 6, 15), "EG", "01", "1357", "S", 0, 0, D(2026, 10, 1), "PT", None, "فني دعم ميداني (دوام جزئي)", "Field Support Technician (part-time)", "OPS", "G6", "OPS-02", "القاهرة — المقر الرئيسي", "PT4", 8000, 0, 0, 0, 0, "EMP-012", "hesham.fathy@example.com", "01123456701", "Active", 0),
]

# ---------------------------------------------------------- org structure ---
ORG_UNITS = [
    ("EXEC-01", "الإدارة التنفيذية", "Executive Office", "", "CC-1000", "Cairo HQ"),
    ("HR-01", "الموارد البشرية", "Human Resources", "EXEC-01", "CC-1100", "Cairo HQ"),
    ("HR-02", "الرواتب والمزايا", "Payroll & Benefits", "HR-01", "CC-1110", "Cairo HQ"),
    ("FIN-01", "المالية والمحاسبة", "Finance & Accounting", "EXEC-01", "CC-1200", "Cairo HQ"),
    ("FIN-02", "المشتريات", "Procurement", "FIN-01", "CC-1210", "Cairo HQ"),
    ("OPS-01", "العمليات", "Operations", "EXEC-01", "CC-1300", "Cairo HQ"),
    ("OPS-02", "الإنتاج", "Production", "OPS-01", "CC-1310", "10th of Ramadan"),
    ("ENG-01", "الهندسة", "Engineering", "EXEC-01", "CC-1400", "10th of Ramadan"),
    ("IT-01", "تقنية المعلومات", "Information Technology", "EXEC-01", "CC-1500", "Cairo HQ"),
    ("SAL-01", "المبيعات", "Sales", "EXEC-01", "CC-1600", "Alexandria"),
    ("SAL-02", "خدمة العملاء", "Customer Service", "SAL-01", "CC-1610", "Cairo HQ"),
    ("SAL-03", "التسويق", "Marketing", "SAL-01", "CC-1620", "Cairo HQ"),
    ("HSE-01", "السلامة والصحة المهنية", "Health, Safety & Environment", "OPS-01", "CC-1700", "10th of Ramadan"),
    ("ADM-01", "الشئون الإدارية", "Administration", "EXEC-01", "CC-1800", "Cairo HQ"),
]

BRANCHES = [
    ("BR-01", "المقر الرئيسي — القاهرة", "Head Office — Cairo", "01", "Cairo", 1),
    ("BR-02", "مصنع العاشر من رمضان", "10th of Ramadan Plant", "13", "10th of Ramadan", 1),
    ("BR-03", "فرع الإسكندرية", "Alexandria Branch", "02", "Alexandria", 1),
]

# ------------------------------------------------------------- timesheet ----
WORKDAYS = []
_d = D(2026, 11, 1)
while _d <= D(2026, 11, 30):
    if _d.weekday() not in (4, 5):  # Fri/Sat weekend in Egypt
        WORKDAYS.append(_d)
    _d += timedelta(days=1)


def timesheet():
    """Deterministic daily records: worked hours, OT, lateness, absence, leave."""
    rows = []
    # Scheduled hours come from the pattern catalogue itself. The previous
    # version read e[19], which is the location, so a compressed or part-time
    # pattern silently ran as an eight-hour day; and it typed 10 and 4 here,
    # which is a second copy of WORK_PATTERNS.
    pattern_hours = {p[0]: p[3] for p in WORK_PATTERNS}
    for i, e in enumerate(EMPLOYEES):
        pattern = e[20]
        sched = pattern_hours.get(pattern, 8)
        for j, d in enumerate(WORKDAYS):
            day_type = "Work"
            worked = float(sched)
            ot_d = 0.0
            ot_n = 0.0
            late = 0
            absent = 0.0
            leave = ""
            # deterministic variety
            if (i * 7 + j * 3) % 23 == 0:
                ot_d = 2.0
            if (i * 5 + j) % 37 == 0:
                ot_n = 1.5
            if (i * 11 + j) % 41 == 0:
                late = 20
            if (i * 13 + j) % 53 == 0:
                absent = float(sched)
                worked = 0.0
            if (i * 3 + j) % 29 == 0:
                leave = "AL"
                worked = 0.0
                absent = 0.0
            if (i * 17 + j) % 71 == 0:
                leave = "SL"
                worked = 0.0
                absent = 0.0
            if d == D(2026, 11, 18) and i in (4, 10):
                absent = float(sched)
                worked = 0.0
            # A real ten-workday absence run (2-15 Nov 2026). It crosses two
            # weekends, and it makes Art. 166 deemed resignation reachable from
            # the ledger itself instead of only from test T27.
            if e[0] == "EMP-013" and D(2026, 11, 2) <= d <= D(2026, 11, 15):
                absent = float(sched)
                worked = 0.0
                leave = ""
            rows.append((e[0], d, day_type, sched, worked, ot_d, ot_n, late, absent, leave))
    # Rest-day work: Art. 121 pays the equivalent of the day's wage plus a
    # substitute rest day, so the hours are priced by P_OT_RESTDAY_MULTIPLIER.
    # Friday 20 Nov 2026 is outside WORKDAYS (Egyptian Fri/Sat weekend).
    rest_day = D(2026, 11, 20)
    for i in (0, 1, 2):
        rows.append((EMPLOYEES[i][0], rest_day, "Rest", 0, 8.0, 0.0, 0.0, 0, 0.0, ""))
    rows.sort(key=lambda x: (x[1], x[0]))
    return rows


# ----------------------------------------------------------- legal library ---
# id, instrument_ar, instrument_en, article, topic_ar, topic_en, summary_ar,
# summary_en, module, obligation, applies_to, eff_from, status, verification, url
LEGAL = _LEGAL_BASE = [

    ("L14-002", "قانون العمل 14/2025", "Labour Law 14/2025", "2", "تفسير المدد", "Time computation",
     "السنة 365 يوماً والشهر 30 يوماً ما لم يُتفق على خلاف ذلك.", "A year is 365 days and a month 30 days unless agreed otherwise.",
     "Payroll", "Interpretive", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-004", "قانون العمل 14/2025", "Labour Law 14/2025", "4", "حظر العمل الجبري والتحرش", "Forced labour & harassment prohibition",
     "يحظر تشغيل العامل جبراً أو سخرة ويحظر التحرش أو التنمر أو العنف.", "Forced labour, harassment, bullying and violence are prohibited.",
     "Relations", "Prohibitive", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-006", "قانون العمل 14/2025", "Labour Law 14/2025", "6", "بطلان الشروط الأقل من القانون", "Void clauses below statutory minimum",
     "يقع باطلاً كل شرط أو اتفاق يخالف أحكام هذا القانون، ولو كان سابقاً على العمل به، إذا تضمن انتقاصاً من حقوق العامل المقررة فيه، أو إبراء من حقوق العامل الناشئة عن عقد العمل خلال مدة سريانه، أو خلال ثلاثة أشهر من تاريخ انتهائه. ويستمر العمل بأية مزايا أو شروط أفضل تكون مقررة، أو تقرر في عقود العمل الفردية، أو الجماعية أو الأنظمة الأساسية، أو غيرها من لوائح المنشأة، أو بمقتضى العرف.",
     "Any term or agreement contrary to the Law is void if it diminishes the worker's statutory rights or releases claims arising during employment or within three months after it ends; more favorable benefits established by contracts, workplace rules, or custom remain in force.",
     "Compliance", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-012", "قانون العمل 14/2025", "Labour Law 14/2025", "12", "العلاوة الدورية السنوية", "Annual periodic increment",
     "يستحق العاملون الذين تسرى في شأنهم أحكام هذا القانون علاوة سنوية دورية في تاريخ استحقاقها لا تقل عن (3%) من الأجر التأميني، وتستحق تلك العلاوة بانقضاء سنة من تاريخ التعيين، أو من تاريخ استحقاق العلاوة الدورية السابقة. وفي حالة تعرض المنشأة لظروف اقتصادية يتعذر معها صرف العلاوة الدورية المشار إليها، يعرض الأمر على المجلس القومي للأجور للبت في تخفيضها أو الإعفاء منها وذلك خلال ثلاثين يوما من تاريخ عرض الأمر عليه.",
     "Covered workers are entitled to an annual periodic increase of at least 3% of the insurable wage, due one year after hiring or after the previous increase became due; if economic circumstances prevent payment, the matter is referred to the National Wages Council to decide on reduction or exemption within 30 days.",
     "Reward", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-021", "قانون العمل 14/2025", "Labour Law 14/2025", "21", "صندوق تمويل التدريب", "Training & rehabilitation fund",
     "0.25% من الحد الأدنى للأجر التأميني على المنشآت التي تعمل بها 30 عاملاً فأكثر، بحد أدنى 10 وأقصى 30 جنيهاً سنوياً للعامل.", "0.25% of the minimum insurable wage for establishments with 30+ workers, min EGP 10 and max EGP 30 per worker per year.",
     "Payroll", "Mandatory", "Establishments 30+", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/en/egypt/law/03-05-2025/no-14?type=1&id=4774353&sub=12189636"),
    ("L14-035", "قانون العمل 14/2025", "Labour Law 14/2025", "35", "رد شهادة القيد", "Return of registration certificate",
     "مع عدم الإخلال بأحكام قانون حقوق الأشخاص ذوي الإعاقة، تلتزم المنشآت القائمة وقت تطبيق هذا القانون، وتلك التي تنشأ مستقبلاً، أن تعيد إلى الجهة الإدارية المختصة شهادة قيد العامل الصادرة عنها خلال خمسة وأربعين يوماً من تاريخ استلام العمل بعد استيفاء البيانات المدونة بها، وعليها تدوين رقم شهادة القيد، وتاريخها أمام اسم العامل في سجل قيد العمال بالمنشأة.",
     "Without prejudice to the Disability Rights Law, existing and future establishments must return the worker's registration certificate to the competent authority within 45 days of starting work after completing its details, and record the certificate number and date beside the worker's name in the establishment's worker register.",
     "Compliance", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-036", "قانون العمل 14/2025", "Labour Law 14/2025", "36", "بيان العاملين السنوي", "Annual workforce statement",
     "تلتزم المنشآت الخاضعة لأحكام هذا القانون بأن ترسل إلى الجهة الإدارية المختصة خلال ثلاثين يوماً من تاريخ بدء العمل بالمنشأة، بياناً مفصلاً بعدد العمال طبقاً لمؤهلاتهم، ومهنهم، وفئات أعمارهم، وجنسياتهم، ونوعهم، والأجور التي يتقاضونها. وعلى هذه المنشآت أن ترسل إلى تلك الجهة خلال شهر يناير من كل عام: (1) ما طرأ من تعديلات على البيانات (2) عدد الوظائف الشاغرة بسبب الإحلال أو التوسعات والوظائف الملغاة (3) بيان بتقدير الاحتياجات المتوقعة. وذلك كله وفق النماذج التي تعدها الوزارة المختصة. وعلى الجهة الإدارية موافاة الهيئة القومية للتأمين الاجتماعي بنسخة.",
     "Covered establishments must submit workforce details (qualifications, occupations, age groups, nationalities, sex, wages) within 30 days of starting operations, and each January report changes, vacancies/abolished positions, and projected needs per ministry forms; the authority forwards data to the National Social Insurance Authority.",
     "Compliance", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-054", "قانون العمل 14/2025", "Labour Law 14/2025", "54", "إجازة الوضع", "Maternity leave",
     "أربعة أشهر مدفوعة الأجر، لا تقل مدة ما بعد الوضع عن 45 يوماً، وبحد أقصى ثلاث مرات طوال الخدمة، مع تخفيض ساعة يومياً من الشهر السادس.", "Four months paid maternity leave, at least 45 days post-delivery, maximum three times in service, with one hour daily reduction from the sixth month.",
     "Time", "Mandatory", "Female workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://alhasswalawfirm.com/law-library/law-14-2025"),
    ("L14-055", "قانون العمل 14/2025", "Labour Law 14/2025", "55", "العودة بعد إجازة الوضع", "Return after maternity leave",
     "للعاملة بعد انتهاء إجازة الوضع الحق في العودة إلى وظيفتها أو وظيفة مماثلة لها دون الإخلال بأية مزايا كانت مقررة لوظيفتها الأصلية. ويحظر فصل العاملة أو إنهاء خدمتها أثناء إجازة الوضع، كما يحظر فصلها أو إنهاء خدمتها عقب عودتها من هذه الإجازة ما لم يثبت صاحب العمل أن الفصل أو الإنهاء لسبب مشروع.",
     "After maternity leave the worker has the right to return to her original or an equivalent position without losing any benefit attached to her original position. Dismissing or terminating her during maternity leave is prohibited, and so is dismissal or termination after her return unless the employer proves a legitimate reason.",
     "Relations", "Mandatory", "Female workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-057", "قانون العمل 14/2025", "Labour Law 14/2025", "57", "إجازة رعاية الطفل (سنتان)", "Unpaid childcare leave (up to 2 years)",
     "للعاملة في المنشأة التي تستخدم خمسين عاملاً فأكثر الحق في إجازة دون أجر لمدة لا تجاوز سنتين لرعاية طفلها، ولا تستحق لأكثر من ثلاث مرات طوال الخدمة، شريطة مرور سنة على وجودها في المنشأة.",
     "In establishments employing 50+ workers a female worker has the right to unpaid leave of up to two years to care for her child, no more than three times during service, provided she has been with the establishment at least one year.",
     "Time", "Mandatory", "Female workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-058", "قانون العمل 14/2025", "Labour Law 14/2025", "58", "إنهاء العقد بسبب الزواج/الحمل/الوضع", "Termination due to marriage, pregnancy or childbirth",
     "للعاملة أن تنهى عقد العمل بسبب زواجها أو حملها أو إنجابها، على أن تخطر صاحب العمل كتابة برغبتها في ذلك خلال ثلاثة أشهر من تاريخ إبرام عقد الزواج أو ثبوت الحمل أو الوضع، مع مراعاة ألا يؤثر ذلك على الحقوق المقررة لها.",
     "A female worker may terminate her contract because of marriage, pregnancy or childbirth, notifying the employer in writing within three months of the marriage, pregnancy or delivery, without prejudice to her statutory rights.",
     "Offboarding", "Mandatory", "Female workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-059", "قانون العمل 14/2025", "Labour Law 14/2025", "59", "نظام تشغيل النساء", "Women's work regulations",
     "يجب على صاحب العمل في حالة تشغيله عاملة أو أكثر أن يعلق في أماكن العمل أو تجمع العمال نسخة من نظام تشغيل النساء، ويتضمن إجراءات وضوابط وقواعد ومواعيد ساعات العمل المرن أو عن بعد للمرأة التي ترعى أطفالاً ذوي إعاقة أو أقزاماً.",
     "An employer employing one or more women must post a copy of the women's work regulations at the workplace or workers' assembly, including procedures and rules for flexible or remote working hours for women caring for children with disabilities or dwarfs.",
     "Compliance", "Mandatory", "Female workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-056", "قانون العمل 14/2025", "Labour Law 14/2025", "56", "فترات الإرضاع", "Breastfeeding periods",
     "للعاملة فترتان للإرضاع يومياً لا تقل كل منهما عن نصف ساعة، تُحسب من ساعات العمل.", "A working mother has two breastfeeding periods a day of at least half an hour each, counted within working hours.",
     "Time", "Mandatory", "Nursing mothers", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-060", "قانون العمل 14/2025", "Labour Law 14/2025", "60", "دار الحضانة", "Nursery obligation",
     "المنشآت التي تعمل بها 100 عاملة فأكثر تنشئ دار حضانة أو تتعاقد معها.", "Establishments with 100+ female workers must establish or contract a nursery.",
     "Compliance", "Mandatory", "100+ female workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-065", "قانون العمل 14/2025", "Labour Law 14/2025", "65", "ساعات عمل الأطفال", "Working hours of minors",
     "لا يزيد عمل الحدث على 6 ساعات يومياً بفاصل ساعة على الأقل، ويُحظر العمل الإضافي والعمل بين 7 مساءً و7 صباحاً.", "A minor may not work more than 6 hours a day with at least a one-hour break; overtime and work between 7 pm and 7 am are prohibited.",
     "Time", "Mandatory", "Minors under 18", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-089", "قانون العمل 14/2025", "Labour Law 14/2025", "89", "نسخ العقد وإيداعه", "Contract copies and deposit",
     "العقد بالعربية في أربع نسخ: صاحب العمل والعامل ومكتب التأمين الاجتماعي والجهة الإدارية؛ وإيداع تجديدات العقود المحددة المدة وإبلاغ انتهائها خلال 15 يوماً (قرار 214/2025 م4).", "The contract is in Arabic in four originals: employer, worker, social insurance office and the administrative authority; fixed-term renewals and terminations are filed within 15 days (Decree 214/2025 Art. 4).",
     "Onboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://manshurat.org/content/qnwn-lml-ljdyd-rqm-14-lsn-2025"),
    ("L14-090", "قانون العمل 14/2025", "Labour Law 14/2025", "90", "فترة الاختبار", "Probation period",
     "لا تزيد فترة الاختبار على ثلاثة أشهر ولا تتكرر لدى صاحب العمل نفسه.", "Probation may not exceed three months and may not be repeated with the same employer.",
     "Onboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/en/egypt/law/03-05-2025/no-14?type=1&id=4774353&sub=12189636"),
    ("L14-092", "قانون العمل 14/2025", "Labour Law 14/2025", "92", "ملف العامل", "Employee file",
     "على صاحب العمل إنشاء ملف ورقي أو إلكتروني لكل عامل يتضمن اسمه ومهنته ودرجة مهارته عند التحاقه بالعمل ومحل إقامته وحالته الاجتماعية وتاريخ بداية خدمته وأجره وبيان ما يطرأ عليه من تطورات والجزاءات التي وقعت عليه وبيان ما حصل عليه من إجازات، وإدراج صورة عقد العمل ومحاضر التحقيق إن وجدت وتقارير رؤسائه عن عمله.",
     "The employer must keep a paper or electronic file for each worker containing name, profession, skill level at hire, residence, marital status, service start date, wage, developments and penalties, leave taken, plus a copy of the contract, investigation minutes and supervisors' reports.",
     "Compliance", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-093", "قانون العمل 14/2025", "Labour Law 14/2025", "93", "نقل العامل إلى مكان العمل", "Transfer to the place of work",
     "يلتزم صاحب العمل بنقل العامل من الجهة التي تم التعاقد معه فيها إلى مكان العمل، كما يلتزم بإعادته إلى تلك الجهة خلال ثلاثة أيام من تاريخ انتهاء عقد العمل لأحد الأسباب المبينة في هذا القانون، ولو كان خلال فترة الاختبار، إلا إذا رفض العامل كتابة العودة خلال المدة المذكورة.",
     "The employer must transport the worker from the place of contracting to the place of work and return him within three days of contract termination for a reason stated in this Law, even during probation, unless the worker refuses in writing to return.",
     "Onboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-095", "قانون العمل 14/2025", "Labour Law 14/2025", "95", "استرداد نفقات التدريب", "Training cost recovery",
     "يلتزم العامل الذي تم تدريبه على نفقة صاحب العمل بأن يقضى لديه المدة المتفق عليها، وفي حالة تركه العمل قبل انقضاء هذه المدة يلتزم بسداد نفقات التدريب، دون إخلال بحق صاحب العمل في التعويض، ما لم ينص عقد العمل على خلاف ذلك.",
     "A worker trained at the employer's expense must serve the agreed period; if he leaves before it ends he must repay the training costs, without prejudice to the employer's right to compensation, unless the contract provides otherwise.",
     "Talent", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-101", "قانون العمل 14/2025", "Labour Law 14/2025", "101", "المجلس القومي للأجور", "National Wages Council",
     "تشكيل المجلس القومي للأجور برئاسة الوزير المعني بالتخطيط وتمثيل ثلاثي، ويختص بتحديد الحد الأدنى للأجور.", "The National Wages Council is tripartite and chaired by the planning minister; it sets the minimum wage.",
     "Reward", "Governance", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.almasdar.com/176087"),
    ("L14-104", "قانون العمل 14/2025", "Labour Law 14/2025", "104", "قرارات المجلس القومي للأجور", "National Wages Council decisions",
     "تلتزم المنشآت الخاضعة لأحكام هذا القانون بتنفيذ قرارات المجلس القومى للأجور، كل فيما يخصها.",
     "Establishments subject to this Law must implement the decisions of the National Wages Council, each within its scope.",
     "Payroll", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-114", "قانون العمل 14/2025", "Labour Law 14/2025", "114", "حجز/استقطاع الأجر", "Wage garnishment and deduction",
     "لا يجوز في جميع الأحوال الاستقطاع أو الحجز، أو النزول عن الأجر المستحق للعامل لأداء أي دين إلا في حدود خمسة وعشرين بالمائة من هذا الأجر، ويجوز رفع نسبة الخصم إلى خمسين بالمائة في حالة دين النفقة.",
     "In no case may deduction, garnishment or assignment of the worker's due wage be made to settle any debt except up to 25% of that wage, raised to 50% for maintenance debts.",
     "Payroll", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-115", "قانون العمل 14/2025", "Labour Law 14/2025", "115", "إثبات سداد الأجر", "Proof of wage payment",
     "لا تبرأ ذمة صاحب العمل إلا بتوقيع العامل في السجل أو كشوف الأجور أو التحويل البنكي، مع بيان بمفردات الأجر.", "Employer liability is discharged only by signed register, payroll sheet or bank transfer, with a pay statement.",
     "Payroll", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.aldhshan.com/2025/09/14-2025.html"),
    ("L14-117", "قانون العمل 14/2025", "Labour Law 14/2025", "117", "ساعات العمل", "Working hours",
     "لا يجوز تشغيل العامل فعلياً أكثر من 8 ساعات يومياً أو 48 ساعة أسبوعياً.", "Actual working time may not exceed 8 hours per day or 48 hours per week.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.aldhshan.com/2025/09/14-2025.html"),
    ("L14-118", "قانون العمل 14/2025", "Labour Law 14/2025", "118", "فترات الراحة", "Rest breaks",
     "فترة أو أكثر للطعام والراحة لا تقل عن ساعة، ولا يعمل العامل أكثر من 5 ساعات متصلة.", "One or more meal/rest breaks totalling at least one hour; no more than 5 consecutive hours of work.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.aldhshan.com/2025/09/14-2025.html"),
    ("L14-119", "قانون العمل 14/2025", "Labour Law 14/2025", "119", "الحد الأقصى للتواجد", "Maximum attendance span",
     "لا تجاوز الفترة بين بداية العمل ونهايته 10 ساعات، و12 ساعة للأعمال المتقطعة.", "The span from start to end of work may not exceed 10 hours (12 for intermittent work).",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://drhisham.org/tax-law/%D9%82%D9%88%D8%A7%D9%86%D9%8A%D9%86-%D8%A3%D8%AE%D8%B1%D9%89-%D8%B0%D8%A7%D8%AA-%D8%B5%D9%84%D8%A9/%D9%82%D8%A7%D9%86%D9%88%D9%86-14-%D9%84%D8%B3%D9%86%D8%A9-2025"),
    ("L14-120", "قانون العمل 14/2025", "Labour Law 14/2025", "120", "الراحة الأسبوعية", "Weekly rest",
     "راحة أسبوعية لا تقل عن 24 ساعة كاملة بعد 6 أيام عمل متصلة على الأكثر، وتكون مدفوعة الأجر.", "At least 24 consecutive hours of paid weekly rest after at most six consecutive working days.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://drhisham.org/tax-law/%D9%82%D9%88%D8%A7%D9%86%D9%8A%D9%86-%D8%A3%D8%AE%D8%B1%D9%89-%D8%B0%D8%A7%D8%AA-%D8%B5%D9%84%D8%A9/%D9%82%D8%A7%D9%86%D9%88%D9%86-14-%D9%84%D8%B3%D9%86%D8%A9-2025"),
    ("L14-121", "قانون العمل 14/2025", "Labour Law 14/2025", "121", "أجر العمل الإضافي", "Overtime pay",
     "لا يقل عن الأجر مضافاً إليه 35% للنهار و70% للّيل، ويوم مقابل عند التشغيل في يوم الراحة مع يوم بديل، وبحد أقصى 12 ساعة تواجد.", "At least wage +35% for daytime and +70% at night; a compensatory day for rest-day work; maximum 12 hours attendance.",
     "Payroll", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://eg.andersen.com/wp-content/uploads/2025/05/Translation-of-Labor-law-No.-14-of-2025.pdf"),
    ("L14-122", "قانون العمل 14/2025", "Labour Law 14/2025", "122", "إعلان جدول العمل", "Posting work schedule",
     "يلتزم صاحب العمل بإعلان جدول الراحة الأسبوعية وساعات العمل وفترات الراحة وإخطار الجهة الإدارية خلال 7 أيام.", "The employer must post weekly rest, hours and rest periods and notify the administrative authority within 7 days.",
     "Compliance", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://eg.andersen.com/wp-content/uploads/2025/05/Translation-of-Labor-law-No.-14-of-2025.pdf"),
    ("L14-123", "قانون العمل 14/2025", "Labour Law 14/2025", "123", "استثناءات من ساعات العمل", "Exemptions from working-hours rules",
     "لا تسرى أحكام المواد (117، 118، 119، 120/فقرة ثانية) على: 1- الوكلاء المفوضين عن صاحب العمل. 2- العمال المشتغلون بالأعمال التجهيزية والتكميلية. 3- العمال المخصصون للحراسة والنظافة. ويحدد الحد الأقصى لساعات العمل الفعلية والإضافية للأعمال (2،3) بقرار من الوزير المختص، ويستحق العمال أجرًا إضافيًا طبقاً للمادة (121).",
     "Articles 117-120 (para. 2) do not apply to: (1) agents authorised by the employer, (2) workers performing preparatory/complementary work, (3) guards and cleaners. The Minister sets the maximum actual and overtime hours for (2) and (3) by decision; those workers receive overtime pay under Article 121.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-124", "قانون العمل 14/2025", "Labour Law 14/2025", "124", "الإجازة السنوية", "Annual leave",
     "15 يوماً في السنة الأولى، 21 من الثانية، 30 بعد 10 سنوات أو تجاوز سن 50، و45 لذوي الإعاقة والأقزام، مع نسبية لمن أمضى 6 أشهر.", "15 days in year one, 21 from year two, 30 after 10 years or age 50, 45 for PWD, pro-rata after six months.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/en/egypt/law/03-05-2025/no-14?type=1&id=4774353&sub=12189636"),
    ("L14-125", "قانون العمل 14/2025", "Labour Law 14/2025", "125", "تنظيم الإجازة وترحيلها", "Leave scheduling & carry-over",
     "يحدد صاحب العمل مواعيد الإجازة السنوية حسب مقتضيات العمل وظروفه، ولا يجوز قطعها إلا لأسباب قوية تقتضيها مصلحة العمل. ولا يجوز للعامل النزول عن إجازته، ويلتزم بالقيام بالإجازة في التاريخ والمدة التي حددها صاحب العمل، وإذا رفض العامل كتابة القيام بالإجازة سقط حقه في اقتضاء مقابلها.",
     "The employer sets annual leave dates according to work requirements; leave may be interrupted only for compelling work reasons. The worker may not waive leave and must take it on the date and for the period set; if the worker refuses in writing to take leave, the right to its cash equivalent is forfeited.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-126", "قانون العمل 14/2025", "Labour Law 14/2025", "126", "إجازة الامتحانات", "Exam leave",
     "للعامل تحديد موعد إجازته عند التقدم لامتحان، بإخطار قبلها بعشرة أيام وإثبات دخول الامتحان.", "A worker sitting an exam may set leave dates with ten days' notice and proof of attendance.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://consortiolawfirm.com/egyptian-labor-law-2025-english-translation"),
    ("L14-128", "قانون العمل 14/2025", "Labour Law 14/2025", "128", "الإجازة العارضة والمولود", "Casual & paternity leave",
     "إجازة عارضة حتى 7 أيام سنوياً بحد أقصى يومين في المرة وتُحسب من السنوية، ويوم مدفوع يوم الولادة بحد أقصى ثلاث مرات.", "Casual leave up to 7 days a year (max 2 at a time) counted from annual leave; one paid day on childbirth, max three times.",
     "Time", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "http://fahmqanon.com/en/laws/14-2025/128"),
    ("L14-131", "قانون العمل 14/2025", "Labour Law 14/2025", "131", "الإجازة المرضية", "Sick leave",
     "إجازة مرضية وفق الجهة الطبية المختصة، وفي المنشآت الصناعية 3 أشهر بأجر ثم 6 أشهر بـ85% ثم 3 أشهر بـ75% كل ثلاث سنوات.", "Sick leave per the competent medical authority; in industrial establishments 3 months full pay, 6 at 85%, 3 at 75% every three years.",
     "Time", "Mandatory", "All (industrial regime 15/2017)", D(2025, 9, 1), "In force", "Official text reviewed", "https://alhasswalawfirm.com/law-library/law-14-2025"),
    ("L14-137", "قانون العمل 14/2025", "Labour Law 14/2025", "137", "لائحة تنظيم العمل", "Work regulations",
     "كل صاحب عمل يستخدم 10 عمال فأكثر يعد لائحة تنظيم العمل خلال 60 يوماً ويسلمها للجهة الإدارية.", "Every employer with 10+ workers prepares work regulations within 60 days and submits them to the authority.",
     "Compliance", "Mandatory", "10+ workers", D(2025, 9, 1), "In force", "Official text reviewed", "https://fahmqanon.com/laws/14-2025/137"),
    ("L14-148", "قانون العمل 14/2025", "Labour Law 14/2025", "148", "الجزاءات التأديبية", "Disciplinary penalties",
     "يكون الاختصاص بتوقيع جزاء الفصل من العمل للمحكمة العمالية المختصة، ويكون توقيع باقي الجزاءات التأديبية لصاحب العمل أو من يفوضه، ويكون لمدير المنشأة توقيع جزائي الإنذار الكتابي والخصم من الأجر لمدة لا تجاوز ثلاثة أيام. وفي جميع الأحوال، لا يجوز فصل العامل إلا إذا ارتكب خطأ جسيماً، ويعتبر من قبيل الخطأ الجسيم: (1) انتحال شخصية/مستندات مزورة (2) خطأ نشأت عنه أضرار جسيمة (3) تكرار عدم مراعاة تعليمات السلامة (4) إفشاء أسرار (5) منافسة صاحب العمل (6) سكر/مواد مخدرة (7) اعتداء على صاحب العمل/المدير.",
     "Dismissal authority rests with the competent Labour Court; other disciplinary penalties are imposed by the employer or delegate; the establishment manager may issue a written warning or a wage deduction of up to three days. Dismissal is permitted only for serious misconduct, including the seven listed cases, and must follow the Law's procedures.",
     "Relations", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-149", "قانون العمل 14/2025", "Labour Law 14/2025", "149", "التظلم والتسوية الودية", "Grievance & amicable settlement",
     "مع عدم الإخلال بحق التقاضي، إذا نشأ نزاع فردي بين صاحب العمل والعامل بشأن تطبيق أحكام هذا القانون، أو أي من القوانين ذات الصلة، كان لأي منهما خلال عشرة أيام من تاريخ نشوء النزاع أن يطلب تسويته ودياً بمعرفة لجنة (مدير مديرية العمل/من ينيبه رئيساً، العامل/من يمثله، صاحب العمل/من يمثله). ولرئيس اللجنة أن يستعين بذوي الخبرة. يجب أن تنتهي اللجنة من أعمالها خلال واحد وعشرين يوماً من تاريخ تقديم الطلب. إذا تمت التسوية الودية، يثبت رئيس اللجنة ذلك في محضر يوقعه طرفا النزاع، ويحال إلى قاضي الأمور الوقتية بالمحكمة العمالية المختصة، ويكون قابلاً للتنفيذ.",
     "Either party to an individual employment dispute may request conciliation by a three-member committee within ten days of the dispute arising. The committee has 21 days to act; a settlement is recorded and referred to the competent court's urgent-matters judge for an enforceable order within the scope of the settlement.",
     "Relations", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-153", "قانون العمل 14/2025", "Labour Law 14/2025", "153", "سجل الجزاءات المالية", "Financial penalties register",
     "يجب على صاحب العمل أن يمسك سجلاً ورقى أو إلكترونياً لقيد الجزاءات المالية الموقعة على العمال، مع بيان سبب توقيعها واسم العامل ومقدار أجره، وأن يفرد لحصيلتها حساباً خاصاً للصرف على عمال المنشأة في الأغراض الاجتماعية والثقافية والرياضية، ولا يجوز صرف هذه المبالغ للوفاء بالالتزامات المنصوص عليها في المادة (272) من هذا القانون وتوزع حصيلة تلك الأموال عند تصفية المنشأة بالتساوي على العمال الموجودين بها وقت التصفية.",
     "Employers must keep a paper or electronic register of financial penalties, stating the reason, worker's name, and wage, and place the proceeds in a separate account for workers' social, cultural, and sports purposes; those funds cannot be used to meet Article 272 obligations and must be distributed equally among the workers present when the establishment is liquidated.",
     "Relations", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-154", "قانون العمل 14/2025", "Labour Law 14/2025", "154", "مكافأة نهاية الخدمة للعقد محدد المدة", "End-of-service gratuity (fixed-term)",
     "ينتهي العقد المحدد المدة بانقضاء مدته، وإذا أنهى صاحب العمل العقد استحق العامل مكافأة شهر عن كل سنة خدمة.", "A fixed-term contract ends on expiry; if the employer terminates it, the worker is entitled to one month's wage per year of service.",
     "Offboarding", "Mandatory", "Fixed-term", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/en/egypt/law/03-05-2025/no-14?type=1&id=4774353&sub=12189636"),
    ("L14-156", "قانون العمل 14/2025", "Labour Law 14/2025", "156", "مهلة الإخطار", "Notice period",
     "لأي من طرفي العقد غير محدد المدة إنهاؤه بإخطار كتابي قبل ثلاثة أشهر.", "Either party to an indefinite contract may terminate it with three months' written notice.",
     "Offboarding", "Mandatory", "Indefinite", D(2025, 9, 1), "In force", "Official text reviewed", "https://drhisham.org/tax-law/%D9%82%D9%88%D8%A7%D9%86%D9%8A%D9%86-%D8%A3%D8%AE%D8%B1%D9%89-%D8%B0%D8%A7%D8%AA-%D8%B5%D9%84%D8%A9/%D9%82%D8%A7%D9%86%D9%88%D9%86-14-%D9%84%D8%B3%D9%86%D8%A9-2025"),
    ("L14-157", "قانون العمل 14/2025", "Labour Law 14/2025", "157", "مبرر الإنهاء المشروع", "Legitimate termination ground",
     "لا يجوز إنهاء العقد غير محدد المدة إلا بمبرر مشروع وكاف وفى وقت مناسب لظروف العمل.", "An indefinite contract may only be terminated for a legitimate and sufficient ground, at a time suited to work circumstances.",
     "Offboarding", "Mandatory", "Indefinite", D(2025, 9, 1), "In force", "Official text reviewed", "https://drhisham.org/tax-law/%D9%82%D9%88%D8%A7%D9%86%D9%8A%D9%86-%D8%A3%D8%AE%D8%B1%D9%89-%D8%B0%D8%A7%D8%AA-%D8%B5%D9%84%D8%A9/%D9%82%D8%A7%D9%86%D9%88%D9%86-14-%D9%84%D8%B3%D9%86%D8%A9-2025"),
    ("L14-158", "قانون العمل 14/2025", "Labour Law 14/2025", "158", "سريان الإخطار", "Notice effectiveness",
     "لا يجوز تعليق الإخطار على شرط، ويبدأ سريان المهلة من تاريخ تسلمه.", "Notice may not be conditional; the period runs from receipt.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://drhisham.org/tax-law/%D9%82%D9%88%D8%A7%D9%86%D9%8A%D9%86-%D8%A3%D8%AE%D8%B1%D9%89-%D8%B0%D8%A7%D8%AA-%D8%B5%D9%84%D8%A9/%D9%82%D8%A7%D9%86%D9%88%D9%86-14-%D9%84%D8%B3%D9%86%D8%A9-2025"),
    ("L14-159", "قانون العمل 14/2025", "Labour Law 14/2025", "159", "الإخطار خلال الإجازة", "Notice during leave",
     "لا يجوز توجيه الإخطار خلال الإجازات، وتبدأ المهلة من اليوم التالي لانتهاء الإجازة.", "Notice may not be served during leave; the period starts the day after leave ends.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.aldhshan.com/2025/09/14-2025.html"),
    ("L14-160", "قانون العمل 14/2025", "Labour Law 14/2025", "160", "استمرار العقد خلال المهلة", "Contract continues during notice",
     "يظل العقد قائماً طوال مهلة الإخطار ويلتزم الطرفان بتنفيذ التزاماته.", "The contract remains in force throughout the notice period with all obligations.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.aldhshan.com/2025/09/14-2025.html"),
    ("L14-164", "قانون العمل 14/2025", "Labour Law 14/2025", "164", "أجر مهلة الإخطار عند الإنهاء الفوري", "Wages for the notice period",
     "إذا أنهى صاحب العمل العقد بغير مهلة يلتزم بأجر ما تبقى من مهلة الإخطار.", "If the employer terminates without notice it owes the wages for the remaining notice period.",
     "Offboarding", "Mandatory", "Indefinite", D(2025, 9, 1), "In force", "Official text reviewed", "https://manshurat.org/content/qnwn-lml-ljdyd-rqm-14-lsn-2025"),
    ("L14-165", "قانون العمل 14/2025", "Labour Law 14/2025", "165", "تعويض الفصل التعسفي", "Unlawful dismissal compensation",
     "تعويض لا يقل عن أجر شهرين لكل سنة خدمة، إضافة إلى الحقوق الأخرى.", "Compensation of not less than two months' wage per year of service, in addition to other entitlements.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://manshurat.org/content/qnwn-lml-ljdyd-rqm-14-lsn-2025"),
    ("L14-166", "قانون العمل 14/2025", "Labour Law 14/2025", "166", "الاستقالة الحكمية بالغياب", "Deemed resignation by absence",
     "يعد العامل مستقيلاً إذا تغيب أكثر من 20 يوماً متقطعة أو 10 أيام متتالية مع إنذار موصى عليه.", "Deemed resigned after more than 20 interrupted or 10 consecutive days' absence, after registered warning.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-167", "قانون العمل 14/2025", "Labour Law 14/2025", "167", "الاستقالة", "Resignation",
     "استقالة كتابية موقعة ومعتمدة، ولا تنتهي الخدمة إلا بقرار قبول، وتُعد مقبولة بفوات 10 أيام، مع حق العدول خلال 10 أيام.", "Written certified resignation; service ends on acceptance, deemed accepted after 10 days, with 10-day withdrawal right.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-171", "قانون العمل 14/2025", "Labour Law 14/2025", "171", "سن التقاعد", "Retirement age",
     "لا يجوز تحديد سن التقاعد بأقل من 60 سنة.", "Retirement age may not be set below 60.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://manshurat.org/content/qnwn-lml-ljdyd-rqm-14-lsn-2025"),
    ("L14-172", "قانون العمل 14/2025", "Labour Law 14/2025", "172", "مكافأة ما بعد الستين", "Gratuity for work after 60",
     "لمن يعمل بعد الستين بلا حق تأميني: نصف شهر لكل سنة من الخمس الأولى وشهر لكل سنة بعدها؛ ويسري على خدمة ما قبل 18 عند بلوغه.", "For work after 60 without an insurance entitlement: half a month per year for the first five years and one month per year thereafter; service before 18 is counted on reaching 18.",
     "Offboarding", "Mandatory", "Post-60 without pension", D(2025, 9, 1), "In force", "Official text reviewed", "https://manshurat.org/content/qnwn-lml-ljdyd-rqm-14-lsn-2025"),
    ("L14-174", "قانون العمل 14/2025", "Labour Law 14/2025", "174", "إنهاء العقد بعقوبة جناية/جنحة", "Termination on criminal conviction",
     "لصاحب العمل أن ينهى عقد العمل ولو كان محدد المدة، أو مبرماً لإنجاز عمل معين إذا حكم نهائياً على العامل بعقوبة جناية أو بعقوبة مقيدة للحرية في جريمة ماسة بالشرف أو الأمانة، وذلك ما لم تأمر المحكمة بوقف تنفيذ العقوبة.",
     "The employer may terminate the contract even if fixed-term or for a specific task if the worker is finally convicted of a felony or a freedom-restricting penalty in a crime involving honour or integrity, unless the court orders suspension of the sentence.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-175", "قانون العمل 14/2025", "Labour Law 14/2025", "175", "شهادة الخبرة ورد الأوراق", "Experience certificate & return of documents",
     "يلتزم صاحب العمل بأن يمكن العامل من الاطلاع على تدرجه الوظيفي وعناصر أجره، وأن يعطى العامل بناء على طلبه ودون مقابل شهادة تحدد خبرته وكفاءته المهنية، وذلك أثناء سريان العقد، أو عند انتهائه. ويلتزم صاحب العمل بمنح العامل عند انتهاء علاقة العمل شهادة يبين فيها تاريخ التحاقه بالعمل، وتاريخ انتهائه، ونوع العمل الذي كان يؤديه، والمزايا التي كان يحصل عليها، ويجوز بناء على طلب العامل، أن تتضمن تلك الشهادة مقدار الأجر الذي كان يتقاضاه، وسبب انتهاء علاقة العمل، وذلك خلال خمسة عشر يوماً من تاريخ طلبها. كما يلتزم بأن يرد للعامل عند انتهاء علاقة العمل ما يكون قد أودعه لديه من أوراق، أو شهادات، أو أدوات، وما يفيد إخلاء طرفه، فور طلبهم.",
     "The employer must let the worker inspect their job progression and wage components and provide, on request and free of charge, a certificate of experience and professional competence during or at the end of the contract. At the end of employment, the employer must issue a service certificate with specified details within 15 days of request and return the worker's deposited documents, certificates, tools, and clearance evidence upon request.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("L14-260", "قانون العمل 14/2025", "Labour Law 14/2025", "260", "الإبلاغ عن إصابات العمل", "Work-injury notification",
     "إبلاغ الجهة الإدارية عن الحادث الجسيم أو أعراض المرض المهني خلال 24 ساعة، وإحصاءات نصف سنوية للمنشآت 30 عاملاً فأكثر في يناير ويوليو؛ أما إبلاغ الشرطة فع خلال 48 ساعة وفق قانون التأمينات 148/2019 م61.", "Notify the administrative authority of a serious accident or occupational-disease symptoms within 24 hours, with half-yearly statistics for establishments of 30+ workers in January and July; police notification is within 48 hours under Social Insurance Law 148/2019 Art. 61.",
     "HSE", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/en/egypt/law/03-05-2025/no-14?type=1&id=4774353&sub=12189636"),
    ("L14-288", "قانون العمل 14/2025", "Labour Law 14/2025", "288", "جزاءات مخالفات العقد والإجازات والساعات", "Penalties for contract, hours and leave breaches",
     "غرامة 500 إلى 5,000 جنيهاً لكل عامل عن المخالفات الواردة بالمواد 89 و90 و117-119 و121 و124 و131 و156 و159 و164 وغيرها، وتُضاعف عند التكرار.", "A fine of EGP 500 to 5,000 per worker for breaches of Articles 89, 90, 117-119, 121, 124, 131, 156, 159 and 164, doubled on repetition.",
     "Compliance", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://manshurat.org/content/qnwn-lml-ljdyd-rqm-14-lsn-2025"),
    ("L148-019", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "19", "نسب الاشتراك", "Contribution rates",
     "حصة العامل 11% (9% شيخوخة + 1% مرض + 1% مكافأة) وحصة صاحب العمل 18.75% في القطاع الخاص.", "Employee 11% (9% old-age + 1% sickness + 1% reward) and employer 18.75% in the private sector.",
     "Payroll", "Mandatory", "Private sector", D(2020, 1, 1), "In force", "Secondary source", "https://npiegypt.com/articles/social-insurance/social-insurance-contribution-rates-egypt"),
    ("L148-036", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "36", "نظام المكافأة", "End-of-service reward scheme",
     "1% من الأجر التأميني يتحمله صاحب العمل و1% من العامل في حساب شخصي.", "1% of insurable wage from employer and 1% from employee into a personal account.",
     "Payroll", "Mandatory", "Insured", D(2020, 1, 1), "In force", "Secondary source", "https://npiegypt.com/articles/social-insurance/social-insurance-contribution-rates-egypt"),
    ("L148-046", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "46", "إصابات العمل", "Work injury insurance",
     "1% للأعباء المالية و0.5% للأعباء النقدية يتحملها صاحب العمل، وقد ترتفع حسب درجة الخطورة.", "1% medical and 0.5% cash work-injury contributions by the employer, adjustable by risk class.",
     "Payroll", "Mandatory", "Insured", D(2020, 1, 1), "In force", "Secondary source", "https://npiegypt.com/articles/social-insurance/social-insurance-contribution-rates-egypt"),
    ("L148-070", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "70", "تأمين المرض", "Sickness insurance",
     "3.25% يتحملها صاحب العمل و1% يتحملها العامل في القطاع الخاص.", "3.25% employer and 1% employee sickness contribution in the private sector.",
     "Payroll", "Mandatory", "Private sector", D(2020, 1, 1), "In force", "Secondary source", "https://npiegypt.com/articles/social-insurance/social-insurance-contribution-rates-egypt"),
    ("L148-121", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "121", "مواعيد السداد", "Payment deadlines",
     "الاشتراكات مستحقة أول الشهر التالي، ولا يفرض مقابل تأخير عند السداد خلال 15 يوماً.", "Contributions due on the first of the following month; no late charge within 15 days.",
     "Payroll", "Mandatory", "Employers", D(2020, 1, 1), "In force", "Secondary source", "https://npiegypt.com/articles/social-insurance/social-insurance-contribution-rates-egypt"),
    ("L91-008", "قانون الضريبة على الدخل 91/2005", "Income Tax Law 91/2005", "8", "شرائح ضريبة المرتبات", "Salary tax brackets",
     "شرائح 0% حتى 40 ألف، 10% حتى 55 ألفاً، 15% حتى 70 ألفاً، 20% حتى 200 ألف، 22.5% حتى 400 ألف، 25% لما زاد، مع جداول تصاعدية لمن تجاوز 600 ألف.", "Brackets 0% to 40k, 10% to 55k, 15% to 70k, 20% to 200k, 22.5% to 400k, 25% above, with tier tables above 600k.",
     "Payroll", "Mandatory", "All taxpayers", D(2024, 3, 1), "In force", "Secondary source", "https://taxsummaries.pwc.com/egypt/individual/taxes-on-personal-income"),
    ("L91-013", "قانون الضريبة على الدخل 91/2005", "Income Tax Law 91/2005", "13", "الإعفاء الشخصي", "Personal exemption",
     "إعفاء شخصي سنوي 20,000 جنيه للمرتبات.", "Annual personal exemption of EGP 20,000 for salaries.",
     "Payroll", "Mandatory", "All taxpayers", D(2024, 3, 1), "In force", "Secondary source", "https://taxsummaries.pwc.com/egypt/individual/taxes-on-personal-income"),
    ("L91-015", "قانون الضريبة على الدخل 91/2005", "Income Tax Law 91/2005", "15", "موعد توريد الضريبة المستقطعة", "Payroll tax remittance",
     "تُورد الضريبة المستقطعة من المرتبات خلال أول 15 يوماً من الشهر التالي مع الإقرار الشهري.", "Withheld salary tax is remitted within the first 15 days of the following month with the monthly return.",
     "Tax", "Mandatory", "Employers", D(2005, 7, 1), "In force", "Needs legal review", "https://eta.gov.eg/sites/default/files/2024-03/law_no.91-2005.pdf"),
    ("L148-061", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "61", "الإبلاغ عن إصابات العمل", "Reporting work injuries",
     "يُبلّغ عن إصابة العمل الجسيمة للشرطة خلال 48 ساعة من غياب العامل، وتُخطر الهيئة فوراً بالنموذج المقرر.", "A serious work injury is reported to the police within 48 hours of the worker's absence, and the authority is notified immediately on the prescribed form.",
     "Relations", "Mandatory", "Employers", D(2020, 1, 1), "In force", "Needs legal review", "https://www.nosi.gov.eg/ar/Lists/NOSILibrary/2-12-2019.pdf"),
    ("L148R-146", "اللائحة التنفيذية لقانون التأمينات 148/2019", "Executive regulations of Social Insurance Law 148/2019", "146", "نموذج الإبلاغ عن الإصابة", "Injury notification form",
     "تحدد اللائحة النموذج (22) وبياناته وإجراءات إخطار الهيئة عن إصابة العمل.", "The regulations set out Form 22, its data and the procedure for notifying the authority of a work injury.",
     "Relations", "Mandatory", "Employers", D(2020, 1, 1), "In force", "Needs legal review", "https://www.nosi.gov.eg/ar/Lists/NOSILibrary/2-12-2019.pdf"),
    ("L7-2024", "قانون 7/2024 بتعديل قانون الضريبة", "Law 7/2024 amending the Income Tax Law", "8, 13", "تعديل الشرائح والإعفاء", "Bracket & exemption amendment",
     "أحل الجدول الجديد للشرائح والإعفاء الشخصي 20,000 جنيه اعتباراً من 1/3/2024.", "Introduced the new bracket table and EGP 20,000 exemption from 1 March 2024.",
     "Payroll", "Mandatory", "All taxpayers", D(2024, 3, 1), "In force", "Secondary source", "https://www.openaccountants.com/skills/eg-income-tax"),
    ("NWC-2025-03", "قرار المجلس القومي للأجور — مارس 2025", "National Wages Council decision — March 2025", "-", "الحد الأدنى لأجر القطاع الخاص 7,000 ج", "Private-sector minimum wage EGP 7,000",
     "يُطبق اعتباراً من 2025-03-01 على العاملين بالقطاع الخاص.", "Applies from 1 March 2025 to private-sector workers.",
     "Payroll", "Binding", "All", D(2025, 3, 1), "In force", "Official text reviewed", "https://www.youm7.com/story/2026/11/20/7625680"),
    ("NWC-2026-11", "قرار المجلس القومي للأجور 15/11/2026", "National Wages Council decision 15 Nov 2026", "-", "الحد الأدنى للأجر 8,500 ج من 2027", "Minimum wage EGP 8,500 from 2027",
     "يرفع الحد الأدنى لأجر القطاع الخاص إلى 8,500 جنيه اعتباراً من 2027-01-01.", "Raises the private-sector minimum wage to EGP 8,500 from 1 January 2027.",
     "Payroll", "Binding", "All", D(2027, 1, 1), "In force", "Official text reviewed", "https://www.almasdar.com/176087"),
    ("L10-2018-022", "قانون حقوق الأشخاص ذوي الإعاقة 10/2018", "Rights of Persons with Disabilities Law 10/2018", "22", "نسبة التشغيل 5%", "5% employment quota",
     "تلتزم المنشآت التي يعمل بها 20 عاملاً فأكثر بتعيين 5% من ذوي الإعاقة.", "Establishments with 20+ workers must employ 5% persons with disabilities.",
     "Compliance", "Mandatory", "20+ workers", D(2018, 3, 1), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("L151-2020", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "-", "حماية بيانات العاملين", "Employee data protection",
     "يضبط جمع ومعالجة البيانات الشخصية على أساس مشروع، وحقوق أصحاب البيانات (العلم والوصول والتصحيح والمحو والتقييد والاعتراض والنقل)، وإخطار المركز خلال 72 ساعة من العلم بالاختراق، والرد على الطلبات خلال 6 أيام عمل، وتعيين مسؤول حماية البيانات وسجل أنشطة المعالجة، وترخيص نقل البيانات خارج مصر.",
     "Sets lawful-basis processing, data-subject rights (notice, access, rectification, erasure, restriction, objection, portability), 72-hour breach notification to the PDPC, responses within six working days, a DPO and a record of processing, and a licence for cross-border transfers.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://www.pdpc.gov.eg/"),
    ("L151-2020-007", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "7", "الإخطار عن اختراق البيانات", "Personal-data breach notification",
     "إخطار مركز حماية البيانات خلال 72 ساعة من العلم بالاختراق (وفوراً عند تعلق الحادث بالأمن القومي)، وإخطار صاحب البيانات خلال 3 أيام عمل، مع وصف طبيعة الحادث وحجمه وآثاره والإجراءات المتخذة وبيانات مسؤول حماية البيانات.", "Notify the Personal Data Protection Center within 72 hours of becoming aware of a breach (immediately where national security is involved) and the data subject within 3 working days, describing the nature, volume, effects, measures taken and the DPO's contact details.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://eg.andersen.com/wp-content/uploads/2026/02/Law-No.-151-of-2020-1.pdf"),
    ("L151-2020-008", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "8", "مسؤول حماية البيانات (DPO)", "Data Protection Officer",
     "على الممثل القانوني لكل شخص اعتباري يتصرف كمراقب أو معالج أن يعين موظفاً مؤهلاً مسؤولاً عن حماية البيانات ويقيده في سجل المركز ويعلن تعيينه.", "The legal representative of every legal person acting as controller or processor must appoint a qualified employee as Data Protection Officer, register the appointment with the Center and disclose it publicly.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://eg.andersen.com/wp-content/uploads/2026/02/Law-No.-151-of-2020-1.pdf"),
    ("L151-2020-032", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "32", "طلبات أصحاب البيانات", "Data-subject requests",
     "لصاحب البيانات أو من له صفة تقديم طلب إلى حائز أو مراقب أو معالج لممارسة الحقوق المقررة في القانون، وعلى من تلقى الطلب الرد خلال 6 أيام عمل من تاريخ تقديمه.", "A data subject, or any person with standing, may submit a request to a holder, controller or processor to exercise the rights granted by the Law; the recipient must respond within six working days of submission.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://youssrysaleh.com/ysp_upload/2026/08/Law-No.-151-of-2020-Unofficial-English-Translation-YSP.pdf"),
    ("L141-2021", "قانون مكافحة التحرش 141/2021", "Anti-Harassment Law 141/2021", "-", "بيئة عمل آمنة", "Safe workplace",
     "تجريم التحرش وضرورة وجود سياسة وإجراءات داخل المنشأة.", "Criminalises harassment and requires workplace policy and procedures.",
     "Relations", "Mandatory", "All", D(2021, 8, 15), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("L213-2017", "قانون المنظمات النقابية 213/2017", "Trade Unions Law 213/2017", "-", "اللجنة النقابية", "Trade union committee",
     "تنظيم العمل النقابي واللجان النقابية بالمنشآت.", "Regulates trade union work and workplace committees.",
     "Compliance", "Mandatory", "50+ workers", D(2017, 6, 1), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("L156-2002", "قانون صندوق الطوارئ 156/2002", "Emergency Fund Law 156/2002", "-", "اشتراك صندوق الطوارئ", "Emergency fund contribution",
     "ينشئ صندوقاً لإعانات الطوارئ للعمال، وتمول موارده من 1% من الأجور الأساسية للعاملين بمنشآت القطاع العام وقطاع الأعمال العام والقطاع الخاص التي يعمل بها ثلاثون عاملاً فأكثر.", "Establishes the Emergency Relief Fund for workers, funded by 1% of the basic wages of workers in public, public-business and private establishments employing 30 or more workers.",
     "Payroll", "Mandatory", "30+ workers", D(2002, 6, 1), "In force", "Official text reviewed", "https://www.laweg.net/framePlain.aspx?NID=18801&action=viewactivepages&itemid=18673&type=6"),
    ("L156-2002-3", "قانون صندوق الطوارئ 156/2002", "Emergency Fund Law 156/2002", "3", "موارد الصندوق", "Fund resources",
     "تتكون موارد الصندوق من: (1%) من الأجور الأساسية للعاملين بمنشآت القطاع العام وقطاع الأعمال العام والقطاع الخاص التي يعمل بها ثلاثون عاملاً فأكثر تتحملها وتلتزم بتسديدها المنشآت المشار إليها على النحو الذي تحدده اللائحة التنفيذية؛ والإعانات والتبرعات والهبات؛ والغرامات المحكوم بها؛ وعائد استثمار أموال الصندوق.", "The Fund's resources are: 1% of the basic wages of workers in public, public-business and private establishments with 30 or more workers, borne and paid by those establishments as the Executive Regulation provides; donations and grants; court-imposed fines; and investment returns.",
     "Payroll", "Mandatory", "30+ workers", D(2002, 6, 1), "In force", "Official text reviewed", "https://www.laweg.net/framePlain.aspx?NID=18801&action=viewactivepages&itemid=18673&type=6"),
    ("L1395-2002-8", "اللائحة التنفيذية لقانون صندوق الطوارئ 1395/2002", "Executive Regulation 1395/2002", "8", "سداد الاشتراك", "Contribution payment",
     "تسدد المنشآت الخاضعة لأحكام القانون رقم 156 لسنة 2002 نسبة قدرها (1%) من الأجور الأساسية للعاملين المؤمن عليهم لديها، خلال النصف الأول من كل شهر، مرفقاً بها نموذج يوضح عدد العمال المؤمن عليهم ومجموع أجورهم الأساسية.", "Establishments subject to Law 156/2002 pay 1% of the basic wages of their insured workers during the first half of each month, with a form showing the number of insured workers and their total basic wages.",
     "Payroll", "Mandatory", "30+ workers", D(2002, 6, 1), "In force", "Secondary source", "https://lawhub.info/eg/?p=12373"),
    ("L16-2018", "قانون صندوق الشهداء والمصابين 16/2018", "Martyrs & Victims Fund Law 16/2018", "-", "خصم 0.05%", "0.05% deduction",
     "خصم 0.05% من الأجر لصالح صندوق الشهداء والمصابين.", "0.05% wage deduction for the Martyrs and Victims Fund.",
     "Payroll", "Mandatory", "All", D(2018, 5, 1), "In force", "Secondary source", "https://www.salaryeg.com/en/guides/social-insurance-rates-2026"),
    ("L127-1980", "قانون التجنيد 127/1980", "Military Service Law 127/1980", "-", "موقف التجنيد", "Military service status",
     "تنظيم التجنيد وحفظ وظيفة المجند، وإثبات الموقف من التجنيد في ملف العامل.", "Regulates conscription, job reservation and proof of military status in the employee file.",
     "Onboarding", "Mandatory", "Egyptian males", D(1980, 1, 1), "In force", "Needs legal review", "https://www.eastlaws.com/"),
    ("L89-1960", "قانون دخول وإقامة الأجانب 89/1960", "Foreigners Entry & Residence Law 89/1960", "-", "إقامة العاملين الأجانب", "Expat residency",
     "ضوابط دخول وإقامة الأجانب وإبلاغ الجهات المختصة.", "Rules for entry, residence and notification for foreign nationals.",
     "Compliance", "Mandatory", "Expats", D(1960, 1, 1), "In force", "Needs legal review", "https://www.eastlaws.com/"),
    ("DEC-279-2025", "قرار 279/2025", "Decree 279/2025", "-", "تراخيص عمل الأجانب", "Expat work permits",
     "م9: سقف العمالة الأجنبية 10% من عدد العمال المصريين، باستثناء المناطق الحرة الخاضعة لق72/2017 وحالات لجنة الاستثناءات. م18: رسم التصريح السنوي 6,000 ج للسنة الأولى، 7,500، 9,000، ثم 12,000 و13,000 و14,000، ثم 17,000 إلى 20,000، ثم 23,000 من السنة 11 و+2,000 سنوياً بحد 100,000؛ واستثناء الحصة 10,000 أول سنة و+3,000 سنوياً بحد 100,000؛ والمهمة القصيرة حتى 14 يوماً 10% من الأجر بحد أدنى 15,000 وأقصى 100,000؛ والتصريح سنة أو أقل وتُحسب كسور السنة سنة كاملة؛ ورسم البطاقة 300 وبدل الفاقد 500. م19: إعفاء بالمعاملة بالمثل للسوداني والفلسطيني واللبناني والإيطالي (5 سنوات) واليوناني والتونسي. م24: طلب التجديد قبل شهرين على الأقل. م25 و31 و32: سجل الأجانب وتقارير يناير/يوليو والإخطار بانتهاء العلاقة.",
     "Art. 9: foreign workers capped at 10% of Egyptian headcount, with free zones under Law 72/2017 and Exceptions Committee cases excluded. Art. 18: annual permit fee EGP 6,000 year 1, 7,500, 9,000, then 12,000 / 13,000 / 14,000, then 17,000 to 20,000, then 23,000 from year 11 and +2,000 a year capped at 100,000; quota-exception fee 10,000 in year 1 and +3,000 a year capped at 100,000; short assignment up to 14 days at 10% of remuneration, minimum 15,000 and maximum 100,000; a permit runs one year or less and part of a year counts as a full year; card 300 and replacement 500. Art. 19: reciprocity exemptions for Sudanese, Palestinian, Lebanese, Italian (5 years), Greek and Tunisian nationals. Art. 24: renewal filed at least two months before expiry. Arts. 25, 31, 32: foreign-worker register, January/July returns and end-of-contract notification.",
     "Compliance", "Mandatory", "Expats", D(2025, 12, 25), "In force", "Needs legal review", "https://dspace.id.com.eg/items/14e94eed-cf9a-4cf8-93b7-c5041c58ba87"),
    ("DEC-279-2025-18", "قرار 279/2025 — المادة 18 (رسوم التصريح)", "Decree 279/2025 — Article 18 (permit fees)", "18", "رسوم تصريح العمل السنوية", "Annual work-permit fees",
     "رسم التصريح: 6,000 ج السنة الأولى، 7,500، 9,000؛ ثم 12,000 و13,000 و14,000؛ ثم 17,000 إلى 20,000؛ ثم 23,000 من السنة 11 و+2,000 سنوياً بحد 100,000. استثناء الحصة: 10,000 أول سنة و+3,000 سنوياً بحد 100,000. المهمة القصيرة حتى 14 يوماً: 10% من الأجر بحد أدنى 15,000 وأقصى 100,000. التصريح سنة أو أقل وكسور السنة سنة كاملة؛ البطاقة 300 وبدل الفاقد 500.",
     "Permit fee: EGP 6,000 year 1, 7,500, 9,000; then 12,000 / 13,000 / 14,000; then 17,000 to 20,000; then 23,000 from year 11 and +2,000 a year capped at 100,000. Quota exception: 10,000 in year 1 and +3,000 a year capped at 100,000. Short assignment up to 14 days: 10% of remuneration, minimum 15,000 and maximum 100,000. A permit runs one year or less and part of a year counts as a full year; card 300 and replacement 500.",
     "Compliance", "Mandatory", "Expats", D(2025, 12, 25), "In force", "Needs legal review", "https://dspace.id.com.eg/items/14e94eed-cf9a-4cf8-93b7-c5041c58ba87"),
    ("DEC-279-2025-24", "قرار 279/2025 — المادة 24 (تجديد التصريح)", "Decree 279/2025 — Article 24 (permit renewal)", "24", "مهلة طلب التجديد", "Renewal lead time",
     "يقدم طلب تجديد تصريح العمل قبل شهرين على الأقل من تاريخ انتهاء التصريح؛ وتُحسب كسور السنة سنة كاملة في الرسم.",
     "A permit renewal must be filed at least two months before the permit expires; part of a year counts as a full year for the fee.",
     "Compliance", "Mandatory", "Expats", D(2025, 12, 25), "In force", "Needs legal review", "https://dspace.id.com.eg/items/14e94eed-cf9a-4cf8-93b7-c5041c58ba87"),
    ("L14-241", "قانون العمل 14/2025", "Labour Law 14/2025", "241", "مكافأة الإنهاء الاقتصادي", "Economic termination gratuity",
     "مع عدم الإخلال بحكم المادة (238) من هذا القانون، في الحالات التي يحق فيها لصاحب العمل إنهاء عقد العمل لأسباب اقتصادية يجوز له بدلاً من استخدام هذا الحق أن يعدل من شروط العقد بصفة مؤقتة، وله على الأخص أن يكلف العامل بعمل غير متفق عليه، ولو كان يختلف عن عمله الأصلي كما له أن يخفض أجر العامل بما لا يقل عن الحد الأدنى للأجور. فإذا قام صاحب العمل بتعديل شروط العقد وفقاً للفقرة الأولى من هذه المادة جاز للعامل أن ينهى عقد العمل دون أن يلتزم بالإخطار، ويعتبر الإنهاء في هذه الحالة إنهاء مبررا من جانب صاحب العمل والعامل. وفي جميع الأحوال، يستحق العامل مكافأة تعادل أجر شهر عن كل سنة من السنوات الخمس الأولى من سنوات الخدمة وشهر ونصف الشهر عن كل سنة تجاوز ذلك.",
     "Where economic grounds would allow termination, the employer may instead temporarily modify contract terms, including assigning different work or reducing wages—but not below the minimum wage. The worker may then end the contract without notice; the termination is treated as justified by both sides, and the worker is entitled to one month's wage per year for the first five years and one-and-a-half months per year thereafter.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("DEC-162-2026", "قرار وزير العمل 162/2026 — القواعد العامة للائحة تنظيم العمل", "Ministerial Decision 162/2026 — general rules for internal work regulations", "-", "لائحة تنظيم العمل", "Internal work regulations",
     "يصدر القواعد العامة التي تلتزم بها المنشآت في لائحة تنظيم العمل بعد قانون 14/2025؛ أُعلنت القواعد في سبتمبر 2026 وتطبق من منتصف أغسطس 2026.",
     "Issues the general rules establishments must follow in their internal work regulations under Law 14/2025; the rules were announced in September 2026 and apply from mid-August 2026.",
     "Compliance", "Binding", "10+ workers", D(2026, 8, 14), "In force", "Needs legal review", "https://www.labour.gov.eg/"),
    ("DEC-49-2026", "قرار وزير العمل 49/2026 — الأعمال والمناطق المستحقة لـ7 أيام إجازة إضافية", "Ministerial Decision 49/2026 — work and areas qualifying for 7 extra leave days", "-", "الإجازة الإضافية للأعمال الخطرة", "Extra leave for hazardous work",
     "يحدد الأعمال الخطرة أو الضارة بالصحة والمناطق النائية التي يستحق العامل فيها 7 أيام إجازة إضافية وفق المادة 124.",
     "Specifies hazardous, harmful or remote work qualifying for seven extra annual leave days under Article 124.",
     "Time", "Binding", "Hazardous work", D(2026, 1, 1), "In force", "Needs legal review", "https://www.labour.gov.eg/"),
    ("L72-2017", "قانون الاستثمار 72/2017", "Investment Law 72/2017", "28", "سقف العمالة الأجنبية", "Expat quota",
     "يحدد سقف العمالة الأجنبية بالمناطق الحرة والاستثمارية وبضوابط الترخيص.", "Sets the expatriate quota in free and investment zones and licensing rules.",
     "Compliance", "Mandatory", "Free zones", D(2017, 6, 1), "In force", "Needs legal review", "https://www.eastlaws.com/"),
    ("L126-2008", "قانون الطفل 126/2008", "Child Law 126/2008", "-", "حماية الأمومة والطفولة", "Maternity & childhood protection",
     "ضمانات حماية الطفل والأم العاملة ودار الحضانة.", "Child and working-mother protections including nursery provision.",
     "Compliance", "Mandatory", "All", D(2008, 6, 1), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("CC-131-1948", "القانون المدني 131/1948", "Civil Code 131/1948", "143, 341", "المسئولية والأمانة", "Liability & custody",
     "قواعد المسئولية المدنية عن الأضرار وحفظ الأمانات.", "Civil liability for damages and custody of entrusted property.",
     "Relations", "Reference", "All", D(1949, 10, 15), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("ILO-C87", "اتفاقية منظمة العمل الدولية 87", "ILO Convention C87", "-", "حرية التنظيم", "Freedom of association",
     "حرية تكوين المنظمات والانضمام إليها.", "Freedom to form and join organisations.",
     "Compliance", "Ratified", "All", D(1955, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C087"),
    ("ILO-C98", "اتفاقية منظمة العمل الدولية 98", "ILO Convention C98", "-", "المفاوضة الجماعية", "Collective bargaining",
     "حماية حق التنظيم والمفاوضة الجماعية.", "Protection of the right to organise and bargain collectively.",
     "Compliance", "Ratified", "All", D(1957, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C098"),
    ("ILO-C100", "اتفاقية منظمة العمل الدولية 100", "ILO Convention C100", "-", "تساوي الأجر", "Equal remuneration",
     "تساوي الأجر بين الرجل والمرأة عن العمل المتساوي القيمة.", "Equal pay for work of equal value.",
     "Reward", "Ratified", "All", D(1960, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C100"),
    ("ILO-C111", "اتفاقية منظمة العمل الدولية 111", "ILO Convention C111", "-", "عدم التمييز", "Non-discrimination",
     "القضاء على التمييز في الاستخدام والمهنة.", "Elimination of discrimination in employment and occupation.",
     "Compliance", "Ratified", "All", D(1960, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C111"),
    ("ILO-C138", "اتفاقية منظمة العمل الدولية 138", "ILO Convention C138", "-", "الحد الأدنى لسن العمل", "Minimum age",
     "الحد الأدنى لسن الاستخدام.", "Minimum age for employment.",
     "Compliance", "Ratified", "All", D(2000, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C138"),
    ("ILO-C182", "اتفاقية منظمة العمل الدولية 182", "ILO Convention C182", "-", "أسوأ أشكال عمل الأطفال", "Worst forms of child labour",
     "حظر أسوأ أشكال عمل الأطفال.", "Prohibition of the worst forms of child labour.",
     "Compliance", "Ratified", "All", D(2002, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C182"),
    ("ILO-C155", "اتفاقية منظمة العمل الدولية 155", "ILO Convention C155", "-", "السلامة والصحة المهنية", "Occupational safety & health",
     "سياسة وطنية للسلامة والصحة المهنية وإدارة المخاطر.", "National OSH policy and risk management.",
     "HSE", "Ratified", "All", D(2003, 1, 1), "Ratified by Egypt", "Secondary source", "https://www.ilo.org/dyn/normlex/en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C155"),
    ("ISO-30414", "المعيار الدولي 30414:2025", "ISO 30414:2025", "-", "الإفصاح عن رأس المال البشري", "Human capital reporting",
     "11 مجالاً و69 مؤشراً مع 14 متطلباً إلزامياً للإفصاح.", "11 reporting areas and 69 metrics with 14 baseline requirements.",
     "Analytics", "Voluntary", "All", D(2025, 8, 24), "Current", "Secondary source", "https://www.iso.org/standard/30414"),
    ("ISO-30405", "المعيار الدولي 30405", "ISO 30405", "-", "إدارة التوظيف", "Recruitment management",
     "إرشادات عملية لإدارة عملية التوظيف.", "Guidelines for recruitment process management.",
     "Talent", "Voluntary", "All", D(2016, 1, 1), "Current", "Secondary source", "https://www.iso.org/standard/67384.html"),
    ("ISO-30409", "المعيار الدولي 30409", "ISO 30409", "-", "تخطيط القوى العاملة", "Workforce planning",
     "إطار تخطيط القوى العاملة.", "Workforce planning framework.",
     "Planning", "Voluntary", "All", D(2017, 1, 1), "Current", "Secondary source", "https://www.iso.org/standard/68184.html"),
    ("ISO-30422", "المعيار الدولي 30422", "ISO 30422", "-", "إدارة التعلم والتطوير", "Learning & development",
     "إرشادات إدارة التعلم والتطوير.", "Learning and development management guidelines.",
     "Talent", "Voluntary", "All", D(2022, 1, 1), "Current", "Secondary source", "https://www.iso.org/standard/79435.html"),
    ("ISO-45001", "المعيار الدولي 45001", "ISO 45001", "-", "نظام إدارة السلامة والصحة المهنية", "OH&S management system",
     "متطلبات نظام إدارة السلامة والصحة المهنية.", "Requirements for an OH&S management system.",
     "HSE", "Certifiable", "All", D(2018, 3, 1), "Current", "Secondary source", "https://www.iso.org/standard/63787.html"),
    ("ISO-10015", "المعيار الدولي 10015", "ISO 10015", "-", "إدارة الجودة في التدريب", "Quality management in training",
     "إرشادات ضمان الجودة في التدريب.", "Guidelines for quality assurance in training.",
     "Talent", "Voluntary", "All", D(2019, 12, 1), "Current", "Secondary source", "https://www.iso.org/standard/69441.html"),
    ("ISO-10667", "المعيار الدولي 10667", "ISO 10667", "-", "تقييم الأفراد في العمل", "Assessment in work settings",
     "متطلبات تقديم واستخدام خدمات تقييم الأفراد.", "Requirements for assessment service delivery and use.",
     "Talent", "Voluntary", "All", D(2022, 1, 1), "Current", "Secondary source", "https://www.iso.org/standard/76751.html"),
    ("ISO-37301", "المعيار الدولي 37301", "ISO 37301", "-", "إدارة الامتثال", "Compliance management",
     "متطلبات نظام إدارة الامتثال.", "Requirements for a compliance management system.",
     "Compliance", "Certifiable", "All", D(2021, 4, 1), "Current", "Secondary source", "https://www.iso.org/standard/75080.html"),
    ("ISO-31000", "المعيار الدولي 31000", "ISO 31000", "-", "إدارة المخاطر", "Risk management",
     "إرشادات إدارة المخاطر.", "Risk management guidelines.",
     "Compliance", "Voluntary", "All", D(2018, 2, 1), "Current", "Secondary source", "https://www.iso.org/standard/65694.html"),
    ("ISO-27001", "المعيار الدولي 27001", "ISO 27001", "-", "أمن المعلومات", "Information security",
     "متطلبات نظام إدارة أمن المعلومات.", "Requirements for an information security management system.",
     "Compliance", "Certifiable", "All", D(2022, 10, 1), "Current", "Secondary source", "https://www.iso.org/standard/27001"),
    ("ISO-8000", "المعيار الدولي 8000", "ISO 8000", "-", "جودة البيانات", "Data quality",
     "متطلبات جودة البيانات والبيانات الرئيسية.", "Data quality and master data requirements.",
     "Core", "Voluntary", "All", D(2022, 1, 1), "Current", "Secondary source", "https://www.iso.org/standard/81745.html"),
]

# ------------------------------------------------------------ ISO metrics ----
# area, code, ar, en, unit, formula_description, mandatory_2025
ISO_METRICS = [
    ("A.1 Workforce composition", "HC-01", "إجمالي عدد العاملين", "Total number of employees", "headcount", "Count of active employees at AS_OF", 1),
    ("A.1 Workforce composition", "HC-02", "مكافئ الدوام الكامل", "Full-time equivalent (FTE)", "FTE", "Sum of FTE per employee", 1),
    ("A.1 Workforce composition", "HC-03", "العمالة المؤقتة", "Contingent / temporary workforce", "headcount", "Count of temporary or fixed-term contracts", 0),
    ("A.1 Workforce composition", "HC-04", "التوزيع الجغرافي", "Workforce by location", "%", "Share of headcount by work location", 0),
    ("A.1 Workforce composition", "HC-05", "التوزيع الوظيفي", "Workforce by job family", "%", "Share of headcount by job family", 0),
    ("A.1 Workforce composition", "HC-06", "متوسط العمر", "Average age", "years", "Mean age of active employees", 0),
    ("A.1 Workforce composition", "HC-07", "متوسط مدة الخدمة", "Average tenure", "years", "Mean completed service", 0),
    ("A.2 Diversity", "DV-01", "تمثيل المرأة", "Gender diversity — female share", "%", "Female headcount / total headcount", 1),
    ("A.2 Diversity", "DV-02", "المرأة في الإدارة العليا", "Female share in management", "%", "Female managers / all managers", 0),
    ("A.2 Diversity", "DV-03", "ذوو الإعاقة", "Persons with disability share", "%", "PWD headcount / total headcount", 0),
    ("A.2 Diversity", "DV-04", "غير المصريين", "Non-national share", "%", "Expat headcount / total headcount", 0),
    ("A.2 Diversity", "DV-05", "الفئات العمرية", "Age distribution", "%", "Share of headcount by age band", 0),
    ("A.3 Costs", "CO-01", "إجمالي تكلفة العمل", "Total workforce cost", "EGP", "Sum of employer cost for the period", 1),
    ("A.3 Costs", "CO-02", "إجمالي تكلفة التدريب", "Total training & development cost", "EGP", "Sum of training cost", 1),
    ("A.3 Costs", "CO-03", "تكلفة التوظيف الخارجي", "External workforce cost", "EGP", "Agency and contractor cost", 0),
    ("A.3 Costs", "CO-04", "تكلفة التعويضات", "Total compensation cost", "EGP", "Gross pay plus employer contributions", 0),
    ("A.3 Costs", "CO-05", "متوسط تكلفة العامل", "Average workforce cost per FTE", "EGP/FTE", "Total workforce cost / FTE", 0),
    ("A.3 Costs", "CO-06", "تكلفة الرواتب كنسبة", "Payroll cost ratio", "% of revenue", "Payroll cost / revenue", 0),
    ("A.3 Costs", "CO-07", "التزام نهاية الخدمة", "End-of-service liability", "EGP", "Sum of accrued EOSB", 0),
    ("A.4 Productivity", "PR-01", "الإيراد لكل FTE", "Revenue per FTE", "EGP/FTE", "Revenue / FTE", 1),
    ("A.4 Productivity", "PR-02", "الربح قبل الفوائد والضرائب لكل FTE", "EBIT per FTE", "EGP/FTE", "EBIT / FTE", 1),
    ("A.4 Productivity", "PR-03", "العائد على رأس المال البشري", "Human capital ROI", "ratio", "(Revenue - non-HC cost) / HC cost", 1),
    ("A.4 Productivity", "PR-04", "القيمة المضافة لكل FTE", "Value added per FTE", "EGP/FTE", "Value added / FTE", 0),
    ("A.5 Health, safety & well-being", "HS-01", "معدل حوادث العمل", "Work-related injury rate", "per 200,000 hours", "Injuries x 200,000 / hours worked", 1),
    ("A.5 Health, safety & well-being", "HS-02", "الوفيات الناتجة عن العمل", "Work-related fatalities", "count", "Fatalities in the period", 1),
    ("A.5 Health, safety & well-being", "HS-03", "معدل الوفيات", "Fatality rate", "per 200,000 hours", "Fatalities x 200,000 / hours worked", 1),
    ("A.5 Health, safety & well-being", "HS-04", "أيام العمل المفقودة", "Lost days due to injury", "days", "Sum of lost days", 0),
    ("A.5 Health, safety & well-being", "HS-05", "معدل الغياب", "Absenteeism rate", "%", "Absent hours / scheduled hours", 0),
    ("A.6 Leadership, culture & engagement", "LC-01", "مؤشر الارتباط الوظيفي", "Engagement score", "%", "Survey score (input)", 0),
    ("A.6 Leadership, culture & engagement", "LC-02", "نطاق الإشراف", "Span of control", "reports/manager", "Headcount / managers", 0),
    ("A.6 Leadership, culture & engagement", "LC-03", "الاحتفاظ بالمواهب", "Talent retention", "%", "Retained high performers / high performers", 0),
    ("A.6 Leadership, culture & engagement", "LC-04", "التنوع القيادي", "Leadership diversity", "%", "Under-represented groups in leadership", 0),
    ("A.7 Compliance, ethics & relations", "CP-01", "حوادث الإبلاغ عن المخالفات", "Whistleblowing cases", "count", "Reported cases", 0),
    ("A.7 Compliance, ethics & relations", "CP-02", "قضايا التمييز", "Discrimination cases", "count", "Substantiated cases", 0),
    ("A.7 Compliance, ethics & relations", "CP-03", "التغطية النقابية", "Collective bargaining coverage", "%", "Covered employees / total", 1),
    ("A.7 Compliance, ethics & relations", "CP-04", "مؤشر الامتثال القانوني", "Statutory compliance index", "%", "Compliant controls / applicable controls", 0),
    ("A.8 Recruitment, mobility & turnover", "RC-01", "معدل الدوران", "Turnover rate", "%", "Separations / average headcount", 1),
    ("A.8 Recruitment, mobility & turnover", "RC-02", "الدوران الطوعي", "Voluntary turnover", "%", "Voluntary separations / average headcount", 0),
    ("A.8 Recruitment, mobility & turnover", "RC-03", "تكلفة التوظيف", "Cost per hire", "EGP", "Total recruitment cost / hires", 0),
    ("A.8 Recruitment, mobility & turnover", "RC-04", "زمن شغل الوظيفة", "Time to fill", "days", "Average days from requisition to offer", 0),
    ("A.8 Recruitment, mobility & turnover", "RC-05", "نسبة الإشغال الداخلي", "Internal fill rate", "%", "Internal hires / total hires", 0),
    ("A.8 Recruitment, mobility & turnover", "RC-06", "معدل الترقيات", "Promotion rate", "%", "Promotions / average headcount", 0),
    ("A.9 Mobility & succession", "SC-01", "تغطية خطة التعاقب", "Succession coverage", "%", "Key roles with ready successor", 0),
    ("A.9 Mobility & succession", "SC-02", "جاهزية المواهب", "Ready-now talent ratio", "%", "Ready-now successors / key roles", 0),
    ("A.11 Skills, capabilities & development", "LD-01", "ساعات التدريب لكل FTE", "Training hours per FTE", "hours/FTE", "Training hours / FTE", 1),
    ("A.11 Skills, capabilities & development", "LD-02", "نسبة العاملين المدربين", "Share of employees trained", "%", "Trained employees / total", 0),
    ("A.11 Skills, capabilities & development", "LD-03", "العائد على التدريب", "Training ROI", "%", "(Benefits - cost) / cost", 0),
]

# selected standards mapping (standard, clause/area, requirement, module, artefact)
STANDARDS = [
    ("ISO 30414:2025", "A.1–A.11", "Human capital reporting: 11 areas, 69 metrics, 14 baseline requirements", "Analytics", "20_ISO30414"),
    ("ISO 30409", "Workforce planning", "Demand/supply planning and gap analysis", "Planning", "08_ORG"),
    ("ISO 30405", "Recruitment", "Recruitment process and measurement", "Talent", "21_RECRUITMENT"),
    ("ISO 30422", "Learning & development", "L&D framework and evaluation", "Talent", "23_TRAINING"),
    ("ISO 30400", "Vocabulary", "HR terminology and definitions", "Core", "02_LABELS"),
    ("ISO 45001", "OH&S management", "Hazard identification, incident reporting, participation", "HSE", "24_RELATIONS"),
    ("ISO 10015", "Training quality", "Competence gap analysis and evaluation", "Talent", "23_TRAINING"),
    ("ISO 10667", "Assessment", "Fair and valid assessment of people at work", "Talent", "22_PERFORMANCE"),
    ("ISO 37301", "Compliance", "Compliance obligations register and controls", "Compliance", "17_COMPLIANCE"),
    ("ISO 31000", "Risk", "Risk identification, analysis and treatment", "Compliance", "17_COMPLIANCE"),
    ("ISO 27001", "Information security", "Access control and protection of personal data", "Compliance", "03_TOGGLES"),
    ("ISO 8000", "Data quality", "Master data completeness, accuracy, consistency", "Core", "28_QA_AUDIT"),
    ("ISO 8601", "Dates", "Date and duration representation", "Core", "All sheets"),
    ("ISO 3166-1/2", "Country codes", "Country and subdivision codes", "Core", "06_REF"),
    ("ISO 4217", "Currency codes", "Currency representation", "Payroll", "06_REF"),
    ("ISO/IEC 5218", "Gender codes", "Human sex representation", "Core", "06_REF"),
    ("ISCO-08", "Occupations", "International standard classification of occupations", "Core", "06_REF"),
    ("ILO C87 / C98", "Freedom of association", "Union and collective bargaining rights", "Compliance", "17_COMPLIANCE"),
    ("ILO C100 / C111", "Equality", "Equal pay and non-discrimination", "Reward", "20_ISO30414"),
    ("ILO C155", "OSH", "Occupational safety and health", "HSE", "24_RELATIONS"),
    ("SHRM BoCK", "HR body of knowledge", "People, organisation, workplace, strategy", "Core", "02_LABELS"),
    ("CIPD Profession Map", "HR profession", "People practice, analytics, culture", "Core", "19_STANDARDS"),
    ("Mercer / Hay", "Job evaluation", "Points-factor job sizing and grade structure", "Reward", "08_ORG"),
    ("Kirkpatrick L1–L4 / Phillips ROI", "Training evaluation", "Reaction, learning, behaviour, results, ROI", "Talent", "23_TRAINING"),
    ("9-Box grid", "Talent review", "Performance x potential calibration", "Talent", "22_PERFORMANCE"),
    ("COSO / Three lines", "Internal control", "Control ownership and assurance", "Compliance", "28_QA_AUDIT"),
]


# ---------------------------------------------------------------------------
# Decree 279/2025, article 18 — the published annual work-permit fee ladder.
# Verified 2026-12-03 against five independent 2026 summaries of the decree
# (Consortio, Ziad El Toni, Legal 500, Sadany & Khalifa, Immigration World):
#   years 1-3   6,000 then +1,500 a year            -> 6,000 / 7,500 / 9,000
#   years 4-6   12,000 then +1,000 a year           -> 12,000 / 13,000 / 14,000
#   years 7-10  17,000 then +1,000 a year           -> 17,000 ... 20,000
#   year 11+    23,000 then +2,000 a year, cap 100,000
#   quota exception: 10,000 in year 1, +3,000 a year, cap 100,000
# The workbook reads this ladder through INDEX/MATCH; no formula carries a fee.
# ---------------------------------------------------------------------------
PERMIT_FEE_BANDS = (
    # first_year, fee_at_first_year, step_per_year, last_year (0 = open-ended)
    (1, 6000, 1500, 3),
    (4, 12000, 1000, 6),
    (7, 17000, 1000, 10),
    (11, 23000, 2000, 0),
)
PERMIT_FEE_CAP = 100000
PERMIT_QUOTA_FEE_BASE = 10000
PERMIT_QUOTA_FEE_STEP = 3000
PERMIT_FEE_MAX_YEAR = 60


def permit_fee(year):
    """Annual permit fee for a given permit year (1 = first year)."""
    if year < 1:
        raise ValueError("permit year starts at 1")
    for first, base, step, last in PERMIT_FEE_BANDS:
        if year >= first and (last == 0 or year <= last):
            return min(PERMIT_FEE_CAP, base + (year - first) * step)
    raise ValueError(f"no fee band covers permit year {year}")


def permit_quota_fee(year):
    """Annual fee where the establishment holds a quota exception."""
    return min(PERMIT_FEE_CAP, PERMIT_QUOTA_FEE_BASE + (max(1, year) - 1) * PERMIT_QUOTA_FEE_STEP)


PERMIT_FEE_SCHEDULE = tuple(
    (year, permit_fee(year), permit_quota_fee(year))
    for year in range(1, PERMIT_FEE_MAX_YEAR + 1)
)
