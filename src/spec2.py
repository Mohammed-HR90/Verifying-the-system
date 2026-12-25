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
     "المنشآت التي تعمل بها 100 عاملة فأكثر تنشئ دار حضانة أو تتعاقد معها (100).", "Establishments with 100+ female workers must establish or contract a nursery (100).",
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
    ("L91-014", "قانون الضريبة على الدخل 91/2005", "Income Tax Law 91/2005", "14", "موعد توريد الضريبة المستقطعة", "Payroll tax remittance",
     "على أصحاب الأعمال والملتزمين بدفع الإيرادات الخاضعة للضريبة — بما في ذلك الشركات والمشروعات المقامة بنظام المناطق الحرة — أن يحجزوا مما يكون عليهم دفعه من المبالغ المنصوص عليها في المادة 9 مبلغاً تحت حساب الضريبة المستحقة، وأن يوردوا إلى مأمورية الضرائب المختصة خلال الخمسة عشر يوماً الأولى من كل شهر ما تم حجزه من الدفعات في الشهر السابق، مع سداد فروق الضريبة المستحقة ودون الإخلال بحقهم في الرجوع على الممول.",
     "Employers must withhold tax on account under Article 9 and remit it within the first fifteen days of each month.",
     "Payroll", "Mandatory", "All", D(2005, 7, 1), "In force", "Official text reviewed", "https://eta.gov.eg/sites/default/files/2024-03/law_no.91-2005.pdf"),
    ("L91-015", "قانون الضريبة على الدخل 91/2005", "Income Tax Law 91/2005", "15", "المادة 15 — ملغاة", "Article 15 — repealed",
     "المادة 15 من قانون الضريبة على الدخل 91/2005 ملغاة بالقانون 206/2020 بإصدار قانون الإجراءات الضريبية الموحد؛ واجب التوريد الشهري للضريبة المستقطعة من المرتبات في المادة 14.",
     "Article 15 of Law 91/2005 was repealed by Law 206/2020; the monthly remittance duty is in Article 14.",
     "Tax", "Historical", "All", D(2005, 7, 1), "Repealed", "Official text reviewed", "https://eta.gov.eg/sites/default/files/2024-03/law_no.91-2005.pdf"),
    ("L148-061", "قانون التأمينات الاجتماعية 148/2019", "Social Insurance Law 148/2019", "61", "الإبلاغ عن إصابات العمل", "Reporting work injuries",
     "يُبلّغ عن إصابة العمل الجسيمة للشرطة خلال 48 ساعة من غياب العامل، وتُخطر الهيئة فوراً بالنموذج المقرر.", "A serious work injury is reported to the police within 48 hours of the worker's absence, and the authority is notified immediately on the prescribed form.",
     "Relations", "Mandatory", "Employers", D(2020, 1, 1), "In force", "Official text reviewed", "https://www.nosi.gov.eg/ar/Lists/NOSILibrary/2-12-2019.pdf"),
    ("L148R-146", "اللائحة التنفيذية لقانون التأمينات 148/2019", "Executive regulations of Social Insurance Law 148/2019", "146", "نموذج الإبلاغ عن الإصابة", "Injury notification form",
     "تحدد اللائحة النموذج (22) وبياناته وإجراءات إخطار الهيئة عن إصابة العمل.", "The regulations set out Form 22, its data and the procedure for notifying the authority of a work injury.",
     "Relations", "Mandatory", "Employers", D(2020, 1, 1), "In force", "Official text reviewed", "https://www.nosi.gov.eg/ar/Lists/NOSILibrary/2-12-2019.pdf"),
    ("L148R-053", "اللائحة التنفيذية لقانون التأمينات 148/2019", "Executive regulations of Social Insurance Law 148/2019", "53", "سقف البدلات المستبعدة من أجر الاشتراك", "Cap on allowances excluded from the insurable wage",
     "البدلات المستبعدة من أجر الاشتراك لا تتجاوز 30% من أجر الاشتراك نفسه، وما زاد يدخل في الأجر التأميني.", "Excluded allowances may not exceed 30% of the contribution wage; the excess is part of the insurable wage.",
     "Payroll", "Mandatory", "All", D(2020, 1, 1), "In force", "Secondary source", "https://www.beansconsult.com/blogs/post/egypt-private-sector-pay-2026"),
    ("L148R-057", "اللائحة التنفيذية لقانون التأمينات 148/2019", "Executive regulations of Social Insurance Law 148/2019", "57", "زيادة نقطة مئوية كل سبع سنوات", "One-percentage-point increase every seven years",
     "تزداد حصة الشيخوخة في اشتراك الشيخوخة والعجز والوفاة نقطة مئوية واحدة كل سبع سنوات اعتباراً من 1/1/2020، وتنصف الزيادة بين العامل وصاحب العمل (من 1/1/2027: العامل 9.5% وصاحب العمل 12.5%).", "The old-age branch contribution rises by one point every seven years from 1/1/2020, split evenly.",
     "Payroll", "Mandatory", "All", D(2020, 1, 1), "In force", "Secondary source", "https://sog.eg/en/blog/payroll-system-insurable-wage-2027-egypt-social-insurance-test-cases"),
    ("L7-2024", "قانون 7/2024 بتعديل قانون الضريبة", "Law 7/2024 amending the Income Tax Law", "8, 13", "تعديل الشرائح والإعفاء", "Bracket & exemption amendment",
     "أحل الجدول الجديد للشرائح والإعفاء الشخصي 20,000 جنيه اعتباراً من 1/3/2024.", "Introduced the new bracket table and EGP 20,000 exemption from 1 March 2024.",
     "Payroll", "Mandatory", "All taxpayers", D(2024, 3, 1), "In force", "Secondary source", "https://www.openaccountants.com/skills/eg-income-tax"),
    ("NWC-2025-03", "قرار المجلس القومي للأجور — مارس 2025", "National Wages Council decision — March 2025", "-", "الحد الأدنى لأجر القطاع الخاص 7,000 ج", "Private-sector minimum wage EGP 7,000",
     "يُطبق اعتباراً من 1 مارس 2025 على العاملين بالقطاع الخاص.", "Applies from 1 March 2025 to private-sector workers.",
     "Payroll", "Binding", "All", D(2025, 3, 1), "In force", "Official text reviewed", "https://www.youm7.com/story/2026/11/20/7625680"),
    ("NWC-2026-11", "قرار المجلس القومي للأجور 15/11/2026", "National Wages Council decision 15 Nov 2026", "-", "الحد الأدنى للأجر 8,500 ج من 2027", "Minimum wage EGP 8,500 from 2027",
     "يرفع الحد الأدنى لأجر القطاع الخاص إلى 8,500 جنيه اعتباراً من 1 يناير 2027.", "Raises the private-sector minimum wage to EGP 8,500 from 1 January 2027.",
     "Payroll", "Binding", "All", D(2027, 1, 1), "In force", "Official text reviewed", "https://www.almasdar.com/176087"),
    ("L10-2018-022", "قانون حقوق الأشخاص ذوي الإعاقة 10/2018", "Rights of Persons with Disabilities Law 10/2018", "22", "نسبة التشغيل 5%", "5% employment quota",
     "تلتزم المنشآت التي يعمل بها 20 عاملاً فأكثر بتعيين 5% من ذوي الإعاقة.", "Establishments with 20+ workers must employ 5% persons with disabilities.",
     "Compliance", "Mandatory", "20+ workers", D(2018, 3, 1), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("L151-2020", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "-", "حماية بيانات العاملين", "Employee data protection",
     "يضبط جمع ومعالجة البيانات الشخصية على أساس مشروع، وحقوق أصحاب البيانات (العلم والوصول والتصحيح والمحو والتقييد والاعتراض والنقل)، وإخطار المركز خلال 72 ساعة من العلم بالاختراق، والرد على الطلبات خلال 6 أيام عمل، وتعيين مسؤول حماية البيانات وسجل أنشطة المعالجة، وترخيص نقل البيانات خارج مصر.",
     "Sets lawful-basis processing, data-subject rights (notice, access, rectification, erasure, restriction, objection, portability), 72-hour breach notification to the PDPC, responses within six working days, a DPO and a record of processing, and a licence for cross-border transfers.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://www.pdpc.gov.eg/"),
    ("L151-2020-007", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "7", "الإخطار عن اختراق البيانات", "Personal-data breach notification",
     "يلتزم كل من المتحكم والمعالج بحسب الأحوال حال علمه بوجود خرق أو انتهاك للبيانات الشخصية لديه بإبلاغ المركز خلال اثنتين وسبعين ساعة، وفي حال كان هذا الخرق أو الانتهاك متعلقًا باعتبارات حماية الأمن القومي فيكون الإبلاغ فوريا، وعلى المركز وفي جميع الأحوال إخطار جهات الأمن القومي بالواقعة فورًا، كما يلتزم بموافاة المركز خلال اثنتين وسبعين ساعة من تاريخ علمه بما يأتي: ١ - وصف طبيعة الخرق أو الانتهاك، وصورته وأسبابه والعدد التقريبي للبيانات الشخصيـة وسجـلاتها. ٢ - بيانات مسئول حماية البيانات الشخصية لديه. ٣ - الآثار المحتملة لحادث الخرق أو الانتهاك. ٤ - وصف الإجراءات المتخذة والمقترح تنفيذها لمواجهة هذا الخرق أو الانتهاك والتقليل من آثاره السلبية. ٥ - توثيق أي خرق أو انتهاك للبيــانات الشخصية، والإجــراءات التصحيحية المتخـذة لمواجهتـه. ٦ - أي وثائق أو معلومات أو بيانات يطلبها المركز. وفي جميع الأحوال يجب على المتحكم والمعالج، بحسب الأحوال، إخطار الشخص المعني بالبيانات خلال ثلاثة أيام عمل من تاريخ الإبلاغ وما تم اتخاذه من إجراءات. وتحدد اللائحة التنفيذية لهذا القانون الإجراءات الخاصة بالإبلاغ والإخطار.",
     "Notify the Personal Data Protection Center within 72 hours of becoming aware of a breach (immediately where national security is involved) and the data subject within 3 working days, describing the nature, volume, effects, measures taken and the DPO's contact details.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://alhasswalawfirm.com/law-library/law-151-2020"),
    ("L151-2020-008", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "8", "مسؤول حماية البيانات (DPO)", "Data Protection Officer",
     "ينشأ بالمركز سجل لقيد مسئولي حماية البيانات الشخصية، وتحدد اللائحة التنفيذية لهذا القانون شروط القيد وإجراءاته وآليات التسجيل. ويلتزم الممثل القانوني للشخص الاعتباري لأي متحكم أو معالج بأن يعين داخل كيانه القانوني وهيكله الوظيفي موظفًا مختصًا مسئولاً عن حماية البيانات الشخصية، وذلك بقيده في سجل مسئولي حماية البيانات الشخصية بالمركز، ويعلن عن ذلك. ويـكــون الشخـــص الطبيعــي المتحكم أو المعــالج هــو المسئول عن تطـبيــق أحكــام هـذا القـانون.",
     "The legal representative of every legal person acting as controller or processor must appoint a qualified employee as Data Protection Officer, register the appointment with the Center and disclose it publicly.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://alhasswalawfirm.com/law-library/law-151-2020"),
    ("L151-2020-032", "قانون حماية البيانات الشخصية 151/2020", "Personal Data Protection Law 151/2020", "32", "طلبات أصحاب البيانات", "Data-subject requests",
     "يجــوز للشخص المعني بالبيانات ولكل ذي صفة أن يتقــدم إلى أي حائز أو متحكم أو معالج بطلب يتعلق بممارسة حقوقه المنصوص عليها في هذا القانون، ويلتزم المقدم إليه الطلب بالرد عليه خلال ستة أيام عمل من تاريخ تقديمه إليه.",
     "A data subject, or any person with standing, may submit a request to a holder, controller or processor to exercise the rights granted by the Law; the recipient must respond within six working days of submission.",
     "Compliance", "Mandatory", "All", D(2020, 10, 18), "In force", "Secondary source", "https://alhasswalawfirm.com/law-library/law-151-2020"),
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
    ("L127-1980", "قانون الخدمة العسكرية والوطنية 127/1980", "Military & National Service Law 127/1980", "39, 43", "موقف التجنيد وحفظ الوظيفة", "Military status and job reservation",
     "م39: لا يجوز تشغيل من تجاوز ثمانية عشر عاماً دون بطاقة الخدمة العسكرية أو شهادة الإعفاء. م43: على الجهات الحكومية والمنشآت الخاصة وأصحاب الأعمال أن يحتفظوا لمن يُجند بوظيفته أو بعمل مماثل حتى انتهاء خدمته العسكرية، ويجوز شغل الوظيفة مؤقتاً، مع إخطار الوحدات العسكرية بما يفيد حفظ الوظيفة خلال ثلاثين يوماً من إخطارها بالتجنيد، وإعادة العامل إذا طلب خلال ثلاثين يوماً من التسريح خلال ستين يوماً من الطلب.",
     "Art. 39: no person over 18 may be employed without the military service card or exemption certificate. Art. 43: public bodies, private companies and employers must keep the job or an equivalent available for a conscript until military service ends, may fill it temporarily, must notify the military within 30 days of being told of the call-up, and must reinstate the worker who applies within 30 days of discharge within 60 days of the request.",
     "Onboarding", "Mandatory", "Egyptian males", D(1980, 12, 1), "In force", "Official text reviewed", "https://alhasswalawfirm.com/law-library/law-127-1980"),
    ("L89-1960", "قانون دخول وإقامة الأجانب 89/1960", "Foreigners Entry & Residence Law 89/1960", "14, 16", "إقامة العاملين الأجانب وإخطار جهات التسجيل", "Expat residence and employer notification",
     "م16: على كل أجنبي مقيم الحصول على ترخيص إقامة والمغادرة عند انتهائها. م14: على كل من يستخدم أجنبياً أن يقدم إقراراً إلى مكتب تسجيل الأجانب أو مقر الشرطة الكائن به محل العمل خلال 48 ساعة من التحاق الأجنبي بالخدمة، ومثل ذلك خلال 48 ساعة من انتهاء علاقته به؛ ويجب إبلاغ تغيير محل الإقامة وفق القانون.",
     "Art. 16: every resident foreigner must hold a residence permit and leave on expiry. Art. 14: anyone employing a foreigner must file a declaration at the foreigners' registration office or police station for the workplace within 48 hours of the foreigner starting service and within 48 hours after the relationship ends; changes of residence must also be notified as the Law requires.",
     "Compliance", "Mandatory", "Expats", D(1960, 3, 24), "In force", "Official text reviewed", "https://alhasswalawfirm.com/law-library/law-89-1960"),
    ("DEC-279-2025", "قرار 279/2025", "Decree 279/2025", "-", "تراخيص عمل الأجانب", "Expat work permits",
     "نشر بالوقائع المصرية العدد 290 تابع \"ب\" في 24/12/2025 وساري من 25/12/2025 (م40) وألغى كل حكم مخالف (م39). م9: سقف العمالة الأجنبية 10% من عدد العمال المصريين، باستثناء المناطق الحرة الخاضعة لق72/2017 والمنشآت الصغيرة وحالات لجنة الاستثناءات. م18: رسم التصريح السنوي 6,000 ج للسنة الأولى، 7,500، 9,000، ثم 12,000 و13,000 و14,000، ثم 17,000 إلى 20,000، ثم 23,000 من السنة 11 و+2,000 سنوياً بحد 100,000؛ واستثناء الحصة 10,000 أول سنة و+3,000 سنوياً بحد 100,000؛ والمهمة القصيرة حتى 14 يوماً 10% من الأجر بحد أدنى 15,000 وأقصى 100,000؛ والتصريح سنة أو أقل وتُحسب كسور السنة سنة كاملة؛ ورسم البطاقة 300 وبدل الفاقد 500. م19: إعفاء بالمعاملة بالمثل للسوداني والفلسطيني واللبناني والإيطالي (5 سنوات) واليوناني والتونسي. م24: طلب التجديد قبل شهرين على الأقل. م25 و31 و32: سجل الأجانب وتقارير يناير/يوليو والإخطار بانتهاء العلاقة.",
     "Published in Al-Waqa'i Al-Misriya No. 290 bis B on 24 Dec 2025, in force 25 Dec 2025 (Art. 40), repealing any conflicting prior rule (Art. 39). Art. 9: foreign workers capped at 10% of Egyptian headcount, with free zones under Law 72/2017, small establishments and Exceptions Committee cases excluded. Art. 18: annual permit fee EGP 6,000 year 1, 7,500, 9,000, then 12,000 / 13,000 / 14,000, then 17,000 to 20,000, then 23,000 from year 11 and +2,000 a year capped at 100,000; quota-exception fee 10,000 in year 1 and +3,000 a year capped at 100,000; short assignment up to 14 days at 10% of remuneration, minimum 15,000 and maximum 100,000; a permit runs one year or less and part of a year counts as a full year; card 300 and replacement 500. Art. 19: reciprocity exemptions for Sudanese, Palestinian, Lebanese, Italian (5 years), Greek and Tunisian nationals. Art. 24: renewal filed at least two months before expiry. Arts. 25, 31, 32: foreign-worker register, January/July returns and end-of-contract notification.",
     "Compliance", "Mandatory", "Expats", D(2025, 12, 25), "In force", "Official Gazette text reviewed (Al-Waqa'i 290 bis B, 24 Dec 2025)", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/24-12-2025/no-279?type=1&id=5037922"),
    ("DEC-279-2025-18", "قرار 279/2025 — المادة 18 (رسوم التصريح)", "Decree 279/2025 — Article 18 (permit fees)", "18", "رسوم تصريح العمل السنوية", "Annual work-permit fees",
     "رسم التصريح: 6,000 ج السنة الأولى، 7,500، 9,000؛ ثم 12,000 و13,000 و14,000؛ ثم 17,000 إلى 20,000؛ ثم 23,000 من السنة 11 و+2,000 سنوياً بحد 100,000. استثناء الحصة: 10,000 أول سنة و+3,000 سنوياً بحد 100,000. المهمة القصيرة حتى 14 يوماً: 10% من الأجر بحد أدنى 15,000 وأقصى 100,000. التصريح سنة أو أقل وكسور السنة سنة كاملة؛ البطاقة 300 وبدل الفاقد 500.",
     "Permit fee: EGP 6,000 year 1, 7,500, 9,000; then 12,000 / 13,000 / 14,000; then 17,000 to 20,000; then 23,000 from year 11 and +2,000 a year capped at 100,000. Quota exception: 10,000 in year 1 and +3,000 a year capped at 100,000. Short assignment up to 14 days: 10% of remuneration, minimum 15,000 and maximum 100,000. A permit runs one year or less and part of a year counts as a full year; card 300 and replacement 500.",
     "Compliance", "Mandatory", "Expats", D(2025, 12, 25), "In force", "Official Gazette text reviewed (Al-Waqa'i 290 bis B, 24 Dec 2025)", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/24-12-2025/no-279?type=1&id=5037922"),
    ("DEC-279-2025-24", "قرار 279/2025 — المادة 24 (تجديد التصريح)", "Decree 279/2025 — Article 24 (permit renewal)", "24", "مهلة طلب التجديد", "Renewal lead time",
     "يقدم طلب تجديد تصريح العمل قبل شهرين على الأقل من تاريخ انتهاء التصريح؛ وتُحسب كسور السنة سنة كاملة في الرسم.",
     "A permit renewal must be filed at least two months before the permit expires; part of a year counts as a full year for the fee.",
     "Compliance", "Mandatory", "Expats", D(2025, 12, 25), "In force", "Official Gazette text reviewed (Al-Waqa'i 290 bis B, 24 Dec 2025)", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/24-12-2025/no-279?type=1&id=5037922"),
    ("L14-241", "قانون العمل 14/2025", "Labour Law 14/2025", "241", "مكافأة الإنهاء الاقتصادي", "Economic termination gratuity",
     "مع عدم الإخلال بحكم المادة (238) من هذا القانون، في الحالات التي يحق فيها لصاحب العمل إنهاء عقد العمل لأسباب اقتصادية يجوز له بدلاً من استخدام هذا الحق أن يعدل من شروط العقد بصفة مؤقتة، وله على الأخص أن يكلف العامل بعمل غير متفق عليه، ولو كان يختلف عن عمله الأصلي كما له أن يخفض أجر العامل بما لا يقل عن الحد الأدنى للأجور. فإذا قام صاحب العمل بتعديل شروط العقد وفقاً للفقرة الأولى من هذه المادة جاز للعامل أن ينهى عقد العمل دون أن يلتزم بالإخطار، ويعتبر الإنهاء في هذه الحالة إنهاء مبررا من جانب صاحب العمل والعامل. وفي جميع الأحوال، يستحق العامل مكافأة تعادل أجر شهر عن كل سنة من السنوات الخمس الأولى من سنوات الخدمة وشهر ونصف الشهر عن كل سنة تجاوز ذلك.",
     "Where economic grounds would allow termination, the employer may instead temporarily modify contract terms, including assigning different work or reducing wages—but not below the minimum wage. The worker may then end the contract without notice; the termination is treated as justified by both sides, and the worker is entitled to one month's wage per year for the first five years and one-and-a-half months per year thereafter.",
     "Offboarding", "Mandatory", "All", D(2025, 9, 1), "In force", "Official text reviewed", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/03-05-2025/no-14?id=2165366&sub=11404110&type=1"),
    ("DEC-162-2026", "قرار وزير العمل 162/2026 — القواعد العامة للائحة تنظيم العمل", "Ministerial Decision 162/2026 — general rules for internal work regulations", "-", "لائحة تنظيم العمل", "Internal work regulations",
     "صدر 28/7/2026 ونشر بالجريدة الرسمية 13/8/2026 وسري من 14/8/2026 (م66). يلزم كل صاحب عمل بعشرة عمال فأكثر بلائحة تنظيم عمل تشمل 15 موضوعاً إلزامياً على الأخص: الإعلان والاختيار، التدريب، العقود، ملف العامل، تقييم الأداء، الترقية، النقل والندب، حماية الأجور، ساعات العمل والراحة والإضافي، أنماط العمل والتحول الرقمي، الإجازات، واجبات العاملين والتحقيق، المخالفات والجزاءات. تقدم اللائحة إلى مديرية العمل بثلاث نسخ، وتُعرض على التنظيم النقابي خلال 3 أيام عمل وله 15 يوماً لإبداء الرأي، وإذا لم توافق المديرية أو تعترض خلال 30 يوماً تسري اللائحة من اليوم التالي لانتهاء المدة (م9)؛ واللائحة مكملة للقانون والعقود ولا تخفض أياً من المزايا المكتسبة.",
     "Issued 28 Jul 2026, published in the Official Gazette 13 Aug 2026, in force 14 Aug 2026 (Art. 66). Every employer with 10+ workers must prepare work regulations covering 15 mandatory subjects, including vacancy announcement and selection, training, contracts, the worker's file, performance appraisal, promotion, transfer and secondment, wage protection, hours, rest and overtime, work patterns and digital transformation, leave, workers' duties and investigation, and violations and penalties. Three signed copies go to the labour directorate; the union receives a copy within 3 working days and has 15 days to comment; if the directorate neither approves nor objects within 30 days, the regulations take effect the next day (Art. 9). The regulations supplement the Law and contracts and may not cut acquired benefits.",
     "Compliance", "Binding", "10+ workers", D(2026, 8, 14), "In force", "Official text reviewed (Gazette 13 Aug 2026; English translation)", "https://eg.andersen.com/wp-content/uploads/2026/10/Minister-of-Labour-Decree-No.-162-of-2026.pdf"),
    ("DEC-49-2026", "قرار وزير العمل 49/2026 — الأعمال والمناطق المستحقة لـ7 أيام إجازة إضافية", "Ministerial Decision 49/2026 — work and areas qualifying for 7 extra leave days", "-", "الإجازة الإضافية للأعمال الخطرة", "Extra leave for hazardous work",
     "صدر 3/3/2026 ونشر بالوقائع المصرية العدد 64 تابع في 18/3/2026 وسري من 19/3/2026. يحدد الأعمال الخطرة والصعبة أو المضرة بالصحة والمناطق النائية التي يستحق العامل فيها 7 أيام إجازة سنوية إضافية وفق المادة 124: 37 عملاً في الصناعات الكيميائية، و7 في الهندسية والمعدنية الثقيلة، و8 في الغذائية عالية الخطورة، و9 في الغزل والنسيج والصباغة، و5 في الإلكترونيات الدقيقة، و6 في استخراج الموارد الطبيعية والطاقة، و7 في الطاقة والإشعاع، و5 في البيئة وإدارة النفايات، إضافة إلى الزراعة والبحوث الزراعية والقطاع الصحي المعرّض للعدوى أو المخاطر البيولوجية أو الكيميائية أو الإشعاعية، والمناطق النائية المحددة بالقرار.",
     "Issued 3 Mar 2026, published in Al-Waqa'i Al-Misriya No. 64 bis on 18 Mar 2026, in force 19 Mar 2026. Specifies the hazardous, arduous, health-harmful work and remote areas qualifying for seven extra annual leave days under Article 124: 37 chemical-industry jobs, 7 heavy engineering and metallurgy jobs, 8 high-risk food jobs, 9 textile and dyeing jobs, 5 micro-electronics jobs, 6 natural-resource and energy extraction jobs, 7 energy and radiation jobs, 5 environment and waste jobs, plus agriculture and agricultural research, health workers exposed to infection or biological, chemical or radiation risks, and the remote areas listed in the decision.",
     "Time", "Binding", "Hazardous work", D(2026, 3, 19), "In force", "Official Gazette text reviewed (Al-Waqa'i 64 bis, 18 Mar 2026)", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/18-03-2026/no-49?id=5542280&type=1"),
    ("DEC-187-2025", "قرار وزير العمل 187/2025 — اعتماد الاستقالة", "Ministerial Decision 187/2025 — acceptance of resignation", "-", "ضوابط اعتماد الاستقالة", "Resignation acceptance controls",
     "قرار وزير العمل 187/2025 (معلن 15/9/2025): الاستقالة تُكتب وتُوقّع من العامل أو وكيله الخاص وتُعتمد من مكتب علاقات العمل أو مديرية العمل، ولا يقدّمها صاحب العمل ولا من يمثله؛ (م4) لا تنتهي الخدمة إلا بقرار قبول الاستقالة أو بفوات عشرة أيام من تاريخ تقديمها ويُعتبر مقبولة بقوة القانون بعدها؛ (م5) يجوز العدول عنها خلال عشرة أيام من إخطار العامل بقبولها بكتاب معتمد من المكتب نفسه؛ (م6) لا تسري على إنهاء العقد بالتراضي (اتفاق تقايل/تحلل).",
     "Ministerial Decision 187/2025 (announced 15 Sep 2025): a resignation must be written, signed by the worker or his agent, and certified by the labour relations office; neither the employer nor its representative may file it; (Art. 4) service ends only by an acceptance decision or after ten days from filing, after which it is deemed accepted by force of law; (Art. 5) it may be withdrawn within ten days of notice of acceptance by a document certified by the same office; (Art. 6) it does not apply to termination by mutual agreement.",
     "Offboarding", "Binding", "All", D(2025, 9, 14), "In force", "Secondary source", "https://www.mohamedabdelfattah.com/library/d/decree-2025-187"),
    ("DEC-214-2025", "قرار وزير العمل 214/2025 — بيانات عقد العمل ونسخه", "Ministerial Decision 214/2025 — contract data and copies", "-", "نسخ عقد العمل", "Employment contract copies",
     "قرار وزير العمل 214/2025 (6/11/2025): عقد العمل بالعربية في أربع نسخ — صاحب العمل والعامل ومكتب التأمين الاجتماعي والجهة الإدارية — مع إيداع تجديدات العقود المحددة المدة وإبلاغ انتهائها خلال خمسة عشر يوماً (م89).",
     "Ministerial Decision 214/2025 (6 Nov 2025): the employment contract is in Arabic in four originals (employer, worker, social insurance office, administrative authority); fixed-term renewals and terminations are filed within 15 days (Art. 89).",
     "Onboarding", "Binding", "All", D(2025, 11, 6), "In force", "Secondary source", "https://www.careerians.com/egyptian-labor-law/%D8%A7%D9%84%D9%84%D8%A7%D8%A6%D8%AD%D8%A9-%D8%A7%D9%84%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%82%D8%A7%D9%86%D9%88%D9%86-%D8%A7%D9%84%D8%B9%D9%85%D9%84-14-2025"),
    ("DEC-259-2025", "قرار وزير العمل 259/2025 — مواعيد الوفاء بحقوق العمال", "Ministerial Decision 259/2025 — payment of workers' entitlements", "-", "الوفاء بالحقوق عند التصفية", "Payment of entitlements on closure",
     "قرار وزير العمل 259/2025 (نُشر بالوقائع المصرية العدد 291 تابع في 25/12/2025، سريان 26/12/2025 — أُعلن 23/12/2025): حقوق العمال لها امتياز على أموال صاحب العمل، وفي حالة الحل أو التصفية أو الإغلاق الكلي أو الجزئي أو الإفلاس يصدر حكم أو قرار ويحدد أجلاً للوفاء لا يزيد على سنة من تاريخه (م3)؛ وخلال ثلاثين يوماً على الأكثر من صدور الحكم أو القرار تُحصر المستحقات وتُوفى فوراً دفعة واحدة عند كفاية الأموال أو يسدد المتاح ويُجدول الباقي بحسب الأقدمية (م4).",
     "Ministerial Decision 259/2025 (Al-Waqa'i Al-Misriya issue 291 bis, 25 Dec 2025; in force 26 Dec 2025; announced 23 Dec 2025): workers' entitlements have priority over the employer's assets; on dissolution, liquidation, closure or bankruptcy a judgment or decision is issued setting a settlement deadline not exceeding one year from its date (Art. 3); within 30 days at most of that judgment or decision the dues are counted and paid at once if funds suffice, otherwise the available part is paid and the rest scheduled by seniority (Art. 4).",
     "Offboarding", "Binding", "All", D(2025, 12, 26), "In force", "Secondary source", "https://lawhub.info/eg?p=17016"),
    ("DEC-260-2025", "قرار وزير العمل 260/2025 — الجهة الإدارية المختصة", "Ministerial Decision 260/2025 — competent administrative authority", "-", "الجهة المختصة بكل خدمة", "Competent office per service",
     "قرار وزير العمل 260/2025 (معلن 4/12/2025): يوزع الاختصاص على مستوى كل مادة من قانون العمل — مكاتب علاقات العمل لإيداع العقود واعتماد الاستقالات والمنازعات الجماعية، ومكاتب التفتيش للسلامة وجداول العمل، ومكاتب التشغيل للوظائف وشئون الإعاقة، والمديريات للتدريب وقياس المهارة. تاريخ النشر بالجريدة الرسمية مذكور في مصدرين بصورة مختلفة.",
     "Ministerial Decision 260/2025 (announced 4 Dec 2025): allocates competence article by article — labour relations offices for contract filing, resignation certification and collective disputes; inspection offices for OSH and rosters; employment offices for vacancies and disability affairs; directorates for training and skills testing. Gazette publication date differs across two secondary sources.",
     "Compliance", "Binding", "Anyone who files", D(2025, 12, 4), "In force", "Secondary source", "https://www.mohamedabdelfattah.com/library/d/decree-2025-260"),
    ("DEC-264-2025", "قرار وزير العمل 264/2025 — ترخيص جهات التدريب", "Ministerial Decision 264/2025 — licensing training providers", "2, 3, 26", "ترخيص التدريب", "Training licensing",
     "قرار وزير العمل 264/2025: ينظم مزاولة عمليات التدريب وترخيص جهاته واعتماد برامجه، ويلزم المدربين بالترخيص، وعلى الجهات القائمة توفيق أوضاعها خلال سنة من تاريخ العمل بقانون العمل.",
     "Ministerial Decision 264/2025: regulates training operations, provider and programme licensing, and trainer licensing; existing providers must comply within one year from the Labour Law's effective date.",
     "Training", "Binding", "Training providers", D(2025, 12, 25), "In force", "Official SIS text reviewed (announcement 28 Dec 2025; publication date not stated)", "https://sis.gov.eg/ar/%D8%A7%D9%84%D9%85%D8%B1%D9%83%D8%B2-%D8%A7%D9%84%D8%A5%D8%B9%D9%84%D8%A7%D9%85%D9%8A/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-%D9%82%D8%B1%D8%A7%D8%B1-%D8%A7-%D9%88%D8%B2%D8%A7%D8%B1%D9%8A-%D8%A7-%D8%B1%D9%82%D9%85-264-%D9%84%D8%B3%D9%86%D8%A9-2025"),
    ("DEC-266-2025", "قرار وزير العمل 266/2025 — قياس مستوى المهارة", "Ministerial Decision 266/2025 — skills testing and craft licences", "5, 16, 17", "قياس المهارة", "Skills certification",
     "قرار وزير العمل 266/2025: ينشئ نظاماً وطنياً لقياس مستوى المهارة في خمسة مستويات وينظم ترخيص مزاولة المهن والحرف؛ يجوز لأصحاب الأعمال تشغيل العمال دون ترخيص مع توفيق الأوضاع خلال ثلاث سنوات من صدور القرار.",
     "Ministerial Decision 266/2025: establishes a national five-level skills-testing system and licenses listed occupations and crafts; employers may operate without the craft licence but must comply within three years from the decision's issue.",
     "Training", "Binding", "Listed occupations", D(2025, 12, 24), "In force", "Official SIS text reviewed (announcement 29 Dec 2025; publication date not stated)", "https://sis.gov.eg/ar/%D8%A7%D9%84%D9%85%D8%B1%D9%83%D8%B2-%D8%A7%D9%84%D8%A5%D8%B9%D9%84%D8%A7%D9%85%D9%8A/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-%D8%A7%D9%84%D9%82%D8%B1%D8%A7%D8%B1-%D8%A7%D9%84%D9%88%D8%B2%D8%A7%D8%B1%D9%8A-%D8%B1%D9%82%D9%85-266-%D9%84%D8%B3%D9%86%D8%A9-2025/"),
    ("DEC-272-2025", "قرار وزير العمل 272/2025 — وكالات التشغيل", "Ministerial Decision 272/2025 — employment agencies", "-", "تنظيم وكالات التشغيل", "Employment agency regulation",
     "قرار وزير العمل 272/2025 (جريدة رسمية 30/12/2025): ينظم عمليات التشغيل بالداخل والخارج ووكالات التشغيل التقليدية والإلكترونية ومنصات التوظيف، ويخضعها لترخيص ورقابة؛ فيتعين قبل التعامل مع أي وكالة التحقق من ترخيصها.",
     "Ministerial Decision 272/2025 (Official Gazette 30 Dec 2025): regulates placement in Egypt and abroad, traditional and electronic employment agencies and job platforms under licence and supervision; a licence must be checked before engaging any agency.",
     "Compliance", "Binding", "Placement activity", D(2025, 12, 31), "In force", "Secondary source", "https://www.careerians.com/egyptian-labor-law/%D8%A7%D9%84%D9%84%D8%A7%D8%A6%D8%AD%D8%A9-%D8%A7%D9%84%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%82%D8%A7%D9%86%D9%88%D9%86-%D8%A7%D9%84%D8%B9%D9%85%D9%84-14-2025"),
    ("DEC-289-2025", "قرار وزير العمل 289/2025 — ساعات العمل في المنشآت الصناعية", "Ministerial Decision 289/2025 — industrial working hours", "-", "ساعات العمل الصناعية", "Industrial working hours",
     "قرار وزير العمل 289/2025 (صدر 11/12/2025، نُشر 30/12/2025، سريان 31/12/2025): لا يجوز تشغيل العامل فعلياً أكثر من ثماني ساعات يومياً أو ثمانٍ وأربعين ساعة أسبوعياً في المنشآت الصناعية دون الإخلال بفترات الراحة، مع الالتزام بالأجر الإضافي عن الزائد.",
     "Ministerial Decision 289/2025 (issued 11 Dec 2025, published 30 Dec 2025, effective 31 Dec 2025): actual work in industrial establishments may not exceed 8 hours a day or 48 hours a week, rest periods respected and overtime paid.",
     "Time", "Binding", "Industrial", D(2025, 12, 31), "In force", "Secondary source", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/30-12-2025/no-289?type=1&id=5008502"),
    ("DEC-290-2025", "قرار وزير العمل 290/2025 — الأعمال المتقطعة بطبيعتها", "Ministerial Decision 290/2025 — intermittent work", "-", "تواجد العامل في الأعمال المتقطعة", "Presence in intermittent work",
     "قرار وزير العمل 290/2025 (صدر 11/12/2025، سريان 31/12/2025): يحدد الأعمال المتقطعة بطبيعتها التي يجوز فيها تواجد العامل أكثر من عشر ساعات على ألا يتجاوز اثنتي عشرة ساعة يومياً، ويلزم بأجر إضافي عن ساعات العمل الفعلية فوق الساعات الأصلية.",
     "Ministerial Decision 290/2025 (issued 11 Dec 2025, effective 31 Dec 2025): defines intermittent work where presence may exceed 10 hours but not 12 hours a day, with overtime pay for actual hours above the establishment's original hours.",
     "Time", "Binding", "Intermittent work", D(2025, 12, 31), "In force", "Secondary source", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/30-12-2025/no-290?id=5008505&type=1"),
    ("DEC-291-2025", "قرار وزير العمل 291/2025 — ضوابط التشغيل الإضافي", "Ministerial Decision 291/2025 — overtime rules", "-", "ضوابط ومبررات الإضافي", "Overtime grounds and controls",
     "قرار وزير العمل 291/2025 (نُشر 30/12/2025 بالوقائع المصرية العدد 295 تابع د، سريان 31/12/2025): التشغيل الإضافي لضرورات العمل غير العادية أو الظروف الاستثنائية؛ على صاحب العمل إخطار مديرية العمل خلال سبعة أيام بالمبررات، وسداد أجر الإضافي وفق المادة 121، وعدم تجاوز التواجد 12 ساعة، وتوزيع ساعات الإضافي بالتناوب على العاملين، وحفظ سجل بها مع إثبات السداد؛ وم4: يحدد المجلس الأعلى للتشاور الاجتماعي الحد السنوي للساعات الإضافية خلال ثلاثة أشهر.",
     "Ministerial Decision 291/2025 (Official Gazette 30 Dec 2025, issue 295 bis d; effective 31 Dec 2025): overtime only for unusual work needs or exceptional circumstances; the employer notifies the labour directorate within 7 days with reasons, pays Art. 121 rates, keeps presence within 12 hours, rotates overtime among staff and keeps a register with proof of payment; Art. 4: the Supreme Council for Social Consultation sets a yearly overtime limit within three months.",
     "Time", "Binding", "All", D(2025, 12, 31), "In force", "Secondary source", "https://www.eastlaws.com/legislation-full-text/ar/egypt/labor/30-12-2025/no-291?id=5064176&type=1"),
    ("DEC-292-2025", "قرار وزير العمل 292/2025 — ساعات العمل في الأعمال التجهيزية والتكميلية والحراسة والنظافة", "Ministerial Decision 292/2025 — hours in preparatory, complementary, guarding and cleaning work", "-", "حدود ساعات العمل في أعمال مخصوصة", "Hour caps in special works",
     "قرار وزير العمل 292/2025 (نُشر بالوقائع المصرية 25/12/2025، سريان اليوم التالي للنشر 26/12/2025): يعرف الأعمال التجهيزية والتكميلية وأعمال الحراسة والنظافة (م1-م4)؛ م5: الحد الأقصى لساعات العمل الفعلية 48 ساعة في الأسبوع؛ م6: الحد الأقصى لساعات العمل الإضافية اثنتا عشرة ساعة في الأسبوع بواقع ساعتين بحد أقصى في اليوم الواحد.",
     "Ministerial Decision 292/2025 (Al-Waqa'i Al-Misriya 25 Dec 2025, in force the next day, 26 Dec 2025): defines preparatory, complementary, guarding and cleaning works (Arts. 1-4); Art. 5 caps actual work at 48 hours a week; Art. 6 caps overtime at 12 hours a week and at most 2 hours a day.",
     "Time", "Binding", "Preparatory, complementary, guarding, cleaning", D(2025, 12, 26), "In force", "Secondary source", "https://lawhub.info/eg?p=17022"),
    ("DEC-299-2025", "قرار وزير العمل 299/2025 — لجنة التسوية الودية للنزاعات الفردية", "Ministerial Decision 299/2025 — amicable settlement committee for individual disputes", "-", "التسوية الودية للنزاع الفردي", "Amicable settlement of individual disputes",
     "قرار وزير العمل 299/2025 (نُشر بالوقائع المصرية 25/12/2025، سريان اليوم التالي): م1: لأي طرف خلال عشرة أيام من نشوء النزاع الفردي طلب تسويته ودياً؛ م2: لجنة برئاسة مدير مديرية العمل وعضوية العامل وصاحب العمل؛ م3: سجل ورقي أو إلكتروني لطلبات التسوية؛ م6: في نزاع الفصل تفصل المحكمة العمالية بصفة مستعجلة خلال ثلاثة أشهر من أول جلسة، وإن ظهر صحة الطلب ألزمت صاحب العمل بأجر من تاريخ الفصل بحد أقصى ستة أشهر؛ والمحكمة تحدد أول جلسة خلال عشرين يوماً (وفق ملخصات القانونيين).",
     "Ministerial Decision 299/2025 (Al-Waqa'i Al-Misriya 25 Dec 2025, in force the next day): Art. 1 either party may request amicable settlement within 10 days of the individual dispute arising; Art. 2 a committee chaired by the labour directorate director with the worker and employer as members; Art. 3 a paper or electronic register of requests; Art. 6 in a dismissal dispute the labour court decides urgently within 3 months of the first hearing and, if the claim appears valid, orders wage from dismissal capped at 6 months; the first hearing is set within 20 days (per practitioner summaries).",
     "Relations", "Binding", "All individual disputes", D(2025, 12, 26), "In force", "Secondary source", "https://lawhub.info/eg?p=17023"),
    ("DEC-319-2025", "قرار وزير العمل 319/2025 — الضبطية القضائية وضوابط التفتيش", "Ministerial Decision 319/2025 — judicial powers and inspection controls", "-", "التفتيش على المنشآت", "Workplace inspection",
     "قرار وزير العمل 319/2025 (الوقائع المصرية 25/12/2025): أحكام الضبطية القضائية وضوابط التفتيش بمديريات العمل، ودخول المفتشين المنشآت في أي وقت دون إذن أو إخطار مسبق، وخطة تفتيش شهرية بالحملات المفاجئة.",
     "Ministerial Decision 319/2025 (Al-Waqa'i Al-Misriya 25 Dec 2025): judicial-officer powers and inspection controls in the labour directorates; inspectors may enter establishments at any time without prior permission or notice; a monthly sudden-campaign inspection plan.",
     "Compliance", "Binding", "Inspected employers", D(2025, 12, 26), "In force", "Secondary source", "https://dspace.id.com.eg/items/37add437-802d-4848-8a24-8e064db22fcc/full"),
    ("DEC-320-2025", "قرار وزير العمل 320/2025 — قواعد التكليف بتفتيش أماكن العمل ليلاً", "Ministerial Decision 320/2025 — rules for ordering night inspections", "-", "تفتيش أماكن العمل ليلاً", "Night inspection of workplaces",
     "قرار وزير العمل 320/2025 (الوقائع المصرية 25/12/2025): قواعد وإجراءات التكليف بتفتيش أماكن العمل ليلاً وفي غير أوقات العمل الرسمية.",
     "Ministerial Decision 320/2025 (Al-Waqa'i Al-Misriya 25 Dec 2025): rules and procedures for ordering inspection of workplaces at night and outside official working hours.",
     "Compliance", "Binding", "Inspected employers", D(2025, 12, 26), "In force", "Secondary source", "https://dspace.id.com.eg/items/37add437-802d-4848-8a24-8e064db22fcc/full"),
    ("DEC-294-2025", "قرار وزير العمل 294/2025 — العطلات والأعياد بأجر كامل", "Ministerial Decision 294/2025 — paid public holidays", "-", "العطلات الرسمية بأجر كامل", "Paid public holidays",
     "قرار وزير العمل 294/2025 (صدر 4/12/2025، نُشر 30/12/2025): يحدد العطلات والأعياد والمناسبات الرسمية التي تُعد إجازة بأجر كامل ولا تُخصم من الإجازة السنوية، وإن شُغل فيها العامل استحق أجره ومثليه أو يوماً بديلاً بطلب كتابي يُودع بملفه؛ ولغير المسلمين إجازة في أعيادهم الدينية وفق قرار رئيس الوزراء.",
     "Ministerial Decision 294/2025 (issued 4 Dec 2025, published 30 Dec 2025): lists the official paid holidays that may not be counted from annual leave; work on them earns double pay or a substitute day on written request; non-Muslims also get their religious feasts under the Prime Minister's decree.",
     "Time", "Binding", "All", D(2025, 12, 31), "In force", "Secondary source", "https://lawhub.info/eg/?p=17019"),
    ("DEC-300-2025", "قرار وزير العمل 300/2025 — التوفيق في المنازعات الجماعية", "Ministerial Decision 300/2025 — conciliation of collective disputes", "-", "التوفيق الجماعي", "Collective conciliation",
     "قرار وزير العمل 300/2025 (نُشر 24/12/2025 بالوقائع المصرية العدد 290 تابع ب، سريان 25/12/2025): ينظم إجراءات وقواعد التوفيق في المنازعات الجماعية بين صاحب العمل والعمال حول شروط العمل أو ظروفه أو التشغيل عند تعثر المفاوضة الجماعية؛ يقدم أي طرف طلب التوفيق للجهة الإدارية المختصة (وحدة فض المنازعات بمديرية العمل أو الإدارة العامة بديوان الوزارة) ببيانات الطرفين والمستندات؛ جلسة التوفيق خلال خمسة أيام من الطلب (م215 من القانون)؛ يحظر إفشاء معلومات المنشأة أو نشر مستندات التوفيق (م13)؛ وعند الاتفاق يثبت في محضر تسوية أو اتفاقية عمل جماعية تُقيد بالسجل.",
     "Ministerial Decision 300/2025 (Official Gazette 24 Dec 2025, issue 290 bis B; effective 25 Dec 2025): regulates conciliation of collective disputes over terms or conditions of work when collective bargaining stalls; either party files with the competent unit (labour directorate disputes unit or the ministry's general administration); first session within five days of the request (Law Art. 215); disclosure of the establishment's information and conciliation papers is barred (Art. 13); a settlement reached is recorded and registered.",
     "Relations", "Binding", "Collective disputes", D(2025, 12, 25), "In force", "Secondary source", "https://www.mohamedabdelfattah.com/library/d/decree-2025-300"),
    ("DEC-301-2025", "قرار وزير العمل 301/2025 — معايير الاستغناء عند الإغلاق", "Ministerial Decision 301/2025 — redundancy selection criteria", "-", "معايير الاختيار عند التقليص", "Selection criteria on downsizing",
     "قرار وزير العمل 301/2025 (نُشر 24/12/2025 بالوقائع المصرية العدد 290 تابع ب، سريان 25/12/2025): المعايير الموضوعية لاختيار من يُستغنى عنهم عند الإغلاق الجزئي أو تقليص النشاط أو العمالة (م239)؛ م2: عند عدم وجود اتفاقية جماعية مشاورات جادة مع المنظمة النقابية خلال مدة لا تقل عن سبعة أيام عمل قبل التنفيذ؛ م3: الشفافية والموضوعية وعدم التمييز وحماية الاستقرار الأسري وإتاحة البيانات للنقابة؛ م4: أولوية البقاء للأقدم في التعيين (ما لم تكن أسباب فنية)، ولصاحب المهارات والتخصصات النادرة ونتائج تقييم الأداء لآخر ثلاث سنوات، مع إعطاء الاستغناء لمن وقعت عليه جزاءات أو ثبت عدم كفاءته، ومراعاة الظروف الأسرية والإعاقة والأمراض؛ م5: لا يخل بمهلة الإخطار وبمستحقات العامل بما فيها مقابل رصيد الإجازات والمكافأة (م241 حداً أدنى)؛ وإخطار الجهة الإدارية بقرار الاستغناء والمبررات، ولها التحقق وطلب المستندات.",
     "Ministerial Decision 301/2025 (Official Gazette 24 Dec 2025, issue 290 bis B; effective 25 Dec 2025): objective criteria for selecting workers laid off on partial closure or downsizing (Law Art. 239); Art. 2: without a collective agreement, good-faith consultation with the union for at least 7 working days before implementation; Art. 3: transparency, objectivity, non-discrimination, family stability and sharing data with the union; Art. 4: priority to stay for seniority (absent objective technical reasons), rarer skills and last three years' appraisal results; those penalised or proved inefficient leave first; family circumstances, disability and illness weighed; Art. 5: notice period and all dues — leave encashment and Art. 241 minimum gratuity — are preserved; the labour directorate is notified with reasons and may verify and request documents.",
     "Offboarding", "Binding", "Economic termination", D(2025, 12, 25), "In force", "Secondary source", "https://www.mohamedabdelfattah.com/library/d/decree-2025-301"),
    ("DEC-346-2025", "قرار وزير العمل 346/2025 — الإجازات الدينية للمسيحيين", "Ministerial Decision 346/2025 — Christian religious leave", "-", "الإجازات الدينية", "Christian religious feasts",
     "قرار وزير العمل 346/2025 (صدر 30/12/2025، سريان اليوم التالي للنشر): للأقباط الأرثوذكس إجازة في عيد الميلاد والغطاس وأحد الزعف وخميس العهد وعيد القيامة، وللكاثوليك والبروتستانت رأس السنة وعيد الميلاد وعيد القيامة، مع السماح بالتأخير للحضور حتى الساعة العاشرة في أحد الزعف وخميس العهد والغطاس.",
     "Ministerial Decision 346/2025 (issued 30 Dec 2025, effective the day after publication): Orthodox Copts get Christmas, Epiphany, Palm Sunday, Maundy Thursday and Easter; Catholics and Protestants get New Year, Christmas and Easter; late arrival up to 10:00 is allowed on Palm Sunday, Maundy Thursday and Epiphany.",
     "Time", "Binding", "Christian workers", D(2025, 12, 31), "In force", "Secondary source", "https://gate.ahram.org.eg/News/5451734.aspx"),
    ("DEC-50-2026", "قرار وزير العمل 50/2026 — تشغيل وتدريب الأطفال", "Ministerial Decision 50/2026 — child work and training", "-", "الأعمال المحظورة على الأطفال", "Prohibited child work",
     "قرار وزير العمل 50/2026 (أُعلن 26/3/2026): يحظر تشغيل الطفل قبل إتمام التعليم الأساسي أو بلوغ خمسة عشر عاماً، ويجيز التدريب المهني من أربعة عشر عاماً بضوابط، ويحدد الأعمال المحظورة على الأطفال كالمناجم والمحاجر والتعامل مع الكيماويات والنفايات الخطرة.",
     "Ministerial Decision 50/2026 (announced 26 Mar 2026): prohibits child work before completion of basic education or age 15, allows vocational training from 14 under controls, and lists work barred to children such as mines, quarries and hazardous chemicals or waste.",
     "Compliance", "Binding", "Minors under 18", D(2026, 3, 26), "In force", "Secondary source", "https://www.mohamedabdelfattah.com/library/d/decree-2026-50"),
    ("DEC-75-2026", "قرار وزير العمل 75/2026 — الأعمال المحظورة على النساء", "Ministerial Decision 75/2026 — work prohibited for women", "-", "تشغيل النساء", "Women's employment",
     "قرار وزير العمل 75/2026 (نُشر 17/5/2026، سريان 18/5/2026): تنفيذاً للمادة 53 من قانون العمل 14/2025 — يحدد الأعمال المحظورة على النساء والحوامل بما يحمي صحتهن وحقوقهن، وحماية الأمومة أثناء الحمل والوضع والرضاعة، ويجيز (م6) تشغيل النساء ليلاً في أي نوع من المنشآت بناءً على طلبهن مع تدابير الحماية الصحية والتوافق مع المسئوليات الأسرية والرعاية الصحية اللازمة؛ ويعمل بأحكام تشغيل العمال على النساء دون تمييز.",
     "Ministerial Decision 75/2026 (published 17 May 2026, effective 18 May 2026): implements Law Art. 53 — lists work barred to women and pregnant workers to protect their health, maternity protection during pregnancy, childbirth and nursing; Art. 6 allows women to work at night in any establishment at their own request with health-protection measures, support for family responsibilities and needed health care; employment rules apply to women without discrimination.",
     "Compliance", "Binding", "Female workers", D(2026, 5, 18), "In force", "Secondary source", "https://eg.andersen.com/wp-content/uploads/2026/09/Minister-of-Labour-Decree-No-75-of-2026-1.pdf"),
    ("PM-2652-2026", "قرار رئيس مجلس الوزراء 2652/2026 — مد مهلة توفيق أوضاع وكالات التشغيل", "Prime Minister Decree 2652/2026 — agency regularisation extension", "-", "مهلة توفيق أوضاع وكالات التشغيل", "Employment agency regularisation period",
     "قرار رئيس مجلس الوزراء 2652/2026 (الجريدة الرسمية العدد 36 مكرر، 7/9/2026): مَدّ فترة توفيق أوضاع وكالات التشغيل الخاصة المرخص لها بإلحاق المصريين للعمل بالداخل أو الخارج — شركات المساهمة والتوصية بالأسهم ذات المسؤولية المحدودة وشركة الشخص الواحد — ستة أشهر إضافية، استناداً إلى الفقرة الأخيرة من المادة السادسة من قانون إصدار قانون العمل 14/2025.",
     "Prime Minister Decree 2652/2026 (Official Gazette No. 36 bis, 7 Sep 2026): extends by six months the regularisation period for private employment agencies licensed to place Egyptians in work in Egypt or abroad (joint-stock, limited partnership by shares, LLC and one-person companies), under the last paragraph of Art. 6 of the issuing law of the Labour Law 14/2025.",
     "Compliance", "Binding", "Licensed placement agencies", D(2026, 9, 7), "In force", "Secondary source", "https://www.almasryalyoum.com/news/details/4355888"),
    ("L72-2017", "قانون الاستثمار 72/2017", "Investment Law 72/2017", "8", "سقف العمالة الأجنبية", "Expat quota",
     "م8: يجوز للمشروع الاستثماري تشغيل عمال أجانب بنسبة لا تتجاوز 10% من إجمالي عدد عمال المشروع، ويجوز رفع النسبة إلى 20% بحد أقصى وفق ضوابط اللائحة التنفيذية إذا تعذر تعيين عمال مصريين بالمؤهلات المطلوبة؛ ولمشروعات استراتيجية محددة بقرار من المجلس الأعلى استثناءات مقابل تدريب العمالة الوطنية؛ وللعامل الأجنبي الحق في تحويل مستحقاته المالية للخارج.",
     "Art. 8: an investment project may employ foreign workers up to 10% of its total workers, raised to a maximum of 20% under the Executive Regulations' controls where qualified Egyptian workers cannot be appointed; strategic projects listed by the Supreme Council may obtain exceptions conditional on training national labour; foreign workers may transfer their financial dues abroad in whole or in part.",
     "Compliance", "Mandatory", "Investment projects", D(2017, 6, 1), "In force", "Official text reviewed", "https://www.investinegypt.gov.eg/flip/library/PDFs/InvestmentLaw72/InvestmentLaw72_EN.pdf"),
    ("L72-2017-45", "قانون الاستثمار 72/2017 — المناطق الحرة", "Investment Law 72/2017 — free zones", "45", "سريان قانون العمل بالمناطق الحرة", "Labour Law in free zones",
     "م45: تسري أحكام قانون العمل وعلاقات العمل والسلامة والصحة المهنية على المشروعات العاملة بالمناطق الحرة وتكون الحد الأدنى الذي يجوز الاتفاق على ما هو أفضل منه في العقود الفردية أو الجماعية؛ وتضع المشروعات لائحة داخلية لنظام العمل وتعتمدها جهة الاستثمار.",
     "Art. 45: the Labour Law, employment relations and occupational safety and health rules apply in free-zone projects and form the minimum that individual or collective contracts may improve on; free-zone projects adopt internal work bylaws and submit them to the investment authority for approval.",
     "Compliance", "Mandatory", "Free zones", D(2017, 6, 1), "In force", "Official text reviewed", "https://www.investinegypt.gov.eg/flip/library/PDFs/InvestmentLaw72/InvestmentLaw72_EN.pdf"),
    ("L126-2008", "قانون الطفل 126/2008", "Child Law 126/2008", "-", "حماية الأمومة والطفولة", "Maternity & childhood protection",
     "ضمانات حماية الطفل والأم العاملة ودار الحضانة.", "Child and working-mother protections including nursery provision.",
     "Compliance", "Mandatory", "All", D(2008, 6, 1), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("CC-131-1948", "القانون المدني 131/1948", "Civil Code 131/1948", "143, 341", "المسئولية والأمانة", "Liability & custody",
     "قواعد المسئولية المدنية عن الأضرار وحفظ الأمانات.", "Civil liability for damages and custody of entrusted property.",
     "Relations", "Reference", "All", D(1949, 10, 15), "In force", "Secondary source", "https://www.eastlaws.com/"),
    ("L143-1994", "قانون الأحوال المدنية 143/1994", "Civil Status Law 143/1994", "-", "الرقم الوطني", "National ID",
     "الرقم الوطني أربعة عشر رقماً: قرن وتاريخ ميلاد ومحافظة وتسلسل.", "The national ID is fourteen digits: century, birth date, governorate and serial.",
     "Compliance", "Reference", "All", D(1994, 1, 1), "In force", "Secondary source", "https://www.eastlaws.com/legislation-full-text/ar/egypt/law/1994/no-143"),
    ("L194-2020", "قانون البنك المركزي والجهاز المصرفي 194/2020", "Central Bank & Banking System Law 194/2020", "-", "أصغر وحدة نقدية", "Smallest currency unit",
     "الجنيه 100 قرش.", "One Egyptian pound equals 100 piastres.",
     "Payroll", "Reference", "All", D(2020, 9, 15), "In force", "Secondary source", "https://www.cbe.org.eg/en/laws-regulations"),
    ("IAS-19", "المعيار المحاسبي الدولي 19", "IAS 19 Employee Benefits", "-", "تعويضات العاملين", "Employee benefits",
     "IAS 19 تعويضات العاملين — تقييم التزام الإجازات.", "IAS 19 Employee Benefits — leave liability valuation.",
     "Analytics", "Reference", "All", D(2024, 1, 1), "In force", "Secondary source", "https://www.iasplus.com/en/standards/ias/ias19"),
    ("ILO-C087", "اتفاقية حرية التنظيم والحماية من حق التنظيم رقم 87 لسنة 1948", "Freedom of Association and Protection of the Right to Organise Convention, 1948 (No. 87)", "-", "حرية التنظيم", "Freedom of association",
     "حماية حق العمال وأصحاب العمل في تكوين منظماتهم والانضمام إليها بحرية؛ صدقت عليها مصر في 6 نوفمبر 1957.",
     "Protects the right of workers and employers to form and join organisations of their own choosing freely; ratified by Egypt on 6 November 1957.",
     "Relations", "Ratified by Egypt", "All", D(1957, 11, 6), "In force", "ILO NORMLEX ratification record reviewed", "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312232"),
    ("ILO-C098", "اتفاقية حق التنظيم والمساومة الجماعية رقم 98 لسنة 1949", "Right to Organise and Collective Bargaining Convention, 1949 (No. 98)", "-", "المساومة الجماعية", "Collective bargaining",
     "حماية حق التنظيم والمساومة الجماعية من التدخل؛ صدقت عليها مصر في 3 يوليو 1954.",
     "Protects the right to organise and collective bargaining against interference; ratified by Egypt on 3 July 1954.",
     "Relations", "Ratified by Egypt", "All", D(1954, 7, 3), "In force", "ILO NORMLEX ratification record reviewed", "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312243"),
    ("ILO-C100", "اتفاقية المساواة في الأجر رقم 100 لسنة 1951", "Equal Remuneration Convention, 1951 (No. 100)", "-", "تساوي الأجر", "Equal remuneration",
     "تساوي الأجر بين الرجل والمرأة عن العمل المتساوي القيمة؛ صدقت عليها مصر في 26 يوليو 1960.",
     "Equal pay between men and women for work of equal value; ratified by Egypt on 26 July 1960.",
     "Reward", "Ratified by Egypt", "All", D(1960, 7, 26), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312245"),
    ("ILO-C111", "اتفاقية التمييز (في مجال الاستخدام والمهنة) رقم 111 لسنة 1958", "Discrimination (Employment and Occupation) Convention, 1958 (No. 111)", "-", "عدم التمييز", "Non-discrimination",
     "القضاء على التمييز في الاستخدام والمهنة؛ صدقت عليها مصر في 10 مايو 1960.",
     "Elimination of discrimination in employment and occupation; ratified by Egypt on 10 May 1960.",
     "Compliance", "Ratified by Egypt", "All", D(1960, 5, 10), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312256"),
    ("ILO-C138", "اتفاقية الحد الأدنى لسن الاستخدام رقم 138 لسنة 1973", "Minimum Age Convention, 1973 (No. 138)", "-", "الحد الأدنى لسن العمل", "Minimum age",
     "الحد الأدنى لسن الاستخدام (15 سنة)؛ صدقت عليها مصر في 9 يونيو 1999.",
     "Minimum age for employment (15 years); ratified by Egypt on 9 June 1999.",
     "Compliance", "Ratified by Egypt", "All", D(1999, 6, 9), "In force",
     "ILO NORMLEX ratification record reviewed (minimum age 15)",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312283"),
    ("ILO-C182", "اتفاقية حظر أسوأ أشكال عمل الأطفال رقم 182 لسنة 1999", "Worst Forms of Child Labour Convention, 1999 (No. 182)", "-", "أسوأ أشكال عمل الأطفال", "Worst forms of child labour",
     "حظر أسوأ أشكال عمل الأطفال؛ صدقت عليها مصر في 6 مايو 2002.",
     "Prohibition of the worst forms of child labour; ratified by Egypt on 6 May 2002.",
     "Compliance", "Ratified by Egypt", "All", D(2002, 5, 6), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312327"),
    ("ILO-C155", "اتفاقية السلامة والصحة المهنية وبيئة العمل رقم 155 لسنة 1981", "Occupational Safety and Health Convention, 1981 (No. 155)", "-", "السلامة والصحة المهنية", "Occupational safety & health",
     "اتفاقية السلامة والصحة المهنية وبيئة العمل لسنة 1981: لم تصدق عليها مصر حتى 20 ديسمبر 2026 (لم ترد في قائمة التصديقات المصرية على NORMLEX)؛ تنظيم السلامة والصحة المهنية في مصر يخضع للكتاب الرابع من قانون العمل 14/2025 ولأحكام الاتفاقية رقم 148 المصدق عليها.", "Occupational Safety and Health Convention, 1981. NOT ratified by Egypt as of 20 December 2026 (absent from the Egyptian ratification list on NORMLEX). OSH in Egypt is governed by Book IV of Labour Law 14/2025 and by ratified Convention No. 148.",
     "HSE", "Not ratified", "All", D(1981, 6, 22), "Not ratified", "ILO NORMLEX ratification record reviewed", "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312300"),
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
     "Core", "Voluntary", "All", D(2022, 1, 1), "Current", "Secondary source", "https://www.iso.org/standard/81745.html"),    ("L151-2026", "قانون 151/2026 بتعديل قانون الضريبة على الدخل 91/2005", "Law 151/2026 amending Income Tax Law 91/2005", "28, 43, 46bis3, 46bis4, 50, 52, 56bis", "تعديلات عقارية وأوراق مالية ومنشآت دائمة", "Real-estate, securities and permanent-establishment amendments",
     "يستبدل نصوص المواد 28 و43 و46 مكررًا 3 و46 مكررًا 4 و50 و52 و56 مكررًا، ويضيف بنودًا للمواد 23 و31 و33 و56. نُشر بالجريدة الرسمية 28/7/2026 وساري من 29/7/2026. لا يمس شرائح المرتبات ولا الإعفاء الشخصي ولا جدول م8/13 في 91/2005، فلا تغيير في حساب ضريبة المرتبات؛ يُراجع قبل أي تفسير موسّع.", "Replaces articles 28, 43, 46bis3, 46bis4, 50, 52 and 56bis, and adds items to articles 23, 31, 33 and 56. Published in the Official Gazette 28 July 2026, in force 29 July 2026. It does not amend salary brackets, the personal exemption, or the Article 8/13 table, so salary tax is unchanged; review before any wider reading.",
     "Payroll", "Mandatory", "All taxpayers", D(2026, 7, 29), "In force", "Official text reviewed", "https://eta.gov.eg/sites/default/files/2026-08/law.no_.151.of_.2026.pdf"),
    ("L151R-816-2025", "اللائحة التنفيذية لقانون حماية البيانات 151/2020 — قرار وزير الاتصالات 816/2025", "PDPL Executive Regulation 151/2020 — MCIT Decree 816/2025", "-", "ضوابط تنفيذية لحماية البيانات", "PDPL implementing controls",
     "نُشرت بالوقائع المصرية 1/11/2025 وسارية من اليوم التالي. تضبط سجلات المعالجة، وطلبات أصحاب البيانات، والإخطار عن الاختراق، ومسؤول الحماية، ونقل البيانات عبر الحدود بما يكمل قانون 151/2020 ويربط شيت 35_PDPL.", "Published in Al-Waqa'i al-Misriyya 1 Nov 2025, effective the next day. Sets controls for processing records, data-subject requests, breach notification, the DPO and cross-border transfers, complementing Law 151/2020 and tying to sheet 35_PDPL.",
     "Compliance", "Mandatory", "All", D(2025, 11, 2), "In force", "Official text reviewed", "https://www.pdpc.gov.eg/assets/pdf-data/Executive%20Regulation.pdf"),
    ("DEC-248-2026", "قرار وزير العمل 248/2026 — نماذج وإحصاءات الأمراض والحوادث الجسيمة", "Labour Minister Decision 248/2026 — occupational disease and serious accident reporting", "-", "إخطار الحوادث والأمراض المهنية", "Serious-accident and occupational-disease reporting",
     "نشر بالجريدة الرسمية 12/10/2026 وسري من 13/10/2026. يحدد نماذج وإحصاءات الأمراض العادية والمزمنة والمهنية والحوادث الجسيمة والإصابات: إبلاغ الجهة الإدارية عن الحادث الجسيم خلال 24 ساعة إذا وقع داخل المنشأة أو الفرع أو موقع العمل وخلال 48 ساعة إذا وقع خارجها، وإبلاغ المرض المهني خلال 24 ساعة من تأكيد الجهة المختصة؛ والمنشآت التي يعمل بها 30 عاملاً فأكثر تقدم إحصاءات نصف سنوية في النصف الأول من يناير ويوليو؛ وحفظ السجلات ذات الصلة ثلاث سنوات على الأقل على جميع المنشآت. ومن الحوادث الجسيمة: الوفاة، والعجز الدائم المتوقع 35% فأكثر، وحروق الدرجة الثالثة فأكثر، وإصابة أكثر من شخص في الموقع والوقت نفسه، والحرائق والانفجارات والانهيارات وتسرب المواد الخطرة التي توقف العمل لوردية أو أكثر، وحوادث نقل العاملين.",
     "Published in the Official Gazette 12 Oct 2026, in force 13 Oct 2026. Sets the forms and statistics for ordinary, chronic and occupational diseases, serious accidents and injuries: a serious accident is notified to the administrative authority within 24 hours if it occurs inside the establishment, branch or workplace and within 48 hours if outside it; an occupational disease within 24 hours of confirmation by the competent authority; establishments with 30+ workers file half-yearly statistics in the first half of January and July; all covered establishments keep the relevant records for at least three years. Serious accidents include death, expected permanent disability of 35% or more, third-degree or worse burns, multiple casualties at the same site and time, fires, explosions, collapses and hazardous-material releases stopping work for a shift or more, and worker-transport accidents.",
     "HSE", "Binding", "All", D(2026, 10, 13), "In force", "Official Ministry of Labour announcement and published legal analysis reviewed (Gazette 12 Oct 2026)", "https://www.labour.gov.eg/ar/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-5-%D9%82%D8%B1%D8%A7%D8%B1%D8%A7%D8%AA-%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%84%D8%AA%D8%B9%D8%B2%D9%8A%D8%B2-%D9%85%D9%86%D8%B8%D9%88%D9%85%D8%A9-%D8%A7%D9%84%D8%B3%D9%84%D8%A7%D9%85%D8%A9-%D9%88%D8%A7%D9%84%D8%B5%D8%AD%D8%A9-%D8%A7%D9%84%D9%85%D9%87%D9%86%D9%8A%D8%A9-%D9%88%D8%AA%D8%A3%D9%85%D9%8A%D9%86-%D8%A8%D9%8A%D8%A6%D8%A9-%D8%A7%D9%84%D8%B9%D9%85%D9%84"),
    ("DEC-249-2026", "قرار وزير العمل 249/2026 — أجهزة ولجان السلامة والصحة المهنية", "Labour Minister Decision 249/2026 — OSH units and committees", "-", "أجهزة ولجان السلامة", "OSH units and committees",
     "نشر بالجريدة الرسمية 12/10/2026 وسري من 13/10/2026. يحدد المنشآت وفروعها الملزمة بإنشاء أجهزة وظيفية للسلامة والصحة المهنية وتأمين بيئة العمل ولجان للسلامة والصحة المهنية — ومنها المنشآت التي يعمل بها 50 عاملاً فأكثر — وعدد العاملين المطلوب بحسب حجم القوى العاملة ودرجة الخطورة (عالية أو متوسطة أو محدودة)، مع عدم الإضرار بالعاملين الحاليين في هذه المهنة والحفاظ على مراكزهم القانونية المكتسبة ورفع كفاءة الكوادر.",
     "Published in the Official Gazette 12 Oct 2026, in force 13 Oct 2026. Sets the establishments and branches required to create functional OSH and work-environment units and OSH committees — including establishments with 50+ workers — and the required staffing by headcount and risk class (high, medium or limited), without prejudice to existing OSH staff or their acquired legal positions, and with skills development for the profession.",
     "HSE", "Binding", "50+ workers", D(2026, 10, 13), "In force", "Official Ministry of Labour announcement and published legal analysis reviewed (Gazette 12 Oct 2026)", "https://www.labour.gov.eg/ar/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-5-%D9%82%D8%B1%D8%A7%D8%B1%D8%A7%D8%AA-%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%84%D8%AA%D8%B9%D8%B2%D9%8A%D8%B2-%D9%85%D9%86%D8%B8%D9%88%D9%85%D8%A9-%D8%A7%D9%84%D8%B3%D9%84%D8%A7%D9%85%D8%A9-%D9%88%D8%A7%D9%84%D8%B5%D8%AD%D8%A9-%D8%A7%D9%84%D9%85%D9%87%D9%86%D9%8A%D8%A9-%D9%88%D8%AA%D8%A3%D9%85%D9%8A%D9%86-%D8%A8%D9%8A%D8%A6%D8%A9-%D8%A7%D9%84%D8%B9%D9%85%D9%84"),
    ("DEC-250-2026", "قرار وزير العمل 250/2026 — قواعد ومعايير الأمان والوقاية", "Labour Minister Decision 250/2026 — workplace safety standards and prevention", "-", "معايير الأمان والوقاية", "Workplace safety standards",
     "نشر بالجريدة الرسمية 12/10/2026 وسري من 13/10/2026. يضع قواعد ومعايير الأمان وحدود السلامة وإجراءات الوقاية من المخاطر المهنية المختلفة داخل أماكن العمل، بما يشمل الضوضاء والحرارة والإشعاعات وأعمال الحفر والهدم والسقالات والأوناش.",
     "Published in the Official Gazette 12 Oct 2026, in force 13 Oct 2026. Sets safety rules, standards, safety limits and prevention measures for workplace hazards including noise, heat, radiation, excavation, demolition, scaffolding and cranes.",
     "HSE", "Binding", "All", D(2026, 10, 13), "In force", "Official Ministry of Labour announcement and published legal analysis reviewed (Gazette 12 Oct 2026)", "https://www.labour.gov.eg/ar/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-5-%D9%82%D8%B1%D8%A7%D8%B1%D8%A7%D8%AA-%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%84%D8%AA%D8%B9%D8%B2%D9%8A%D8%B2-%D9%85%D9%86%D8%B8%D9%88%D9%85%D8%A9-%D8%A7%D9%84%D8%B3%D9%84%D8%A7%D9%85%D8%A9-%D9%88%D8%A7%D9%84%D8%B5%D8%AD%D8%A9-%D8%A7%D9%84%D9%85%D9%87%D9%86%D9%8A%D8%A9-%D9%88%D8%AA%D8%A3%D9%85%D9%8A%D9%86-%D8%A8%D9%8A%D8%A6%D8%A9-%D8%A7%D9%84%D8%B9%D9%85%D9%84"),
    ("DEC-251-2026", "قرار وزير العمل 251/2026 — ترخيص خبراء ومستشاري السلامة والصحة المهنية", "Labour Minister Decision 251/2026 — licensing OSH experts and consultants", "-", "ترخيص خدمات السلامة", "Licensing OSH consultancy",
     "نشر بالجريدة الرسمية 12/10/2026 وسري من 13/10/2026. ينظم ضوابط منح التراخيص لمزاولة أعمال ومهن الاستشارات والخدمات في مجال السلامة والصحة المهنية وتأمين بيئة العمل.",
     "Published in the Official Gazette 12 Oct 2026, in force 13 Oct 2026. Regulates licensing of OSH and work-environment consultancy and expert services.",
     "HSE", "Binding", "OSH service providers", D(2026, 10, 13), "In force", "Official Ministry of Labour announcement and published legal analysis reviewed (Gazette 12 Oct 2026)", "https://www.labour.gov.eg/ar/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-5-%D9%82%D8%B1%D8%A7%D8%B1%D8%A7%D8%AA-%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%84%D8%AA%D8%B9%D8%B2%D9%8A%D8%B2-%D9%85%D9%86%D8%B8%D9%88%D9%85%D8%A9-%D8%A7%D9%84%D8%B3%D9%84%D8%A7%D9%85%D8%A9-%D9%88%D8%A7%D9%84%D8%B5%D8%AD%D8%A9-%D8%A7%D9%84%D9%85%D9%87%D9%86%D9%8A%D8%A9-%D9%88%D8%AA%D8%A3%D9%85%D9%8A%D9%86-%D8%A8%D9%8A%D8%A6%D8%A9-%D8%A7%D9%84%D8%B9%D9%85%D9%84"),
    ("DEC-252-2026", "قرار وزير العمل 252/2026 — نظم الترخيص والتدريب في السلامة والصحة المهنية", "Labour Minister Decision 252/2026 — OSH licensing and training systems", "-", "التدريب والترخيص في السلامة", "OSH training and licensing",
     "نشر بالجريدة الرسمية 12/10/2026 وسري من 13/10/2026. ينظم ضوابط منح التراخيص ونظم التدريب في مجال السلامة والصحة المهنية وتأمين بيئة العمل، بما يدعم تطوير الكوادر المتخصصة وتعزيز الالتزام باشتراطات الوقاية.",
     "Published in the Official Gazette 12 Oct 2026, in force 13 Oct 2026. Regulates licensing and training systems in occupational safety, health and work-environment protection to develop specialised staff and strengthen compliance with prevention requirements.",
     "HSE", "Binding", "All", D(2026, 10, 13), "In force", "Official Ministry of Labour announcement and published legal analysis reviewed (Gazette 12 Oct 2026)", "https://www.labour.gov.eg/ar/%D8%A7%D9%84%D8%A3%D8%AE%D8%A8%D8%A7%D8%B1/%D9%88%D8%B2%D9%8A%D8%B1-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D9%8A%D8%B5%D8%AF%D8%B1-5-%D9%82%D8%B1%D8%A7%D8%B1%D8%A7%D8%AA-%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%84%D8%AA%D8%B9%D8%B2%D9%8A%D8%B2-%D9%85%D9%86%D8%B8%D9%88%D9%85%D8%A9-%D8%A7%D9%84%D8%B3%D9%84%D8%A7%D9%85%D8%A9-%D9%88%D8%A7%D9%84%D8%B5%D8%AD%D8%A9-%D8%A7%D9%84%D9%85%D9%87%D9%86%D9%8A%D8%A9-%D9%88%D8%AA%D8%A3%D9%85%D9%8A%D9%86-%D8%A8%D9%8A%D8%A6%D8%A9-%D8%A7%D9%84%D8%B9%D9%85%D9%84"),
    ("ILO-C029", "اتفاقية منظمة العمل الدولية 29 (1930)", "Forced Labour Convention, 1930 (No. 29)", "-", "العمل الجبري", "Forced labour",
     "اتفاقية بشأن العمل الجبري أو القسري؛ صدقت عليها مصر في 29 نوفمبر 1955.", "Convention concerning forced or compulsory labour; ratified by Egypt on 29 Nov 1955.",
     "Compliance", "Ratified by Egypt", "All", D(1955, 11, 29), "Ratified by Egypt", "Official ILO record",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C029"),
    ("ILO-C105", "اتفاقية منظمة العمل الدولية 105 (1957)", "Abolition of Forced Labour Convention, 1957 (No. 105)", "-", "إلغاء العمل الجبري", "Abolition of forced labour",
     "اتفاقية بشأن إلغاء العمل الجبري؛ صدقت عليها مصر في 23 أكتوبر 1958.", "Convention concerning the abolition of forced labour; ratified by Egypt on 23 Oct 1958.",
     "Compliance", "Ratified by Egypt", "All", D(1958, 10, 23), "Ratified by Egypt", "Official ILO record",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_ILO_CODE:C105"),
    ("ARAB-001", "الاتفاقية العربية رقم (1) لسنة 1966", "Arab Labour Convention No. (1) (1966)", "-", "بشأن مستويات العمل", "Arab Labour Convention No. (1) (1966)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1979 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1979 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1979, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_1.pdf"),
    ("ARAB-002", "الاتفاقية العربية رقم (2) لسنة 1967", "Arab Labour Convention No. (2) (1967)", "-", "بشأن تنقل الأيدي العاملة", "Arab Labour Convention No. (2) (1967)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1969 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1969 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1969, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_2.pdf"),
    ("ARAB-003", "الاتفاقية العربية رقم (3) لسنة 1971", "Arab Labour Convention No. (3) (1971)", "-", "بشأن المستوى الأدنى للتأمينات الإجتماعية", "Arab Labour Convention No. (3) (1971)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1977 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1977 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1977, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_3.pdf"),
    ("ARAB-004", "الاتفاقية العربية رقم (4) لسنة 1975", "Arab Labour Convention No. (4) (1975)", "-", "بشأن تنقل الأيدي العاملة “معدله”", "Arab Labour Convention No. (4) (1975)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1976 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1976 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1976, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_4.pdf"),
    ("ARAB-005", "الاتفاقية العربية رقم (5) لسنة 1976", "Arab Labour Convention No. (5) (1976)", "-", "بشأن المرأة العاملة", "Arab Labour Convention No. (5) (1976)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ ولا يسجل جدول المنظمة تصديقاً من مصر.", "Listed on the official ALO convention list; no ratification by Egypt is recorded in the ALO table.",
     "Compliance", "Not recorded", "All", D(1, 1, 1), "Not ratified", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_5.pdf"),
    ("ARAB-006", "الاتفاقية العربية رقم (6) لسنة 1976", "Arab Labour Convention No. (6) (1976)", "-", "بشأن مستويات العمل ” معدلة “", "Arab Labour Convention No. (6) (1976)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1977 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1977 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1977, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_6.pdf"),
    ("ARAB-007", "الاتفاقية العربية رقم (7) لسنة 1977", "Arab Labour Convention No. (7) (1977)", "-", "بشأن السلامة والصحة المهنية", "Arab Labour Convention No. (7) (1977)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ ولا يسجل جدول المنظمة تصديقاً من مصر.", "Listed on the official ALO convention list; no ratification by Egypt is recorded in the ALO table.",
     "Compliance", "Not recorded", "All", D(1, 1, 1), "Not ratified", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_7.pdf"),
    ("ARAB-008", "الاتفاقية العربية رقم (8) لسنة 1977", "Arab Labour Convention No. (8) (1977)", "-", "بشأن الحريات والحقوق النقابية", "Arab Labour Convention No. (8) (1977)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ ولا يسجل جدول المنظمة تصديقاً من مصر.", "Listed on the official ALO convention list; no ratification by Egypt is recorded in the ALO table.",
     "Compliance", "Not recorded", "All", D(1, 1, 1), "Not ratified", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_8.pdf"),
    ("ARAB-009", "الاتفاقية العربية رقم (9) لسنة 1977", "Arab Labour Convention No. (9) (1977)", "-", "بشأن التوجيه والتدريب المهنى", "Arab Labour Convention No. (9) (1977)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1990 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1990 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1990, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_9.pdf"),
    ("ARAB-010", "الاتفاقية العربية رقم (10) لسنة 1979", "Arab Labour Convention No. (10) (1979)", "-", "بشأن الأجازة الدراسية مدفوعة الأجر", "Arab Labour Convention No. (10) (1979)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1991 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1991 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1991, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_10.pdf"),
    ("ARAB-011", "الاتفاقية العربية رقم (11) لسنة 1979", "Arab Labour Convention No. (11) (1979)", "-", "بشأن المفاوضة الجماعية", "Arab Labour Convention No. (11) (1979)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ ولا يسجل جدول المنظمة تصديقاً من مصر.", "Listed on the official ALO convention list; no ratification by Egypt is recorded in the ALO table.",
     "Compliance", "Not recorded", "All", D(1, 1, 1), "Not ratified", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_11.pdf"),
    ("ARAB-012", "الاتفاقية العربية رقم (12) لسنة 1980", "Arab Labour Convention No. (12) (1980)", "-", "بشأن العمال الزراعيين", "Arab Labour Convention No. (12) (1980)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1991 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1991 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1991, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_12.pdf"),
    ("ARAB-013", "الاتفاقية العربية رقم (13) لسنة 1981", "Arab Labour Convention No. (13) (1981)", "-", "بشأن بيئة العمل", "Arab Labour Convention No. (13) (1981)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1991 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1991 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1991, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_13.pdf"),
    ("ARAB-014", "الاتفاقية العربية رقم (14) لسنة 1981", "Arab Labour Convention No. (14) (1981)", "-", "بشأن حق العامل العربى فى التأمينات الإجتماعية عند تنقله للعمل فى أحد الأقطار", "Arab Labour Convention No. (14) (1981)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1996 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1996 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1996, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_14.pdf"),
    ("ARAB-015", "الاتفاقية العربية رقم (15) لسنة 1983", "Arab Labour Convention No. (15) (1983)", "-", "بشأن تحديد وحماية الأجور", "Arab Labour Convention No. (15) (1983)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ ولا يسجل جدول المنظمة تصديقاً من مصر.", "Listed on the official ALO convention list; no ratification by Egypt is recorded in the ALO table.",
     "Compliance", "Not recorded", "All", D(1, 1, 1), "Not ratified", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_15.pdf"),
    ("ARAB-016", "الاتفاقية العربية رقم (16) لسنة 1983", "Arab Labour Convention No. (16) (1983)", "-", "بشأن الخدمات الإجتماعية العمالية", "Arab Labour Convention No. (16) (1983)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1991 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1991 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1991, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_16.pdf"),
    ("ARAB-017", "الاتفاقية العربية رقم (17) لسنة 1993", "Arab Labour Convention No. (17) (1993)", "-", "بشأن تأهيل وتشغيل المعوقين", "Arab Labour Convention No. (17) (1993)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 1994 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 1994 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified by Egypt", "All", D(1994, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_17.pdf"),
    ("ARAB-018", "الاتفاقية العربية رقم (18) لسنة 1996", "Arab Labour Convention No. (18) (1996)", "-", "بشأن عمل الأحداث", "Arab Labour Convention No. (18) (1996)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ ولا يسجل جدول المنظمة تصديقاً من مصر.", "Listed on the official ALO convention list; no ratification by Egypt is recorded in the ALO table.",
     "Compliance", "Not recorded", "All", D(1, 1, 1), "Not ratified", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_18.pdf"),
    ("ARAB-019", "الاتفاقية العربية رقم (19) لسنة 1998", "Arab Labour Convention No. (19) (1998)", "-", "بشأن تفتيش العمل", "Arab Labour Convention No. (19) (1998)",
     "مدرجة في قائمة اتفاقيات منظمة العمل العربية؛ وتسجل المنظمة تصديق مصر سنة 2001 (السنة فقط؛ لم تنشر المنظمة اليوم والشهر، لذا يُحتفظ بتاريخ سنوي كمبدأ سريان محايد).", "Listed on the official ALO convention list; Egypt ratification recorded by ALO as 2001 (year only; exact day/month not published by ALO, so the year-only date is retained as a neutral effective date).",
     "Compliance", "Ratified", "All", D(2001, 1, 1), "Ratified by Egypt", "Official ALO convention list and ratification table (year only)",
     "https://alolabor.org/wp-content/uploads/2010/10/Ar_Convention_19.pdf"),

    ("L12-2003", "قانون العمل 12/2003", "Labour Law 12/2003", "-",
     "قانون العمل (السابق)", "Labour Law (previous)",
     "قانون العمل 12/2003؛ أُلغي بالقانون 14/2025 (المادة 12 من مواد الإصدار).",
     "Labour Law 12/2003; repealed by Law 14/2025 (Article 12 of the issuing articles).",
     "Compliance", "Historical", "All", D(2003, 4, 7), "Repealed",
     "Official Ministry of Labour portal and Law 14/2025 Article 12 of issuing articles reviewed",
     "https://www.labour.gov.eg/media/225nyfw5/%D9%82%D8%A7%D9%86%D9%88%D9%86-%D8%A7%D9%84%D8%B9%D9%85%D9%84-12-%D9%84%D8%B3%D9%86%D9%87-2003.pdf"),
    ("L180-2008", "تعديل قانون العمل بالقانون رقم 180 لسنة 2008", "Amendment to Labour Law by Law 180/2008", "-",
     "تعديل قانون العمل", "Amendment to Labour Law",
     "تعديل قانون العمل 12/2003 بالقانون 180/2008؛ أُلغي تبعاً لإلغاء القانون الأصل.",
     "Amendment to Labour Law 12/2003 by Law 180/2008; repealed with the parent law.",
     "Compliance", "Historical", "All", D(2008, 1, 1), "Repealed",
     "Official Ministry of Labour portal and Law 14/2025 Article 12 of issuing articles reviewed",
     "https://www.labour.gov.eg/media/1d3psheo/%D8%AA%D8%B9%D8%AF%D9%8A%D9%84-%D9%82%D8%A7%D9%86%D9%88%D9%86-%D8%A7%D9%84%D8%B9%D9%85%D9%84-%D8%A8%D8%A7%D9%84%D9%82%D8%A7%D9%86%D9%88%D9%86-%D8%B1%D9%82%D9%85-180-%D9%84%D8%B3%D9%86%D9%87-2008.pdf"),
    ("L142-2019", "القانون رقم 142 لسنة 2019 بتعديل قانون المنظمات النقابية 213/2017", "Law 142/2019 amending Trade Union Law 213/2017", "1, 2",
     "تعديل قانون المنظمات النقابية", "Amendment to Trade Union Law",
     "تعديل مواد من قانون المنظمات النقابية 213/2017 وإلغاء مواد أخرى؛ نشر بالجريدة الرسمية في 5 أغسطس 2019 وساري من اليوم التالي.",
     "Amends articles of Trade Union Law 213/2017 and repeals other articles; published in the Official Gazette on 5 August 2019 and effective the next day.",
     "Relations", "Mandatory", "All", D(2019, 8, 6), "In force",
     "Official Gazette text / NATLEX record reviewed",
     "https://natlex.ilo.org/dyn/natlex2/natlex2/files/download/108770/EGY108770%20Eng.pdf"),
    ("L125-2010", "قانون رقم 125 لسنة 2010 بشأن مرتبة إمتياز حقوق العمال", "Law 125/2010 on rank of privilege of workers' rights", "-",
     "مرتبة امتياز حقوق العمال", "Rank of privilege of workers' rights",
     "قانون 125/2010؛ أُلغي بالقانون 14/2025 (المادة 12 من مواد الإصدار).",
     "Law 125/2010; repealed by Law 14/2025 (Article 12 of the issuing articles).",
     "Compliance", "Historical", "All", D(2010, 1, 1), "Repealed",
     "Official Ministry of Labour portal and Law 14/2025 Article 12 of issuing articles reviewed",
     "https://www.labour.gov.eg/media/qa3hfdb0/%D8%A7%D9%84%D9%82%D8%A7%D9%86%D9%88%D9%86.pdf"),
    ("L125R-2010", "اللائحة التنفيذية لقانون 125 لسنة 2010 بشأن امتياز حقوق العمال", "Executive regulation of Law 125/2010 on rank of privilege of workers' rights", "-",
     "اللائحة التنفيذية لقانون 125/2010", "Executive regulation of Law 125/2010",
     "اللائحة التنفيذية لقانون 125/2010؛ أُلغي القانون الأصل بالقانون 14/2025.",
     "Executive regulation of Law 125/2010; the parent law was repealed by Law 14/2025.",
     "Compliance", "Historical", "All", D(2010, 1, 1), "Repealed",
     "Official Ministry of Labour portal and Law 14/2025 Article 12 of issuing articles reviewed",
     "https://www.labour.gov.eg/media/t0vfr5u3/%D8%A7%D9%84%D9%84%D8%A7%D8%A6%D8%AD%D8%A9-%D8%A7%D9%84%D8%AA%D9%86%D9%81%D9%8A%D8%B0%D9%8A%D8%A9-%D9%84%D9%84%D9%82%D8%A7%D9%86%D9%88%D9%86.pdf"),    # --- executive decrees under Labour Law 14/2025 found in the 2026 register ---
    ("DEC-267-2025", "قرار وزير العمل رقم 267 لسنة 2025 بشأن التلمذة الصناعية", "Ministerial Decision 267/2025 — apprenticeship", "28",
     "التلمذة الصناعية", "Apprenticeship",
     "تنظيم التلمذة الصناعية: سن لا يقل عن 14 سنة، عقد محدد المدة، وأجر متدرج.",
     "Regulates apprenticeship: minimum age 14, fixed-term agreement and rising pay.",
     "Talent", "Mandatory", "Employers", D(2025, 12, 31), "In force",
     "Gazette text reviewed (published 30 December 2025)",
     "https://lawhub.info/eg/wp-content/uploads/2026/01/lawhub.info-eg-dec-267-2025.pdf"),
    ("DEC-270-2025", "قرار وزير العمل رقم 270 لسنة 2025 بشأن بيان القوى العاملة", "Ministerial Decision 270/2025 — workforce statement", "36",
     "بيان القوى العاملة", "Workforce statement",
     "تقديم بيان القوى العاملة خلال 30 يوماً من بدء العمل وتحديثه كل يناير.",
     "File the workforce statement within 30 days of starting work and update it each January.",
     "Compliance", "Mandatory", "Employers", D(2025, 12, 31), "In force",
     "Gazette text reviewed (published 30 December 2025)",
     "https://lawhub.info/eg/wp-content/uploads/2026/01/lawhub.info-eg-dec-270-2025.pdf"),
    ("DEC-271-2025", "قرار وزير العمل رقم 271 لسنة 2025 بشأن سجل العاملين ذوي الإعاقة", "Ministerial Decision 271/2025 — register of employees with disabilities", "37",
     "سجل ذوي الإعاقة", "Register of employees with disabilities",
     "سجل بالعاملين من ذوي الإعاقة أو القصر، وبيانات في يناير ويوليو من كل عام.",
     "Register of employees with disabilities or short stature; data each January and July.",
     "Compliance", "Mandatory", "Employers", D(2025, 12, 26), "In force",
     "Gazette text reviewed (published 25 December 2025)",
     "https://lawhub.info/eg/wp-content/uploads/2025/12/lawhub.info-eg-dec-271-2025.pdf"),
    ("DEC-288-2025", "قرار وزير العمل رقم 288 لسنة 2025 بشأن الأعمال التي يجوز تشغيلها بلا انقطاع", "Ministerial Decision 288/2025 — work that may run without a standard break", "118",
     "العمل بلا انقطاع", "Work without a standard break",
     "أعمال يجوز تشغيلها دون فاصل الراحة الاعتيادي مثل النظافة والحراسة والمستشفيات وبعض عمل المنصات الرقمية، مع راحة تعويضية.",
     "Work that may run without the standard break, including cleaning, guarding, hospitals and some digital-platform work, with compensatory rest.",
     "Payroll", "Mandatory", "Employers", D(2025, 12, 31), "In force",
     "Gazette text reviewed (published 30 December 2025)",
     "https://lawhub.info/eg/wp-content/uploads/2026/01/lawhub.info-eg-dec-288-2025.pdf"),
    ("DEC-48-2026", "قرار وزير العمل رقم 48 لسنة 2026 بشأن دار الحضانة", "Ministerial Decision 48/2026 — workplace nursery", "60",
     "حضانة أطفال العاملات", "Nursery for children of women workers",
     "منشأة يوجد بها 100 عاملة فأكثر في مكان واحد تنشئ دار حضانة أو تتعاقد معها أو تتحمل تكلفة حضانة مرخصة، ولمنشآت أصغر في نطاق 500 متر أن تنضم.",
     "An employer with 100 or more women workers in one place sets up a nursery, contracts with one, or pays the cost of a licensed nursery; smaller employers within 500 metres may join.",
     "Relations", "Mandatory", "100+ female workers", D(2026, 3, 19), "In force",
     "Published 18 March 2026; summary of the text reviewed",
     "https://adsero.me/employment-law-in-egypt-updates-on-employers-nursery-obligation-classification-of-hazardous-work-and-remote-areas-and-child-employment-and-training/"),
    ("DEC-74-2026", "قرار وزير العمل رقم 74 لسنة 2026 بشأن مراصد سوق العمل", "Ministerial Decision 74/2026 — labour market observatories", "-",
     "مراصد سوق العمل", "Labour market observatories",
     "قرار وزير العمل 74/2026 بشأن مراصد سوق العمل؛ نُشر في 17 مايو 2026.",
     "Ministerial Decision 74/2026 on labour market observatories; published 17 May 2026.",
     "Analytics", "Reference", "All", D(2026, 5, 18), "In force",
     "Catalogue record reviewed (title only; article not stated)",
     "https://dspace.id.com.eg/handle/123456789/7852"),
    # --- Prime Minister decrees 2026 for bodies named in Labour Law 14/2025 ---
    ("PM-2402-2026", "قرار رئيس مجلس الوزراء رقم 2402 لسنة 2026 بشأن المجلس الأعلى للتشاور الاجتماعي", "Prime Minister Decree 2402/2026 — Supreme Council for Social Consultation", "190",
     "المجلس الأعلى للتشاور الاجتماعي", "Supreme Council for Social Consultation",
     "تشكيل المجلس الأعلى للتشاور الاجتماعي المنصوص عليه في المادة 190 من قانون العمل 14/2025.",
     "Forms the Supreme Council for Social Consultation under Article 190 of Labour Law 14/2025.",
     "Relations", "Reference", "All", D(2026, 8, 6), "In force",
     "Catalogue record reviewed (published 5 August 2026)",
     "https://dspace.id.com.eg/handle/123456789/9040"),
    ("PM-2403-2026", "قرار رئيس مجلس الوزراء رقم 2403 لسنة 2026 بشأن صندوق الطوارئ للعمالة غير المنتظمة", "Prime Minister Decree 2403/2026 — emergency fund for irregular workers", "78",
     "صندوق الطوارئ للعمالة غير المنتظمة", "Emergency fund for irregular workers",
     "تنظيم صندوق الطوارئ المنصوص عليه في المادة 78 من قانون العمل 14/2025.",
     "Organises the emergency fund under Article 78 of Labour Law 14/2025.",
     "Relations", "Reference", "All", D(2026, 8, 6), "In force",
     "Catalogue record reviewed (published 5 August 2026)",
     "https://dspace.id.com.eg/handle/123456789/9040"),
    ("PM-3165-2026", "قرار رئيس مجلس الوزراء رقم 3165 لسنة 2026 بشأن المجلس القومي للأجور", "Prime Minister Decree 3165/2026 — National Council for Wages", "102",
     "المجلس القومي للأجور", "National Council for Wages",
     "تشكيل المجلس القومي للأجور المنصوص عليه في المادة 102 من قانون العمل 14/2025.",
     "Forms the National Council for Wages under Article 102 of Labour Law 14/2025.",
     "Payroll", "Reference", "All", D(2026, 10, 13), "In force",
     "Catalogue record reviewed (published 12 October 2026)",
     "https://dspace.id.com.eg/handle/123456789/8952"),
    ("PM-3356-2026", "قرار رئيس مجلس الوزراء رقم 3356 لسنة 2026 بشأن صندوق تمويل التدريب والتأهيل", "Prime Minister Decree 3356/2026 — Training and Qualification Fund", "20",
     "صندوق تمويل التدريب والتأهيل", "Training and Qualification Fund",
     "تنظيم صندوق تمويل التدريب والتأهيل المنصوص عليه في المادة 20 من قانون العمل 14/2025.",
     "Organises the Training and Qualification Fund under Article 20 of Labour Law 14/2025.",
     "Talent", "Reference", "All", D(2026, 11, 2), "In force",
     "Catalogue record reviewed (published 1 November 2026)",
     "https://dspace.id.com.eg/handle/123456789/8968"),
    ("PM-3561-2026", "قرار رئيس مجلس الوزراء رقم 3561 لسنة 2026 بشأن المجلس الأعلى لتنمية مهارات الموارد البشرية", "Prime Minister Decree 3561/2026 — Supreme Council for Human Resources Skills Development", "18",
     "المجلس الأعلى لتنمية مهارات الموارد البشرية", "Supreme Council for Human Resources Skills Development",
     "تشكيل المجلس الأعلى لتنمية مهارات الموارد البشرية المنصوص عليه في المادة 18 من قانون العمل 14/2025.",
     "Forms the Supreme Council for Human Resources Skills Development under Article 18 of Labour Law 14/2025.",
     "Talent", "Reference", "All", D(2026, 11, 16), "In force",
     "Catalogue record reviewed (published 15 November 2026)",
     "https://dspace.id.com.eg/handle/123456789/8999"),
    # --- ILO conventions ratified by Egypt and relevant to HR (NORMLEX, in force) ---
    ("ILO-C001", "اتفاقية ساعات العمل (الصناعة) رقم 1 لسنة 1919", "Hours of Work (Industry) Convention, 1919 (No. 1)", "-",
     "ساعات العمل", "Hours of work",
     "ثماني ساعات عمل في اليوم و48 ساعة في الأسبوع؛ صدقت عليها مصر في 10 مايو 1960.",
     "Eight hours of work a day and 48 hours a week; ratified by Egypt on 10 May 1960.",
     "Payroll", "Ratified by Egypt", "All", D(1960, 5, 10), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312146"),
    ("ILO-C014", "اتفاقية الراحة الأسبوعية (الصناعة) رقم 14 لسنة 1921", "Weekly Rest (Industry) Convention, 1921 (No. 14)", "-",
     "الراحة الأسبوعية", "Weekly rest",
     "راحة أسبوعية متصلة لا تقل عن 24 ساعة؛ صدقت عليها مصر في 10 مايو 1960.",
     "A weekly rest of at least 24 consecutive hours; ratified by Egypt on 10 May 1960.",
     "Payroll", "Ratified by Egypt", "All", D(1960, 5, 10), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312159"),
    ("ILO-C026", "اتفاقية آليات تحديد الحد الأدنى للأجور رقم 26 لسنة 1928", "Minimum Wage-Fixing Machinery Convention, 1928 (No. 26)", "-",
     "تحديد الحد الأدنى للأجور", "Minimum wage fixing",
     "إنشاء آليات لتحديد الحد الأدنى للأجور؛ صدقت عليها مصر في 10 مايو 1960.",
     "Requires machinery to fix minimum wages; ratified by Egypt on 10 May 1960.",
     "Payroll", "Ratified by Egypt", "All", D(1960, 5, 10), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312171"),
    ("ILO-C095", "اتفاقية حماية الأجور رقم 95 لسنة 1949", "Protection of Wages Convention, 1949 (No. 95)", "-",
     "حماية الأجور", "Protection of wages",
     "حماية الأجر: الدفع نقداً في موعده، وحدود الخصم، وعدم الاستقطاع بلا ضوابط؛ صدقت عليها مصر في 26 يوليو 1960.",
     "Protects wages: payment in money when due, limits on deductions and safeguards on withholding; ratified by Egypt on 26 July 1960.",
     "Payroll", "Ratified by Egypt", "All", D(1960, 7, 26), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312240"),
    ("ILO-C118", "اتفاقية المساواة في المعاملة في الضمان الاجتماعي رقم 118 لسنة 1962", "Equality of Treatment (Social Security) Convention, 1962 (No. 118)", "-",
     "المساواة في الضمان الاجتماعي", "Equality in social security",
     "معاملة متساوية في فروع الضمان الاجتماعي لغير الوطنيين وللأسر؛ صدقت عليها مصر في 12 يناير 1993.",
     "Equal treatment in social security branches; ratified by Egypt on 12 January 1993.",
     "Payroll", "Ratified by Egypt", "All", D(1993, 1, 12), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312263"),
    ("ILO-C131", "اتفاقية تحديد الحد الأدنى للأجور رقم 131 لسنة 1970", "Minimum Wage Fixing Convention, 1970 (No. 131)", "-",
     "تحديد الحد الأدنى للأجور", "Minimum wage fixing",
     "تحديد حد أدنى للأجور يغطي جميع العمال المستخدمين ويُراجع دورياً؛ صدقت عليها مصر في 12 مايو 1976.",
     "A minimum wage covering all employed workers and reviewed periodically; ratified by Egypt on 12 May 1976.",
     "Payroll", "Ratified by Egypt", "All", D(1976, 5, 12), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312276"),
    ("ILO-C142", "اتفاقية تنمية الموارد البشرية رقم 142 لسنة 1975", "Human Resources Development Convention, 1975 (No. 142)", "-",
     "تنمية الموارد البشرية", "Human resources development",
     "سياسات التوجيه والتدريب المهني لتنمية المهارات؛ صدقت عليها مصر في 25 مارس 1982.",
     "Policies of vocational guidance and training to develop skills; ratified by Egypt on 25 March 1982.",
     "Talent", "Ratified by Egypt", "All", D(1982, 3, 25), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312287"),
    ("ILO-C159", "اتفاقية التأهيل المهني وتشغيل المعاقين رقم 159 لسنة 1983", "Vocational Rehabilitation and Employment (Disabled Persons) Convention, 1983 (No. 159)", "-",
     "تشغيل المعاقين", "Employment of disabled persons",
     "تأهيل وتشغيل ذوي الإعاقة على أساس المساواة وتكافؤ الفرص؛ صدقت عليها مصر في 3 أغسطس 1988.",
     "Vocational rehabilitation and employment of disabled persons on the basis of equality of opportunity; ratified by Egypt on 3 August 1988.",
     "Compliance", "Ratified by Egypt", "All", D(1988, 8, 3), "In force",
     "ILO NORMLEX ratification record reviewed",
     "https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:12100:0::NO::P12100_INSTRUMENT_ID:312304"),

]

# Article-level rows added by the live 2026-12-20 legal review live in a separate
# module so this file stays readable. The combined list is the single library
# every consumer reads as spec2.LEGAL.
from legal_extra import LEGAL_EXTRA  # noqa: E402
from legal_extra2 import LEGAL_EXTRA_2  # noqa: E402
from legal_extra3 import LEGAL_EXTRA_3  # noqa: E402
from legal_extra4 import LEGAL_EXTRA_4  # noqa: E402
from legal_extra5 import LEGAL_EXTRA_5  # noqa: E402
from legal_extra6 import LEGAL_EXTRA_6  # noqa: E402
from legal_extra7 import LEGAL_EXTRA_7  # noqa: E402
LEGAL = _LEGAL_BASE = _LEGAL_BASE + LEGAL_EXTRA + LEGAL_EXTRA_2 + LEGAL_EXTRA_3 + LEGAL_EXTRA_4 + LEGAL_EXTRA_5 + LEGAL_EXTRA_6 + LEGAL_EXTRA_7
# Normalise the older ILO rows: their status column read "Ratified by Egypt"; the
# register status is "In force" now that the full NORMLEX list is loaded.
for _i, _r in enumerate(LEGAL):
    if _r[0].startswith("ILO-") and _r[12] == "Ratified by Egypt":
        LEGAL[_i] = _r[:12] + ("In force",) + _r[13:]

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
    ("ISO/IEC 45001 (2018 + 2024 amend.)", "OH&S management", "Hazard identification, incident reporting, participation — 2018 edition with 2024 climate amendment; revision underway", "HSE", "24_RELATIONS"),
    ("ISO 10015", "Training quality", "Competence gap analysis and evaluation", "Talent", "23_TRAINING"),
    ("ISO 10667", "Assessment", "Fair and valid assessment of people at work", "Talent", "22_PERFORMANCE"),
    ("ISO 37301", "Compliance", "Compliance obligations register and controls", "Compliance", "17_COMPLIANCE"),
    ("ISO 31000", "Risk", "Risk identification, analysis and treatment", "Compliance", "17_COMPLIANCE"),
    ("ISO/IEC 27001 (2022 + 2024 amend.)", "Information security", "Access control and protection of personal data — 2022 edition with 2024 amendment", "Compliance", "35_PDPL"),
    ("ISO 8000", "Data quality", "Master data completeness, accuracy, consistency", "Core", "28_QA_AUDIT"),
    ("ISO 8601", "Dates", "Date and duration representation", "Core", "All sheets"),
    ("ISO 3166-1/2", "Country codes", "Country and subdivision codes", "Core", "06_REF"),
    ("ISO 4217", "Currency codes", "Currency representation", "Payroll", "06_REF"),
    ("ISO/IEC 5218", "Gender codes", "Human sex representation", "Core", "06_REF"),
    ("ISCO-08", "Occupations", "International standard classification of occupations", "Core", "06_REF"),
    ("ILO C87 / C98", "Freedom of association", "Union and collective bargaining rights", "Compliance", "17_COMPLIANCE"),
    ("ILO C100 / C111", "Equality", "Equal pay and non-discrimination", "Reward", "20_ISO30414"),
    ("ILO C155", "OSH", "Occupational safety and health", "HSE", "24_RELATIONS"),
    ("EOS ES 9074/2025", "Workforce planning (Egyptian standard)", "Egyptian Organization for Standardization workforce-planning standard, adopted 26 May 2025 — voluntary (not obligatory); no mandatory EOS payroll/Excel standard exists. Maps to MOD_WFP / 08_ORG.", "Planning", "08_ORG"),
    ("CAPMAS labour force statistics", "Egyptian labour-market statistics", "CAPMAS Labour Force Survey (annual: unemployment 6.3% in 2025) and establishment wages/hours bulletin — statistical reference, not a payroll rule.", "Analytics", "20_ISO30414"),
    ("SHRM BASK 2026", "HR body of applied skills & knowledge (renamed from BoCK)", "8 behavioural competencies + HR Expertise: 14 functional areas in People/Organisation/Workplace — live-verified 14 Dec 2026 vs shrm.org/cicd; BoCK is the former name (superseded).", "Core", "02_LABELS"),
    ("CIPD Profession Map", "HR profession", "People practice, analytics, culture", "Core", "19_STANDARDS"),
    ("Mercer / Hay", "Job evaluation", "Points-factor job sizing and grade structure", "Reward", "08_ORG"),
    ("Kirkpatrick L1–L4 / Phillips ROI", "Training evaluation", "Reaction, learning, behaviour, results, ROI", "Talent", "23_TRAINING"),
    ("9-Box grid", "Talent review", "Performance x potential calibration", "Talent", "22_PERFORMANCE"),
    ("COSO / Three lines", "Internal control", "Control ownership and assurance", "Compliance", "28_QA_AUDIT"),
    ("ISO 30201:2026", "HR management systems", "Human resources management systems — Requirements (official ISO title; detailed scope not verified in this session)", "Core", "19_STANDARDS"),
    ("ISO 30401:2018", "Knowledge management", "Knowledge management systems — Requirements (official ISO title; detailed scope not verified in this session)", "Core", "19_STANDARDS"),
    ("ISO/CD 30404", "HR metrics", "Committee draft; not yet published (official ISO page; detailed scope not verified in this session)", "Analytics", "20_ISO30414"),
    ("ISO/TR 30406:2017", "Sustainable employability", "Human resource management — Sustainable employability management for organizations (official ISO title; detailed scope not verified in this session)", "Talent", "23_TRAINING"),
    ("ISO/TS 30407:2017", "Cost per hire", "Human resource management — Cost-Per-Hire (official ISO title; detailed scope not verified in this session)", "Talent", "21_RECRUITMENT"),
    ("ISO 30415:2021", "Diversity and inclusion", "Human resource management — Diversity and inclusion (official ISO title; detailed scope not verified in this session)", "Compliance", "17_COMPLIANCE"),
    ("ISO 30434:2023", "Workforce allocation", "Human resource management — Workforce allocation (official ISO title; detailed scope not verified in this session)", "Planning", "08_ORG"),
    ("ISO 30435:2023", "Workforce data quality", "Human resource management — Workforce data quality (official ISO title; detailed scope not verified in this session)", "Core", "28_QA_AUDIT"),
    ("ISO 45010:2026", "OSH", "Occupational health and safety management — Menstruation and menopause in the workplace — Guidance (official ISO title; detailed scope not verified in this session)", "HSE", "24_RELATIONS"),
    ("ISO 23326:2022", "Employee engagement", "Human resource management — Employee engagement — Guidelines (official ISO title; detailed scope not verified in this session)", "Talent", "22_PERFORMANCE"),
    ("ISO 25325:2026", "Citizen science divers", "Requirements for the training of citizen science divers (official ISO title; detailed scope not verified in this session)", "Training", "23_TRAINING"),
    ("ECMA-376 / ISO/IEC 29500", "Office Open XML", "Office Open XML file formats (official Ecma/ISO title; detailed SpreadsheetML rules not verified in this session)", "Core", "build.py"),
    ("ISO 30408:2016", "Human governance", "Human resource management — Guidelines on human governance (published; under revision)", "Core", "08_ORG"),
    ("ISO/TS 24178:2021", "Organizational culture metrics", "Human resource management — Organizational culture metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 24179:2020", "OSH metrics", "Human resource management — Occupational health and safety metrics", "HSE", "20_ISO30414"),
    ("ISO/TS 30410:2018", "Impact of hire metric", "Human resource management — Impact of hire metric", "Talent", "21_RECRUITMENT"),
    ("ISO/TS 30411:2018", "Quality of hire metric", "Human resource management — Quality of hire metric", "Talent", "21_RECRUITMENT"),
    ("ISO/TS 30421:2021", "Turnover and retention metrics", "Human resource management — Turnover and retention metrics", "Analytics", "20_ISO30414"),
    ("ISO/TS 30423:2021", "Compliance and ethics metrics", "Human resource management — Compliance and ethics metrics cluster", "Compliance", "17_COMPLIANCE"),
    ("ISO/TS 30425:2021", "Workforce availability metrics", "Human resource management — Workforce availability metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 30427:2021", "Costs metrics", "Human resource management — Costs metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 30428:2021", "Skills and capabilities metrics", "Human resource management — Skills and capabilities metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 30430:2021", "Recruitment metrics", "Human resource management — Recruitment metrics cluster", "Talent", "21_RECRUITMENT"),
    ("ISO/TS 30431:2021", "Leadership metrics", "Human resource management — Leadership metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 30432:2021", "Workforce productivity metrics", "Human resource management — Workforce productivity metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 30433:2021", "Succession planning metrics", "Human resource management — Succession planning metrics cluster", "Analytics", "20_ISO30414"),
    ("ISO/TS 30437:2023", "Learning and development metrics", "Human resource management — Learning and development metrics", "Talent", "23_TRAINING"),
    ("ISO/TS 30438:2024", "Employee engagement metrics", "Human resource management — Employee engagement metrics", "Analytics", "20_ISO30414"),
    ("ISO 30439:2026", "Safe handling of data", "Human resource management — Safe handling of data", "Compliance", "35_PDPL"),
    ("EOS 9073/2025", "Recruitment (Egyptian standard)", "Human resource management — Guidelines on recruitment; Egyptian standard adopted 26 May 2025, voluntary, based on ISO 30405:2023", "Talent", "21_RECRUITMENT"),
    ("EOS 8678/2023", "HR vocabulary (Egyptian standard)", "Human resource management — Vocabulary; Egyptian standard adopted 4 Sep 2023, voluntary, based on ISO 30400:2022", "Core", "02_LABELS"),
    ("EOS 9077/2025", "Competence management (Egyptian standard)", "Quality management — Guidelines for competence management and people development; Egyptian standard adopted 26 May 2025, voluntary, based on ISO 10015:2019", "Talent", "23_TRAINING"),
    ("EOS 9301/2026", "Knowledge management (Egyptian standard)", "Knowledge management systems — Requirements; Egyptian standard adopted 5 Aug 2026, voluntary, based on ISO 30401:2018 + Amd 2:2024", "Core", "19_STANDARDS"),
]


HR_FUNCTIONS = [
    ("تخطيط القوى العاملة والملاك الوظيفي", "Workforce planning and establishment control", "08_ORG", "منفّذ / IMPLEMENTED", "الهيكل والدرجات والوظائف المعتمدة والمعاملات المؤرخة", "—"),
    ("الهيكل التنظيمي وتقييم الوظائف", "Organisation design, job evaluation and grading", "08_ORG", "منفّذ / IMPLEMENTED", "Hay/Mercer points and grade matrix", "—"),
    ("التوظيف وتتبع المتقدمين", "Recruitment and applicant tracking", "21_RECRUITMENT", "منفّذ / IMPLEMENTED", "ISO 30405/30430; requisitions, cost per hire, time to fill", "لا تكامل بريدى تلقائى مع المرشحين"),
    ("العقود والتعيين والاختبار", "Contracts, onboarding and probation", "09_EMPLOYEES, 10_CONTRACTS", "منفّذ / IMPLEMENTED", "Law 14/2025 Arts. 89-90; Decree 214/2025; 29-document dossier", "—"),
    ("ملف العامل والمستندات", "Employee records and document management", "09_EMPLOYEES, 27_DOCS", "منفّذ / IMPLEMENTED", "Law 14/2025 Art. 92; archive links; expiry tracking", "المسح الضوئى والربط بالورق خارج المصنف"),
    ("الحضور والانصراف والورديات", "Time, attendance and shifts", "13_TIMESHEET, 36_SHIFTS, 38_ATTENDANCE", "منفّذ / IMPLEMENTED", "Law 14/2025 Arts. 117-123; Decrees 289/291/292/2025", "استيراد البصمات بلصق CSV لا اتصال حى بالجهاز"),
    ("الإجازات والغياب", "Leave and absence", "14_LEAVE", "منفّذ / IMPLEMENTED", "Law 14/2025 Arts. 54-60, 124-131; Decree 49/2026", "—"),
    ("الرواتب والضرائب والتأمينات", "Payroll, tax and social insurance", "15_PAYROLL, 05_TAX, 33_PAY_RUNS, 32_RETRO_PAY", "منفّذ / IMPLEMENTED", "Law 91/2005 Arts. 8/13/14; Law 148/2019; Law 156/2002", "الرفع للبوابات الحكومية إجراء خارجى (G-12)"),
    ("القسائم والخدمة الذاتية", "Payslips and employee self-service", "16_PAYSLIP, 02A_VIEW_AR, 02B_VIEW_EN", "جزئى / PARTIAL", "قسيمة حية وثلاثة أوضاع عرض AR/EN/Bilingual", "لا بوابة خدمة ذاتية تفاعلية؛ xlsx بلا VBA"),
    ("المزايا والقروض والعهد", "Benefits, loans and custody", "37_CUSTODY_LOANS, 06_REF", "منفّذ / IMPLEMENTED", "Custody lifecycle, loan instalments and payroll deduction tie-out", "لا إدارة لمطالبات التأمين الطبى"),
    ("التعويضات والمكافآت", "Compensation and rewards", "06_REF, 15_PAYROLL, 04_PARAMS", "منفّذ / IMPLEMENTED", "33 pay elements with statutory flags; dated minimum wage and increment", "—"),
    ("الأداء والكفاءات", "Performance management", "22_PERFORMANCE", "منفّذ / IMPLEMENTED", "Two dated cycles, goals and competency weights, calibration", "لا اختبار نفسى مقنن (ISO 10667 gap)"),
    ("التدريب والتعلم", "Learning and development", "23_TRAINING", "منفّذ / IMPLEMENTED", "ISO 10015/30422; training cost, hours and ROI", "—"),
    ("المواهب والتعاقب", "Talent, succession and 9-box", "22_PERFORMANCE", "منفّذ / IMPLEMENTED", "Eight critical roles, successors and readiness", "—"),
    ("علاقات العمل والتأديب والتظلمات", "Employee relations, discipline and grievances", "24_RELATIONS, 17_COMPLIANCE", "منفّذ / IMPLEMENTED", "Law 14/2025 Arts. 148-153; Decree 162/2026", "—"),
    ("الصحة والسلامة المهنية", "Occupational safety and health", "24_RELATIONS, 17_COMPLIANCE", "منفّذ / IMPLEMENTED", "OSH Decrees 248-252/2026; ISO 45001; injury registers", "تحليل السبب الجذرى للحوادث سجل أساسى فقط"),
    ("إنهاء الخدمة والمستحقات", "Offboarding and final settlement", "25_OFFBOARDING", "منفّذ / IMPLEMENTED", "13 separation grounds; Law 14/2025 Arts. 154-175, 241", "—"),
    ("الامتثال والسجلات القانونية", "Compliance and statutory registers", "17_COMPLIANCE, 18_LEGAL", "منفّذ / IMPLEMENTED", "Live controls C-01..C-27; 167 legal citations and traceability", "—"),
    ("تحليلات الموارد البشرية والتقارير", "HR analytics and human capital reporting", "20_ISO30414, 28_QA_AUDIT", "منفّذ / IMPLEMENTED", "ISO 30414:2025; 69 indicators with documented external inputs", "بعض المؤشرات تعتمد على مدخلات خارجية موثقة"),
    ("خصوصية البيانات وأمنها", "Data privacy and security", "35_PDPL", "منفّذ / IMPLEMENTED", "Law 151/2020; MCIT Decree 816/2025; breach and DSR logs", "الصلاحيات على مستوى الملف لا الصف (G-13)"),
    ("الإدارة متعددة الفروع ومراكز التكلفة", "Multi-branch and cost-centre management", "07_COMPANY, 08_ORG, 34_PAY_RECON", "منفّذ / IMPLEMENTED", "Company profile, branches and cost-centre bridge", "—"),
    ("الأنماط المرنة والعمل عن بعد", "Flexible and remote work", "09_EMPLOYEES, 36_SHIFTS, 14_LEAVE", "جزئى / PARTIAL", "Work patterns, shifts and maternity hour reduction", "لا تتبع للمهام أو المواقع عن بعد"),
    ("سير العمل والموافقات", "Workflow and approvals", "25_OFFBOARDING, 21_RECRUITMENT", "جزئى / PARTIAL", "Status fields and dated approval registers", "لا محرك موافقات متعدد المستويات"),
    ("التدقيق وسلامة الملف", "Audit, testing and certification", "28_QA_AUDIT, 29_TEST_CERT, 30_CHANGELOG", "منفّذ / IMPLEMENTED", "37 QA checks, 37 tests, seal chain and independent engines", "Excel 365 Desktop غير مُختبر (BF-05)"),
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


# ---------------------------------------------------------------------------
# Activity catalogue — the company's activity is DATA, not an example list.
# Any activity is a row: add one and the legal category and the flags flow to
# 07_COMPANY (via Act_* names) and from there to the applicability engine on
# 18_LEGAL. Nothing in a formula names a specific activity.
#   code, AR, EN, legal category, NOSI hazard class (1-4),
#   industrial licence (1/0), hazardous activity (1/0), basis, note
# ---------------------------------------------------------------------------
ACTIVITY_TYPES = [
    ("IND-ENG", "الصناعات الهندسية والمعدنية", "Engineering & metallurgy industries", "INDUSTRY", 3, 1, 0,
     "قانون العمل 14/2025؛ قانون المنشآت الصناعية 15/2017", "فئة INDUSTRY تخضع لنظام المنشآت الصناعية"),
    ("IND-MFG", "الصناعات التحويلية", "Manufacturing", "INDUSTRY", 3, 1, 0,
     "قانون العمل 14/2025؛ قانون 15/2017", ""),
    ("IND-CHEM", "الصناعات الكيميائية", "Chemical industries", "INDUSTRY", 4, 1, 1,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026 (الأعمال الخطرة)", "أعمال كيميائية خطرة"),
    ("IND-FOOD", "الصناعات الغذائية", "Food industries", "INDUSTRY", 3, 1, 0,
     "قانون العمل 14/2025؛ قانون 15/2017", ""),
    ("IND-TEXT", "الغزل والنسيج والصباغة", "Textiles & dyeing", "INDUSTRY", 3, 1, 0,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", ""),
    ("IND-ELEC", "الإلكترونيات الدقيقة", "Micro-electronics", "INDUSTRY", 3, 1, 0,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", ""),
    ("IND-ENRG", "الطاقة والإشعاع", "Energy & radiation", "INDUSTRY", 4, 1, 1,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", "مخاطر إشعاعية"),
    ("IND-WAST", "البيئة وإدارة النفايات", "Environment & waste management", "INDUSTRY", 4, 1, 1,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", ""),
    ("IND-EXT", "استخراج الموارد الطبيعية", "Natural resources extraction", "INDUSTRY", 4, 1, 1,
     "قانون العمل 14/2025؛ قانون 15/2017", ""),
    ("CON-BLD", "التشييد والمقاولات", "Construction & contracting", "CONTRACTING", 4, 0, 1,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", "أعمال هدم وإنشاء وسقالات"),
    ("TRD-COM", "التجارة والتوزيع", "Trade & distribution", "COMMERCE", 1, 0, 0,
     "قانون العمل 14/2025", ""),
    ("SRV-PRO", "الخدمات المهنية والاستشارية", "Professional services", "SERVICES", 1, 0, 0,
     "قانون العمل 14/2025", ""),
    ("SRV-ICT", "تكنولوجيا المعلومات والاتصالات", "ICT", "SERVICES", 1, 0, 0,
     "قانون العمل 14/2025", ""),
    ("FIN-BNK", "الخدمات المالية والتأمين", "Financial services & insurance", "SERVICES", 1, 0, 0,
     "قانون العمل 14/2025", ""),
    ("SRV-HRS", "توريد وتشغيل العمالة", "Labour supply & placement", "LABOUR_SUPPLY", 2, 0, 0,
     "قانون العمل 14/2025 (وكالات التشغيل الخاصة)", "فئة LABOUR_SUPPLY تشغّل قواعد النشاط"),
    ("SRV-FAC", "النظافة والحراسة والخدمات التجهيزية", "Cleaning, guarding & facility services", "FACILITY", 2, 0, 0,
     "قانون العمل 14/2025؛ قرار وزير العمل 292/2025", ""),
    ("SRV-OSH", "خدمات السلامة والصحة المهنية", "OSH services", "OSH_SERVICES", 2, 0, 0,
     "قانون العمل 14/2025؛ قرارات 248-252/2026", ""),
    ("LOG-TRN", "النقل واللوجستيات", "Transport & logistics", "LOGISTICS", 3, 0, 0,
     "قانون العمل 14/2025", ""),
    ("HLT-HLT", "الخدمات الصحية", "Healthcare", "HEALTH", 3, 0, 0,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", "مخاطر عدوى"),
    ("EDU-EDU", "التعليم والتدريب", "Education & training", "EDUCATION", 1, 0, 0,
     "قانون العمل 14/2025", ""),
    ("HOS-TOU", "السياحة والفنادق", "Hospitality & tourism", "HOSPITALITY", 2, 0, 0,
     "قانون العمل 14/2025", ""),
    ("AGR-AGR", "الزراعة والثروة الحيوانية", "Agriculture & livestock", "AGRICULTURE", 3, 0, 0,
     "قانون العمل 14/2025؛ قرار وزير العمل 49/2026", ""),
    ("UTL-ENG", "المرافق والطاقة", "Utilities & energy", "INDUSTRY", 4, 1, 1,
     "قانون العمل 14/2025؛ قانون 15/2017", ""),
]


# ---------------------------------------------------------------------------
# Applicability rules: one rule per 'Applies to' value in the legal library.
# kind and value are read by the formulas in tblAppliesRules on 18_LEGAL; a new
# 'Applies to' value in the library with no rule here stops the build, so a law
# can never sit in the register with an undecided scope.
#   kinds: ALWAYS | HEADCOUNT | FEMALE | EXPAT | MINOR | EGY_MALES |
#          FLAG_FREEZONE | FLAG_INVESTMENT | FLAG_LICENCE | FLAG_HAZARDOUS |
#          CATEGORY | CONTRACT_UNL | CONTRACT_FT | CONTRACT_TMP | DATA
#   DATA = the condition needs a data field the workbook does not collect yet;
#          the engine reports NOT TRACKED instead of guessing a verdict.
# ---------------------------------------------------------------------------
APPLIES_RULES = {
    "All": ("ALWAYS", "", "ينطبق على كل منشأة خاصة داخل النطاق"),
    "Private sector": ("ALWAYS", "", "النطاق مقفول على القطاع الخاص المصري"),
    "All taxpayers": ("ALWAYS", "", "كل ممول"),
    "Anyone who files": ("ALWAYS", "", "كل من يقدم إقراراً"),
    "All individual disputes": ("ALWAYS", "", "كل منازعة فردية"),
    "Collective disputes": ("ALWAYS", "", "كل منازعة جماعية"),
    "Economic termination": ("ALWAYS", "", "أي إنهاء لأسباب اقتصادية"),
    "Employers": ("HEADCOUNT", 1, "يوجد عامل واحد على الأقل"),
    "Inspected employers": ("HEADCOUNT", 1, "منشآت خاضعة للتفتيش"),
    "Insured": ("HEADCOUNT", 1, "يوجد مؤمَّن عليهم"),
    "10+ workers": ("HEADCOUNT", 10, "10 عمال فأكثر"),
    "20+ workers": ("HEADCOUNT", 20, "20 عاملاً فأكثر"),
    "30+ workers": ("HEADCOUNT", 30, "30 عاملاً فأكثر"),
    "Establishments 30+": ("HEADCOUNT", 30, "منشآت 30 عاملاً فأكثر"),
    "50+ workers": ("HEADCOUNT", 50, "50 عاملاً فأكثر"),
    "Female workers": ("FEMALE", 1, "توجد عاملة نشطة واحدة على الأقل"),
    "100+ female workers": ("FEMALE", 100, "100 عاملة نشطة فأكثر"),
    "Expats": ("EXPAT", 1, "يوجد عامل أجنبي نشط"),
    "Minors under 18": ("MINOR", 1, "يوجد عامل تحت 18 سنة"),
    "Egyptian males": ("EGY_MALES", 1, "يوجد ذكر مصري نشط"),
    "Free zones": ("FLAG_FREEZONE", "", "المنشأة بمنطقة حرة (من 07_COMPANY)"),
    "Investment projects": ("FLAG_INVESTMENT", "", "مشروع استثماري/منطقة حرة (من 07_COMPANY)"),
    "All (industrial regime 15/2017)": ("FLAG_LICENCE", "", "نشاط مرخص صناعياً (من كتالوج الأنشطة)"),
    "Industrial": ("CATEGORY", "INDUSTRY", "فئة نشاط صناعي (من كتالوج الأنشطة)"),
    "Placement activity": ("CATEGORY", "LABOUR_SUPPLY", "فئة توريد وتشغيل العمالة"),
    "Licensed placement agencies": ("CATEGORY", "LABOUR_SUPPLY", "وكالة تشغيل مرخصة"),
    "Training providers": ("CATEGORY", "EDUCATION", "فئة التعليم والتدريب"),
    "OSH service providers": ("CATEGORY", "OSH_SERVICES", "فئة خدمات السلامة والصحة المهنية"),
    "Preparatory, complementary, guarding, cleaning": ("CATEGORY", "FACILITY", "فئة الخدمات التجهيزية والحراسة والنظافة"),
    "Hazardous work": ("FLAG_HAZARDOUS", "", "علامة الأعمال الخطرة في كتالوج الأنشطة"),
    "Indefinite": ("CONTRACT_UNL", "", "يوجد عقد ساري غير محدد المدة"),
    "Fixed-term": ("CONTRACT_FT", "", "يوجد عقد ساري محدد المدة"),
    "Intermittent work": ("CONTRACT_TMP", "", "يوجد عقد مؤقت/موسمي ساري"),
    "Nursing mothers": ("DATA", "", "يحتاج حقل «مرضعة» في 14_LEAVE — غير مسجل بعد"),
    "Post-60 without pension": ("DATA", "", "يحتاج حقل «فوق 60 بلا معاش» — غير مسجل بعد"),
    "Listed occupations": ("DATA", "", "يحتاج حقل «مهنة مدرجة بالقرار» — غير مسجل بعد"),
    "Christian workers": ("DATA", "", "الديانة بيانات حساسة لا يجمعها النظام"),
}


# ---- company policy layer (demo) -------------------------------------------
# POLICIES: (code, AR, EN, version, from, to, owner, approved by, state)
POLICIES = [
    ("POL-001", "سياسة الأجور والمزايا", "Pay & benefits policy", 3, D(2026, 1, 1), D(9999, 12, 31), "HR", "Board", "Active"),
    ("POL-002", "سياسة العمل الإضافي", "Overtime policy", 2, D(2025, 9, 1), D(9999, 12, 31), "HR", "COO", "Active"),
    ("POL-003", "سياسة الإجازات", "Leave policy", 3, D(2026, 1, 1), D(9999, 12, 31), "HR", "COO", "Active"),
    ("POL-004", "سياسة الجزاءات", "Disciplinary policy", 2, D(2025, 11, 1), D(9999, 12, 31), "HR", "Board", "Active"),
    ("POL-005", "سياسة العمل عن بُعد", "Remote work policy", 2, D(2026, 3, 1), D(9999, 12, 31), "HR", "COO", "Active"),
    ("POL-006", "سياسة المصروفات والعهد", "Expenses & custody policy", 1, D(2025, 1, 1), D(2025, 12, 31), "Finance", "CFO", "Superseded"),
    ("POL-006", "سياسة المصروفات والعهد", "Expenses & custody policy", 2, D(2026, 1, 1), D(9999, 12, 31), "Finance", "CFO", "Active"),
    ("POL-007", "سياسة الخصوصية وحماية البيانات", "Privacy & data protection policy", 1, D(2026, 1, 1), D(9999, 12, 31), "Compliance", "DPO", "Active"),
    ("POL-008", "سياسة السلامة والصحة المهنية", "OH&S policy", 4, D(2025, 9, 1), D(9999, 12, 31), "HSE", "Board", "Active"),
    ("POL-009", "سياسة التوظيف والاختيار", "Recruitment & selection policy", 2, D(2026, 1, 1), D(9999, 12, 31), "HR", "COO", "Active"),
    ("POL-010", "سياسة التدريب والتطوير", "Learning & development policy", 1, D(2025, 6, 1), D(9999, 12, 31), "HR", "COO", "Active"),
    ("POL-011", "سياسة مكافحة التحرش", "Anti-harassment policy", 1, D(2025, 9, 1), D(9999, 12, 31), "HR", "Board", "Active"),
    ("POL-012", "لائحة تنظيم العمل", "Work regulations", 1, D(2025, 11, 1), D(9999, 12, 31), "HR", "Board", "Active"),
]
# POLICY_PARAMS: (policy, parameter code, value, direction MAX/MIN, from, to,
#                 version, approved by, note)
POLICY_PARAMS = [
    ("POL-003", "LEAVE_YEAR1", 18, "MAX", D(2025, 1, 1), D(2025, 12, 31), 2, "COO", "الإصدار السابق — انتهى بنهاية 2025"),
    ("POL-003", "LEAVE_YEAR1", 21, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "COO", "سياسة الإجازات: 21 يوماً من السنة الأولى فوق حد القانون 15"),
    ("POL-003", "LEAVE_YEAR2", 24, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "COO", "24 يوماً بعد سنة الخدمة فوق حد القانون 21"),
    ("POL-003", "LEAVE_YEAR10", 30, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "COO", "30 يوماً بعد 10 سنوات — مساوٍ لحد القانون"),
    ("POL-003", "LEAVE_HAZARD_EXTRA", 5, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "COO", "مثال مرفوض: 5 أيام أقل من حد القانون 7 — لا تُطبَّق"),
    ("POL-012", "PROBATION_MAX_MONTHS", 2, "MIN", D(2026, 1, 1), D(9999, 12, 31), 1, "Board", "لائحة تنظيم العمل: اختبار شهران بدلاً من ثلاثة"),
    ("POL-001", "NOTICE_MONTHS", 3, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "Board", "إشعار ثلاثة أشهر — مساوٍ لحد القانون"),
    ("POL-003", "CASUAL_LEAVE_DAYS", 10, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "COO", "الإجازة العارضة 10 أيام فوق حد القانون 7"),
    ("POL-001", "ANNUAL_INCREMENT_RATE", 0.10, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "Board", "العلاوة الدورية 10% من الأجر التأميني فوق حد القانون 3%"),
    ("POL-002", "OT_NIGHT_PREMIUM", 0.80, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "COO", "علاوة الإضافي الليلي 80% فوق حد القانون 70%"),
    ("POL-007", "PDPL_ROPA_REVIEW_MONTHS", 6, "MIN", D(2026, 1, 1), D(9999, 12, 31), 3, "DPO", "مراجعة سجل أنشطة المعالجة كل 6 أشهر — أقرب من دورية القانون 12 شهراً"),
    ("POL-007", "FILE_RETENTION_YEARS", 7, "MAX", D(2026, 1, 1), D(9999, 12, 31), 2, "DPO", "الاحتفاظ بملف العامل 7 سنوات من آخر يوم خدمة، فوق الحد 5"),
    ("POL-010", "TRAINING_FUND_RATE", 0.003, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "HR", "مساهمة صندوق التدريب 0.3% من الحد الأدنى للأجر التأميني، فوق الحد القانوني 0.25%"),
    ("POL-012", "EXPAT_RENEWAL_LEAD_DAYS", 90, "MAX", D(2026, 1, 1), D(9999, 12, 31), 3, "HR", "تقديم طلب تجديد تصريح العمل قبل 90 يوماً من الانتهاء، فوق الحد 60 يوماً"),
    ("POL-004", "DISCIPLINE_MAX_WARNINGS", 5, "MAX", D(2026, 1, 1), D(9999, 12, 31), 2, "HR", "الإنذار (5) قبل الفصل، فوق الحد 3"),
    ("POL-005", "REMOTE_MAX_DAYS_PER_MONTH", 12, "MAX", D(2026, 3, 1), D(9999, 12, 31), 2, "HR", "12 يوم عمل عن بُعد شهرياً، فوق الحد 8"),
]


def apply_policy(p, as_of):
    """Return parameter dict p with accepted company policy values applied.

    Mirrors tblPolicyParams / 01_CONTROL: a value is accepted only when its
    policy document is active at as_of, the row window covers as_of, and the
    value is not below the statutory one in its direction (MAX / MIN).
    """
    out = dict(p)
    active_docs = {r[0] for r in POLICIES if r[4] <= as_of <= r[5]}
    for pol, code, val, direction, dfrom, dto, _v, _a, _n in POLICY_PARAMS:
        if pol not in active_docs or code not in out:
            continue
        if not (dfrom <= as_of <= dto):
            continue
        ok = val >= out[code] if direction == "MAX" else val <= out[code]
        if ok:
            out[code] = val
    return out


# Cross-references between legal instruments: (from_id, to_id, relation, note).
# relation in {"repeals", "amends", "cited by", "supersedes"}.
CROSS_REFS = [
    ("L91-015", "L91-014", "repealed by Law 206/2020; monthly remittance duty now in Art. 14", "L91-015"),
    ("L12-2003", "L14", "repealed by Law 14/2025 (issuing Art. 12)", "L12-2003"),
    ("L180-2008", "L14", "repealed with parent law 12/2003", "L180-2008"),
    ("L125-2010", "L14", "repealed by Law 14/2025 (issuing Art. 12)", "L125-2010"),
    ("L125R-2010", "L14", "parent law repealed by Law 14/2025", "L125R-2010"),
    ("L142-2019", "L213-2017", "amends articles of Trade Union Law 213/2017", "L142-2019"),
]


# Derive additional cross-references from the library's own text, so column R
# of 18_LEGAL is populated beyond the hand-seeded entries above.
def _derive_cross_refs():
    import re
    # instrument key -> set of "number/year" strings it owns
    inst_numbers = {}
    for r in LEGAL:
        lid = r[0]
        key = lid.split("-")[0]
        m = re.search(r"\d+\s*/\s*\d{4}", r[1] or "")
        if m:
            inst_numbers.setdefault(key, set()).add(m.group(0).replace(" ", ""))
    # map a "number/year" string to an instrument key
    num_to_key = {}
    for key, nums in inst_numbers.items():
        for n in nums:
            num_to_key[n] = key
    seen = {(a, b) for (a, b, _r, _n) in CROSS_REFS}
    out = list(CROSS_REFS)
    for r in LEGAL:
        frm = r[0]
        frm_key = frm.split("-")[0]
        text = " ".join(str(x or "") for x in (r[6], r[7]))
        low = text.lower()
        relation = None
        if any(k in text for k in ("ألغي", "أُلغي", "ملغاة", "ملغى", "إلغاء")) or \
           any(k in low for k in ("repealed", "repeal")):
            relation = "repealed"
        elif any(k in text for k in ("عُدّل", "تعديل", "مُعدّل", "معدل")) or \
             any(k in low for k in ("amended", "amendment")):
            relation = "amended"
        if not relation:
            continue
        for m in re.finditer(r"\d+\s*/\s*\d{4}", text):
            num = m.group(0).replace(" ", "")
            to_key = num_to_key.get(num)
            if not to_key or to_key == frm_key:
                continue
            if (frm, to_key) in seen:
                continue
            seen.add((frm, to_key))
            out.append((frm, to_key, f"{relation} by {num}", frm))
    return out


CROSS_REFS = _derive_cross_refs()
