"""Instrument-scoped citation registry.

Each dated parameter row that relies on a statutory article is bound to that
article here, as ``INSTRUMENT:ARTICLE``. The audit then resolves the instrument
against the ids in 18_LEGAL (an instrument owns every id equal to its key or
starting with ``key-``), so article 121 of the Social Insurance Law can no
longer be satisfied by article 121 of the Labour Law — the exact blind spot the
old union-of-all-articles check had.

A token without a colon binds an instrument that has no article-level entry
(e.g. a ministerial decision cited for its subject rather than a numbered
article).

Keys are ``(code, version)`` because the same parameter can change its legal
basis between versions: ``NOSI_EE_RATE`` v1 and v2 both cite art. 19, but a
future version could cite a different article and must be bound separately.
"""

# Instruments referenced here, with the ids they own in 18_LEGAL:
#   L14          law 14/2025 (labour)          L14-022, L14-124, L14-241 ...
#   L148         law 148/2019 (social insurance) L148-019, L148-061, L148-121
#   L148R        executive regulations of 148    L148R-146, L148R-053, L148R-057
#   L91          law 91/2005 (income tax)      L91-008, L91-013, L91-014 (L91-015 repealed)
#   L151-2020    law 151/2020 (data protection) L151-2020-007/008/032
#   L10-2018     law 10/2018 (disability)      L10-2018-022
#   DEC-279-2025 decree 279/2025               DEC-279-2025-18/24
#   DEC-49-2026  ministerial decision 49/2026  DEC-49-2026 (no article)
#   L151-2026    law 151/2026 (income tax) L151-2026 (no salary article)
#   L151R-816-2025 PDPL exec. reg. 816/2025  L151R-816-2025 (no article)
#   DEC-248-2026..252-2026 OSH decisions    DEC-248-2026 (no article)
#   DEC-301-2025   ministerial decision 301/2025  DEC-301-2025-1..6
#   A token with an article must be the only form: the audit requires the
#   basis to name that article, and the basis names article 2, not the instrument.

CITES = {
    # --- social insurance (law 148/2019) -----------------------------------
    ("NOSI_EE_RATE", 1): ("L148:19",),
    ("NOSI_EE_RATE", 2): ("L148:19", "L148R:57"),
    ("NOSI_ER_RATE", 1): ("L148:19",),
    ("NOSI_ER_RATE", 2): ("L148:19", "L148R:57"),
    ("NOSI_MIN_WAGE", 4): ("L148R:53",),
    ("NOSI_MAX_WAGE", 4): ("L148R:53",),
    ("NOSI_PAYMENT_GRACE_DAYS", 1): ("L148:121",),
    ("NOSI_ALLOW_EXCL_CAP", 1): ("L148R:53",),
    # --- income tax (law 91/2005) ------------------------------------------
    ("TAX_PERSONAL_EXEMPTION", 1): ("L91:13",),
    ("TAX_ROUNDING_UNIT", 1): ("L91:8",),
    ("TAX_TIER1_MAX", 1): ("L91:8",),
    ("TAX_TIER2_MAX", 1): ("L91:8",),
    ("TAX_TIER3_MAX", 1): ("L91:8",),
    ("TAX_TIER4_MAX", 1): ("L91:8",),
    ("TAX_TIER5_MAX", 1): ("L91:8",),
    ("TAX_TIER6_MAX", 1): ("L91:8",),
    ("TAX_TOP_RATE", 1): ("L91:8",),
    ("TAX_RETURN_MONTHLY_DAY", 1): ("L91:14",),
    # --- labour law (law 14/2025) ------------------------------------------
    ("WORK_HOURS_DAY", 1): ("L14:117",),
    ("WORK_HOURS_WEEK", 1): ("L14:117",),
    ("WORK_DAYS_MONTH", 1): ("L14:2",),
    ("L14_BOOK1_MAX", 1): ("L14",),
    ("L14_BOOK2_MAX", 1): ("L14",),
    ("L14_BOOK3_MAX", 1): ("L14",),
    ("L14_BOOK4_MAX", 1): ("L14",),
    ("PROBATION_MAX_MONTHS", 1): ("L14:90",),
    ("NOTICE_MONTHS", 1): ("L14:156",),
    ("CALENDAR_DAYS_MONTH", 1): ("L14:2",),
    ("LEAVE_YEAR1", 1): ("L14:124",),
    ("LEAVE_YEAR2", 1): ("L14:124",),
    ("LEAVE_YEAR10", 1): ("L14:124",),
    ("LEAVE_DISABILITY", 1): ("L14:124",),
    ("LEAVE_MIN_SERVICE_MONTHS", 1): ("L14:124",),
    ("LEAVE_ACCRUAL_MONTHS", 1): ("L14:124",),
    ("LEAVE_SENIOR_YEARS", 1): ("L14:124",),
    ("LEAVE_AGE_10", 1): ("L14:124",),
    # art. 124 sets the extra leave; decision 49/2026 names the work and areas
    ("LEAVE_HAZARD_EXTRA", 1): ("L14:124", "DEC-49-2026"),
    ("MATERNITY_DAYS", 1): ("L14:54",),
    ("MATERNITY_MAX_TIMES", 1): ("L14:54",),
    ("MATERNITY_REDUCE_HOURS", 1): ("L14:54",),
    ("MATERNITY_REDUCE_POST_MONTHS", 1): ("L14:54",),
    ("PATERNITY_DAYS", 1): ("L14:128",),
    ("CASUAL_LEAVE_DAYS", 1): ("L14:128",),
    ("DISCIPLINE_MAX_WARNINGS", 1): ("L14:148",),
    ("REMOTE_MAX_DAYS_PER_MONTH", 1): ("L14",),
    ("SICK_TIER1_MONTHS", 1): ("L14:131",),
    ("SICK_TIER2_MONTHS", 1): ("L14:131",),
    ("SICK_TIER3_MONTHS", 1): ("L14:131",),
    ("SICK_PAY_RATE_T2", 1): ("L14:131",),
    ("SICK_PAY_RATE_T3", 1): ("L14:131",),
    ("SICK_CYCLE_MONTHS", 1): ("L14:131",),
    ("OT_DAY_PREMIUM", 1): ("L14:121",),
    ("OT_NIGHT_PREMIUM", 1): ("L14:121",),
    ("OT_RESTDAY_MULTIPLIER", 1): ("L14:121",),
    ("ANNUAL_INCREMENT_RATE", 1): ("L14:12",),
    ("ANNUAL_INCREMENT_MIN", 1): ("L14:12",),
    ("ANNUAL_INCREMENT_MIN", 2): ("L14:12", "NWC-2026-11"),
    ("TRAINING_FUND_RATE", 1): ("L14:21",),
    ("TRAINING_FUND_MIN", 1): ("L14:21",),
    ("TRAINING_FUND_MAX", 1): ("L14:21",),
    ("TRAINING_FUND_THRESHOLD", 1): ("L14:21",),
    ("WORK_REGS_THRESHOLD", 1): ("L14:137",),
    ("WORK_REGS_DAYS", 1): ("L14:137",),
    ("NURSERY_THRESHOLD_FEMALES", 1): ("L14:60",),
    ("FILE_RETENTION_YEARS", 1): ("L14:92",),
    ("DOSSIER_COMPLETE", 1): ("L14:92",),
    ("DOSSIER_PARTIAL", 1): ("L14:92",),
    # --- end of service (Arts. 154/165/172/241 have different rules) --------
    ("EOSB_MONTHS_PER_YEAR", 1): ("L14:154", "L14:172", "L14:165", "L14:241"),
    ("EOSB_MIN_SERVICE_YEARS", 1): ("L14:154", "L14:172"),
    ("EOSB_UNLAWFUL_MONTHS_PER_YEAR", 1): ("L14:165",),
    ("EOSB_ECON_FIRST_YEARS", 1): ("L14:241",),
    ("EOSB_ECON_FIRST5_MONTHS", 1): ("L14:241",),
    ("EOSB_ECON_AFTER5_MONTHS", 1): ("L14:241",),
    ("RESIGNATION_DECISION_DAYS", 1): ("L14:167",),
    ("RESIGNATION_WITHDRAW_DAYS", 1): ("L14:167",),
    ("DEEMED_RESIGN_CONSEC_DAYS", 1): ("L14:166",),
    ("DEEMED_RESIGN_TOTAL_DAYS", 1): ("L14:166",),
    # --- injury reporting: labour art. 260 plus insurance art. 61 ----------
    ("INJURY_NOTICE_HOURS", 1): ("L14:260", "L148:61"),
    ("INJURY_POLICE_HOURS", 1): ("L148:61", "L148R:146"),
    ("INJURY_STATS_MONTHS", 1): ("L14:260",),
    # --- disability quota (law 10/2018) ------------------------------------
    ("DISABILITY_QUOTA", 1): ("L10-2018:22",),
    ("DISABILITY_THRESHOLD", 1): ("L10-2018:22",),
    # --- expat permits (decree 279/2025) -----------------------------------
    ("EXPAT_RENEWAL_LEAD_DAYS", 1): ("DEC-279-2025:24", "DEC-279-2025:18"),
    ("EXPAT_QUOTA_STANDARD", 1): ("DEC-279-2025",),
    ("EXPAT_QUOTA_FREEZONE", 1): ("L72",),
    ("EXPAT_CARD_FEE", 1): ("DEC-279-2025",),
    ("EXPAT_CARD_REPLACE_FEE", 1): ("DEC-279-2025",),
    ("EXPAT_SHORT_ASSIGN_RATE", 1): ("DEC-279-2025:18",),
    ("EXPAT_SHORT_ASSIGN_MIN", 1): ("DEC-279-2025:18",),
    ("EXPAT_SHORT_ASSIGN_MAX", 1): ("DEC-279-2025:18",),
    # --- emergency relief fund (law 156/2002 + regulation 1395/2002) -------
    ("EMERGENCY_FUND_RATE", 1): ("L156-2002:3", "L1395-2002:8"),
    ("EMERGENCY_FUND_THRESHOLD", 1): ("L156-2002:3",),
    # martyrs and victims fund (law 16/2018)
    ("MARTYRS_FUND_RATE", 1): ("L16-2018",),
    # --- personal data protection (law 151/2020) ---------------------------
    ("PDPL_BREACH_SUBJECT_WORKDAYS", 1): ("L151-2020:7", "L151R-816-2025",),
    ("PDPL_DSR_RESPONSE_WORKDAYS", 1): ("L151-2020:32",),
    ("PDPL_ROPA_REVIEW_MONTHS", 1): ("L151-2020",),
    # --- 2025-2026 instruments (no salary parameter relies on them yet) ----
    ("PDPL_BREACH_NOTICE_HOURS", 1): ("L151-2020:7", "L151R-816-2025"),
    # --- G-40: executive decisions of Labour Law 14/2025 -------------------
    ("OT_DIRECTORATE_NOTICE_DAYS", 1): ("DEC-291-2025",),
    ("OT_MAX_PRESENCE_HOURS", 1): ("DEC-291-2025",),
    ("SPECIAL_WORK_HOURS_WEEK", 1): ("DEC-292-2025",),
    ("SPECIAL_WORK_OT_WEEK", 1): ("DEC-292-2025",),
    ("SPECIAL_WORK_OT_DAY", 1): ("DEC-292-2025",),
    ("INDUSTRIAL_HOURS_DAY", 1): ("DEC-289-2025",),
    ("INDUSTRIAL_HOURS_WEEK", 1): ("DEC-289-2025",),
    ("CLOSURE_PAYMENT_DAYS", 1): ("DEC-259-2025",),
    ("CLOSURE_SETTLE_MONTHS", 1): ("DEC-259-2025",),
    ("DOWNSIZE_CONSULT_WORKDAYS", 1): ("DEC-301-2025:2",),
    ("CONTRACT_FILING_DAYS", 1): ("DEC-214-2025",),
    ("DISPUTE_SETTLE_REQUEST_DAYS", 1): ("DEC-299-2025",),
    ("DISPUTE_SETTLE_COMMITTEE_DAYS", 1): ("DEC-299-2025",),
    ("DISPUTE_COURT_FIRST_HEARING_DAYS", 1): ("DEC-299-2025",),
    ("DISPUTE_DISMISSAL_DECISION_MONTHS", 1): ("DEC-299-2025",),
    ("DISPUTE_INTERIM_PAY_MAX_MONTHS", 1): ("DEC-299-2025",),
    ("DOC_ARCHIVE_ROOT", 1): ("L14:92",),
    # --- trade unions (law 213/2017) ---------------------------------------
    ("UNION_THRESHOLD", 1): ("L213-2017",),
    # --- minimum wage (NWC decisions) --------------------------------------
    ("MIN_WAGE", 3): ("NWC-2025-03",),
    ("MIN_WAGE", 4): ("NWC-2026-11",),
    ("MIN_HOURLY_PARTTIME", 1): ("NWC-2025-03",),
    ("MIN_HOURLY_PARTTIME", 2): ("NWC-2026-11",),
    # --- civil status (law 143/1994) ---------------------------------------
    ("NATIONAL_ID_LENGTH", 1): ("L143-1994",),
    ("NID_CENTURY_1900", 1): ("L143-1994",),
    ("NID_CENTURY_2000", 1): ("L143-1994",),
    # --- central bank (law 194/2020) ---------------------------------------
    ("EGP_MINOR_UNIT", 1): ("L194-2020",),
    # --- IAS 19 (employee benefits) ----------------------------------------
    ("IAS19_DISCOUNT_RATE", 1): ("IAS-19",),
    ("IAS19_SALARY_GROWTH", 1): ("IAS-19",),
    ("IAS19_TURNOVER_RATE", 1): ("IAS-19",),
    ("IAS19_AVG_REMAINING_SERVICE", 1): ("IAS-19",),
    # --- ISO 30414 (human capital reporting) -------------------------------
    ("PERF_GOALS_WEIGHT", 1): ("ISO-30414",),
    ("PERF_COMP_WEIGHT", 1): ("ISO-30414",),
    ("ISO_LTI_BASE_HOURS", 1): ("ISO-30414",),
}
