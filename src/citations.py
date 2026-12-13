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
#   L148R        executive regulations of 148    L148R-146
#   L91          law 91/2005 (income tax)      L91-008, L91-013, L91-015
#   L151-2020    law 151/2020 (data protection) L151-2020-007/008/032
#   L10-2018     law 10/2018 (disability)      L10-2018-022
#   DEC-279-2025 decree 279/2025               DEC-279-2025-18/24
#   DEC-49-2026  ministerial decision 49/2026  DEC-49-2026 (no article)

CITES = {
    # --- social insurance (law 148/2019) -----------------------------------
    ("NOSI_EE_RATE", 1): ("L148:19",),
    ("NOSI_EE_RATE", 2): ("L148:19",),
    ("NOSI_ER_RATE", 1): ("L148:19",),
    ("NOSI_ER_RATE", 2): ("L148:19",),
    ("NOSI_PAYMENT_GRACE_DAYS", 1): ("L148:121",),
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
    ("TAX_RETURN_MONTHLY_DAY", 1): ("L91:15",),
    # --- labour law (law 14/2025) ------------------------------------------
    ("WORK_HOURS_DAY", 1): ("L14:117",),
    ("WORK_HOURS_WEEK", 1): ("L14:117",),
    ("WORK_DAYS_MONTH", 1): ("L14:2",),
    ("PROBATION_MAX_MONTHS", 1): ("L14:90",),
    ("NOTICE_MONTHS", 1): ("L14:156",),
    ("CALENDAR_DAYS_MONTH", 1): ("L14:2",),
    ("NOTICE_FIXED_FACTOR", 1): ("L14:156",),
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
    ("SICK_TIER1_MONTHS", 1): ("L14:131",),
    ("SICK_TIER2_MONTHS", 1): ("L14:131",),
    ("SICK_TIER3_MONTHS", 1): ("L14:131",),
    ("SICK_PAY_RATE_T2", 1): ("L14:131",),
    ("SICK_PAY_RATE_T3", 1): ("L14:131",),
    ("OT_DAY_PREMIUM", 1): ("L14:121",),
    ("OT_NIGHT_PREMIUM", 1): ("L14:121",),
    ("OT_RESTDAY_MULTIPLIER", 1): ("L14:121",),
    ("ANNUAL_INCREMENT_RATE", 1): ("L14:12",),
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
    ("EXPAT_SHORT_ASSIGN_RATE", 1): ("DEC-279-2025:18",),
    ("EXPAT_SHORT_ASSIGN_MIN", 1): ("DEC-279-2025:18",),
    ("EXPAT_SHORT_ASSIGN_MAX", 1): ("DEC-279-2025:18",),
    # --- emergency relief fund (law 156/2002 + regulation 1395/2002) -------
    ("EMERGENCY_FUND_RATE", 1): ("L156-2002:3", "L1395-2002:8"),
    ("EMERGENCY_FUND_THRESHOLD", 1): ("L156-2002:3",),
    # --- personal data protection (law 151/2020) ---------------------------
    ("PDPL_BREACH_NOTICE_HOURS", 1): ("L151-2020:7",),
    ("PDPL_BREACH_SUBJECT_WORKDAYS", 1): ("L151-2020:7",),
    ("PDPL_DSR_RESPONSE_WORKDAYS", 1): ("L151-2020:32",),
}
