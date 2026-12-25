# Source Registry and Gap List

## Scope
This registry lists authoritative sources used to test coverage of `18_LEGAL`, `19_STANDARDS`, and `tblArticleCoverage` in `out/EG_HRIS_v2026.1.xlsx`. It lists gaps only.

## Current Workbook Counts
- Workbook version: 2026.1.70 (47 sheets, 86 tables, 693 defined names, 48 validations, 79 conditional formats, 50,184 formulas, 982 explanatory notes on table headers, no VBA).
- Company policy layer: 07_COMPANY `tblPolicyParams` binds 16 dated policy-value rows (15 parameters: ANNUAL_INCREMENT_RATE, CASUAL_LEAVE_DAYS, DISCIPLINE_MAX_WARNINGS, EXPAT_RENEWAL_LEAD_DAYS, FILE_RETENTION_YEARS, LEAVE_HAZARD_EXTRA, LEAVE_YEAR1, LEAVE_YEAR10, LEAVE_YEAR2, NOTICE_MONTHS, OT_NIGHT_PREMIUM, PDPL_ROPA_REVIEW_MONTHS, PROBATION_MAX_MONTHS, REMOTE_MAX_DAYS_PER_MONTH, TRAINING_FUND_RATE) to `tblPolicies`; 01_CONTROL reads accepted values in place of the statute. Reaches leave, payroll, timesheet, increment register, discipline, remote work, expat permits, training fund, document retention and the PDPL processing register. Guards: `Q-policy` (16 rows over 15 parameters) and `V50`.
- Atom dependency network on `99_INDEX` (plain block, header at row 51, rows 52–1726): 1,675 rows — 693 defined names and 982 table columns. Each row shows the atom, sheet, table/column, target, number of formula cells that read it, reader sheets, and status. Result: defined names READ 470 / UNREAD 201; table columns READ 224 / UNREAD 705. Directory rows (=ROWS / =COUNTA alone) are not counted as readers. Guard `P-atommap` in `audit_atomic.py` re-derives every count, sheet list and pointing-name list from the saved file; negative test changed one count to 999999 and the audit failed with exit 1.
- Activity catalogue in `06_REF` (`Act_*` names): 23 activities; any other activity is one added row.
- Applicability rules in `18_LEGAL` `tblAppliesRules`: 38 rules (one per "Applies to" value); engine output in `tblLegalApplicability`: 1,704 rows, one per library row; each row's result is computed by formula from the demo company data.
- Payroll cycle is an effective-dated company policy in `07_COMPANY` `tblPayCycle` (version, start day, end day, from, to, state at reference date); `07_COMPANY` resolves the version in force and `01_CONTROL` derives `PAY_START` / `PAY_END`. Demo: PC-001 (1→30) until 2026-12-31, PC-002 (26→25) from 2027-01-01. Tested by real recalculation: reference date 2026-11-15 → 2026-11-01 → 2026-11-30; reference date 2027-01-15 → PC-002 active → 2026-12-26 → 2027-01-25; and activity change to `SRV-HRS` + free zone (category LABOUR_SUPPLY, quota 20%, 151 applies).
- No formula may read a fixed cross-sheet range; `audit_atomic.py` check `B-ranges` fails the build if one appears (cross-sheet ranges must be defined names; 99_INDEX is the only exempt sheet).
- Every table header cell carries an Excel note that states the column, its role (input / formula / reference) and the defined names that read it (`postprocess.add_atom_notes`, 961 notes). `audit_atomic.py` check `O-notes` fails the build if any table header has no note; negative test removed two notes from 15_PAYROLL and the audit reported the two columns.
- Legal citations in `18_LEGAL`: 1,704 rows (includes 177 article-level rows for 11 Minister of Labour implementing decrees of Labour Law 14/2025: 259, 264, 272, 279, 289, 290, 291, 292, 294, 299 and 301; plus 316 of 319 articles of the Social Insurance executive regulation 2437/2021, all 175 remaining articles of Income Tax Law 91/2005, and all 176 articles of its executive regulation 991/2005). `39C_PARAM_EVIDENCE` (tblParamEvidence, 1,898 rows) shows each parameter's cited token, article text and live applicability. Source-text hashes are frozen in `src/data/legal_source_hashes.json` and re-checked by `G-source-hash`; ID contiguity and article-number match are checked by `G-id-contiguity`; citation completeness is checked by `L2-citation-completeness`.
- Standards in `19_STANDARDS`: 61 rows.
- Traceability rows in `tblTraceability`: 1,765 rows (1,704 laws + 61 standards). `39_TRACEABILITY` (tblLegalTraceability, 1,704 rows) carries a filter panel for instrument, parameter and applicability plus a live Filter match column.
- HR function coverage rows in `tblHRFunctions`: 24 rows (implemented / partial with gap).
- Article coverage rows in `tblArticleCoverage`: 298 rows for Labour Law 14/2025.
- Legal citations generated from Labour Law 14/2025: 298 rows (all 298 articles).

## Source Registry

| Source | URL | Type | Workbook Coverage | Gap |
|---|---|---|---|---|
| Egyptian Ministry of Labour – Laws and Legislations | https://www.labour.gov.eg/en/laws-and-legislations | Official Egyptian portal | Partial: Law 14/2025, Law 12/2003, Law 213/2017, Law 148/2019, executive regulations, and 30+ ministerial decisions | Not all portal-listed decisions, agreements, and related laws are cited |
| Egyptian Ministry of Finance – Legislation | https://mof.gov.eg/ar/legislation/laws | Official Egyptian portal | Partial: Income Tax Law 91/2005 and amendment 7/2024 | Tax forms, decisions, and other tax laws are not fully mapped |
| Egyptian Ministry of Social Solidarity – Laws | https://moss.gov.eg/ar-eg/Pages/laws.aspx | Official Egyptian portal | Partial: Child Law 126/2008, Disability Law 10/2018 (all 58 articles) | Other solidarity laws are not mapped |
| Egyptian Data Protection Law 151/2020 and Executive Regulation 816/2025 | https://alhasswalawfirm.com/law-library/law-151-2020 | Legal library (secondary) | 56 article rows: 7 promulgation articles + all 49 body articles, full Arabic text and English abstract | Executive Regulation 816/2025 not yet atom-level mapped |
| Egyptian Labour Law 14/2025 | https://alhasswalawfirm.com/law-library/law-14-2025 (consolidated text; live read 2026-12-20) | Official Egyptian law (text read from a legal library) | 298 citations; 298 article coverage rows (298 of 298 converted); added articles carry their exact rule | No uncovered Labour Law article; newly added rows are marked Secondary source until matched to the Gazette PDF |
| Egyptian Social Insurance Law 148/2019 | https://alhasswalawfirm.com/law-library/law-148-2019 (live read 2026-12-20) | Official Egyptian law (text read from a legal library) | 170 article rows | All 170 articles mapped |
| Egyptian Comprehensive Health Insurance Law 2/2018 | https://alhasswalawfirm.com/law-library/law-2-2018 (live read 2026-12-20) | Official Egyptian law (text read from a legal library) | 67 article rows | All 67 articles mapped |
| ILO Ratifications for Egypt | https://normlex.ilo.org/dyn/nrmlx_en/f?p=NORMLEXPUB:11200:0::NO::P11200_COUNTRY_ID:102915 | International official source | 65 ILO convention rows: all 45 conventions in force for Egypt (8 fundamental, 3 governance, 34 technical, including MLC 2006) with NORMLEX ratification dates and in-force status, plus 18 superseded conventions, C147 (Repealed) and C155 (Not ratified) | All 45 in-force conventions are mapped; denounced, abrogated and superseded instruments are not exhaustively mapped |
| Arab Labour Conventions on Ministry of Labour portal | https://www.labour.gov.eg/en/laws-and-legislations | Official Egyptian portal | 19 Arab conventions cited; ALO publishes ratification years only, so effective dates are neutral year-only values | ALO now lists 21 conventions; conventions 20 and 21 are not cited unless exhaustive ALO coverage is wanted |
| ISO/TC 260 – Human Resource Management | https://www.iso.org/committee/628737/x/catalogue/p/0/u/1/w/0/d/0 | International standard source | 61 standards cited, including the TC 260 metric clusters (24178/24179/30410/30411/30421/30423/30425/30427/30428/30430/30431/30432/30433/30437/30438), ISO 30408, ISO 30439:2026, and 4 Egyptian standards (EOS 9073/2025, 8678/2023, 9077/2025, 9301/2026) | Standards under development (e.g. ISO/CD 30404) are not cited as published; other ISO/EOS standards may remain unmapped |
| Excel 365 / OOXML specification | Microsoft Open Specifications and Open XML SDK references | Software standard source | Structural audit passes in LibreOffice and independent engines | Excel 365 Desktop has not opened and recalculated the file; repair behaviour is not proven |
| Top HR systems (Workday, SAP SuccessFactors, Oracle HCM, UKG, BambooHR) | Vendor documentation and comparison sources | Market reference | SHRM, CIPD, and Mercer are cited | No feature-parity audit against named HR systems is recorded |

## Gaps Only

### Legal Gaps
1. Labour Law 14/2025 has 298 articles; all 298 now carry an article row (298 of 298 converted; no unconverted article remains).
2. Labour Law 12/2003, its amendment 180/2008, Trade Union Law amendment 142/2019, and Law 125/2010 with its executive regulation are cited as repealed; Decisions 264/2025 and 266/2025 were verified against official SIS text. Many ministerial decisions, agreements, and related laws on the Ministry of Labour portal are still not cited. Social Insurance Law 148/2019 has 170 article rows of 170; Comprehensive Health Insurance Law 2/2018 has 67 of 67; Disability Law 10/2018 has 58 of 58.
3. The Ministry of Finance portal lists more tax laws and decisions than are cited.
4. The Ministry of Social Solidarity portal lists more social solidarity laws than are cited.
5. Data Protection Law 151/2020 has 56 article rows (all articles); its Executive Regulation 816/2025 is not yet mapped article by article.
6. The 19 Arab labour conventions on the Ministry of Labour portal are now cited; ALO now lists 21 conventions, so conventions 20 and 21 remain optional.
7. ILO coverage is now 65 rows: all 45 conventions in force for Egypt on NORMLEX (8 fundamental, 3 governance, 34 technical, including MLC 2006), plus 18 superseded conventions, C147 (Repealed; denounced by MLC 2006 on 7 Jun 2025) and C155 (Not ratified; corrected from an earlier wrong 'ratified' row). All 45 in-force conventions are mapped; denounced or abrogated instruments are not exhaustively mapped.

### Standards Gaps
8. 61 standards are now cited with official titles; standards still under development are excluded, and other ISO/EOS standards may remain unmapped.
9. Egyptian standards cited: EOS ES 9074/2025, EOS 9073/2025, EOS 8678/2023, EOS 9077/2025, EOS 9301/2026; the EOS catalogue is not exhaustively mapped.
10. No market feature-parity audit against Workday, SAP SuccessFactors, Oracle HCM, UKG, or BambooHR is recorded.
10a. HR function coverage is documented in `tblHRFunctions` (24 functions): 21 implemented and 3 partial (employee self-service, flexible/remote work, multi-level workflow); gaps such as ATS email integration, machine-readable biometric import, medical-insurance claims and row-level security remain open.

### Excel 365 Gaps
11. The file has not been opened and recalculated in Excel 365 Desktop.
12. Excel Desktop repair behaviour has not been tested after the shared-strings and data-validation formula fixes.

### Audit Boundary
13. Technical checks prove internal consistency only. They do not prove exhaustive coverage of every Egyptian law, decision, standard, market practice, or Excel 365 behaviour.
- Art. 12 annual increment: 12_PAY_HISTORY `tblIncrement` (11 columns) gives every employee completed years, last and next anniversary, live insurable wage, annual increment = ROUND(MAX(ANNUAL_INCREMENT_MIN, ANNUAL_INCREMENT_RATE × insurable), 2) at the POL-001 rate, days to next due, status (OVERDUE when the last anniversary is later than the active pay effective date, DUE within 30 days, CURRENT, INACTIVE), next pay version to add, and current pay effective date. Demo: all active workers read OVERDUE. Guards: V51 rebuilds all 31 rows and statuses; tests T40 and T41.
- Open dependency (now handled): external demo statements in 34_PAY_RECON must be re-tied whenever a policy changes payroll money. They are currently tied to the 2026.1.45 payroll (OT night 80%).
