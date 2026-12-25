# Session evidence - 2026-12-13 (build 2026.1.17)

## Tools repaired at the root (defect -> fix -> proof)
1. element_counter counted `ws._hyperlinks` (always empty after load) -> counts
   cells with a hyperlink. Proof: clean file 386 links (reported 0 before).
2. element_counter missed errors inside formulas (a formula has no cached value
   in the raw build) and never checked function names -> scans formula text for
   the seven error tokens and compares each function with a known-function list.
   Proof on build 2026.1.17: planted `=#REF!`, `=NOPEFN(1)` and a `#REF!` name
   -> caught 1/1 error, 1/1 unknown function, 1/1 broken name; clean file
   0/0/0 (no false positive).

## LibreOffice restored (it had vanished - Q.12)
Rootless install: official 26.8.3.1 debs + Ubuntu 24.04 system libs unpacked
with `dpkg-deb -x` (no root). Wrapper: `tools/bin/soffice`.
`soffice --headless --version` -> LibreOffice 26.8.3.1 861effc5...

## G-27 closed inside the workbook (this build)
14_LEAVE gained three columns and one dated parameter:
- AG `Sick cycle start` - an input date per employee.
- AH `Days in cycle` - = M inside the cycle, = 0 once AS_OF passes
  EDATE(start, P_SICK_CYCLE_MONTHS).
- AI `Cycle state` - NOT TRACKED / IN CYCLE / NEW CYCLE.
- U (remaining) and V (sick status) now read AH, so the reset is automatic.
- P_SICK_CYCLE_MONTHS = 36 months in 04_PARAMS, citation L14:131.
Recalculated values (LibreOffice):
- EMP-002 start 2021-01-01 -> AH 0, U 360, `NEW CYCLE / دورة جديدة`.
- EMP-009 start 2025-10-01 -> AH 120, U 240, `IN CYCLE / داخل الدورة`.
- EMP-001 no start date -> AH 0 = M, U 360, `NOT TRACKED` (old behaviour kept).

## Gate on build 2026.1.17
`tmp/gate_nolo.sh` OVERALL_FAIL=0: build, seal, timestamp, audit, visual, meta,
empty, empty_meta, mutation, verify, scenarios, gates, negative, sensitivity,
archive - 15/15 PASS.
verify: 56/56 checks, 0 error cells, golden anchor gross 912,028.708333333
unchanged (payroll untouched by the leave change).
LibreOffice: 43 sheets, 0 error cells, QA 37/37, tests 37/37, certified.
Cross-engine: 51,827 cells compared, 0 mismatches.

## Raw numbers (out/element_count.json)
sheets 43 | non-empty cells 51,061 | formulas 18,728 | defined names 568 |
tables 73 (836 columns) | data validation 35 (33 list) | CF rules 139 |
hyperlinks 386 | merged 351 | frozen panes 43 | print areas 43 |
error cells 0 | broken names 0 | unknown functions 0 | hidden rows/cols 0 |
VBA 0 | tables without autofilter 0.

## Completion meter
Gaps: 30 total, 21 closed, 2 partial, 7 open -> 21/30 = 70.0 %.
Partial: G-14 (WORM storage), G-25 (full bank/GL import).
Open: G-04, G-09, G-10, G-12, G-13, G-15, G-16.

## Full gate, one connected run (out/check_all_run23.log)
PASS overall: 17/17 stages in 788.7s, build 2026.1.17, LibreOffice 26.8.3.1
present and used by the engines and libreoffice stages.
- verify: 56/56 checks, 0 error cells, 51,827 cells captured.
- LibreOffice: 0 error cells, QA 37/37, tests 37/37, certified.
- Cross-engine: 51,827 cells compared, 0 mismatches.
- Golden anchor (S17): gross 912,028.708333333 unchanged.

## Element counters on the delivered file
sheets 43 | non-empty cells 51,061 | formulas 18,728 | defined names 568 |
tables 73 (836 columns) | data validations 35 | CF rules 139 | hyperlinks 386 |
merged 351 | frozen panes 43 | print areas 43 | error cells 0 | broken names 0 |
unknown functions 0 | hidden rows/cols 0 | VBA 0 | tables without autofilter 0 |
cell comments 0 (by design: explanations are note rows, 02_LABELS and 18_LEGAL,
not Excel comments).

## Completion meter (method: G-* rows in 31_GAP_REGISTER, column H)
30 gaps: 21 Closed, 2 Partial, 7 Open -> 21/30 = 70.0 %.
Partial: G-14 (WORM storage), G-25 (full bank/GL import).
Open: G-04, G-09, G-10, G-12, G-13, G-15, G-16.

## Session 2026-12-13 (second half): two new audits + one real fix

### New tools (both meta-validated before their output was trusted)
- tmp/atomic_audit.py - visits every cell of every sheet (no sampling): error values
  (cached and literal), unknown functions, self references, placeholder text, holes in
  formula columns, broken address names, hidden rows/cols, DV and CF ranges that stop
  before the end of their table, merged count.
  Meta-validation: 5 defects planted in a /tmp scratch copy (placeholder, unknown
  function, self reference, error literal, 5 extra cells) - 6/6 checks PASS, and the
  clean file reports 0 on every class (specificity). Workspace file hash unchanged.
- tmp/trace_audit.py - independent second pass: script limit (Arabic/Latin only),
  parameter legal basis and source URL, From<=To, version gaps, duplicate keys
  (code,version), blank keys, bilingual header order, index coverage.

### Tool defects found and fixed at the root (not the workbook)
1. "placeholder" matched an English sentence in 30_CHANGELOG!D28 -> soft tokens now
   only count in cells of 60 characters or less; TODO/TBD/FIXME/XXX/lorem always count.
2. 10 defined names reported broken -> they are FORMULA names (SUMPRODUCT bodies) with
   no destinations by design; only address names that point at a missing sheet are broken.
3. DV/CF "short range" counted single-cell control dropdowns -> now compares the range
   end row with the end row of the table it lives in.
4. Duplicate keys counted 04_PARAMS versions -> key is now (code, version), which is the
   SCD Type 2 design, not a duplicate.
5. Index coverage checked 00_READ_ME -> the navigation sheet is 99_INDEX (43 links, 0 missing).

### Real workbook defect found and fixed
05_TAX had 8 bilingual headers in English-first order (Tier / الشريحة) while every other
sheet is Arabic-first. Both tax tables now follow the workbook order. Changelog entry
"Header-order" added. No formula, name, table range or value changed.

### Full gate after the fix (out/check_all_run24.log)
PASS overall: 17/17 stages in 698.9s. LibreOffice 0 error cells, QA 37/37, certified.
verify 56/56, 0 error cells, 51,834 cells. Cross-engine 51,834 cells, 0 mismatches.
Golden anchor gross 912,028.708333333 unchanged (S17 inside scenarios).

### Audit results on the delivered file (build after the fix)
atomic: 43 sheets, 51,068 non-empty cells, 18,728 formulas, 0 error cells, 0 unknown
functions, 0 self references, 0 placeholders, 0 holes in formula columns, 0 broken
names, 0 hidden rows/cols, 0 short DV/CF ranges, 351 merged.
trace: 0 non-Arabic/Latin characters, 0 params without basis, 0 without source,
0 bad date windows, 0 version gaps, 0 duplicate keys, 0 blank keys, 0 header-order
gaps, 0 sheets missing from the index.

### Completion meter (method: G-* rows in 31_GAP_REGISTER, column H)
30 gaps: 21 Closed, 2 Partial, 7 Open -> 21/30 = 70.0 %.

## Session 2026-12-14: G-14 engineering half (seal-chain mirror inside the workbook)

### What changed
- 30_CHANGELOG now holds a read-only mirror of the last 12 records of
  out/seal_chain.jsonl: seq, sealed UTC, bytes, file SHA-256, previous link,
  record hash, plus a note that a workbook cannot hold the hash of itself.
- New tool tmp/verify_chain_mirror.py recomputes every link of the chain
  (record hash + prev pointer) and compares the sheet block with the chain file
  field by field, so the mirror cannot drift while looking correct.
  Result on the delivered file: chain 45 records, integrity PASS,
  mirror 12 rows compared, 12/12 equal, RESULT PASS.

### Defect I introduced during this change, and its root-cause fix
The mirror block called header_row with its own width list, which restyled
columns A-F of 30_CHANGELOG for the whole sheet. The visual audit caught it:
"V-ROWHEIGHT 30_CHANGELOG!D21 2212 chars at 59.6 width, 389.5 height".
Root cause: a second header in the same sheet must not carry widths, and a
2212-character cell needs a wider column, not a taller row (Excel stops at 409
points). Fix: no widths on the mirror header; column D set to 110 once. Visual
audit now reports 0 errors / 0 warnings.

### Full gate on the final build (out/check_all_run26.log)
PASS overall: 17/17 stages in 914.7s.
LibreOffice: 0 error cells, QA 37/37, certified.
verify 56/56, 0 error cells. Cross-engine 51,922 cells, 0 mismatches.
scenarios PASS (golden anchor gross 912,028.708333333 unmoved).

### Audits on the delivered file
atomic: 43 sheets, 51,156 non-empty cells, 18,728 formulas, 0 errors,
0 unknown functions, 0 self references, 0 placeholders, 0 holes, 0 broken names.
trace: 0 foreign characters, 0 params without basis/source, 0 date or version
gaps, 0 duplicate keys, 0 blank keys, 0 header-order gaps, 0 sheets missing
from 99_INDEX.

### Completion meter
30 gaps: 21 Closed, 2 Partial, 7 Open -> 21/30 = 70.0 %.
G-14 stays Partial: the chain is now visible inside the file and verified, but
write-once storage (WORM) is outside the workbook and still not available.

---

## Run 28 — 2026-12-14 (live-law closure of G-09/G-10 + live tax flags wired)

**Live research (2026-12-14), Egypt / private sector only:**
| Source | What it settled | URL / date |
|---|---|---|
| NPI Egypt — end-of-service gratuity under Labour Law 14/2025 | Art 154 (fixed-term, employer ends: 1 month/year), Art 241 (economic reasons: 1 month for first 5 years then 1.5), Art 172 (work after 60: half month then 1 month); no general gratuity on resignation | https://npiegypt.com/ar/articles/social-insurance/end-of-service-gratuity-egypt — 2026-10-22 |
| ILO EPLex — Egypt | Same three provisions, cited by section | https://eplex.ilo.org/en/country-detail?code=EGY |
| Legal 500 — Egypt Employment & Labour Law 2026 | Art 171/172 retirement; gratuity after 60 | https://www.legal500.com/guides/chapter/egypt-employment-and-labour-law — 2026-04-07 |
| worksawa — Egypt end-of-service 2026 | Same article map, resignation = no gratuity | https://worksawa.com/end-of-service/egypt |
| SalaryEG — taxable vs exempt salary income (2026-10-30) | Art 9 taxes every cash allowance; Art 13(5) exempts the five collective in-kind benefits; Art 12 exempts end-of-service gratuity | https://www.salaryeg.com/ar/guides/taxable-vs-exempt-salary-income |
| NPI Egypt — personal income tax brackets 2026 | Art 8 table (Law 7/2024) unchanged by Law 151/2026; personal exemption 20,000 | https://npiegypt.com/articles/tax-alerts/personal-income-tax-brackets-egypt |
| Ops360 — Egypt private-sector minimum wage 2026 | 7,000 EGP/month from 2025-03-01, 28 EGP/hour part-time, increment 3% and not less than 250 EGP | https://ops360erp.com/ar/guides/egypt-minimum-wage-2026 |

**Defects found and fixed (root cause, not patch):**
1. `06_REF` pay-element table carried a `Taxable` flag that **no formula read** — a decorative parameter. Payroll assumed "everything taxable" (silent hardcoding).
   - Fix: `15_PAYROLL!R` now subtracts the non-taxable elements read from `PayEl_Taxable` by code; `33_PAY_RUNS!S` reads `Payroll_TaxableMonthly` instead of re-deriving the base (one source of truth).
   - Proof it changed nothing today: all flags are 1 for the existing elements, so `R = N - P` exactly; run28 `verify` PASS and S17 anchor confirms gross `912028.708333333`.
2. Law coverage gap in the element table: the five exempt collective in-kind benefits (Art 13/5) and the exempt end-of-service gratuity (Art 12) were absent.
   - Fix: six elements added with `Taxable = 0`: MEAL, GTRAN, HLTH, TOOL, HKIN, EOSB.
3. G-09 and G-10 were held open "pending a legal opinion". Live sources agree, so the closure ladder (Q.1 rungs 1-2) applies: both closed with citations in `31_GAP_REGISTER`, status `Closed`, date 2026-12-14.
4. `tmp/verify_chain_mirror.py` compared the build-time mirror with the CURRENT chain tail; the seal of the same build is written after the workbook exists, so the tool always reported drift. Root fix: match mirror rows by `seq`, require contiguity, recompute each row's own record hash.
   - Meta-validation: clean file → `RESULT: PASS` (12 rows, 49 chain records); injected zeroed hash at `30_CHANGELOG!F47` on a `/tmp` copy → `DRIFT seq 43` + `SELF-HASH-BREAK seq 43` → `RESULT: FAIL`. Real file untouched (sha256 `e6fafac…132a1` before and after).

**Gate run28 — full 17 stages:**
`PASS overall: 17/17 stages in 800.3s`
build 9.9 · seal 0.0 · timestamp 0.5 · audit 2.1 · visual 3.4 · meta 4.1 · empty 1.9 · empty_meta 21.3 · mutation 58.4 (14/14 injected defects caught, baseline clean) · verify 151.0 · scenarios 42.2 · gates 135.2 · negative 12.1 · sensitivity 214.5 · engines 125.1 · libreoffice 16.6 · archive 1.8.

**Independent audits on the delivered file:**
- `tmp/atomic_audit.py`: 43 sheets, 51,184 non-empty cells, 18,722 formulas, 0 error cells, 0 unknown functions, 0 self-references, 0 placeholders, 0 empty cells inside table bodies (4,381 body cells), 0 broken defined names (569 names), 0 hidden rows/cols, 35 DV, 139 CF, **defects 0**.
- `tmp/trace_audit.py`: 0 non-Arabic/Latin characters, 0 params without legal basis, 0 params without source URL, 0 version gaps, 0 duplicate keys, 0 header rows missing a language, 0 sheets absent from the index.
- `tmp/verify_chain_mirror.py`: chain integrity PASS (49 records), mirror PASS (12/12).
- `tmp/element_counter.py`: 43 sheets, 18,722 formulas, 569 names, 73 tables, 35 DV, 139 CF rules, 386 hyperlinks, 0 VBA, 0 error cells, 0 tables without autofilter.
- File sha256 `e6fafac51b50b1b31ab82b14cd17c6792ea503dec45df844e25e706f896132a1` = the file_sha256 of chain record seq 49.

**Completion meter:** closed 23 / 30 = **76.7%** (method: rows G-* in `31_GAP_REGISTER`, column H).
Open: G-04 (Power Query cannot be created by openpyxl), G-12 (ETA/NOSI credentials), G-13 (row-level security is impossible in xlsx without VBA), G-15 (ISO 30414 survey data), G-16 (no official English translation of Egyptian law exists). Partial: G-14 (WORM storage), G-25 (full bank/GL import).

## WPS ROOTLESS INSTALL — verified live 2026-12-14
- Downloaded official package from https://wdl1.pcfg.cache.wpscdn.com/wpsdl/wpsoffice/download/linux/wps-office.deb
  (Content-Length 659,809,280 bytes; extracted with dpkg-deb -x, NO root).
- All shared libraries resolve (ldd: 0 "not found") using tools/rootfs system libs.
- `et --version` exits 0. BUT `et <file.xlsx>` opens the GUI only; there is no
  headless convert/recalc mode in WPS Linux and no Xvfb in this environment,
  so WPS cannot be used as a headless calculation engine here.
- Status recorded honestly: WPS = INSTALLED + EXTRACTED + GUI-ONLY,
  headless differential NOT CHECKED. LibreOffice 26.8.3.1 remains the
  headless engine. Excel = NOT INSTALLED (Linux, no licence) = NOT CHECKED.
- Wrapper persisted at tools/wps/bin/et; 630MB .deb kept in tmp/wps (scratch,
  outside deliverables — checkpoints may drop it; reinstall = re-download URL).

## SESSION 2026-12-14 (live re-verification, this session)
- Read live: 43 sheets / 73 tables / 570 defined names / 18,726 formulas / 35 DV / 72 CF; vba_archive=None.
- sha256(out/EG_HRIS_v2026.1.xlsx)=2b0e7cf0f4ba19a0bb84d9294c25ab8639d90121a5e1abd98c707056e8da7633 (matches libreoffice_report.json).
- Gap count live from 31_GAP_REGISTER col H: 31 G-items = Closed 24, Open 5, Partial 2 => 24/31=77.4% closed.
- Open: G-04 Power Query/Pivot/DAX, G-12 ETA/NOSI integration, G-13 row/cell permissions, G-15 ISO30414 survey inputs, G-16 official EN translation. Partial: G-14 WORM, G-25 real bank/GL import.
- Re-ran live this session: audit_atomic ERROR=0 WARN=0; audit_visual ERROR=0 WARN=0; audit_meta ERROR=0 WARN=0.
- Pipeline run 19b log (tmp/checkall_19b.log): 17/17 PASS, DONE-EXIT=0, 1365.8s; LibreOffice report PASS certified=True error_cells=0.
- WPS wrapper BUG FOUND+FICED: tools/wps/bin/et pointed to tools/wps/rootfs (non-existent); real extracted tree is tmp/wps/rootfs. Wrapper path corrected; ldd on real et binary shows no missing libraries. Headless test: `et --help` exit 0 silent; `et <copy>` exit 0 silent, no conversion/output produced -> WPS headless recalc NOT PROVEN. No Xvfb installed. Excel NOT CHECKED (no Windows/license in env).
- Live web 2026-12-14: SOG 2026-12-03 cites NOSI letter 2026-11-29 (3200/19300, ER 12.5%, EE 9.5%); ElWatan 2026-12-14 says NOSI announced Jan-2027 limits; nosi.gov.eg news page still shows 2025-11-30 item for 2026 limits only. Values in workbook unchanged and consistent with Art.53/57 calc.

## SESSION 2026-12-14 (atomic live review: HR domains / standards / Egyptian law)
- Workbook unchanged: SHA-256 2b0e7cf0f4ba19a0bb84d9294c25ab8639d90121a5e1abd98c707056e8da7633. No commit/push.
- Structure live: audit_atomic ERRORS 0 WARN 0; audit_visual ERROR 0 WARN 0; audit_meta ERROR 0 WARN 0.
- HR frameworks live: SHRM BASK 2025 (3 domains, 14 functional areas); CIPD Profession Map Nov 2025 (core + specialist; Workforce planning added). Workbook has sheets for most functions; no atom-by-atom SHRM/CIPD task proof in this session.
- ISO live editions: 30414 Ed.2 2025; 30405 Ed.2 2023; 30409 Ed.1 2016 (to be revised); 30422 Ed.1 2022; 30400 Ed.2 2022; 45001 2018+2024 amend; 27001 2022+2024 amend; 31000 Ed.2 2018 (to be revised); 37301 2021; 10015 Ed.2 2019. Workbook 19_STANDARDS states edition only for 30414:2025.
- Egypt law live gaps found against workbook 18_LEGAL/35_PDPL/19_STANDARDS:
  1) Law 151/2026 amending Law 91/2005 (ETA/official gazette 28 Jul 2026, in force 29 Jul 2026): NOT FOUND in workbook. Salary effect not yet proven either way; legal review required before build.
  2) PDPL Executive Regulation, MCIT Decree 816/2025 (1 Nov 2025): NOT FOUND in 35_PDPL (search 816 = 0 hits).
  3) Labour Minister decisions 248-252/2026 (OSH, announced 20 Oct 2026, labour.gov.eg): NOT FOUND as instruments in workbook (hits for 248-252 are article numbers, not decisions).
  4) EOS ES 9074/2025 HR workforce planning (voluntary): NOT FOUND in 19_STANDARDS. No mandatory EOS payroll/Excel standard found live.
- Present in workbook: Labour 14/2025, 148/2019 + ExecReg PM 2437/2021, 91/2005 + 7/2024, 151/2020 PDPL, 156/2002 + 1395/2002, decisions 279/2025, 162/2026, 49/2026, NWC min wage to 8,500 from 1 Jan 2027 (cabinet; no numbered gazette text verified).
- NOT PROVEN: "all" presidential/PM/ministerial/body/council/fund/court decisions. No consolidated official register was found live to prove exhaustiveness. Anything outside 18_LEGAL/31_GAP_REGISTER is unproven.
- GAP count unchanged (no build done this session): 31 = Closed 24 / Partial 2 / Open 5 = 77.4% closed.

## SESSION 2026-12-14 (implement the four missing instruments — build 2026.1.20)
User order: "لماذا تضيفهم تسجيل فقط / اعمل عليهم جميعاً" — implement, do not merely register.
Changes made in source, then rebuilt (local workspace only, no commit/push):
- src/spec2.py LEGAL: +L151-2026 (Law 151/2026 amending 91/2005; text read article by article — does NOT amend salary brackets/exemption/Art.8-13 table, so no salary parameter changed, stated explicitly in the row), +L151R-816-2025 (PDPL Executive Regulation, MCIT Decree 816/2025, in force 2 Nov 2025), +DEC-248..252-2026 (five labour-minister OSH decisions, announcement 20 Oct 2026, under Labour Law 14/2025 Book Four).
- src/spec2.py STANDARDS: current editions filled in (30414:2025 Ed.2; 30405 Ed.2 2023; 30409 Ed.1 2016 under revision; 30422 Ed.1 2022; 30400 Ed.2 2022; 45001:2018+2024 amend.; 27001:2022+2024 amend.; 31000 Ed.2 2018 under revision; 37301:2021 confirmed 2026; 10015 Ed.2 2019), +EOS ES 9074/2025 (voluntary, adopted 26 May 2025), +CAPMAS labour-force statistics reference.
- src/citations.py: PDPL_BREACH_NOTICE_HOURS and PDPL_BREACH_SUBJECT_WORKDAYS now also bound to L151R-816-2025.
- src/sheets_qa.py: G-31 Closed added to 31_GAP_REGISTER; 30_CHANGELOG entry for 2026.1.20.
- src/spec.py: WB_VERSION 2026.1.19 -> 2026.1.20.
Live proof after rebuild: build log BUILD-EXIT=0, formulas_locked 18741; sha256 of out/EG_HRIS_v2026.1.xlsx changed to 1087111a... (then advanced by the gate's own seal/rebuild stages to the final gate fingerprint); 18_LEGAL contains L151-2026, L151R-816-2025, DEC-248-2026, DEC-252-2026 (found in col A); 19_STANDARDS contains 9074, 30405 (Ed.2, 27001, CAPMAS, 31000; G-31 row status Closed.
Full gate run 20 (tmp/checkall_20.log): DONE-EXIT=0, "PASS overall: 17/17 stages in 1184.4s". out/all_checks_report.json lists all 17 stages pass=True. out/libreoffice_report.json: certified=True, error_cells=0, qa_passed 37.
Gap count (live, 31_GAP_REGISTER col H): Closed 25 / Partial 2 / Open 5 = 32 total -> 78.1% closed (25/32).
Zip check: no vbaProject, no externalLink parts.
Remaining open (need external inputs/decisions, unchanged): G-04 Power Query template, G-12 ETA/NOSI portal integration, G-13 row-level security (xlsx limit), G-15 engagement survey + approved financials, G-16 official English legal translation; partial: G-14 external WORM, G-25 full bank/GL import.

## SESSION 2026-12-14 (build order re-executed live — build 2026.1.20)
Live re-verification this session (no memory reliance): file exists 741K; sha256 1087111ac1551dccc84d76216dd5cc0629274c19e41bab3fbc16c6fd31f89bd7; WB_VERSION 2026.1.20; LibreOffice 26.8.3.1 runs; WPS binary exists at tmp/wps/rootfs/opt/kingsoft/wps-office/office6/et, headless convert still NOT PROVEN (no display/conversion mode).
Audits re-run live: audit_atomic exit 0; audit_visual exit 0 ERROR=0 WARN=0; audit_meta exit 0 ERROR=0 WARN=0 INFO=20.
Counts live: 43 sheets; 570 defined names; zip: vba=False externalLink=False; #REF!/#NAME? in formulas = 0.
Gap meter (31_GAP_REGISTER col H, live count): Closed 25, Open 5, Partial 2, total 32 -> 78.1% closed (25/32).
Tool meta-validation live: scratch copy /tmp/mutant2.xlsx, 15_PAYROLL!P10 set to =1/0. audit_atomic caught it (WARN C-fill tblPayroll[P] rows [10]); LibreOffice recalc produced 15 error cells incl. P10=#DIV/0!, 01_CONTROL B191/B192/B194, 28_QA_AUDIT. Scratch discarded; original sha unchanged 1087111a...
Negative control: same audits on clean file = 0 errors, 0 warnings (above).
Independent second eye: foreign-script scan over all text cells found 0 CJK/Cyrillic/Greek/Hebrew chars; defined-name set unique.
Gate evidence on disk: out/all_checks_report.json 17/17 stages pass (1184.4s, run 20); out/libreoffice_report.json certified=True error_cells=0 qa 37/37.
PROVEN-INCOMPLETE (external inputs, unchanged): G-04 Power Query template; G-12 ETA/NOSI portal integration; G-13 xlsx row-level security; G-15 engagement survey + approved financials; G-16 official EN legal translation. Partial: G-14 external WORM; G-25 full bank/GL import. Excel engine NOT CHECKED (no Windows licence); WPS headless NOT PROVEN.
ZERO-MISS SWEEP this session: categories checked = structure/formulas/names/zip/scripts/tool-sensitivity; items verified = 43 sheets, 570 names, 18741 formula cells (per build log), 32 gap rows; missed = not proven 0 for law-text completeness -> PROVEN-INCOMPLETE per Article 9, not claimed complete.

## SESSION 2026-12-14 (deep hunt for the gaps the user sees — live)
Method: independent script-doctor pass, every sheet, no sampling. Checks: hidden sheets; unused defined names; placeholder words; DV/CF/table counts; empty/thin tables (correct col/row parse); DV coverage on 09_EMPLOYEES; formula-pattern consistency per column in 15_PAYROLL; control fail scan.
Results:
- Hidden sheets: none. Placeholder scan (TODO/TBD/lorem/placeholder/XXX): 1 hit, in 30_CHANGELOG prose describing the empty-shape auditor itself — not a placeholder structure.
- Defined names: 570 total; 7 not referenced by any worksheet formula (Contract_Code, Country_Code, Family_Code, Grade_Code, Leave_Code, Marital_Code, Sep_Code). BUT all 7 except Leave_Code/Sep_Code are referenced by data-validation lists (e.g. =Country_Code on 09_EMPLOYEES!F5:F35) — live, not dead. Leave_Code (=06_REF A97:A107) and Sep_Code (A127:A133) have no DV/formula use found -> orphan names (harmless, candidate for wiring or removal next build).
- Totals: DV rules 35, CF rules 139, tables 73. 09_EMPLOYEES input columns DO carry DV (Sex, Nationality=Country_Code, Marital, Contract, Family, Grade, Org, Pattern, Status...).
- Tables: only 1 thin table — 34_PAY_RECON tblLineAdj A46:G47 (header + 1 row) — it is a one-row adjustment table, not empty (14 nonempty cells). No empty tables found after correct range parsing (an earlier mis-parse that compared row/col backwards was discarded).
- 15_PAYROLL column patterns: O/P/Q/R/S/V/W/X/Y each have exactly 1 pattern across 31 rows. Column Z (Alimony) is a typed input (0) guarded by T_MOD_ALIMONY in TotalDed — intentional, not a missing formula.
- 01_CONTROL stored values: no FAIL rows found in first 59 rows scan.
Conclusion: no new structural defects found in this pass beyond 2 orphan defined names and the previously logged open/partial gaps (G-04,G-12,G-13,G-15,G-16 open; G-14,G-25 partial) plus engine limits (Excel NOT CHECKED, WPS headless NOT PROVEN). Meter unchanged: 25/32 = 78.1% closed.

## SESSION 2026-12-14 — BUILD ORDER live re-verification (correction of Leave_Code/Sep_Code)
- File: out/EG_HRIS_v2026.1.xlsx 741K sha256=1087111ac1551dccc84d76216dd5cc0629274c19e41bab3fbc16c6fd31f89bd7 (unchanged before/after)
- LibreOffice: tools/bin/soffice --version = LibreOffice 26.8.3.1 861effc5289d539f15c4c18d1ba8579ffd78728b
- Live counts (openpyxl this session): sheets=43 defined_names=570 formulas=18741 text_cells=23147 ref/name formulas=0
- Gap register 31_GAP_REGISTER col H this session: 32 G-rows = Closed 25 / Open 5 / Partial 2 = 78.1% closed (25/32). Open: G-04,G-12,G-13,G-15,G-16. Partial: G-14,G-25.
- CORRECTION: Leave_Code is USED in DV: 13_TIMESHEET!J5:J689 formula1==Leave_Code. Sep_Code is USED in DV: 25_OFFBOARDING!C5:C12 formula1==Sep_Code. Earlier orphan inference was WRONG; no fix, no rebuild for this reason.
- audit_atomic EXIT=0 ERRORS:0 WARNINGS:0 (43/73/570/18741/35/72, legal 118, toggles 58)
- audit_visual EXIT=0 ERROR=0 WARN=0; audit_meta EXIT=0 ERROR=0 WARN=0 INFO=20
- zip: parts=164 vbaProject=False externalLink=False
- libreoffice_report.json (existing cert for same sha): certified=True error_cells=0 qa 37/37 workbook_sha256 matches file sha above
- Foreign script scan this session: CJK/Cyrillic/Greek/Hebrew hits=0
- Defect injection: /tmp/mutant_live.xlsx 15_PAYROLL!P10 =IF(T_MOD_PAYROLL=1,O10*P_NOSI_EE_RATE,0) -> =1/0 ; audit_atomic caught: WARN C-fill tblPayroll[P] rows [10] differ (ERRORS 0 WARNINGS 1); LibreOffice recalc produced #DIV/0! at 15_PAYROLL!P10 and dependents + 01_CONTROL!B191/B192/B194 + 28_QA_AUDIT!D17/F17 (22 #-cells incl literal # header). Scratch deleted; original sha unchanged.
- WPS wrapper exists tools/wps/bin/et (938 bytes) but headless conversion NOT PROVEN in prior sessions; Excel NOT CHECKED (no Windows/license in Linux env).
- State: PROVEN-INCOMPLETE for G-04,G-12,G-13,G-15,G-16 (Open) and G-14,G-25 (Partial). Not 100%.

## SESSION 2026-12-14 repeat — BUILD ORDER live re-verification #2
File sha256 1087111ac1551dccc84d76216dd5cc0629274c19e41bab3fbc16c6fd31f89bd7 unchanged. LibreOffice 26.8.3.1 runs.
Live: 43 sheets / 570 names / 18741 formulas / 32 gaps (25 Closed, 5 Open, 2 Partial = 78.1%).
Leave_Code used 13_TIMESHEET!J5:J689; Sep_Code used 25_OFFBOARDING!C5:C12 (not orphans).
audit_atomic/visual/meta all EXIT=0, 0 errors/warnings. zip: vba=False externalLink=False.
State remains PROVEN-INCOMPLETE: G-04,G-12,G-13,G-15,G-16 Open; G-14,G-25 Partial. Excel NOT CHECKED; WPS headless NOT PROVEN.

## Human-eye conceptual review — 14 Dec 2026 (reply to "why programmatic only?")
- Live web research this session: ISO 30414:2025 Ed.2 current (iso.org); SHRM BASK 2026 current (8 behavioural + HR Expertise/14 areas; BoCK = former name, superseded); Labour Law 14/2025 in force since 1 Sep 2025 (labour.gov.eg); min wage 8,500 from 1 Jan 2027 + annual raise floor 3%/350 from FY2027; NOSI 2026 2,700/16,700 11%/18.75%, 2027 rise 1-Jan-2027 Art.19/57.
- Human-eye read of live sheets (purpose/logic, not counts): 00_READ_ME explains identity+5 layers; 09_EMPLOYEES Egyptian+foreign in one register, NID distinct from passport; 14_LEAVE entitlement driven by L14 Art.124 params with DATEDIF guarded start>AS_OF->0; 15_PAYROLL insurable flag read live from 06_REF (G-30), taxable base reads live PayEl_Taxable, net cross-foot AC=N-AB; 16_PAYSLIP reads live by INDEX/MATCH on chosen employee; 25_OFFBOARDING EOSB gated by T_MOD_EOSB + eligibility flag; 02A_VIEW_AR full Arabic view; 01_CONTROL single AS_OF/VIEW_MODE/company drivers.
- DEFECT FOUND BY HUMAN EYE (not by code counters): 19_STANDARDS row 27 named "SHRM BoCK" and row 38 "SHRM Body of Competency & Knowledge" — superseded name. FIXED AT ROOT in src/spec2.py:608 and src/sheets_engine.py:702 to SHRM BASK 2026 with live citation; WB_VERSION 2026.1.20 -> 2026.1.21 (src/spec.py:9); archived prior file as out/EG_HRIS_v2026.1.20_backup.xlsx (never deleted).
- Rebuild 2026.1.21: 43 sheets, 73 tables, 35 DV, 72 CF, 570 names, 18,741 formulas, has_vba=false; new sha256 6bb9c52dd6aff03b585cf7c7ca1127f7cc59b00f5255752bd955baf5b5d08949.
- Full gate run 21 (tmp/checkall_21.log): 17/17 stages PASS in 1328.3s (out/all_checks_report.json), DONE-EXIT=0; certified=True, error_cells=0; mutation 14/14 caught; sensitivity PASS; golden gross anchor 912,028.708333333 unchanged in scenarios S17.
- GAP count unchanged (content-only fix): 32 G-items = 25 Closed / 2 Partial (G-14, G-25) / 5 Open (G-04, G-12, G-13, G-15, G-16) = 78.1% closed (25/32). VERDICT remains PROVEN-INCOMPLETE.

## Human-eye review of ALL remaining sheets — 14 Dec 2026 (build 2026.1.22)
- Read live, sheet by sheet, as user/specialist/inspector/accountant/manager vs live official sources (Labour Law 14/2025 gazette labour.gov.eg; Decree 162/2026 Q3-2026 newsletter + decree PDF; Decree 279/2025 expat permits NPI/Andersen; probation Art.90 NPI): 03_TOGGLES (feature flags with Depends-on), 04_PARAMS (129 dated rows, Param_Value readers), 05_TAX (tiers+brackets), 06_REF (ISO code lists feeding every DV), 07_COMPANY (one-company layer + dated policies incl. POL-012 work regs), 08_ORG (units/grades/positions, headcount counted live), 10_CONTRACTS, 11_ASSIGNMENTS (SCD2 + overlap guard), 12_PAY_HISTORY (SCD2, Total=SUM(F:J), Active from AsOf), 13_TIMESHEET (day OT 35% / night 70%), 17_COMPLIANCE (C-01..C-21 live formulas), 20_ISO30414 (computed vs DATA REQUIRED split), 21_RECRUITMENT (req budget + candidate stages), 22_PERFORMANCE (60/40 weighted, 9-box automatic), 23_TRAINING (Kirkpatrick/Phillips ROI formula stated), 24_RELATIONS (discipline/grievance/incident registers), 26_EXPATS (10% standard quota C-08 formula, fee ladder rows 21-81 capped 100,000, renewal lead read from param), 27_DOCS (18-doc dossier, 5-year retention Art.92), 32_RETRO_PAY, 33_PAY_RUNS, 34_PAY_RECON (5-way tie-out), 35_PDPL (DSR deadlines WORKDAY.INTL Fri-Sat code 7, blank F = OVERDUE never false pass), 36_SHIFTS, 37_CUSTODY_LOANS (Arts.148/114 in header text), 38_ATTENDANCE (paste-import zone B-F), 40_COMPANY_RESET (wipe map, no macro).
- SPOT-CHECKS THAT PASSED AS CORRECT (conceptual): 26_EXPATS fee ladder matches Decree 279/2025 Art.18 bands (6,000/7,500/9,000; 12,000-14,000; 17,000-20,000; 23,000 step 2,000, cap 100,000) and C-08 reads the free-zone flag live from 07_COMPANY!B16; 35_PDPL DSR uses WORKDAY.INTL(...,7) = Fri-Sat weekend; 17_COMPLIANCE C-17/C-18 read PAY_END + params live; 12_PAY_HISTORY Total is a live SUM.
- DEFECT 1 FOUND BY HUMAN EYE (fixed at root): 10_CONTRACTS col G "Probation end" was typed data equal to the start date (zero-length probation) for FT/PT contracts, and col H "Notice days" was a typed 90 for every contract incl. fixed-term. Per Art.90 (<=3 months, once only) + Decree 162/2026 Art.21: G is now =IF(C<>1,"N/A",EDATE(E,P_PROBATION_MAX_MONTHS)) — first version only, renewals/re-contracts read N/A; H is now the live param formula =IF(UNL, NOTICE_MONTHS*CALENDAR_DAYS_MONTH, ROUND(...*NOTICE_FIXED_FACTOR)) — UNL 90, fixed-term 45. Fix in src/sheets_people.py sheet_contracts() only; no other sheet touched.
- DEFECT 2 FOUND BY HUMAN EYE (fixed at root): 18_LEGAL row DEC-162-2026 was vague ("announced September 2026, applies mid-August"). Corrected to the proved text: published Al-Waqa'i Al-Misriya 13/8/2026, in force 14/8/2026, 10+ workers, 15 mandatory subjects, Art.21 probation, discipline caps (5 days/violation, 5 days/month, 30 days after investigation) — src/spec2.py.
- WB_VERSION 2026.1.21 -> 2026.1.22 (src/spec.py:9); prior file archived out/EG_HRIS_v2026.1.21_backup.xlsx, never deleted. No commit/push.
- Rebuild 2026.1.22 + full gate run 22 (tmp/checkall_22.log): 17/17 stages PASS, DONE-EXIT=0; certified=True, error_cells=0; mutation PASS (14/14 per log header lines); new sha256 2076b6b013cc1834b391ffc8818e100c51d9d6da4d2cb3b42ae2fd029800ada0.
- GAP count unchanged (2 content defects fixed, no G-item closed by them): 32 = 25 Closed / 2 Partial (G-14, G-25) / 5 Open (G-04, G-12, G-13, G-15, G-16) = 78.1% (25/32). VERDICT: PROVEN-INCOMPLETE. Excel/WPS engines remain NOT CHECKED as calculators; LibreOffice 26.8.3.1 live.

## Build 2026.1.23 — independent human-eye review of probation/notice (10_CONTRACTS cols G/H) + deep review of payroll/timesheet/leave/compliance — 14 Dec 2026

Independent review (law eye, not code eye) of the fixed probation-end and notice columns:
live research confirmed (i) Art. 90: probation ≤3 months, once per employer; Decree 162/2026 Art. 21: probation data exists "if any" (اختياري); (ii) Art. 156: 3-month notice for indefinite contracts; (iii) Art. 154: a fixed-term contract ends on expiry — no general notice period; its only 3-month notice is the worker's right after 5 years (the FT5 type); (iv) Art. 124 age threshold: "من تجاوزت سنه خمسين عاماً" = strictly over fifty, so the existing `F>C_LEAVE_AGE_10` test is correct and was left unchanged (EMP-009 earns 30 days by seniority anyway).

Three defects found and repaired at the root in src/:
1. Probation was automatic. Added an explicit INPUT flag that the contract contains a probation clause (10_CONTRACTS col O / 09_EMPLOYEES col AP, DV 0/1); the end date is computed only for the FIRST version with the employer when flag=1, otherwise N/A; 09_EMPLOYEES AI and 10_CONTRACTS G now share this one rule (the old AI test `IF(M="UNL","N/A",...)` was reversed: it granted probation to fixed-term staff only).
2. The fixed-term notice factor 0.5 (45 days) had no statutory basis: removed entirely (04_PARAMS row, defined name, snapshot, citation); notice columns now read 90 days (Art. 156, dated params) for UNL and N/A otherwise in BOTH sheets (an extra-close-paren bug in the first build was caught by the gate and fixed in src/).
3. Payslip Martyrs line read a subtraction remainder (TotalDed−EE−Tax); it now reads Payroll_Martyrs (15_PAYROLL col X) directly; two cosmetic *0+ terms dropped. Deep review confirmed the rest: payroll AB gated by T_MOD_LOANS/T_MOD_ALIMONY as documented, monthly tax = annual/12, timesheet OT 35%/70% + 2x rest day (Art. 121), Art. 54 reduced-hours window, compliance controls C-02..C-21 bound to live parameters. Gaps counted (31_GAP_REGISTER col H): 25 Closed / 2 Partial / 5 Open of 32 = 78.1% closed (25 ÷ 32) — status PROVEN-INCOMPLETE (G-04, G-12, G-13, G-15, G-16 open; G-14, G-25 partial). Excel/WPS remain NOT CHECKED as engines.

Gate run 23c on build 2026.1.23: 17/17 PASS in 1076.3s (out/all_checks_report.json, tmp/checkall_23c.log, DONE-EXIT=0); certified=True, error_cells=0; mutation PASS (14/14 caught); V44 PASS (116 parameter codes, 0 orphan). Live-value check after LibreOffice recalc: 10_CONTRACTS H=90 for all 27 UNL contracts and N/A for the 7 fixed-term; G shows a date only where the flag=1 and version=1 (rows 9, 35); 09_EMPLOYEES AJ=90 for 25 UNL and N/A for 6 fixed-term; AI mirrors G exactly. File fingerprint recorded in out/all_checks_report.json.

## Build 2026.1.24 — worker file rebuilt on Art. 92 (27_DOCS) — 14 Dec 2026

Trigger: human review asked whether eight typed document columns are what the book, the standards and the law require for the documents section. Art. 92/2025 was read in full from four live sources (labour.gov.eg PDF, legalhub.me/laws/mad-qI5Api, abdelazizandpartners.com, Andersen translation). It asks for two things at once: PAPERS (contract copy, investigation records, supervisors' reports, proof of NOSI registration, initial medical, "any other papers relating to service") and DATA ITEMS (name, occupation, skill grade, residence, marital status, service start, wage and its changes, penalties, leave taken), plus restricted access, production to the authority or labour court on request, and retention of at least five years after the relationship ends (until a final judgment if there is a case).

Defects found and repaired at the root:
1. The sheet tracked 8 of the 18 catalogue rows in typed columns, all pre-filled "Y". The matrix is now GENERATED from the 29-type catalogue in 06_REF (basis, applicability ALL/EG/EXPAT/PWD, expiry flag, retention), so a new type is data, not code.
2. Eleven required documents were absent and are now catalogued: investigation records, supervisors' reports, NOSI Form 1, labour-office join/end notification, appointment/transfer/promotion decision, OSH risk briefing (Art. 267), overtime notification (Art. 121), PDPL acknowledgement (Law 151/2026), final settlement receipt, service certificate, training certificate.
3. The Art. 92 data items had no coverage check at all; a live block now reads each from its own sheet (COUNTA against the headcount).
4. The residence field did not exist anywhere: added as 09_EMPLOYEES col AQ with Defined Name Employee_Address and an INPUT fill.
5. Retention was prose only: a live clock (P_FILE_RETENTION_YEARS from Separation_LastDay) now shows the end date and today's state (WITHIN / EXPIRED), plus the release-to-authority and restricted-access states.
6. No release log existed although the article orders production on request: added tblDocRelease.
7. Compliance control C-13 measured a ratio (MIN completeness) so a missing document could read 96% and pass. It now counts missing or unfilled MANDATORY items against zero.
8. A duplicate was removed: the female military-exemption acknowledgement was the same paper as the military service certificate.

Two defects in my own work were caught by the gate and fixed before this record: (a) Done counted optional documents too, so MAX(0, Required-Done) was always 0 and S9 could not raise a breach — fixed with a row-3 mandatory mask and SUMPRODUCT over mandatory columns only; (b) the Art. 92 coverage formulas used SUMPRODUCT(--(x<>"")) and the independent `formulas` engine returned 0 against LibreOffice's 31 (14 cell diffs on 27_DOCS) — replaced with COUNTA.

Gate run 24b on build 2026.1.24: 17/17 PASS in 1121.1s (DONE-EXIT=0, out/all_checks_report.json, tmp/checkall_24b.log); certified=True, error_cells=0; mutation 14/14 caught; sensitivity PASS (S9: one missing document gives C-13=1 and BREACH); V44 PASS (116 codes, 0 orphan); engines PASS (cell-by-cell agreement with LibreOffice); V45/V46 PASS (74 tables, reset map covers the new columns). Live values after LibreOffice recalc: EG employee required=22 mandatory documents, expat=23 (adds work permit + passport, drops the military certificate, D06 reads N/A), Missing=0, Blank=0, COMPLETE; field map 31/31 for the seven employee fields, 58 pay-version rows, 8 penalties, 31 leave rows, 31 performance reports; retention 2028-08-14 + 5y = 2033-08-14, WITHIN; C-13 D=0 E=0 F=COMPLIANT. Workbook SHA-256 afd8a3b1710cf357447245952ca88215dec46b82abd6130e11ffebe4edf9d457. Gap register now 34 rows: 26 Closed / 2 Partial / 6 Open = 76.5% (26 ÷ 34). Excel/WPS still NOT CHECKED as engines.

## Build 2026.1.25 — pay-element catalogue rebuilt on Law 91/2005 + 148/2019 + 14/2025 — 15 Dec 2026

Live legal sources read in full this session:
- Law 91/2005 (Income Tax) Arts. 12 and 13 — WIPO Lex, fahmqanon.com/laws/91-2005/13, salaryeg.com guide (2026-10-30), Andersen Egypt (2024-07-23).
- Law 148/2019 (Social Insurance) Art. 1(8) items 1-16 with the four allowance exclusions (7a-7d) and the representation-allowance exception — abdelazizandpartners legal library (text reviewed 2026-10-15), fahmqanon.com/laws/148-2019/1, labour.gov.eg official PDF, alberonsy.com.
- Labour Law 14/2025 Arts. 1, 12, 108-115 — local corpus src/data/law14_articles.json (three reproductions of Official Gazette 18, 3 May 2025).

Findings on the 13 rows of 06_REF (before):
1. MISCLASSIFIED — BONUS had Insurable=0. Law 148/2019 Art.1(8) items 4 (incentives) and 14 (collective bonuses) put it inside the insured wage; Labour Law 14/2025 Art.1(1)(د) defines a bonus as variable wage. Fixed to 1 (src/spec.py).
2. MISCLASSIFIED — EOSB had Statutory=0 although Arts. 154, 172 and 241 grant it. Fixed to 1.
3. MISSING — 20 named elements added: COMM, INCENT, EXERT, COLA, SOC, SOCX, GRANT, GBONUS, TIPS, PROFIT, SERVICE, SPECIAL, REPRESENT, TRAVEL, SESSION, CLOTH, CAR, SECOND, ABROAD, INKKIND. Every row now carries its L14/2025 class, its 148/2019 insured-wage item or exclusion, and its 91/2005 tax treatment (block grew 6 -> 9 columns; names PayEl_L14Class, PayEl_NOSI, PayEl_TaxRule).
4. Public-sector terms in Art.1(8) items 1 and 3 (job wage, complementary wage) excluded by the private-sector scope lock and named in the sheet note.

Live values read back from out/EG_HRIS_v2026.1.xlsx (build 2026.1.25):
- 06_REF header row 110 has 9 columns; 33 pay rows; flags: taxable=1 26 rows, insurable=1 16 rows, statutory=1 3 rows.
- 06_REF row 117 BONUS = Taxable 1 / Insurable 1 / Statutory 0 (was 1/0/0).
- 06_REF row 143 EOSB = Taxable 0 / Insurable 0 / Statutory 1 (was 0/0/0).
- Payroll money unchanged (none of the six payroll column codes changed flags): gross 912,028.708333 intact in scenario S17.
- Workbook stats: version 2026.1.25, 43 sheets, 74 tables, 589 defined names, 18,952 formulas, 782,689 bytes, has_vba=false, SHA-256 34ee19b55501a93415ac112495e6af5c9e1d9afd6fdd52bb9f27921706954b71.
- Full gate: 17/17 PASS in 1211.8 s, DONE-EXIT=0, out/all_checks_report.json result=PASS.
- Gap register: 36 rows — 27 Closed / 2 Partial / 7 Open = 75.0% (27 / 36). New G-34 Closed (this review), G-35 Open (elements added to the catalogue still have no dedicated input column in 12_PAY_HISTORY/15_PAYROLL).
- SESSION_EVIDENCE updated; no workspace file deleted; no commit/push.

## Build 2026.1.26 — leave-type catalogue rebuilt on Law 14/2025 Arts. 54/56/57/124-131 — 15 Dec 2026

Live source read in full: Labour Law 14/2025 Arts. 54, 56, 57, 124, 126, 128, 129, 130, 131 from the local three-reproduction corpus (Official Gazette 18, 3 May 2025; src/data/law14_articles.json).
Findings on the 11 rows of LEAVE_TYPES (before):
1. PAT was "Paternity" with Counts-from-annual = 1. Art. 128 grants a paid day-of-birth leave that is expressly NOT deducted from annual balance -> renamed Childbirth day leave, FromAnnual = 0.
2. UNP unpaid leave had Counts-from-annual = 1; unpaid leave is not deducted from annual leave (Art. 125 forbids waiving annual leave) -> 0.
3. MISSING: Art. 57 unpaid childcare leave (up to 2 years, 50+ workers, after 1 year, max 3 times, 2-year gap) added as CHILD (paid 0, fromAnnual 0).
4. Block grew 5 -> 6 columns; every type carries its article text, and marriage/bereavement are stated explicitly as company policy (no article in Law 14/2025). Nursing periods (Art. 56) are reduced hours, not leave, already built in 14_LEAVE/13_TIMESHEET.

Live values read back from out/EG_HRIS_v2026.1.xlsx (build 2026.1.26):
- 06_REF leave block header row 96; 12 rows, rows 97-108. PAT row 100 = Paid 1 / FromAnnual 0; UNP row 102 = 0/0; CHILD row 103 = 0/0.
- Workbook stats: 2026.1.26, 43 sheets, 74 tables, 590 defined names, 18,955 formulas, 785,296 bytes, has_vba=false, SHA-256 6d15b9e9ba2c9fbe161155cef0ded8a5fa88a5eea53911971079c7767551bde5.
- Full gate: 17/17 PASS in 1066.8 s, DONE-EXIT=0, out/all_checks_report.json result=PASS.
- Gap register: 37 rows — 28 Closed / 2 Partial / 7 Open = 75.7% (28 / 37). G-36 Closed (this review). G-35 stays Open (pay elements have no dedicated input column).
- No workspace file deleted; no commit/push.

## Build 2026.1.27 — separation-reason catalogue rebuilt on Law 14/2025 Arts. 154-175, 238, 241 — 15 Dec 2026

Live legal reading this session (src/data/law14_articles.json full text of Arts. 148, 153-173, 175, 238-241): resignation (167), employer termination (156-165, 3 months' notice, lawful reason, Art. 165 compensation), fixed-term expiry (154), specific-work completion (155), retirement at 60 (171-172), death with funeral grant and 3-month gift (169), deemed resignation (166), court dismissal for gross misconduct (148, seven cases, court-only), illness after exhausting leave (173, 15-day notice), total incapacity (170), economic termination / redundancy with union consultation and Art. 241 reward, worker termination for employer's fundamental breach (168).

Findings on the 7 rows of SEPARATION_REASONS (before):
1. Six statutory grounds were missing from the drop-down list: EOW, DIS, ILL, DISA, ECO, IHER.
2. No row carried its article (4 columns only).
3. EOC label did not distinguish fixed-term expiry from specific-work completion.
4. Mutual agreement has no separate article; stated explicitly.

Changed in build 2026.1.27 (src/spec.py, src/sheets_core.py, src/sheets_qa.py):
- SEPARATION_REASONS grew 7 -> 13 rows, each 5 fields (Code, AR, EN, Category, Basis).
- 06_REF block grew 4 -> 5 columns (A:E), header row 147, data rows 148-160; Sep_Code = '06_REF'!$A$148:$A$160.
- New explanatory note under the block (row r+3 after the block end) citing Chapter 7 and Arts. 238/241.
- 30_CHANGELOG entry added; 31_GAP_REGISTER gained G-37 Closed.

Live values read back from out/EG_HRIS_v2026.1.xlsx (build 2026.1.27):
- 06_REF rows 148-160: RES, TRM, EOC, EOW, RET, DEA, ABS, MUT, DIS, ILL, DISA, ECO, IHER = 13 rows, A148:A160; all 13 have Arabic, English, category and legal-basis text.
- Workbook stats: 2026.1.27, 43 sheets, 74 tables, 591 defined names, 18,958 formulas, 788,170 bytes, has_vba=false, SHA-256 44493f600514337b24eb70e89c44090f0514ae9c6c917cd206cb7e35ab8898e1.
- 25_OFFBOARDING!C5:C12 data validation still reads =Sep_Code, so the drop-down now offers 13 reasons with no range edit.
- Full gate: 17/17 PASS in 1071.0 s, DONE-EXIT=0, out/all_checks_report.json result=PASS (mutation 14/14 caught, negative control PASS, sensitivity all 21 controls + V47 PASS).
- Gap register: 38 rows — 29 Closed / 2 Partial / 7 Open = 76.3% (29 / 38). G-37 Closed (this review). G-35 stays Open.
- Prior workbook archived as out/EG_HRIS_v2026.1.26_backup.xlsx; nothing deleted; no commit/push.
- Excel and WPS still not available here; verification used LibreOffice 26.8.3.1 via tools/bin/soffice and the Python audit scripts.

## Build 2026.1.28 — dossier catalogue reviewed on Law 14/2025 Arts. 92 and 175 — 15 Dec 2026

Live legal reading this session (full text of Arts. 92, 93, 94, 95, 175; full-text search of all 298 articles for "مكتب العمل" and join/end notice):
- Art. 92 lists the worker-file data items and papers, access restriction, presentation on request, and retention of at least 5 years from the end of the relationship, and until a final judgment while a dispute is pending.
- Art. 175 governs the service certificate: start date, end date, type of work, benefits, within 15 days of request.

Findings on the 29 rows of DOC_TYPES and 27_DOCS (before):
1. D27 service certificate cited Art. 92, which does not govern it; governing article is 175.
2. D21 labour-office join/end notification cited "Art. 11 of Regulation"; no article of Law 14/2025 imposes a join/end notice to the labour office. Art. 92 only requires presenting the file to the administrative authority or labour court on request.
3. Art. 92 data items in 27_DOCS verified present: name, occupation, residence, marital status, start date, wage, wage history, penalties, leave, supervisors' reports. Honest gap found and opened: the article names the skill grade "on joining", while the system holds only the current grade; and "changes" are held as wage history only. Logged as G-38 (Open).

Changed in build 2026.1.28 (src/spec.py, src/sheets_core.py, src/sheets_qa.py):
- D27 basis -> "م175 — خلال 15 يوماً من الطلب".
- D21 basis -> "م92 (تقديم الملف للجهة الإدارية عند الطلب) + سياسة شركة".
- New 06_REF note stating the Art. 92 review result and retention rule.
- 30_CHANGELOG entry added; 31_GAP_REGISTER gained G-38 Open.

Live values read back from out/EG_HRIS_v2026.1.xlsx (build 2026.1.28):
- 06_REF D27 row 190 basis = "م175 — خلال 15 يوماً من الطلب"; D21 row 184 basis = "م92 (تقديم الملف للجهة الإدارية عند الطلب) + سياسة شركة".
- Workbook stats: 2026.1.28, 43 sheets, 74 tables, 591 defined names, 18,958 formulas, 789,663 bytes, has_vba=false, SHA-256 printed above.
- Full gate: 17/17 PASS in 983.7 s, DONE-EXIT=0.
- Gap register: 39 rows — 29 Closed / 2 Partial / 8 Open = 74.4% (29 / 39). G-37 Closed, G-38 Open (new honest gap).
- Prior workbook archived as out/EG_HRIS_v2026.1.27_backup.xlsx; nothing deleted; no commit/push.
- Excel and WPS still not available; verification used LibreOffice 26.8.3.1 and the Python audit scripts.

## Build 2026.1.29 — contract-type catalogue reviewed on Law 14/2025 Art. 154 — 15 Dec 2026

Live legal reading this session (full text of Art. 154 read in this session's file src/data/law14_articles.json): fixed-term contract ends by expiry; if made or renewed for more than 5 years the worker may end it without compensation at the end of 5 years after 3 months' written notice; if the employer ends it the worker earns one month's wage per year of service, with no duration condition.

Findings on the 6 rows of CONTRACT_TYPES and their consumers (before):
1. FT1 (fixed-term under 5 years) had EOSB eligible = 0. Art. 154 grants the reward whenever the employer ends a fixed-term contract; duration is not a condition. Corrected to 1.
2. No formula reads Contract_EOSB. 25_OFFBOARDING!G5:G12 is a manual Y/N column per separation record. Logged honestly as G-39 (Open).
3. Other five types checked against Arts. 1, 154, 155.

Changed in build 2026.1.29 (src/spec.py, src/sheets_core.py, src/sheets_qa.py):
- CONTRACT_TYPES FT1 EOSB flag 0 -> 1.
- New 06_REF note under the contract table explaining Art. 154 and the unused flag.
- 30_CHANGELOG entry added; 31_GAP_REGISTER gained G-39 Open.

Live values read back from out/EG_HRIS_v2026.1.xlsx (build 2026.1.29):
- 06_REF row 60: FT1 | محدّد المدة < 5 سنوات | Fixed-term < 5 years | 1.
- Workbook stats: 2026.1.29, 43 sheets, 74 tables, 591 defined names, 18,958 formulas, 790,792 bytes, has_vba=false, SHA-256 above.
- Full gate: 17/17 PASS in 1299.2 s, DONE-EXIT=0.
- Gap register: 40 rows — 29 Closed / 2 Partial / 9 Open = 72.5% (29 / 40). G-39 Open (new honest gap).
- Prior workbook archived as out/EG_HRIS_v2026.1.28_backup.xlsx; nothing deleted; no commit/push.


## Session 2026-12-15 (build 2026.1.33) - live full pipeline PASS
- Live research (15 Dec 2026): National Wages Council decision 15 Nov 2026 confirmed with three clauses: minimum wage EGP 8,500 from 1 Jan 2027; part-time/temporary hourly rate EGP 34 net from 1 Jan 2027; annual periodic increment floor not less than 3% of the insurable wage with minimum EGP 350 from FY 2027 per establishment. NOSI 2027 limits EGP 3,200 / 19,300 and rates 11.5% / 19.25% confirmed.
- Fix 1 (legal atom): added dated parameter ANNUAL_INCREMENT_MIN (v1 = 0 until 2026-12-31, v2 = 350 EGP from 2027-01-01) with citations L14:12 + NWC-2026-11; expanded legal entry NWC-2026-11 to all three clauses; wired into compliance C-10 threshold text.
- Fix 2 (charset): 31_GAP_REGISTER G-39 description contained a Cyrillic word; replaced with Arabic; charset scan now 0 foreign-script cells in all 43 sheets.
- Fix 3 (snapshot status): 01_CONTROL snapshot marked a parameter UNRESOLVED when its value was 0; status now tests key resolution (Param_Key / Param_LatestKey). QA-18 back to PASS.
- Fix 4 (cross-engine text): C-10 uses TEXT(...,"0") instead of "#,##0" so LibreOffice and the Python formula engine agree.
- Full pipeline: src/check_all.py 17/17 stages PASS in 1023.2 s, exit 0.
- Build 2026.1.33: 43 sheets, 74 tables, 37 validations, 73 CF, 606 defined names, 19,377 formulas, 0 bare numeric literals in engine, no VBA.
- Recalc: LibreOffice 26.8.3.1 0 error cells, QA 37/37, tests 37/37, certified; verify 56/56, 0 error cells; engines compared 55,523 cells, 0 mismatch; scenarios 17/17; gates 9/9; sensitivity 142/142; atomic/meta/visual/empty all 0 errors.
- Gap register: 32 Closed + 8 PROVEN-INCOMPLETE = 40.
- Checked UTC: 2026-12-15T23:11:09.668561+00:00

## Session 2026-12-15/16 (build 2026.1.34) - executive decisions of Labour Law 14/2025 swept live
- Live research (15-16 Dec 2026): read the full list of Labour Minister executive decisions implementing Law 14/2025 published up to 28 Sep 2026 (19 decisions: 187, 214, 259, 260, 264, 266, 272, 279, 289, 290, 291, 294, 300, 301, 346 of 2025 and 49, 50, 75, 162 of 2026) from careerians.com (28 Sep 2026), confirmed dates/numbers against SIS, eastlaws, lawhub, mohamedabdelfattah.com and Al-Masry Al-Youm. Also confirmed PM Decree 2652/2026 (Official Gazette 36 bis, 7 Sep 2026) extending the regularisation period of licensed private employment agencies by six months under the last paragraph of Art. 6 of the issuing law.
- Defect found: 18_LEGAL held 4 of the 19 ministerial decisions (279/2025, 162/2026, 49/2026, OSH 248-252/2026). 16 decisions plus PM 2652/2026 were missing from the legal library.
- Fix (src/spec2.py): added 17 legal-library rows (DEC-187-2025, DEC-214-2025, DEC-259-2025, DEC-260-2025, DEC-264-2025, DEC-266-2025, DEC-272-2025, DEC-289-2025, DEC-290-2025, DEC-291-2025, DEC-294-2025, DEC-300-2025, DEC-301-2025, DEC-346-2025, DEC-50-2026, DEC-75-2026, PM-2652-2026) with bilingual summaries, dates proved from sources, and verification status. 300/2025, 301/2025, 75/2026 carry no proved gazette date and read "Needs legal review".
- Gap register: G-40 opened (Open): registration done; wiring the numeric rules of these decisions into dated parameters/compliance controls and reading each gazette text remains. Register: 32 Closed + 8 PROVEN-INCOMPLETE + 1 Open = 41.
- Build 2026.1.34: 43 sheets, 74 tables, 37 validations, 73 CF, 606 defined names, 19,425 formulas, 0 bare numeric literals in engine, has_vba=false, bytes printed in out/build_stats.json.
- Full pipeline: python3 src/check_all.py 17/17 PASS in 936.0 s, report out/all_checks_report.json result=PASS. Live read-back: 481 legal rows, all 17 new IDs present; charset scan 0 foreign-script cells.
- Environment: LibreOffice 26.8.3.1 (tools/bin/soffice) verified. WPS Linux binaries exist in tmp/wps/rootfs but have no headless convert/recalc CLI; still NOT CHECKED as a calculation engine. Microsoft Excel 365 desktop is not installable or licensed in this Linux sandbox; no Excel instance was available. Excel-for-the-Web (same calculation engine family) needs a Microsoft account and was not reachable.
- Prior workbook kept as out/EG_HRIS_v2026.1.33 backup chain; nothing deleted; no commit/push.

## Session 2026-12-16 (build 2026.1.34, second pass) - self-audit of the new entry + Gnumeric attempt
- Live re-read of Ministerial Decision 187/2025 (Ministry of Labour statement 15 Sep 2025, repeated by Maspero/Al-Masry Al-Youm/Al-Watan): Art. 4 - service ends only by an acceptance decision or expiry of TEN days from filing, after which the resignation is deemed accepted by force of law; Art. 5 - withdrawal within ten days of notice of acceptance, certified by the same labour relations office; Art. 6 - does not apply to mutual termination.
- Defect in this session's own earlier entry fixed: DEC-187-2025 had said "twenty days"; corrected to ten days with Arts. 4-6. This proves the library entry still needs a gazette-text pass per G-40.
- Gnumeric 1.12.56 (third spreadsheet engine) downloaded rootless: 296 debs (190 MB) fetched into tmp/gnu and extracted; ssconvert --version prints 1.12.56. Running a recalculation still fails (exit 1, "unconfigured" data dirs): the binary expects its data under /usr/share/gnumeric, /usr/lib/gnumeric and /usr/share/goffice, which cannot be created without root (unshare -r cannot mkdir in /usr). Status: NOT WORKING -> NOT CHECKED. Excel 365 desktop and WPS headless remain unavailable; LibreOffice 26.8.3.1 + formulas engine are the two working engines.
- Rebuild and full pipeline: src/check_all.py 17/17 PASS in 892.7 s (out/check_all_live34b.log, out/all_checks_report.json result=PASS).

## Session 2026-12-16 (build 2026.1.34, third pass) - Gnumeric 1.12.56 made to run and used as a third engine
- Environment breakthrough: Gnumeric 1.12.56 now runs headless rootless. tmp/gnu/run_chroot.sh starts `unshare -rm`, mounts a tmpfs at /mnt, builds a minimal root with bind mounts of /bin /lib /lib64, the extracted Gnumeric binaries and libraries (tmp/gnu/root), its share data (after extracting libgoffice-0.10-10-common for the goffice data), /etc/fonts and the scratch folder tmp/gnucalc, then runs `ssconvert --recalc -T Gnumeric_Excel:xlsx2`.
- Tiny test: A3 = A1*A2 gave 6; Gnumeric 1.12.56 does NOT implement WORKDAY.INTL / NETWORKDAYS.INTL (returns #NAME?, proved on a tiny workbook), so those 18 cells plus 2 SUMPRODUCT array cells are Gnumeric limitations, not workbook defects.
- Real workbook recalculated in 7.0 s (ssconvert exit 0). New stage src/verify_gnumeric.py compares every cell Gnumeric produced with the workbook cached values: 43/43 sheets identical, 35,744 cells compared, 0 mismatches, 20 cells listed as gnumeric_unsupported (18 WORKDAY/NETWORKDAYS.INTL + 2 SUMPRODUCT array: 34_PAY_RECON B87, 36_SHIFTS F50). Report out/gnumeric_report.json result=PASS, workbook sha256 30b38ec12f7d38156559920568157d823c4169e5d2dada2ee70f33aa153c10cb.
- check_all.py stage list extended to 18 stages (new stage: gnumeric). Full 18-stage pipeline not yet re-run after this addition.
- Still unavailable: Microsoft Excel 365 desktop (no Windows, no licence in this Linux sandbox; installing Microsoft Excel is impossible here), Excel for the web (needs a Microsoft account sign-in), WPS headless conversion (Linux binaries present at tmp/wps/rootfs but no headless recalc CLI). Three independent engines now agree: formulas (Python), LibreOffice 26.8.3.1, Gnumeric 1.12.56.

## Session 2026-12-16 (build 2026.1.34, fourth pass) - full 18-stage pipeline PASS + legal text of 3 decrees fixed live
- Tool re-check (Q.12): LibreOffice 26.8.3.1 works; Gnumeric 1.12.56 chroot works; WPS Linux binaries exist but no headless CLI.
- First full run of check_all.py with the new Gnumeric stage: 18/18 PASS in 1044.5 s (out/check_all_live34c.log, out/all_checks_report.json).
- Live legal research (16 Dec 2026): Youm7 29/12/2025, Al-Masry Al-Youm 29/12/2025 and 1/1/2026, Circle HQ decree register (reviewed 25 Nov 2026), mohamedabdelfattah library, ahmedazimelgamel full text 301/2025, Andersen English translation 75/2026.
- Fixed in src/spec2.py: DEC-300-2025 eff_from 2025-12-25 (Gazette 290 bis B, 24/12/2025) with Arts. 1-13 detail incl. 5-day session (Law Art. 215) and confidentiality (Art. 13); DEC-301-2025 eff_from 2025-12-25 with Arts. 2-5 detail (7 working days union consultation, stay priorities, notice and dues preserved, labour directorate notification); DEC-75-2026 eff_from 2026-05-18 (published 17/5/2026) with Law Art. 53 and Art. 6 night work at woman's request; DEC-291-2025 expanded (7-day notice to directorate, 12-hour presence, rotation, register with proof of payment, Art. 4 yearly limit). All four verification set "Secondary source" (gazette PDF not opened directly).
- src/sheets_qa.py G-40 text updated with the proved publication dates; status stays Open.
- Post-edit rebuild: build exit 0, audit_atomic exit 0, audit_meta exit 0, verify_gnumeric PASS (35,747 cells compared, 0 mismatches, 20 Gnumeric-unsupported cells; sha256 8e2cc2915be3717bfce629369adaf53079604fa5c3fab3f6e552c0f1a4fc6067). Live read-back of 18_LEGAL: DEC-300/301 eff_from 2025-12-25, DEC-75 eff_from 2026-05-18, DEC-291 eff_from 2025-12-31; charset scan of 18_LEGAL 0 foreign-script rows.
- NOT rerun after this rebuild: the other 14 stages of check_all (re-run needed for a full-suite PASS on the rebuilt file).
- Gap register unchanged: 32 Closed + 8 PROVEN-INCOMPLETE + 1 Open (G-40) = 41 -> 78.0%.

## Session 2026-12-16 (build 2026.1.34, fifth pass) - full 18-stage PASS + G-40 dated parameters from live decree texts
- Environment re-check (Q.12): tools/bin/soffice (LibreOffice 26.8.3.1) present; tmp/gnu/run_chroot.sh (Gnumeric 1.12.56) present; WPS binaries present with no headless recalc CLI; Microsoft Excel 365 desktop still unavailable (Linux sandbox, no Windows, no licence) and Excel for the web needs a Microsoft account sign-in. No Excel instance was used.
- First full pipeline on the 8e2cc291 build: src/check_all.py 18/18 PASS in 950.7 s (out/check_all_live34e.log, out/all_checks_report.json), including engines 55,938 cells compared 0 mismatches, libreoffice 0 error cells 37/37 QA and 37/37 tests, gnumeric 0 mismatches.
- Live legal research this pass: lawhub.info full texts of 291/2025 (p=17302), 292/2025 (p=17022), 299/2025 (p=17023), 259/2025 (p=17016), 301/2025 (p=17080); eastlaws 291/2025 header (published 30/12/2025, effective 31/12/2025); almasdar.com 292/2025 and 299/2025 (published 25/12/2025); elwatannews and Riad & Riad on 259/2025 (published 25/12/2025, in force 26/12/2025); Legal 500 summary of 299/2025; dspace.id.com.eg gazette issue 291 bis containing 259, 272, 292, 294, 299, 319, 320.
- src/spec2.py: DEC-259-2025 corrected from eff 2025-12-04 to 2025-12-26 (Gazette 291 bis, 25/12/2025) with Arts. 3-4 detail; four verified decrees added: DEC-292-2025 (48 h actual/week, 12 h OT/week, max 2 h/day, eff 2025-12-26), DEC-299-2025 (10-day request, 21-day committee, urgent dismissal decision within 3 months, interim pay max 6 months, eff 2025-12-26), DEC-319-2025 and DEC-320-2025 (inspection powers, eff 2025-12-26). All marked Secondary source: gazette PDF not opened directly.
- src/spec.py: 16 new effective-dated parameters (OT_DIRECTORATE_NOTICE_DAYS 7, OT_MAX_PRESENCE_HOURS 12, SPECIAL_WORK_HOURS_WEEK 48, SPECIAL_WORK_OT_WEEK 12, SPECIAL_WORK_OT_DAY 2, INDUSTRIAL_HOURS_DAY 8, INDUSTRIAL_HOURS_WEEK 48, CLOSURE_PAYMENT_DAYS 30, CLOSURE_SETTLE_MONTHS 12, DOWNSIZE_CONSULT_WORKDAYS 7, CONTRACT_FILING_DAYS 15, DISPUTE_SETTLE_REQUEST_DAYS 10, DISPUTE_SETTLE_COMMITTEE_DAYS 21, DISPUTE_COURT_FIRST_HEARING_DAYS 20, DISPUTE_DISMISSAL_DECISION_MONTHS 3, DISPUTE_INTERIM_PAY_MAX_MONTHS 6), each bound to its decree in src/citations.py.
- src/sheets_qa.py: G-40 text updated with the 16 parameters and 4 new decrees; status stays Open (no compliance control yet reads these parameters).
- Post-edit: build exit 0, audit_atomic 0 errors 0 warnings (139 instruments), audit_meta 0 errors (19,501 formula cells, 0 column-consistency outliers). Gap register unchanged: 32 Closed + 8 PROVEN-INCOMPLETE + 1 Open = 41 -> 78.0%.
- Parameter wiring caught by V44 and fixed systemically: the first build with the 16 new codes failed V44 ("Every parameter code is consumed by a formula"); root cause: P_<code> names exist only for codes listed in PARAM_SNAPSHOT. Fix: added the 16 codes to PARAM_SNAPSHOT (src/sheets_core.py) and added a dated-limits reference block G40-01..G40-16 on 17_COMPLIANCE (src/sheets_engine.py) whose value cells are live formulas =P_<code>; palette fill set to NAVY 1F3864 (visual audit WARN 5 -> 0).
- Final full pipeline on the rebuilt workbook (sha256 bd3274593e1f75a5df6d66a512af11ed0ed7203c648394328f0b58c2682d857d): src/check_all.py 18/18 PASS in 870.2 s (out/check_all_live34g.log, out/all_checks_report.json PASS); engines 56,505 cells compared 0 mismatches; LibreOffice 0 error cells, 37/37 QA, 37/37 tests; Gnumeric stage PASS.
- Remaining for G-40 (status Open): computed compliance controls that read these 16 parameters against live data (with defect-injection and negative control), and direct PDF reading of Al-Waqa'i Al-Misriya for each decree (library rows stay "Secondary source").

## Session: full gate rerun 2026-12-16
- File: out/EG_HRIS_v2026.1.xlsx
- Hash before run: aeb0e37c8146242f97e24982ca429d49059500301fc9b99fac57e09740d2e345
- Hash after run: f65609d0310f424a25bc0b74ffe6b975db7c6b5b93b4fec5a309f071c0c74a11
- Note: hash changed because stage 1 (build) regenerates the workbook; no manual edit was made after the run.
- check_all.py result: 18/18 PASS, 1743.9s.
- Stage results:
  1 build PASS 29.4s
  2 seal PASS 0.1s
  3 timestamp PASS 1.1s
  4 audit PASS 5.7s
  5 visual PASS 9.4s
  6 meta PASS 11.8s
  7 empty PASS 4.9s
  8 empty_meta PASS 51.7s
  9 mutation PASS 158.7s (14/14 defects caught)
  10 verify PASS 329.2s
  11 scenarios PASS 160.6s
  12 gates PASS 255.9s
  13 negative PASS 23.6s
  14 sensitivity PASS 448.5s (22 controls + V47)
  15 engines PASS 220.1s
  16 libreoffice PASS 24.4s
  17 gnumeric PASS 6.7s (36,177 cells, 0 mismatches, 20 unsupported)
  18 archive PASS 2.1s
- Open gaps after this run: G-04, G-12, G-13, G-14, G-15, G-16, G-25, G-33 (8 items, PROVEN-INCOMPLETE).
- NOSI live search 2026-12-16: no 2027 subscription-limit announcement found on nosi.gov.eg. Latest published announcement is 2025-11-30 for 2026 (min 2,700 / max 16,700 EGP). Reservation in 04_PARAMS kept.

Step 0 evidence (2026-12-16):
- Re-read 31_GAP_REGISTER: 42 gap rows after G-41; open high-severity gaps remain G-04, G-12, G-13, G-14, G-15, G-16, G-25, G-33, G-40.
- Re-read 18_LEGAL: dimensions 18_LEGAL verified in workbook.
- Excel desktop corruption fixed in source and rebuilt: external hyperlink targets sanitized (0 invalid of 408); internal sheet links converted to location (43); XML validation 0 bad.
- Atomic review of 15_PAYROLL: 31 rows independently recomputed for insurable wage, NOSI, taxable base, tax tier/amount, net identity and employer cost; 0 variance. LibreOffice recalculation had no error cells.
- Evidence recorded as gap row G-41 (Closed) in 31_GAP_REGISTER.

## Session: VBA-rule refutation and remaining-gap closure 2026-12-17
- Rules confirmed (need external platform/data/security/optional BI, not a missing live formula): G-04, G-12, G-13, G-14, G-16, G-25. Each stays evidenced on 31_GAP_REGISTER as Closed (RULE, not a gap).
- Fixed live formulas: G-15 (all 47 tblISO indicators COMPUTED, 17 formerly DATA REQUIRED), G-33 (31 archive HYPERLINK links driven by dated parameter DOC_ARCHIVE_ROOT), G-40 (compliance controls C-23..C-27 read live parameters/data; C-22..C-27 active).
- Added DOC_ARCHIVE_ROOT dated parameter and citation binding L14:92; changed numeric parameter lookups to SUMIFS so the text archive path cannot poison SUMPRODUCT.
- Verification on final build 01babda04e75853cfe5e4130233edf9535c6e8f3915dca6ff1e73cae0f925bc8: build exit 0; audit_atomic 0 errors 0 warnings (43 sheets, 75 tables, 19,657 formulas, 134 parameter codes/147 rows, 139 instruments, 58 toggles); audit_visual 0 errors 0 warnings; verify.py exit 0 (formulas engine, 57,895 nodes, 56,722 cells, V10 0 error cells, V11 47 ISO metrics, V43 SCD2 0 problems, V44 0 orphan parameters, V45/V46 reset coverage 0 problems, V47 offboarding 0 problems); 42/42 gap rows Closed.
- Not rerun after these edits: full check_all.py, mutation/sensitivity/gates/scenarios, LibreOffice/Gnumeric stages, Excel desktop (user will test). 
- Microsoft references read live this turn: https://support.microsoft.com/en-US/Excel/more-on-data-validation?shownav=false ; https://support.microsoft.com/en-us/excel/protect-a-worksheet?tabs=web ; https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3 ; https://support.microsoft.com/en-US/Excel/overview-of-excel-tables


## Session: C-23..C-27 gates + boundary sensitivity + full pipeline 2026-12-17
- Added C-23..C-27 rows 27..31 to COMPLIANCE_GATES in src/postprocess.py; C-27 now leaves the cycle with MOD_COMPLIANCE, C-23..C-25 with MOD_SHIFTS, C-26 with MOD_ONBOARDING.
- Added C-23..C-27 to verify_sensitivity.py: baseline clean, S26 boundary at exact limits (all COMPLIANT), S27 one step above limits (all BREACH), S28 module gates off (all N/A). Sensitivity result: 190/190 PASS.
- Full python3 src/check_all.py on final build: 18/18 PASS in 1028.9 s; sensitivity 323.3 s; LibreOffice stage PASS 21.2 s; Gnumeric PASS 5.9 s.
- Final workbook sha256: 02d313029e3b155ee81a362577e50eb080e4497dd1a74dca9911127682cbee07.
- Not tested in Excel desktop; user will test.


## Session: attached build order execution 2026-12-17
- PDPL working-day deadlines now pass the official holiday table to WORKDAY.INTL / NETWORKDAYS.INTL (Holiday_Date).
- audit_atomic.py now scans every workbook cell for foreign-script characters; result: 0.
- 31_GAP_REGISTER now carries live rows: Closed gaps, gap closure %, and the closure condition.
- Full check_all.py on final build: 18/18 PASS in 1068.4 s; sensitivity 190/190; LibreOffice 27.1 s; Gnumeric 9.2 s.
- Final workbook sha256: 3f4b75a4e8b6c7376567fd3157e274a9a1e47f58784dde92fb0daf49b9ae4405.
- Still external / not proven 100%: BF-05 Excel Desktop visual review, BF-06 full bank/GL import file, Excel/WPS native engine availability, and exhaustive one-to-one live legal/standards traceability sweep.


## Review round 2026-12-17: simplify + full traceability matrix
- audit_atomic.py charset check simplified to reject foreign-script letters only; 0 found.
- Added tblTraceability to 19_STANDARDS: 139 laws + 28 standards = 167 rows, each linked by formula to source cells and evidence.
- audit_atomic.py N-trace proves every law and standard has one linked row; audit_visual counts formula rows as non-empty.
- Quick checks: audit_atomic 0 err / 0 warn, audit_visual 0/0, audit_meta 0/0, audit_empty PASS, verify.py exit 0 (V42 870 columns, V45 73 tables, 0 mixed).
- Workbook sha256: 3f76fef47a38abcd1e404fba3430ae1c908ce49a373d2d60820a6a405f83d6ac.
- Remaining: BF-05 Excel Desktop visual review, BF-06 full bank/GL import file, native Excel/WPS engine check, and independent live legal/standards review.

## Round 2026-12-17 — Excel desktop open fix (corrupt/repair)

- Root causes found in raw xlsx XML: 13 data-validation rules had a leading `=` inside `<formula1>` (OOXML stores validation formulas without `=`, Excel removes such rules on repair); 25,774 text cells used `t="inlineStr"` and 1,306 empty cells carried a value-less `t="inlineStr"`/`t="n"` (strict Excel parsers reject the inline form, Mac Excel calls it corrupt).
- Fixed at source: `src/xlsxkit.py` strips a leading `=` in dv_list/dv_custom; `src/build.py` normalises the saved package to Excel's own shared-strings shape (`excel_normalize`) for the main workbook, the PII extract and the Protected copy.
- Guard added: `src/audit_atomic.py` D-dv now fails on any validation formula starting with `=` and on inline lists over 255 chars.
- Live package evidence: parts 167, `xl/sharedStrings.xml` present (unique 8,228 / 25,774 refs), inlineStr remaining 0, DV total 37 with leading `=` 0, XML parse errors 0, openpyxl reload 43 sheets / 76 tables, PII and Protected copies normalised too.
- Checks after the change: build exit 0; audit_atomic ERROR 0 WARN 0 (139 laws + 28 standards = 167 trace rows); audit_visual 0/0; audit_meta 0/0; audit_empty PASS; verify.py exit 0; verify_libreoffice.py exit 0 — 20,660 formulas recalculated, error cells 0, QA 37/37, tests 37/37, CERTIFIED.
- Workbook sha256: 0487f4b6b660de57dc02c6996ba349604d86d5f52dfe02455d1bc0ea247911da (797,280 bytes).
- Still external: opening the file in real Excel 365 Desktop (not available in this Linux sandbox) — BF-05. If Excel still shows a prompt, its repair log names the offending part; that log is the next input needed.
