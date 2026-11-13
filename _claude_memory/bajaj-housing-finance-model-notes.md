---
name: bajaj-housing-finance-model-notes
description: Company-specific gotchas for the Bajaj Housing Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 7cc781c4-f07e-45fc-87c4-bdfbfc91cd51
  modified: 2026-09-08T07:23:33.289Z
---

Bajaj Housing Finance Ltd (NSE BAJAJHFL / BSE 544252) model lives at
`D:\AI Work\NBFCs\Bajaj Housing Finance Ltd\Financial Model\` — `build_bhfl_model.py` +
`BHFL_Financial_Data_Extract.md` + `Bajaj Housing Finance - Financial Model.xlsx`. Built 08-Sep-2026
following [[nbfc-financial-model-workflow]]; [[aadhar-housing-finance-model-notes]] was the closest
reference (HFC, single blended-yield + two-instrument CoF build, nil dividend, fully-disclosed capital
adequacy). FY23A-FY26A audited standalone Ind-AS + FY27E-FY30E forecast (FY22A opening also hardcoded).
Reports natively in Rs Crore (Ratios tab Rs Mn = Cr x10).

Distinct from the [[bajaj-finance-model-notes]] parent model — BHFL is BFL's 86.70%-owned listed HFC
subsidiary. The two are separate models/folders.

Gotchas:
- **STANDALONE IS THE WHOLE ENTITY** — BHFL has NO subsidiaries of its own (it is itself a subsidiary),
  so there is no consolidated BHFL; no memo consol column. Single Ind AS 108 segment ("financing"),
  single geographical segment. Source of record: AR2026 p190-193 (FY25/FY26 BS+P&L), AR2024 p117-120
  (FY23/FY24), AR2023 p78-81 (FY22 comparative). Stage tables AR2026 p210-211 / AR2024 p137-138. CRAR
  AR2026 note 48 p245 / AR2024 note 45 p165. Income/finance-cost note splits AR2026 p230-231. Used the
  pdfplumber `ext.py` helper (no pdf-viewer MCP). BHFL AR2026 = 288 PDF pages (small vs BAF).
- **FV Rs 10, NO split / NO bonus ever.** Period-end shares = Equity share capital / 10. Equity capital
  120.89-style trap does NOT apply here — it's 6712.16 (FY23=FY24), 8328.15 (FY25, after the 3-Apr-2024
  Rs 2,000 Cr rights to BFL + 16-Sep-2024 IPO Rs 3,560 Cr fresh issue), 8328.66 (FY26). EPS as reported
  1.88 / 2.58 / 2.67 / 3.07. FY25 EPS uses weighted-avg 809.22 Cr shares (mid-year rights+IPO) so
  PAT/period-end-shares ≈ 2.60 ≠ reported 2.67 — headline EPS row keeps the reported hardcode.
- **DIVIDEND = NIL every year** ("Board has not recommended any dividend for FY2026" AR2026 p128; SOCIE
  shows no outflow — 20% goes to the NHB s.29C statutory reserve, rest retained). Modelled DPS 0
  throughout. This is THE structural feature and the mirror-image of the parent's 19-21% RoE corridor:
  RoA is a healthy ~2.3% but RoE is stuck ~12-13% because BHFL gears slowly (~5.6x) AND pays nothing.
- **NON-deposit-taking.** Funding = Debt Securities (NCD+CP) + Borrowings-other (bank TL + NHB refinance
  ~10% + WCDL/CC + securitisation). The BS "Deposits" line is inter-corporate deposits only (Rs 47 Cr
  FY26). NO subordinated / Tier-II debt, NO ECB, NO perpetual debt. Two-instrument CoF build: DS rate
  input (7.10→7.75% FY23-26), Borrowings-other rate BACK-SOLVED to hit audited Finance Costs exactly
  (implied 6.52 / 7.69 / 8.01 / 6.83%). The sharp FY25→FY26 BO-CoF drop (~8.0%→6.8%) is REAL — NHB
  refinance ramp + repo cuts while the bank book barely grew.
- **"NTI" = Total Income − Finance Costs.** Opex INCLUDES the Fees & Commission Expense line (like BAF).
  PPOP = NTI − Opex; PBT-bx = PPOP − Impairment. FY25A/FY26A model NTI/PPOP tie to the deck to <1 Cr;
  FY23A/FY24A run ~0.4-0.6% above (AR2024 is on the OLD presentation basis — recoveries on written-off
  loans reclassified from Other Operating Income to Impairment "across all periods" in AR2026, but only
  Rs 13.46 Cr FY26 / Rs 21.63 Cr FY25, immaterial vs BAF's ~Rs 800 Cr). Flagged on PL memo rows.
- **Exceptional item: FY26A Rs 13.14 Cr ONLY** = New Labour Codes gratuity past-service cost (Ind AS 19),
  below a PBT-before-exceptional subtotal. NO BHFL-share-sale gain here — the IPO/MPS OFS gains sit in
  the PARENT (Bajaj Finance) P&L, not BHFL's. Forecast exceptional = 0.
- **Capital Adequacy FULLY DISCLOSED** (Tier I / Tier II / RWA in Rs Cr) for all four years — nothing
  derived (contrast BAF / PNB Housing / India Shelter). Model reproduces reported CRAR exactly
  (22.97 / 21.28 / 28.24 / 22.46% FY23A-26A). FY25 spike = Rs 5,560 Cr rights+IPO equity; FY26 fell
  back as RWA +42% (the 1-Apr-2025 FVOCI→amortised-cost reclassification of Rs 54,129 Cr of home loans
  + mix shift to LAP/DF/LRD lifted RWA/assets 0.68→0.786x). Forecast RWA/assets held ~0.80-0.81x.
- **Asset quality: one of the lowest GNPAs among large HFCs** — 0.22 / 0.27 / 0.29 / 0.27% FY23A-26A;
  NNPA ~0.08-0.11%; PCR (Stage-3 ECL / Stage-3 gross) ~60-64% by design (mortgage-secured; LRD ~11% of
  AUM has near-zero NPA). Do NOT use total-ECL/GNPA (~220% — heavy Stage-1 standard-asset provisions).
  Credit cost ~7-23 bps ("loan loss to avg loan assets" 0.21 / 0.06 / 0.07 / 0.17%). FY27 guidance
  10-15 bps; model holds 16-18 bps (deliberately above).
- **Central forecast tension**: strong book growth (~18-22%) + falling opex/NTI (25.8%→~19%) but RoE
  capped ~12-13% and RoA drifting to ~1.7% by FY30E — gross-spread compression from CASA-funded bank
  competition on prime home loans is the core risk (model holds blended yield ~8.85%, CoF easing;
  operating leverage is the only offset). Balance sheet re-levers borrowings/advances 0.838→0.885x
  (D/E ~4.6→6.1x, within the 5.8-6.3x FY27 guidance); CRAR drifts to ~17% by FY30E, no raise modelled.
  Cash & Cash Equivalents is the BS plug — set borrowings/advances multiple carefully or the plug goes
  NEGATIVE (it did on the first build at 0.85-0.87x; fixed at 0.855-0.885x → plug Rs 595-2,179 Cr).
- **FY27 management assessment** (Q1FY27 PPT p42-43, explicit table): AUM growth 21-23%, NIM moderation
  20-25 bps, opex/NTI 19-20%, GNPA 30-35 bps, credit cost 10-15 bps, PCR 50-60%, RoA 2.1-2.3%,
  leverage 5.8-6.3x, RoE 12-13%.
- **9-year snapshot** (Q1FY27 PPT p11) is gold — full FY18-FY26 P&L headlines + every key ratio (yield,
  CoF, spread, NIM, opex/NTI, GNPA, NNPA, PCR, CRAR, leverage, RoA, RoE). AUM Rs 53,322→1,40,706 Cr
  FY22-26; PAT Rs 710→2,560 Cr. Annual DISBURSEMENT history is NOT deck-disclosed — FY23A-FY25A modelled
  as estimates (flagged); Q-level disbursement available (Q1FY27 Rs 19,509 Cr).
- Verified via `formulas` engine: BS CHECK = 0 all 8 years; BS Total Assets tie to the rupee FY23A-26A;
  PL PAT/PBT/NII tie exactly; EPS ties as-reported; yield calibration 100.00%, CoF calibration
  100.00-100.01%; CRAR modelled = reported exactly; zero Excel error cells; cash plug positive all
  forecast years. `formulas` key format:
  `'[Bajaj Housing Finance - Financial Model.xlsx]SHEETNAME'!A1` (filename original case, sheet UPPERCASED).

**Q2FY27 update (31-Oct-2026):** Sources `Banks Investor Presentation & Results\Q2FY27\Bajaj Housing Finance Ltd\` (PPT + Result PDF; the Q2 concall transcript IS on file at `D:\AI Work\Con Call Transcript\Q2FY27 Con Call Transcripts\` (older tree, not the NBFC one - I wrongly said none existed at first); mgmt did NOT revise the Q1 FY27 assessment). Quarterly tab got col G (Q2FY27; PAT 757, NTI 1,254, AUM 1,58,205, GNPA 0.29%, CRAR 21.24%) and Q2FY26 mix/disbursement n.d. filled. FY27E drivers recalibrated to H1 (BS F50 24%, F51 0.86x, yield 8.95%, DS/BO CoF 7.35/6.60%, fees +70%, opex/NTI 19.3%, credit cost 12bps) -> FY27E PAT ~Rs 3,000 Cr, RoE 12.5%; FY28-30 yields/CoF shifted -15/-12/-10bps; disbursement row re-chained; 'Q2FY27 Guidance Map' last. Excel COM gotchas: a crashed script leaves a hidden Excel holding the file so the next run's Save silently does nothing (check ~$ lock file, verify with openpyxl after save); heredoc with many quotes broke bash, use Write for scripts; Worksheets.Move(After=) deletes the sheet, use Move(None, ws). Committed without Co-Authored-By per [[feedback-git-memory-fundamental-sync]].

Q2FY27 concall takeaways saved: `D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Bajaj Housing\Bajaj Housing Finance Q2FY27 Concall Key Takeaways.docx` (folder is 'Bajaj Housing', user-specified) (cloned from the Bajaj Finance sibling docx for styles). Key call facts: ~80% repo-hike flow-through to CoF (CoF ~7.0% -> ~7.6% by Mar-27 on 3 hikes), 88% floating both sides, PLR +15bps, acquisition risk not portfolio risk, Sambhav 16% of HL originations -> ~20% by year-end/30% in 3-4 yrs, PBC 60.49%/IHL 50.6%, insurance-commission draft = 6-7% PBT hit & flattish opex/NTI next year. Model does NOT yet carry the H2 CoF step-up (flat spread) - flagged on Guidance Map. Check BOTH transcript trees before saying a transcript is missing.

**Q2FY27 call projection update (01-Nov-2026):** Segment Profile yield 9.12/9.35/9.27/9.21%, DS CoF 7.58/7.93/7.88/7.85%, BO CoF 6.83/7.18/7.13/7.10% (FY27E-30E; blended CoF 7.20/7.55/7.50/7.47% = mgmt's 3-hike path 7.0% -> ~7.6% Mar-27, ~80% flow-through); PL F28 employee x1.19, F79 derecognition -11%, G83 opex/NTI 19.3% flat FY28E. FY27E PAT ~Rs 2,982 Cr (+16.5%), FY28E ~3,358 (+12.6%), RoE ~12.4%, spread 1.92% FY27E (-22bps, matches 25bps NIM guide). Guidance Map got employee/rate-path/Sambhav rows. Excel gotcha: text starting with a single quote (e.g. 'Sheet'!A1) loses the quote - avoid. Insurance-commission draft (6-7% PBT hit) NOT in base case.
