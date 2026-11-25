---
name: aadhar-housing-finance-model-notes
description: Company-specific gotchas for the Aadhar Housing Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 16dbd718-fca8-4047-a119-6727e191db63
  modified: 2026-09-07T08:49:56.318Z
---

Aadhar Housing Finance Ltd (NSE AADHARHFC / BSE 544176) model lives at
`D:\AI Work\NBFCs\Aadhar Housing Finance Ltd\Financial Model\` —
`build_aadharhfc_model.py` + `AADHARHFC_Financial_Data_Extract.md` +
`Aadhar Housing Finance - Financial Model.xlsx`. Built 07-Sep-2026 following
[[nbfc-financial-model-workflow]]; [[india-shelter-model-notes]] / [[pnb-housing-finance-model-notes]]
were the closest references (affordable HFC, single blended-yield + two-instrument CoF build).
FY23A-FY26A audited standalone + FY27E-FY30E forecast (FY22A opening also hardcoded).

Gotchas:
- **Reports in Rs LAKHS.** Every hardcode restated to Rs Crore (÷100). Ratios tab Rs Mn (×10).
  Source of record: AR2026 p188/189 (FY26/FY25 standalone BS+P&L), AR2024 p127/128 (FY24/FY23),
  AR2023 p112/113 (FY22). RBI/NHB notes: AR2026 note 39 p237-240 (stage tables), note 40 p243
  (CRAR — full Rs-Cr build), note 60.37 p256 (NPA movement), note 41 (single Ind AS 108 segment).
- **DIVIDEND = NIL every year FY22A-FY26A** (100% retention, Blackstone-owned). Modelled DPS = 0
  throughout. This is THE structural feature: equity compounds at the full retained-earnings rate,
  so D/E actually FELL 3.39x→2.51x FY22A-26A, CRAR stays ~42%, and forecast RoE only holds ~15%
  (mild drift) — management's ~17% RoE target is unreachable on a no-dividend / no-lever-up path
  without a decisive gearing-up (CRAR toward ~25%) or a capital return. Flagged in 3 notes.
- **FV Rs 10 throughout — NO split, NO bonus.** EPS hardcoded as reported (13.80/18.96/21.44/25.31
  FY23A-26A). Shares o/s (Cr): FY22-24 39.476 / FY25 43.138 (IPO fresh issue 3.662 Cr new shares,
  ~Rs 1,043 Cr gross into capital + securities premium) / FY26 43.570 (+0.432 ESOP exercise).
- **IPO May-2024** (listed 15-May-24): fresh issue ~Rs 1,000 Cr gross + Rs 2,000 Cr OFS by
  Blackstone. Promoter now BCP Asia II Holdco VII Pte. Ltd. 64.90% (was BCP Topco VII 75.2%).
- **Exceptional items** sit BELOW a PBT-before-exceptional subtotal (PL rows 42/46/47): FY23A
  Rs 25.00 Cr = one-time employee special bonus (AR2023 note 57); FY26A Rs 15.92 Cr (net-of-tax
  Rs 12.40 Cr) = Labour-Codes past-service cost on gratuity + comp. absences (AR2026 note 59,
  booked in Q3FY26). Company deck PAT "Rs 1,108 Cr FY26" = reported Rs 1,095.49 Cr + Rs 12.40 Cr.
- **Capital Adequacy is FULLY DISCLOSED** (Rs Cr) for every year — RWA / Net-owned-funds(Tier I) /
  Tier II all given (AR2026 note 40; AR2024 p169-170; AR2023 p156). NOTHING derived (contrast
  India Shelter / PNB Housing). Model reproduces reported CRAR exactly (42.73/38.46/44.61/42.49%
  FY23A-26A). FY24A dip = RWA +29% pre-IPO; FY25A rebuild = IPO equity.
- **Single Ind AS 108 segment** ("Housing Finance business"). Segment Profile tab = blended yield
  on avg net advances (calibrated 13.76/14.76/14.55/14.32% FY23A-26A → 100% of audited Interest
  Income) + two-instrument CoF (Debt Securities/NCDs ~17-19% + Borrowings-other = bank TL + NHB +
  ECB + deposits + subordinated; NCD rate set ~8.5%, borrowings-other rate BACK-SOLVED to hit
  audited Finance Costs → implied blended 7.00/7.56/7.75/7.78%). Company "portfolio yield" is
  PERIOD-END/exit (13.5% FY26A) and runs ~40-90 bps below the model's average-book yield.
- **Spread is remarkably STABLE across the rate cycle** — 6.0/5.8/5.9/5.7/5.8% FY22A-26A
  (period-end, company basis). Guidance ≥ 5.5% ("protect spreads, not chase yields").
- **Asset quality:** low PCR by design (Stage-3 ECL/Gross Stage 3 ~41/34.5/35.7% FY24A-26A) —
  100% residential-mortgage-secured, LTV ~60%; NNPA/net advances 0.71% FY25A and FY26A. GNPA on
  AUM 1.16/1.08/1.05/1.08% FY23A-26A; own-book GNPA ~1.08-1.11%. Q1FY27 own-book Stage-3b stepped
  to 1.31% (seasonal self-employed stress). Credit cost ~27 bps on AUM FY26A; Q1FY27 elevated
  40-45 bps but mgmt guides full-year P&L charge to settle ~23-25 bps. Model holds 27-32 bps
  (deliberately above the mgmt number). No RBI/NHB divergence; no gold/share collateral;
  developer book now nil.
- **Most geographically diversified affordable HFC** — no single state > 15% of AUM (MH 15 / RJ 13
  / UP 12 / GJ 11 / MP 9 / TN 9 …). Contrast India Shelter's Rajasthan concentration.
- **ECB** (~5-7% of borrowings, USD ~95 mn) is 100% hedged (CCIRS + FX-forward); the derivative
  MTM (FY25A Rs 14.67 Cr liab, FY26A Rs 69.94 Cr asset) sits in BS "Other Liabilities"/"Other
  Assets". FY26A "Other financial liabilities" spiked to Rs 895.59 Cr (assignment / EIS-payable
  timing) → "Other Liab & Provisions" 4.47% of net advances, modelled to normalise to ~3.2-3.5%.
- **Quarterly tab** on the company investor-deck (consolidated presentation) basis — "Net interest
  margin" line there = Total Income − Finance costs (incl. DA-upfront + investment income), NOT
  the audited standalone NII. Q1FY26-Q1FY27 from the Q1FY27/Q2FY26/Q3FY26 PPTs (all INR Mn);
  Q4FY26 PPT P&L is in USD $ Mn (FX ~Rs 95/$) — used the INR-Mn Q1FY27 PPT for Q4FY26 instead.
- **FY22A AUM/disbursement + FY22A-FY24A branch counts are ESTIMATES** (PPT product charts start
  FY23; milestone slide gives FY25 "580", FY26 "626/628"). Flagged.
- **CMP placeholder** Rs 500 in Ratios!B3 (not a filed source — refresh for live use).
- Verified via `formulas` engine: 0 Excel error cells; BS CHECK = 0.00 every year; BS ties to
  reported Total Assets to the rupee FY23A-26A; PL PAT/PBT/EPS tie to filings exactly (incl. the
  exceptional-item split); Segment Profile yield/CoF calibration = 100.0%; Capital Adequacy model
  CRAR = reported. `formulas` key format:
  `'[Aadhar Housing Finance - Financial Model.xlsx]SHEETNAME'!A1` (filename original case,
  sheet UPPERCASED).

## Q2FY27 update (2026-11-23)
- **Quarterly tab:** col G = Q2FY27 (copied F then overwrote inputs, via Excel COM; consolidated deck basis). Q2FY27 PAT Rs 308.3 Cr, AUM Rs 32,643 Cr, CRAR 42.2%.
- **Forecast rebased to H1FY27 STANDALONE actuals** (result PDF p3/p6, Rs lakhs): drivers BS!F50 19%, F51 0.775x->0.81x, F53 3.0%, F54 3.2%, F56 14%; PL!F78 fees 3.5%, F79 DA +24%, F80 FVTPL 21-22, F82 cost/NTI 35.7/34.8/33.9/33.2%, F83 credit cost 34/30/28/27bp; Segment Profile F16:I16 yield 13.83->13.50%, F29:I29 other-borrowing rate 7.53->7.35%; Disbursement-AUM C10:F10 gap growth 14/13/12/11%, C14:F18; Asset Quality F6 1.18%, F9:I9 PCR 34.5->37%; Capital Adequacy F15:I15 RWA/TA 0.61->0.64.
- **Result:** FY27E PAT Rs 1,250 Cr (+14.1% reported, ~+17% ex-ESOP) vs ~20% mgmt guide (deliberate ~3pt conservatism: H1 on-book only +6.9%, credit cost kept above 25bp guide); FY28E 1,470 / FY30E 1,980; RoE ~15.3%; CRAR 41.1% -> 38.1%; AUM Rs 36.1k Cr (+18%). No equity raise, NIL dividend unchanged.
- **Guidance Map tab** 'Q2FY27 Guidance Map' added (live formulas + H1FY27A-vs-implied-H2 block). Gotcha: Sheets.Add(After=...) put it FIRST; fix with `g.Move(None, wb.Sheets('Capital Adequacy'))` (Move(After=Worksheets(Count)) silently spawned a new workbook and lost the sheet).
- Backups in Financial Model\_backup (pre-Q2FY27, pre-projection-rebase). Concall takeaways docx saved in Result Update NBFC\Q2FY27 Result Update\Aadhar Housing Finance Ltd. Model NCD share still 19% of borrowings vs 15.5% actual (blended unaffected). Not committed to git.
