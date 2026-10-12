---
name: aptus-value-housing-model-notes
description: Company-specific gotchas for the Aptus Value Housing Finance India Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 6619f6c4-d220-48e5-b436-721ab474e8e0
  modified: 2026-09-07T10:25:20.801Z
---

Aptus Value Housing Finance India Ltd (NSE APTUS / BSE 543335) model lives at
`D:\AI Work\NBFCs\Aptus Value Housing Finance Ltd\Financial Model\` — `build_aptus_model.py` +
`APTUS_Financial_Data_Extract.md` + `Aptus Value Housing Finance - Financial Model.xlsx`.
Built following [[nbfc-financial-model-workflow]]; Aadhar Housing + India Shelter were the closest
references (affordable HFC). FY23A–FY26A audited + FY27E–FY30E forecast.

Gotchas:
- **Built CONSOLIDATED-primary — a deliberate deviation from the house standalone default.** Aptus is
  "one company, two businesses" (Chairman's phrase): the listed NBFC-HFC parent PLUS its **100%**
  subsidiary **Aptus Finance India Pvt Ltd** (NBFC-ICC, business loans / LAP to the self-employed —
  acquired 18-Sep-2015). The sub is **~29% of consolidated PAT** (FY26 PAT ₹275.34 Cr on the AOC-1)
  and **~28% of the loan book**, and *all* guidance / decks / the Q1FY27 call are consolidated. A
  standalone model would miss too much. **Standalone (HFC parent) is a memo** — PL tab Section 9.
  Management will disclose HFC + NBFC separately in the deck "from September 2026" (after this source set).
- **Reports in ₹ LAKHS** → every hardcode ÷100 to ₹ Cr. Ratios tab ₹ Mn (×10). **FV ₹2** (no split /
  bonus in the FY22–FY26 window; IPO Aug-2021).
- Source of record: **AR2026** p279/p280 (consol BS/P&L, FY26+FY25), **AR2024** p230/p231 (consol,
  FY24+FY23 — FY23 shown *as restated in AR2024*: Other income and Impairment each grossed up ~₹4.6 Cr
  vs AR2023; PBT/PAT unchanged — use the AR2024 version), **AR2023** p213/p214 (FY22 opening).
  AR2026 p21 has a clean 6-year yield/CoB/spread/NIM series (consolidated). Quarterly **PPT decks are
  image-only (no extractable text)** — use the quarterly **result** PDFs; the Q1FY27 call transcript
  is text-extractable and carries all FY27 guidance.
- **Single Ind AS 108 segment** (AR2026 note 32/41). Segment Profile = one blended-yield build +
  two-instrument CoF build (Debt Securities / Borrowings-other). **NO deposits, NO subordinated /
  perpetual debt ever.** Borrowing mix (consol, Jun-26): Banks 60 / Securitisation+DA 18 / NCD 14 /
  NHB ~8. Implied blended yield 18.14/17.46/17.43/17.23% FY23A-26A (runs above the company "yield on
  advances" 17.0-17.4% — the model uses the average net-of-EIR book). Implied CoF 8.48/8.65/8.98/8.81%.
- **NO exceptional items any year** → PL tab has no exceptional row. FY26 employee cost carries a
  ~₹5-6 Cr one-time New-Labour-Codes gratuity plan-amendment *inside* "Employee benefits expense"
  (current service cost 40.91 → 210.55 lakh + past service cost 374.34 lakh) — not broken out.
- **Direct-Assignment upfront gain ("Net gain on derecognition", PL row 16) is a HUGE volatile swing
  line:** ₹0 / 0 / 0 / 16.3 / **172.4** Cr FY22A-26A. Off-book margin ~23% now, was ~40%, management
  guides DOWN to **12-15%** (Q1FY27 call) while the pool grows ~20% → modelled −5% FY27E then +5-10%.
  A real PAT sensitivity; the biggest reason model FY27E PAT growth (~15%) sits below the ~20% implied.
- **PCR (Stage-3 ECL / Stage-3 gross) a structurally LOW ~25%** — 100% mortgage-secured at low
  origination LTV (<50%). **Do NOT "fix"** — same logic as India Shelter / Muthoot-gold. Full FY23A-26A
  consolidated Stage 1/2/3 table (AR2026 p333-334, AR2024 p233). Consol GNPA 1.15/1.07/1.19/1.52%
  FY23A-26A; NNPA 1.15% FY26A. **FY26/Q1FY27 asset-quality uptick is the NBFC sub** (Q1FY27 credit cost:
  HFC 0.24%, NBFC 1.4%; consol GNPA stepped to 1.70%, 30+ DPD 6.87%) — management calls it a Jun-26
  month-end timing miss that reversed in July.
- **Aggressive write-off at 500+ DPD** → effective tax rate only ~20% (write-offs tax-deductible;
  credit cost is mostly write-off, not incremental provision). "This will continue" (Q1FY27 call).
  Forecast ETR 20.5-21.5% (FY26A audited 22.1%).
- **Capital Adequacy = REGULATORY (HFC-parent) basis — the only CRAR Aptus discloses.** The AR2026
  standalone RBI note (p229) and the consolidated section (p328) carry IDENTICAL Tier I/II/RWA/CRAR.
  CRAR 77.4/73.0/71.3/71.0% FY23A-26A — **>4× the 15% RBI minimum**. RWA **derived** for FY23A/FY24A
  (= Total capital ÷ CRAR), **disclosed** FY25A/FY26A (₹5,065 / 5,790 Cr). **NO equity raised since the
  Aug-2021 IPO** — 100% internally generated; none modelled. Forecast Tier I rolls with *consolidated*
  PAT − dividend (mild overstatement vs parent-only NOF — flagged, immaterial at 71% CRAR). Model CRAR
  eases only to **~61%** by FY30E (not ~46% — Aptus generates far more capital than it can deploy at
  22-24% growth; the model re-levers only gently, borrowings/advances 0.66x → 0.72x).
- **Dividend history (₹ Cr paid):** FY22A 0 · FY23A 99.60 · FY24A 199.40 · FY25A 224.68 · FY26A 225.08
  (AR2026 p215 SOCIE). DPS ≈ 0 / 2.00 / 4.00 / 4.50 / 4.50 on ~50 Cr shares. FY26 = two interim, no
  final. NHB Act s.29C: ≥20% of net profit to Special Reserve before any dividend. Forecast DPS
  ₹5.00 → 6.50, payout ~19-23% of consol PAT.
- **FY27 guidance (Q1FY27 call, 01-Aug-2026):** AUM growth **22-24%**; gross spread **~9%**, NIM **~13%**;
  opex/AUM **2.6-2.8%** (Q1 2.7%); credit cost **0.5% ± 10 bps**; RoE **>20%**; **60-70 branch adds**
  (33 in Q1); effective tax ~20%. New lending products under evaluation — **in the NBFC entity only**
  (won't touch the HFC principal-business criterion / ROA / ROE). Long-run vision ₹15k → 25k → 50k Cr AUM.
- Opex driven off **target Opex / Average Gross Advances (~2.6-2.7%)**, NOT Cost-to-NTI — the volatile
  DA line distorts NTI (model NTI = deck "Net Income Margin": FY26A ₹1,597 Cr ✓).
- Model RoE holds ~19-20% (roughly in line with the >20% target), drifts down ~50-60 bps; RoA eases
  7.8% → 6.6% as the equity base compounds faster than the book gears up.
- **Verified** via `formulas` engine: 0 Excel error cells; forecast BS CHECK = 0.00 (historical ±0.02
  rounding); BS ties to reported Total Assets (7,176.28 / 9,004.61 / 11,243.41 / 13,047.66);
  Segment Profile yield/CoF calibration 99.99-100.01%; CRAR model reproduces reported
  (77.38/73.03/71.31/71.04%); EPS ties as-reported consol basic (10.11/12.27/15.04/18.84, FV ₹2);
  computed PBT/PAT tie the reported memo rows (≤0.01 Cr). `formulas` key format:
  `'[Aptus Value Housing Finance - Financial Model.xlsx]SHEETNAME'!A1` (filename original case,
  sheet UPPERCASED).
