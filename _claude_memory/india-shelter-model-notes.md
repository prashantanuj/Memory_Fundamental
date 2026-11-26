---
name: india-shelter-model-notes
description: Company-specific gotchas for the India Shelter Finance Corporation Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 94292e73-f8e1-4110-bd9a-ca38f91d4992
  modified: 2026-11-26T04:59:16.299Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G) in
`D:\AI Work\NBFCs Model\India Shelter Finance Corporation Ltd\Financial Model\` (path below is old).
Sources: `Banks Investor Presentation & Results\Q2FY27\<company>\` (results 5-Nov-2026), call
transcript in `Con Call Transcript\Q2FY27 Con Call Transcripts`. Corrected: Q3FY26 RoE/RoA had
9M-style values (now 16.6/5.7%), Q3/Q4FY26 credit cost 0.6/0.3%, Mar-26 CRAR 56.4% (restated).
Disbursement booking moved to realisation basis in Q1FY27 (641 vs 1,046 clearance); Q2 QoQ uses 1,046.
Q2: PAT 145.6, gross AUM 11,997, CRAR 53.5%. Do NOT rerun `_quarterly_build/co_ishelter.py`.
**Same day: FY27E-30E re-projected** from the Q2FY27 call + `Q2FY27 Guidance Map` tab (last
sheet). PAT 610 / 730 / 882 / 1,077 Cr; EPS 56.1 / 67.1; RoE 17.7 -> 19.6%; gross AUM 13,804 /
17,531 / ... / 27,612 (below the Rs 30,000 Cr FY30 target); CRAR 50 -> 37%; FY27E PAT +21% vs
~25% management aim (flagged). Borrowings/advances now 0.76-0.81x (was 0.88x, piled cash). Fixed
"Other income" driver (was 0.1% of assets ~Rs 10 Cr vs <Rs 1 Cr actual). Drivers cols F..I: BS
r50/51; Segment Profile r15/27/28; PL r73-79; Asset Quality r6/9; Capital Adequacy r15;
Disbursement-AUM C..F r10/14/16-18.
**Write-ups done 26-Nov-2026** in `Result Update NBFC\Q2FY27 Result Update\India Shelter Finance
Corporation Ltd\` (Five-Star docx as layouts): Concall Key Takeaways (2 pages) and
`_Q2FY27RU_write up.docx` (1 page); rating / target price left for the user. Ratios!B3 CMP =
622.75 (NSE close 25-Nov-2026, Screener chart) -> P/ABV 1.9x FY27E / 1.6x FY28E. NBFC Model
Update Status file refreshed 26-Nov-2026 to show India Shelter as worked.

India Shelter Finance Corporation Ltd (NSE INDIASHLTR / BSE 544044) model lives at
`D:\AI Work\NBFCs\India Shelter Finance Corporation Ltd\Financial Model\` —
`build_indiashltr_model.py` + `INDIASHLTR_Financial_Data_Extract.md` +
`India Shelter Finance - Financial Model.xlsx`. Built 07-Sep-2026 following
[[nbfc-financial-model-workflow]]; PNB Housing was the closest reference (affordable HFC).
FY23A-FY26A audited standalone + FY27E-FY30E forecast.

Gotchas:
- **Reports in Rs LACS.** Every hardcode restated to Rs Crore (÷100). Ratios tab Rs Mn (×10).
  Source of record: AR2026 p208/209 (FY26/FY25 standalone BS+P&L), AR2024 p92 (FY24/FY23,
  two-column layout — use pdfplumber layout mode), AR2023 p125 (FY22 opening). AR2026 MD&A
  "Annexure 7" p185-193 has a clean Rs-Cr BS/P&L/ratio summary + the FY27 outlook.
- **Affordable NBFC-HFC**, single line of business — NO Ind AS 108 segments. Used the PNBHF/
  Sundaram single-blended-yield + two-instrument CoF build (only Debt Securities/NCDs +
  Borrowings-other; **NO deposits, NO subordinated/perpetual debt ever** — RBI Note 44.02
  Tier II = eligible standard-asset ECL only, 0.28% of RWA).
- **IPO Dec-2023** (~Rs 1,200 Cr, ~Rs 800 Cr fresh). Drove CRAR 52.7% (FY23A) → 70.9% (FY24A);
  since drifted to 56.4% (FY26A). Model **deliberately re-levers** the balance sheet in the
  forecast (borrowings/advances 0.73x→0.88x, leverage ~3x→~4x) so ROE rises to ~18% and CRAR
  eases to ~37% by FY30E — a flagged modelling judgement, NOT guided.
- **FV Rs 5.** A FV Rs 10→Rs 5 sub-division happened in FY24 pre-IPO (equity-capital amount
  unchanged, share count doubled). AR2024 restates FY23 EPS Rs 35.43→17.72. Model headline
  EPS row (PL row 67) = reported basic for FY23A-26A (17.72/26.24/35.10/46.63), computed on
  period-end shares for the forecast — because FY24 weighted-avg (IPO mid-year) ≠ period-end.
- **PPOP/PBT/PAT computed, not hardcoded.** The statutory line items foot to reported PBT/PAT
  within Rs 0.01 Cr (2-dp rounding). The company investor-deck P&L is CONSOLIDATED and
  regroups ~Rs 1-2 Cr of fee expense into opex, so its "PPOP" (693.6 FY26) sits ~1.7 Cr below
  the model's statutory-line PPOP (695.3) — carried as a memo row, not forced.
- **Consolidated ≈ standalone.** The one subsidiary, India Shelter Capital Finance Ltd, never
  commenced business and is in voluntary liquidation from 16-Dec-2025. No consol memo column.
- **Direct Assignment upfront gain** ("Net gain on derecognition", PL row 16) is a big volatile
  P&L swing line (Rs 43.9→79.2→98.1→146.4 Cr FY23-26A, +49% FY26A). DA kept ≤18% of Gross AUM
  per guidance. Modelled at a smoothed 12-14% growth — a real PAT sensitivity.
- **Fee & commission income** jumped FY24→FY25 (Rs 37.8→114.5 Cr) — a reclassification, not
  organic; grow off the FY25 base.
- **Asset quality:** low PCR by design (Stage-3 ECL/Stage-3 gross ~25%, NNPA > gross-adjusted)
  — 100% mortgage-secured, sanctioned LTV 52%; don't "fix" it (same logic as Muthoot gold).
  Full FY24A-FY26A Ind-AS Stage 1/2/3 table available (AR2026 Note 7.8 p228). Gross Stage 3
  1.1/1.0/1.0/1.2% FY23-26A, stepped to 1.5% + 30+DPD 5.2% in Q1FY27 (self-employed
  seasonality; mgmt expects peak end-Q2FY27, improve from Q3FY27). Model GNPA 1.25%→1.4% FY27E
  then eases. No RBI/NHB divergence, no restructured book.
- **Capital Adequacy is ALL DERIVED** — India Shelter discloses only CRAR / Tier I % / Tier II %,
  never an absolute Rs figure, for ANY year. Method: Tier I ≈ regulatory net worth; RWA =
  Tier I ÷ Tier I %; reproduces disclosed CRAR (52.72/70.90/60.59/56.36) by construction.
- **Dividend:** FY25 maiden Rs 5.00/sh (100% of FV); **FY26 final Rs 10.00/sh (200% of FV, 22%
  payout)** — AR2026 Directors' Report p85. Forecast DPS Rs 10→16 (payout ~18-22%).
- **FY27 guidance (Q1FY27 call, explicit & re-iterated):** AUM growth 25-30%; spread >6%
  medium-term; credit cost 40-50 bps; 40-45 branch adds; Stage 3 peak ~1.5% end-Q2FY27. CFO
  also: portfolio yield 14.8%, CoF 8.2% (marginal 7.9%), NHB share 16%.
- Verified via `formulas` engine: 0 Excel error cells; forecast BS CHECK = 0.00 (historical
  ±0.01 rounding, displays 0); BS ties to reported Total Assets & the AR MD&A summary;
  Segment Profile yield/CoF calibration 99.99-100.01%; CRAR model vs reported ties;
  EPS/PBT/PAT tie to filings. `formulas` key format:
  `'[India Shelter Finance - Financial Model.xlsx]SHEETNAME'!A1` (filename original case,
  sheet UPPERCASED).
