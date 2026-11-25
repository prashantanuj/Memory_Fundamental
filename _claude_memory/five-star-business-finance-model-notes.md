---
name: five-star-business-finance-model-notes
description: Company-specific gotchas for the Five-Star Business Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 069de4fa-7a57-4433-8868-d3fddb81e170
  modified: 2026-11-25T10:56:34.239Z
---

**25-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G) in
`D:\AI Work\NBFCs Model\Five-Star Business Finance Ltd\Financial Model\` (the paths below are old).
Sources: `D:\AI Work\Banks Investor Presentation & Results\Q2FY27\Five-Star Business Finance Ltd\`
(results 26-Oct-2026). Fixed chart-read values that sat in the wrong quarters: disbursements
Q1/Q3/Q4FY26, incremental borrowing amount+cost (all quarters), bank-TL share Mar/Jun-26. CRAR is
disclosed every quarter (Reg 52(4) annexure). Q2 PAT 299.3 Cr includes a Rs 18.75 Cr prior-year tax
reversal. Do NOT rerun `_quarterly_build/co_fs.py` - it holds the old wrong values.
**Same day: FY27E-30E re-projected** from the 26-Oct-2026 call (transcript downloaded from BSE into
`Con Call Transcript\Q2FY27 Con Call Transcripts` with the user's OK) + `Q2FY27 Guidance Map` tab
(last sheet). PAT 1,183 / 1,434 / 1,799 / 2,183 Cr; EPS 40.1 / 48.6; RoE 14.9 -> 17.4%; AUM
16,313 / 20,060 Cr; CRAR 47 -> 43%. **This replaces the "re-levering to 2x D/E" call below**:
borrowings/advances now 0.60-0.66x (cash ~8-9% of assets), D/E ~1.4x FY30E; 2x needs faster growth
than modelled (flagged to user). Drivers cols F..I: BS r49/50/51/54/55; Segment Profile r16/28/29;
PL r73-78; Asset Quality r6/9; Capital Adequacy r15; Disbursement-AUM C..F r10/14/16-18.
Model CoF FY27E reads 8.1% (two-point average) = ~8.8% company basis.
**Write-ups done 25-Nov-2026** in `Result Update NBFC\Q2FY27 Result Update\Five-Star Business
Finance Ltd\` (CreditAccess docx as layouts): Concall Key Takeaways (2 pages) and
`_Q2FY27RU_write up.docx` (1 page, ~1,100 words); rating / target price left for the user.
Ratios!B3 CMP = 424.55 (NSE close 25-Nov-2026, Screener) -> P/ABV 1.5x FY27E / 1.3x FY28E.

Five-Star Business Finance Ltd (NSE FIVESTAR / BSE 543663) model lives at
`D:\AI Work\NBFCs\Five-Star Business Finance Ltd\Financial Model\` — `build_fivestar_model.py` +
`FIVESTAR_Financial_Data_Extract.md` + `Five-Star Business Finance - Financial Model.xlsx`.
Built following [[nbfc-financial-model-workflow]]; India Shelter / Aavas were the closest
references. FY23A–FY26A audited standalone + FY27E–FY30E forecast; FY22A opening hardcoded.

Gotchas:
- **Reports in Rs LAKHS** → every hardcode ÷100 to Rs Cr. Ratios tab Rs Mn (×10). **FV Re 1**
  (not Rs 10) — no split/bonus; equity share capital only creeps 29.13→29.52 Cr on ESOP exercise.
- **Pure STANDALONE** — Five-Star has NO subsidiary / associate / JV (AR2026 note 42 explicitly:
  not required to prepare consolidated). Standalone == the whole entity; no consol memo column.
- **Single Ind AS 108 segment** (business + small housing loans, one CODM view). NBFC-ICC,
  **non-deposit-taking**. **NO subordinated / perpetual debt EVER** → Tier II = 0 every year;
  BS rows 13/14 (sub-debt, lease) kept 0, lease liabilities folded into Other Liabilities.
  Funding = Debt Securities (plain NCD, ~9% of borrowings) + Borrowings-other (bank TL ~66% +
  securitisation ~16% + ECB ~6%). ECB scaling fast (ADB tranche planned).
- Source of record: **AR2026** ("ar 2026.pdf") p134/p136 (BS/P&L FY26+FY25), **AR2024** p122/p124
  (FY24+FY23), **AR2023** p113/p115 (FY22 opening). AR statement pages render CLEAN with
  pdfplumber `extract_text(x_tolerance=1.5, layout=True)`; **note tables (stage recon, ECL by
  DPD) render ROTATED/mirrored** — use the MD&A stage table + Q1FY27 PPT "ECL Provisioning" page
  instead. pdftotext -layout is fast for indexing but mangles the two-column statements.
- **AUM == gross on-book loan portfolio** (ex-ECL) — Five-Star does negligible off-book
  assignment (securitised pools stay on balance sheet). So Disbursement-AUM tab "gap" = just the
  ECL allowance (~Rs 240 Cr FY26A), NOT a DA pool. FY26A AUM Rs 13,224.6 Cr; net advances
  Rs 12,984.8 Cr. AR2024 MD&A loosely calls it "Consolidated AUM" — ignore, there is no consol.
- **MAIDEN DIVIDEND**: Rs 2.00/sh (200% of Re 1 FV) declared for **FY25A and FY26A** (~5.4%
  payout FY26); **NIL FY22A–FY24A** (AR2024: "No dividend has been declared or paid").
- **FY26 CREDIT-COST SPIKE is the whole story**: impairment Rs 216.3 Cr (FY25 Rs 89.0 Cr), GNPA
  1.79%→3.37%, **PAT essentially FLAT YoY (+2.5%)** despite +11% AUM. Cause: micro-LAP stress
  after the **~200 bps Oct-2024 lending-rate cut** + MFI-sector customer-overlap deleveraging.
  PPOP was fine (+10.5%) — the hit was entirely below PPOP. FY26 write-offs Rs 154.8 Cr
  ("technical", recoveries continue). Q1FY27 already turning (1+DPD −60 bps, 30+DPD −31 bps QoQ).
- **PCR – Stage 3 structurally LOW ~41–54%** (41.4% FY26A, FELL from 51.3% as the Stage-3 pool
  doubled faster than provisions). 100% mortgage-secured at ~40–45% LTV on self-occupied
  residential property → **do NOT "fix"** (India Shelter / Aptus logic). Stage 3 == RBI NPA, no
  divergence. Stage 2 ballooned FY25A (Rs 934 Cr) & FY26A (Rs 1,232 Cr, 9.3% of book) — the
  leading stress indicator; coverage cut deliberately (lean on collateral not P&L).
- **Capital adequacy FULLY DISCLOSED** in every AR "Regulatory capital" note (Tier I, Tier II,
  RWA, CRAR absolutes) — the tab uses the disclosed figures, does NOT derive them (contrast
  Aavas/India Shelter). CRAR 75.2/67.2/50.5/50.1/51.9% FY22A–26A. Model reproduces reported CRAR
  to the bp. FY23→FY24 fall = post-IPO cash deployed into loans.
- Implied yield calibrated on **average NET advances** runs ~25–26% (vs deck "portfolio yield"
  on avg AUM ~23–24%) — statutory Interest income also carries deposit/G-sec interest. Implied
  CoF FY23A/FY24A (~7.8%/8.9%) sits BELOW the deck contractual CoB (~9.7%) because a 2-point
  balance average understates a year of very rapid post-IPO borrowing growth — flagged, and
  CoF-other is back-solved to hit audited Finance Costs (calibration row 36 = 100%).
- **CENTRAL FORECAST CALL = RE-LEVERING.** Management guides **Gross D/E 1.11x (FY26A) → ~2.0x**
  over 6–8 quarters. Model borrowings/net-advances 0.63x → 1.00x by FY30E → D/E ~2.06x, CRAR
  52%→~35%, **RoE roughly HELD ~15%** (rising leverage offsets a compressing spread + still-
  normalising credit cost; it does NOT recover to high-teens), RoAA eases 8.7%→~5%. BS row 50
  is the scenario lever. Cash-&-bank plug runs elevated (~13–17% of assets) through the
  re-levering phase (debt raised ahead of deployment) — flagged in the BS note.
- FY27 guidance (Q1FY27 call 27-Jul-2026): AUM growth **~20%**; credit cost **1.7–1.9%** of AUM
  trending to lower end, **GNPA <3%**, write-offs Rs 225–250 Cr; yield contraction "largely
  done", settling **~22%** contractual, spreads flat; opex/assets **5.75–6.0% FY27** then
  operating leverage **from FY28** (steady-state 5.25–5.5%); ~50–60 branch adds/yr; **new
  product launch in 3–6 months** (single-product concentration was the FY26 lesson).
- **Verified** via `formulas` engine: 0 Excel error cells; BS CHECK = 0.00 all forecast years
  (±0.01 rounding FY24A/FY26A); BS ties to reported Total Assets (8,702.83 / 11,688.78 /
  14,420.56 / 15,789.74); EPS ties as-reported basic (20.71/28.64/36.61/37.31, FV Re 1);
  computed PBT/PAT tie reported memo (≤0.02 Cr); PPOP ties deck (PBT + loan losses); Segment
  Profile yield/CoF calibration 99.95–100.00%; Capital Adequacy model CRAR == reported to the
  bp. `formulas` key format: `'[Five-Star Business Finance - Financial Model.xlsx]SHEETNAME'!A1`
  (filename original case, sheet UPPERCASED).
