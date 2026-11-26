---
name: iifl-finance-model-notes
description: "IIFL Finance Ltd NBFC model - company-specific gotchas (built STANDALONE per the 9-tab house pattern; RBI gold-loan embargo Mar-Sep 2024 = the whole story; FY25A a reported loss incl. a Rs 586.5 Cr SR exceptional; 3-entity group with big HFC + Samasta subs memo-only; assignment-strip income is the swing line; capital \"at the edge\")"
metadata: 
  node_type: memory
  type: project
  originSessionId: 416b756f-ccae-4bbe-a5d5-fa014c05cfba
  modified: 2026-11-26T05:19:30.738Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G); model now at
`D:\AI Work\NBFCs Model\IIFL Finance Ltd\Financial Model\`. Source:
`IIFL Finance Databook Q2FY27.xlsx` (downloaded with the user's OK from iifl.com's data-book page,
saved beside the model folder) + Q2FY27 deck for consolidated balance sheet / RoA / RoE. Fixed:
standalone RoE row 64 held annual figures. Databook Sep-26 on+off-book exceeds entity AUM by
~Rs 200 Cr (check row shows it). Q2: standalone PAT 548.5, consol PAT pre-NCI 805, AUM 124,268,
standalone CRAR 17.0%. Do NOT rerun `_quarterly_build/co_iifl.py`.
**Same day: FY27E-30E re-projected** from H1 actuals + 15-Oct call + `Q2FY27 Guidance Map` tab.
**User chose (26-Nov) to INCLUDE a house-assumed Rs 3,500 Cr equity raise at Rs 600 in FY27**
(BS rows 56-57; F7/F8, Capital Adequacy F5, PL F77 wired to them) - replaces the old "raise not
modelled" stance. PAT 2,317 / 2,806 / 3,325 / 3,894 Cr; EPS 52.5 / 57.8; RoE 22.3 -> 18.8%; CRAR
24.3%; no-raise scenario (static on Guidance Map): PAT 2,174 / 2,549, EPS 50.9 / 59.7, CRAR 17.3%.
Assignment gain cut to ~Rs 74 Cr (co-lending). Model yield/CoF are two-point-average basis.
Drivers cols F..I: BS r46-51; Segment Profile r16/31-35; PL r83-92; Asset Quality r6/7/17;
Capital Adequacy r10/16; Disbursement-AUM C..F r10/15.
**Same day: concall takeaways (2 pages) + RU one-pager written** in
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\IIFL Finance Ltd\`; Ratios!B3 = 610.50
(25-Nov close). RU headlines are consolidated but table/estimates standalone; standalone P/ABV
2.3x/1.9x overstates vs ~1.8x on Sep-26 consolidated adjusted book (own computation) - say so in
any valuation. Screener company id 1424.

Model at `D:\AI Work\NBFCs\IIFL Finance Ltd\Financial Model\` (`build_iifl_model.py`, `IIFL Finance - Financial Model.xlsx`, `IIFL_Financial_Data_Extract.md`). Built 06-Sep-2026 to the [[nbfc-financial-model-workflow]] 9-tab pattern, closely mirroring the MMFSL build.

**Basis decision (user chose):** STANDALONE primary (strict house-pattern consistency), NOT consolidated — even though standalone is only ~53% of the Rs 1.08 lakh Cr group AUM and misses all of IIFL Home Finance. The two big subs — **IIFL Home Finance (~98.7%, ~Rs 40,000 Cr AUM, well-capitalised CRAR ~42%)** and **IIFL Samasta microfinance (~99%, MFI-downcycle hit)** — plus the consolidated group are a **full 3-entity + product-vertical memo** on Segment Profile §7 and Disbursement-AUM §4 (user chose "full 3-entity + vertical build").

**Company-specific gotchas:**
- **The RBI gold-loan embargo (04-Mar-2024 → 19-Sep-2024)** [AR24 Note 42] is the entire FY24-FY25 story: barred new gold loans + assignment/securitisation of gold. Standalone gold AUM Rs 24,693 Cr (Q4FY24) → Rs 10,797 Cr (Q2FY25) → Rs 52,581 Cr (FY26). FY24A-FY25A is a BROKEN SERIES; growth rates off FY25A/FY26A are optically absurd (FY26A on-book Loans +67%, AUM +109%). Forecast normalises to 15-22%.
- **FY25A standalone = a reported LOSS of Rs (409.57) Cr**, incl. a **Rs (586.50) Cr exceptional** = 100% provision on Security Receipts (AIF investments → in-specie SPV debentures → assigned to an ARC; RBI 19-Dec-2023 AIF circular) [AR26 Note 35]. Non-recurring, excluded from forecast. FY25A ratios that divide by PAT are n.m.
- **P&L "Net gain/(loss) on derecognition of financial instruments (FVTOCI)" = the assignment INTEREST STRIP** — hugely volatile and embargo-sensitive: FY23A +348.06 / FY24A −166.77 / FY25A −379.12 / FY26A **+735.41** Cr. Modelled as a normalised +8-10% growth line off the FY26A base; it's the key P&L swing factor. Bundled into the model's "Non-Interest & Other Income" block along with net FV changes (also two-signed) + dividend income from subsidiaries (Rs 121.98 Cr FY26A, lumpy, held flat).
- **Not deposit-taking** — all-wholesale funding. Model BS "Other Liabilities & Provisions" is defined as **Total Liabilities − Total Debt** (bundles the lease liability + the large Rs 2,466 Cr "payable on account of assignment/securitisation" line + payables + provisions) so the historical BS ties to the rupee. "Fixed Assets" folds in **Investment Property** (Rs 868.70 Cr Mar-26 — a Mumbai office bought FY25 for Rs 575 Cr).
- **Off-book book is core** — ~37% of standalone AUM (assignment + co-lending). Disbursement-AUM tab builds AUM as on-book BS Loans grossed up by an off-book share (held ~33-36%).
- **Databook is gold** — "IIFL Finance Databook Q1FY27_Final.xlsx" has standalone + consol + HFC + Samasta P&L (MIS format, not statutory), loan growth by product, capital position (Tier I/II/RWA FY18-Q1FY27 for all 3 entities — reconciles to AR statutory CRAR % to <5bp), biz-update yields. Statutory P&L/BS still came from AR24 (FY23/FY24, report p.256/257) + AR26 (FY25/FY26, report p.308/309). Stage 1/2/3 from AR "Credit grading details" (AR26 Note 38A.6) / EAD recon (AR24 Note 38A.3).
- **Asset quality is structurally LOW** — gold is ~91-93% of the standalone book, fully collateralised. Stage-3 EAD % on BS Loans: FY23A 1.23 / FY24A 3.55 (embargo spike, non-gold book) / FY25A 1.85 / FY26A 1.12. Total ECL ~Rs 429 Cr FY26A. PCR (S3) ~49% (rose to ~64% FY25A).
- **CRAR "at the edge"** (management, Q1FY27 call) — standalone 17.84% FY26A, Tier I only **12.24%**. Rs 600 Cr Perpetual Debt (PDI) already used in Tier I. Board enabling resolution for a PROPOSED equity raise (QIP / partial sale of the microfinance sub / debt). **NOT modelled** — at the modelled ~15-22% growth the strong earnings recovery roughly holds CRAR ~17% but Tier I stays thin ~12-13%; management targets faster (25%+) growth which is why a raise is on the table. Key model risk/upside.
- **Dividend:** Rs 4.00/share FY23A, FY24A, FY26A; NIL FY25A (loss). ~15% payout. FV Rs 2.
- **FY25 rights issue:** 4,23,94,270 shares at Rs 300 = Rs 1,271.83 Cr (allotted 17-May-2024). Share count 38.15 → 42.45 → 42.53 Cr.
- **Guidance is mostly CONSOLIDATED** (~25% AUM growth FY27, credit cost 1.5-1.7% → 1.0-1.2%, ROA 3.1-3.3% → 3.6-3.8%, ROE 16-20%, off-book 35-40%). Moody's Ba3 assigned Q1FY27; US$500m social bond; outstanding income-tax demand Rs 475 Cr.
- **Verification clean:** BS CHECK=0 all years, 0 error cells, PL/EPS/CRAR/Tier I tie exactly to filings, yield & CoF builds tie to ~100%, bottom-up ECL ties to <0.1%. Model output: FY27E PAT Rs 1,538 Cr / EPS Rs 36.16 / ROAE 18.7% / CRAR 16.75%; FY30E PAT Rs 2,384 Cr / CRAR 17.05%.
