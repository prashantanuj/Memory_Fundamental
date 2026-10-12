# Aditya Birla Capital Ltd — Financial Data Extract

Source documentation for **`build_abcl_model.py`** / **`Aditya Birla Capital - Financial Model.xlsx`**.
Built **06-Sep-2026**, following the house NBFC-model pattern (Northern Arc / Manappuram / Muthoot / L&T Finance).

All figures **Rs Crore**, **standalone**, **merged (post-amalgamation) basis**, unless stated.
Ratios tab only is Rs Million (= Rs Cr × 10).

---

## 0. The entity & the merger — why the basis is what it is

- **Aditya Birla Capital Ltd (ABCL)** — NSE **ABCAPITAL** / BSE **540691**. The Aditya Birla group's
  diversified financial-services company; parent **Grasim Industries 52.3%** (+ promoter group 16.3%).
- Group businesses: **NBFC lending** (was Aditya Birla Finance Ltd), **Housing Finance** (ABHFL, ~86%
  post an Apr-26 Advent infusion), **Life Insurance** (ABSLI 51%, JV w/ Sun Life), **Asset Management**
  (ABSLAMC ~45%, separately listed), **Health Insurance** (ABHI ~46%), **broking** (Aditya Birla Money 74%),
  **ARC** (Aditya Birla ARC 100%).
- **THE MERGER.** Erstwhile **Aditya Birla Finance Ltd (ABFL)** — the wholly-owned NBFC-Upper-Layer —
  was **amalgamated into ABCL**. Appointed Date **1-Apr-2024**; Scheme sanctioned by NCLT Ahmedabad
  **24-Mar-2025**; **effective 1-Apr-2025** (filing of the order). Pooling-of-interests (Ind AS 103
  Appendix C — common control). ABCL surrendered its NBFC-CIC CoR and the ABFL NBFC-ICC CoR; ABCL
  received a fresh **NBFC-ICC Certificate of Registration on 9-Dec-2025**. [AR2026 Note 66; AR2026 Board
  Report p122; AR2025 Note 65-66 p386-388]
- **Consequence for the model.** Audited **merged-basis standalone** exists for:
  - **FY26A** & **FY25A** — AR2026 (FY25 restated).
  - **FY24A** — AR2025 (FY24 restated, since pooling runs from the earliest period presented; AR2025
    also restated its 1-Apr-2023 opening equity & loan reconciliation).
  - **FY23A** — **never published on a merged basis.** Reconstructed here (see §7).
- Model = **STANDALONE (merged NBFC)**. Consolidated (which adds Housing Finance + Life Insurance +
  equity-accounted AMC / Health) is a **memo only** — its balance sheet carries ~Rs 1.07 lakh Cr of
  life-insurance policyholder liabilities and does not fit the NBFC template.

Columns: **B = FY23A** (reconstruction, flagged blue) · **C = FY24A** · **D = FY25A** · **E = FY26A**
(all audited merged) · **F–I = FY27E–FY30E** (forecast).

---

## 1. Standalone P&L (merged), Rs Cr

| Line | FY23A* | FY24A | FY25A | FY26A | Source |
|---|---|---|---|---|---|
| Interest Income | 8,950* | 12,134.06 | 14,029.35 | 16,149.57 | AR2025 p241; AR2026 p255; Note 27 |
| Dividend Income | 186* | 78.32 | 236.60 | 311.17 | Note 28 (FY26: assoc 311.15 + FVTPL 0.02) |
| Fees & Commission Income | 420* | 511.31 | 495.34 | 678.96 | Note 29 (advisory 374.93 + brokerage 304.03 FY26) |
| Net Gain on FV Changes | 90* | 183.79 | 277.02 | 87.08 | Note 30 |
| Net Gain on Derecognition (amortised cost) | 15* | 18.54 | 97.15 | 246.22 | Note 31 |
| Gain on Sale of Investments | 5* | 635.77 | 283.22 | – | Note 32 (see §5) |
| Other Income | 35* | 63.39 | 134.39 | 112.04 | Note 33 |
| **Total Revenue from Operations** | 9,691* | 13,561.79 | 15,418.68 | 17,473.00 | as filed |
| **Total Income** | 9,726* | 13,625.18 | 15,553.07 | 17,585.04 | as filed |
| Finance Costs | 5,000* | 6,468.64 | 7,981.36 | 9,111.96 | Note 34 (FY26: DebtSec 3,250.02 + Borr-other 5,320.70 + Sub 441.10 + Lease 19.04 + Other 10.79 + FVTPL-DebtSec 70.31) |
| Impairment on Financial Instruments | 905* | 1,355.66 | 1,447.57 | 1,569.43 | Note 35 (FY26: write-off-net-recov 1,572.03; Stage III (75.32); **Delinquency Support (149.44)**; Stage I&II 216.55; DA 1.35; TR 4.82; Inv (0.56)) |
| Employee Benefits Expense | 830* | 968.54 | 1,119.07 | 1,340.49 | Note 36 |
| Depreciation & Amortisation | 105* | 122.45 | 133.80 | 146.65 | Note 37 |
| Other Expenses | 600* | 927.48 | 944.47 | 1,237.00 | Note 38 (Business Support 339.75 vs 155.31 FY25 — the FY26 opex bulge) |
| **Total Expenses** | 7,440* | 9,842.77 | 11,626.27 | 13,405.53 | |
| **PBT before Exceptional** | 2,286* | 3,782.41 | 3,926.80 | 4,179.51 | |
| Exceptional Items | – | – | – | **(11.54)** | AR2026 Note 70 — one-time New Labour Codes past-service cost |
| **PBT** | 2,286* | 3,782.41 | 3,926.80 | 4,167.97 | |
| Current Tax | 600* | 933.29 | 978.20 | 1,000.21 | |
| Short/(Excess) prior-year tax | – | (30.08) | (0.44) | (1.86) | |
| Deferred Tax | (32)* | (55.95) | (8.18) | 60.30 | |
| **Total Tax** | 568* | 847.26 | 969.58 | 1,058.65 | |
| **PAT** | **1,693\*** | **2,935.15** | **2,957.22** | **3,109.32** | |
| OCI | – | (14.49) | (54.32) | 125.63 | |
| **EPS — basic (Rs, FV 10)** | 7.00* | 11.49 | 11.36 | 11.90 | Note 39 |
| — diluted | – | 11.40 | 11.26 | 11.78 | |
| Wtd-avg shares (Cr) | – | – | 260.4185 | 261.3088 | Note 39 |

\* **FY23A = reconstruction** — see §7. Every FY23A P&L line is an estimate.

**Dividend:** **NIL, every year.** ABCL has never paid a dividend ("The Board do not recommend any
dividend" — AR2026 Board Report p123). Only the statutory ≥20% transfer to **Special Reserve u/s 45-IC**
of the RBI Act (Rs 621.78 Cr FY26A). Model retains 100% of PAT.

---

## 2. Standalone Balance Sheet (merged), Rs Cr

| Line | FY23A* | FY24A | FY25A | FY26A | Source |
|---|---|---|---|---|---|
| Cash & Cash Equivalents | (plug) | 199.34 | 2,376.77 | 467.47 | AR2025 p240; AR2026 p254 |
| Bank Balances other | (plug) | 1,044.07 | 0.01 | 16.07 | |
| Derivative Fin. Instr. (asset) | 0.84 | 10.41 | 31.03 | 1,149.91 | FY26 large — ECB cross-currency-swap MTM |
| Trade + Other Receivables | ~55* | 43.71 | 44.19 | 86.12 | |
| **Loans (net)** | **78,858.72** | **103,916.49** | **122,344.51** | **150,635.11** | Note 7 (FY23A = merged gross 80,462.05 − ECL 1,603.33, AR2025 Note 7.1) |
| Investments | 8,000* | 11,634.90 | 12,829.40 | 16,691.37 | Note 8 (FY26: equity-in-subs 7,532.70 + JV 1,346.20 + assoc 29.75 + pref 123.72 strategic; ~7,659 treasury) |
| Other Financial Assets | ~150* | 81.91 | 417.81 | 290.17 | Note 9 (incl. EIS on DA: 62.89 FY25 / 216.93 FY26) |
| Non-Financial Assets (total) | ~1,000* | 1,138.47 | 1,256.17 | 1,249.71 | current tax, DTA, PP&E, ROU, goodwill 64.46, intangibles, inv. property 13.07 |
| **Total Assets** | **88,843\*** | **118,069.30** | **139,299.89** | **170,585.93** | |
| Debt Securities | 23,534.86 | 30,527.10 | 37,065.73 | 49,211.63 | Note 19; FY23A per AR2025 Note 66 |
| Borrowings (other than debt sec.) | 44,785.97 | 58,893.03 | 69,860.79 | 82,141.75 | Note 20; FY23A per AR2025 Note 66 |
| Subordinated Liabilities | 2,449.90 | 2,872.01 | 4,209.16 | 7,061.33 | Note 21 (FY26: perpetual 1,516.07 + sub-debt 5,545.26) |
| Lease Liabilities | 196.48 | 302.75 | 266.45 | 246.43 | |
| **Borrowings (model total, incl. lease)** | **70,967.21** | **92,594.89** | **111,402.13** | **138,661.14** | RBI-schedule ex-lease: 1,11,135.68 / 1,38,414.71 [Note 72A] |
| Other Liabilities & Provisions (model) | ~1,900* | 3,440.47 | 2,704.12 | 3,223.67 | deriv-liab + trade payables + other fin liab + curr-tax + provisions + other non-fin |
| Equity Share Capital | 2,417.99 | 2,600.02 | 2,607.01 | 2,619.61 | Note 25 |
| Other Equity | 13,557.96 | 19,433.92 | 22,586.63 | 26,081.51 | Note 26 |
| **Net Worth** | **15,975.95\*** | **22,033.94** | **25,193.64** | **28,701.12** | FY23A = AR2025 SoCiE "Balance as at 1-Apr-2023" (13,557.96 + 2,417.99) — audited |

Model BS summary lines: **Cash & Bank is the balancing plug** for FY27E-30E → CHECK = 0.00.
FY24A/FY25A/FY26A tie to reported Total Assets **to the rupee**. FY23A ties by construction.

Company-quoted standalone ratios [AR2026 MD&A p117; AR2025 p97]:
**D/E** 4.19x (FY24A) · 4.41x (FY25A) · 4.82x (FY26A) · **CRAR** 18.97%* / 18.22% / 16.79% ·
**Tier I** 16.95%* / 15.94% / 13.82% · **RoE (adj.)** 15.8% / 14.1% / 15.1%.

---

## 3. Asset Quality — Ind-AS Stage 1/2/3 (merged standalone), Rs Cr

Gross carrying amount [AR2025 Note 7.1 → 1-Apr-2023 opening & Mar-24; AR2026 Note 7.1 → Mar-25 & Mar-26]:

| | FY23A (1-Apr-23) | FY24A (Mar-24) | FY25A (Mar-25) | FY26A (Mar-26) |
|---|---|---|---|---|
| Stage 1 gross | 75,767.59 | 100,952.21 | 119,431.39 | 148,655.02 |
| Stage 2 gross | 2,187.36 | 2,094.24 | 1,914.12 | 1,669.43 |
| Stage 3 gross (GNPA) | 2,507.10 | 2,649.06 | 2,777.43 | 2,024.46 |
| **Total gross** | **80,462.05** | **105,695.51** | **124,122.94** | **152,348.91** |
| Stage 1 ECL | 374.73 | 377.63 | 415.41 | 636.00 |
| Stage 2 ECL | 70.66 | 80.32 | 113.62 | 109.58 |
| Stage 3 ECL | 1,157.94 | 1,322.45 | 1,249.40 | 968.22 |
| **Total ECL** | **1,603.33** | **1,780.40** | **1,778.43** | **1,713.80** |
| GS3 % | 3.12% | 2.51% | 2.24% | 1.33% |
| GS2 % | 2.72% | 1.98% | 1.54% | 1.10% |
| **PCR (Stage-3 ECL / Stage-3)** | 46.2% | 49.9% | 45.0% | 47.8% |
| Gross write-offs during year | ~1,400* | 1,702.85 | 1,947.31 | 1,842.47 |

**PCR is structurally sub-50%** — ~72% of the book is **secured** (MSME LAP/LRD/working-capital against
property & cash-flows) and ~40% of the unsecured Stage-3 is under **Central-Government guarantee**
(CGTMSE/CGFMU). Management: "given the proportion of secured loans… the provision coverage is quite
adequate." Do **not** "fix" it upward.

Company-reported **entity-level** deck figures (EAD basis, incl. non-fund): GS2+GS3 5.84% (Mar-23) →
4.49% → 3.78% → **2.42%** (Mar-26); Stage-3 PCR 46 → 50 → 45 → **47.8**. Credit cost (NBFC deck)
1.50% (FY23/24) → 1.31% (FY25) → **1.18%** (FY26) → **1.03%** (Q1FY27). Q1FY27 GS3 **1.30%**.

Segment asset quality Mar-26 [Q4FY26 PPT p24]: Personal&Consumer GS3 1.3% / PCR 77% · Unsecured-Biz
GS3 1.5% / PCR 48% · Secured-Biz GS3 1.0% / PCR 36% · Corporate GS3 1.7% / PCR 48%.

---

## 4. Capital Adequacy (standalone merged)

| | FY23A* | FY24A | FY25A | FY26A |
|---|---|---|---|---|
| Tier I (%) | 13.92%* | 16.95% (unaud.) | 15.94% | 13.82% |
| Tier II (%) | 2.46%* | 2.02% (unaud.) | 2.28% | 2.97% |
| **CRAR (%)** | **16.38%\*** | **18.97%** (unaud.) | **18.22%** | **16.79%** |
| Tier I Capital (Rs Cr) | — | — | 20,678.75 | 22,378.38 |
| Tier II Capital (Rs Cr) | — | — | 2,962.90 | 4,806.98 |
| RWA (Rs Cr) | — | — | — | **1,61,891.03** (4-qtr avg) |

Sources: FY25A/FY26A [AR2026 Note 59 & Note 72B — RBI 2025 Capital-Adequacy Directions]. FY24A "unaudited"
[AR2025 MD&A p97]. **FY23A = erstwhile-ABFL FY23 standalone CRAR 16.38% (Tier I 13.92% / Tier II 2.46%)**
used as the FY23A proxy [AR2024 MD&A p74]. RBI NBFC-UL minimum 15% (Tier I 10%). FY26 perpetual debt
Rs 1,516.07 Cr = 6.61% of Tier I. Sub-debt raised FY26 Rs 1,920 Cr; perpetual raised FY26 Rs 925 Cr.

**FY27E: Rs 4,000 Cr preferential equity raise** — completed Q1FY27: **Rs 3,080 Cr from promoter /
promoter group + Rs 920 Cr from International Finance Corporation** (World Bank); 87.5% earmarked for
NBFC growth [Q1FY27 press release & earnings call]. Modelled as an FY27E equity injection (~16 Cr new
shares) → CRAR steps to ~17.8%, then drifts to ~15.7% by FY30E on retained-profit-only growth.

---

## 5. Strategic stake sales in "Gain on Sale of Investments"

- **FY24A** Rs 635.77 Cr — ABSLAMC offer-for-sale (ABCL + Sun Life sold 4.86% + 6.30%, ~Rs 570 Cr to
  ABCL's balance sheet) + others [AR2024 MD&A p68]. Deck one-off (net of tax) ~Rs 433 Cr.
- **FY25A** Rs 283.22 Cr — sale of the **entire 50.002% in Aditya Birla Insurance Brokers Ltd** to Edme
  Services (30-Aug-2024; Rs 262.74 Cr net of tax) + ABSLAMC 0.14% (Rs 20.48 Cr) [AR2026 Note 62].
  Deck one-off (net) ~Rs 191 Cr.
- **FY26A / forecast** — NIL.

---

## 6. NBFC-business (lending-segment) history — deck / MD&A, Rs Cr

Used to (a) reconstruct FY23A and (b) populate the Disbursement-AUM & Quarterly memo tabs.
This is the **lending-business** view — below the merged standalone, which adds the holding-company
dividend / stake-sale stub.

| | FY22 | FY23 | FY24 | FY25 | FY26 |
|---|---|---|---|---|---|
| Lending AUM | 55,180 | 80,556 | 105,639 | 126,351 | 159,916 |
| On-book gross advances | — | 80,462 | 105,696 | 124,123 | 152,349 |
| Disbursements | 24,018 | 49,223 | 64,387 | 67,520 | 84,204 |
| Gross Revenue (incl. fee) | — | ~9,400 | 12,436 | 14,522 | 16,977 |
| Interest Cost | — | ~5,000 | 6,139 | 7,583 | 8,807 |
| NII (incl. fee) | 4,410 | ~4,403 | 6,296 | 6,940 | 8,170 |
| Operating Expenses | — | ~1,418 | 1,957 | 2,136 | 2,574 |
| Credit Provisioning | — | ~885 | 1,352 | 1,444 | 1,573 |
| PBT | — | 2,090 | 2,987 | 3,360 | 4,023 |
| PAT | — | 1,553 | 2,221 | 2,501 | 3,001 |
| RoA | — | ~2.30% | 2.46% | 2.27% | 2.25% |
| RoE | 11.9% | 14.8% | 17.1% | ~14% | ~15% |
| Avg yield incl. fee | — | ~13.5% | 13.70% | 13.10% | 12.68% |
| NIM incl. fee | — | ~6.84% | 6.90% | 6.22% | 6.06% |
| Cost-to-Income | — | ~32.1% | 31.08% | 30.78% | 31.50% |

Sources: [AR2024 p68-74; AR2025 p67-72; AR2026 MD&A p88-91; Q4FY26 PPT p18-25]. FY23 P&L rows are
back-solved from the AR2024 "+43% y-o-y" statements + the NII/PBT/PAT charts; FY22 figures are chart reads.

**Customer-segment AUM** (Rs Cr, period-end):

| | Mar-23 | Mar-24 | Mar-25 | Mar-26 |
|---|---|---|---|---|
| Personal & Consumer | 15,442 | 17,434 | 15,532 | 21,432 |
| Unsecured Business | 8,409 | 10,979 | 12,066 | 17,792 |
| Secured Business / MSME | 31,944 | 45,256 | 57,992 | 73,659 |
| Corporate / Mid-Market | 24,761 | 31,970 | 40,760 | 47,033 |
| Secured share of book | 71% | 72% | 74% | 72% |

**Borrowing mix** (Mar-26, RBI schedule, Rs 1,38,414.71 Cr ex-lease) [AR2026 Note 72A]:
Term Loans + ECB + WCDL **79,986.86 (57.8%)** · NCDs 39,629.24 (28.6%; incl. Rs 1,476.74 FVTPL) ·
Commercial Paper 9,582.39 (6.9%) · Subordinated Debt 5,545.26 (4.0%) · Perpetual Debt 1,516.07 (1.1%) ·
Inter-Corporate Borrowing 1,390.57 + CC/CBLO 764.32 (1.6%). ECB ~Rs 12,280 Cr, fully hedged.
Ratings **AAA** (CRISIL, ICRA, India Ratings, CARE) / **A1+**. Avg cost of borrowing **7.49%** FY26.

---

## 7. FY23A reconstruction — method & anchors

FY23A merged-standalone was **never published**. Built as **erstwhile ABFL FY23 + ABCL holding-company
FY23**, netted, with these **audited-derived anchors**:

| Item | FY23A value | Anchor |
|---|---|---|
| Gross advances | 80,462.05 | AR2025 Note 7.1 — "Opening Balance of Gross Carrying Amount" 1-Apr-2023 |
| Stage 1/2/3 gross | 75,767.59 / 2,187.36 / 2,507.10 | same |
| Total ECL | 1,603.33 | AR2025 Note 7.1(b) — opening ECL 1-Apr-2023 (S1 374.73 / S2 70.66 / S3 1,157.94) |
| **Net advances** | **78,858.72** | = gross − ECL (ties to AR2025 Note 66 "ABFL Loans taken over, Mar-23" Rs 78,849.50 + holdco Rs 9.70) |
| Debt Securities | 23,534.86 | AR2025 Note 66 — ABFL assets/liabilities taken over, "Comparative Period 31-Mar-2023" |
| Borrowings (other) | 44,785.97 | same |
| Subordinated Liabilities | 2,449.90 | same |
| Lease Liabilities | 196.48 | same |
| **Net Worth** | **15,975.95** | AR2025 Statement of Changes in Equity — "Balance as at 1st April 2023": Other Equity 13,557.96 + Equity Capital 2,417.99 |
| Equity Share Capital / shares | 2,417.99 / 241.799 Cr | same |

**Estimated** (flagged blue, ~±10% uncertainty): FY23A **P&L lines** (calibrated to reconstructed
PAT ≈ Rs 1,700 Cr = ABFL FY23 PAT Rs 1,553 Cr + holdco FY23 PAT Rs 141.29 Cr per AR2024 p231),
**Investments** (Rs 8,000 Cr = ABFL Mar-23 Rs 3,702.70 + holdco ex-ABFL ~Rs 4,300), **Fixed Assets**
(Rs 400 Cr), **Other Liabilities** (Rs 1,900 Cr), **Other Assets** (Rs 1,050 Cr), **Cash & Bank**
(residual Rs 534 Cr), **CRAR** (16.38% = ABFL FY23 proxy), **write-offs** (Rs 1,400 Cr).

ABCL holding-company FY23 standalone (pre-merger, AR2024 p230-231): Total Assets Rs 10,282.24 Cr ·
Total Equity Rs 10,097.94 Cr · Total Income Rs 222.52 Cr · PBT Rs 184.20 Cr · **PAT Rs 141.29 Cr**
(mostly dividend income Rs 186.28 Cr from ABSLAMC / ABSLI / etc.). ABFL FY23 net worth ≈ Rs 11,426 Cr
(AR2025 Note 66: Mar-23 total assets 84,122.82 − total liab 72,696.61).

---

## 8. Consolidated (memo)

[AR2026 p438-441; Q4FY26 PPT p5-7]

| | FY24A | FY25A | FY26A |
|---|---|---|---|
| Segment revenue | ~39,536 | 47,104 | **53,871** |
| Revenue from Operations (statutory) | — | 40,589.98 | 45,508.98 |
| PBT | — | 4,842.84 | 5,271.24 |
| PAT (total, incl. NCI) | — | 3,409.89 | 3,863.80 |
| **PAT attributable to owners** | ~3,332 | **3,332.32** | **3,764.49** |
| PAT ex one-offs (deck) | 2,902 | 3,142 | 3,797 |
| EPS (total, Rs) | — | 12.80 | 14.41 |
| Total Assets | — | 279,061.38 | 335,393.12 |
| Equity attributable to owners | — | 30,388.72 | 34,423.11 |
| Non-Controlling Interests | — | 1,958.33 | 2,344.29 |
| Policyholders' Liabilities | — | 98,350.55 | 107,377.59 |
| Consol Loans (NBFC + HFC) | — | 152,643.80 | 195,330.75 |
| Share of profit of Assoc/JV (AMC + Health) | — | 416.80 | 451.45 |

Business-wise PBT FY25 → FY26 [Q4FY26 PPT p7]: Lending ex-HFC 3,360 → 4,034 · HFC 419 → 839 ·
AMC 1,245 → 1,268 · Life Ins 158 → 288 · Health Ins 6 → 47 · Others 287 → (298).
Group AUM (AMC + Life + Health) **Rs 5.91 lakh Cr** FY26A (Rs 7.53 lakh Cr Q1FY27). Overall lending
portfolio (NBFC + HFC) **Rs 2.07 lakh Cr** FY26A (Rs 2.19 lakh Cr Q1FY27).

**ABHFL (Housing Finance)** FY25 → FY26 [Q4FY26 PPT p32]: NII 1,126 → 1,756 · PBT 419 → 832 ·
PAT 323 → 647 · Net Worth 3,783 → 5,979 · Borrowings 26,102 → 37,891 · RoA 1.46% → 1.88% ·
RoE 11.03% → 14.27% · CRAR 16.54% → 18.98% · D/E 6.90x → 6.34x. Q1FY27 AUM Rs 51,833 Cr (+50%),
PBT Rs 300 Cr (+95%); Advent put in Rs 2,750 Cr primary (ABCL now ~86%).

---

## 9. Q1FY27A reference (quarter ended 30-Jun-2026)

[Q1FY27 press release; Q1FY27 earnings-call transcript 31-Jul-2026]

- Consolidated PAT **Rs 1,175 Cr (+40% YoY)**; consol revenue Rs 14,731 Cr (+29%).
- **NBFC**: AUM **Rs 1,67,456 Cr** (+28% YoY, +5% QoQ) · disbursements Rs 21,201 Cr (+34%) ·
  NII Rs 2,377 Cr (+28%) · PBT Rs 1,222 Cr (+32%) · PAT Rs 927 Cr (+35%) · RoA **2.39%** (+14 bp YoY) ·
  NIM+Fee 6.07% · Opex/AUM 1.95% · credit cost 1.03% · **GS3 1.30%** (−97 bp YoY) · PCR 48.2%.
- **Rs 4,000 Cr equity growth capital** raised (preferential: Rs 3,080 Cr promoter/group + Rs 920 Cr IFC).
- **Gold-loan foray** — live Q2FY27, target 200–300 standalone branches by Mar-27 (not separately modelled).
- HFC AUM Rs 51,833 Cr (+50%); AMC MF QAAUM Rs 4,27,675 Cr (+6%); Life FYP Rs 952 Cr (+20%); Health GWP Rs 2,196 Cr (+50%).

---

## 10. Forecast drivers (FY27E–FY30E) — summary

| Driver | FY27E | FY28E | FY29E | FY30E | Basis |
|---|---|---|---|---|---|
| Net advances growth | 25% | 23% | 20% | 17% | "double AUM in 3 yrs" ≈ 26% CAGR; Q1FY27A +28% |
| Blended yield (avg net adv) | 11.58% | 11.42% | 11.28% | 11.18% | FY26A implied 11.83%; RBI easing vs mix-shift to PL/gold |
| Blended cost of funds | ~7.15% | ~7.05% | ~6.97% | ~6.93% | FY26A implied 7.29%; falling rates |
| Impairment / avg gross adv | 1.15% | 1.10% | 1.05% | 1.00% | FY26A NBFC 1.18%, Q1FY27A 1.03% |
| Opex envelope / prior assets | 1.80% | 1.78% | 1.75% | 1.72% | FY26A actual 1.76%; CI lands ~30–31% |
| Effective tax | 25.2% | 25.2% | 25.2% | 25.2% | ~ statutory 25.17%; FY26A 25.4% |
| Fees & commission growth | 20% | 18% | 16% | 15% | origination + insurance corp-agency + broking cross-sell |
| Equity raise | Rs 4,000 Cr | – | – | – | preferential (promoter + IFC), completed Q1FY27 |
| GS3 % / GS2 % | 1.28 / 1.05 | 1.22 / 1.00 | 1.18 / 1.00 | 1.15 / 1.00 | gradual improvement, secured mix holds |
| PCR (Stage-3) | 49% | 50% | 51% | 51% | nudge up from 47.8% |
| RWA / total assets | 0.95x | 0.95x | 0.95x | 0.95x | FY26A implied ~0.95x (RWA 1,61,891 disclosed) |

**Model output:** PAT Rs 3,875 → 6,416 Cr (growth +25% → +14%) · standalone ROA ~2.0–2.05% · ROE
~11.9% → 12.8% · CRAR 17.8% (FY27E raise) → 15.7% (FY30E) · GS3 1.28% → 1.15% · EPS Rs 14.5 → 24.0.

---

## 11. Verification (formulas engine)

`ExcelModel().loads(...).finish().calculate()` — all green:

- **BS CHECK = 0.00** every forecast year (residuals < 1e-10).
- **Zero Excel error values** across the workbook.
- **PL Total Income** ties exactly FY24A/FY25A/FY26A (13,625.18 / 15,553.07 / 17,585.04).
- **BS Total Assets** ties exactly FY24A/FY25A/FY26A (118,069.30 / 139,299.89 / 170,585.93).
- **Segment Profile** yield-build tie 100.0% / 99.99% / 99.98%; cost-of-funds-build tie 100.1% / 100.2% / 99.98% (FY24A–26A).
- **Asset Quality** bottom-up ECL / audited 99.9–100.3% (FY23A–26A).
- **CRAR** reproduces reported 16.38% / 18.97% / 18.22% / 16.79% (FY23A–26A).
- **PCR (Stage-3)** reproduces 46.2 / 49.9 / 45.0 / 47.8 (FY23A–26A).

`formulas` key format: `'[Aditya Birla Capital - Financial Model.xlsx]SHEETNAME'!A1` — filename original
case, sheet name UPPERCASED.

---

## 12. Source PDF index (all local, `D:\AI Work\NBFCs\Aditya Birla Capital Ltd\`)

| File | Key pages used |
|---|---|
| `Annual Reports/…AR 2026.pdf` (615 pp) | Standalone BS/PL/CF p254-257; Notes 3-40 p277-356; Note 7.1 stage recon p283-284; Note 59 (CRAR) p386; Note 66 (business combination) p387; Note 70 (labour codes) / 72A-B (RBI schedule / CRAR) p388-391; Consolidated BS/PL p438-441; MD&A (NBFC business) p88-91; Board Report p120-123 |
| `Annual Reports/…AR 2025.pdf` (591 pp) | Standalone BS/PL/CF/SoCiE (merged, FY24 restated) p240-245; Note 7.1 (1-Apr-2023 opening) p268-270; **Note 66 (ABFL assets/liabilities taken over, Mar-24 & Mar-23)** p367; MD&A standalone summary p97; MD&A NBFC business p67-72; MD&A HFC p73-74 |
| `Annual Reports/…AR 2024.pdf` (486 pp) | **Old holding-company standalone** BS/PL p230-231; MD&A NBFC (ABFL) business incl. FY23 P&L charts & stage table p68-74; merger rationale p68 |
| `Quarterly PPT/…Q4FY26 PPT.pdf` (70 pp) | Consolidated performance p4-7; NBFC AUM/mix/asset-quality p18-24; borrowing mix p30-31; **NBFC P&L & ratios p25-26**; HFC P&L p32 |
| `Quarterly PPT/…Q1FY27 PPT.pdf` (71 pp) | Q1FY27 consolidated + segment highlights |
| `Quarterly Results/…Q1FY27 Result.pdf` | Press release p21-23 (financial statements pp are scanned images — not extractable) |
| `…Earnings Call 2026731…pdf` | Q1FY27 earnings-call transcript (NBFC & HFC commentary, Rs 4,000 Cr raise, gold-loan foray) |
