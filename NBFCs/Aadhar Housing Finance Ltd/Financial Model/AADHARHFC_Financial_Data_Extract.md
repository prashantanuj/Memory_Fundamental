# Aadhar Housing Finance Ltd — Financial Data Extract

**Ticker:** NSE: AADHARHFC / BSE: 544176 | ISIN INE883F01010 | CIN L66010KA1990PLC011409
**Entity:** NBFC-Housing Finance Company (RBI-regulated; RBI HFC Directions, 2025). India's
largest affordable / low-income housing finance company by AUM — home loans (ATS ~Rs 11 lakh)
+ loan-against-property, skewed to **salaried** informal-income borrowers in Tier 2–5 towns.
**Promoter:** Blackstone, through **BCP Asia II Holdco VII Pte. Ltd.** — 64.90% at 31-Mar-2026
(down from BCP Topco VII Pte. Ltd. 75.2% pre-IPO). **IPO May 2024** (listed 15-May-2024):
fresh issue ~Rs 1,000 Cr (gross ~Rs 1,043 Cr) + Rs 2,000 Cr OFS by Blackstone.
**Reporting currency:** the company reports in **Rs lakhs**. Every hardcode in the build script
is restated to **Rs Crore = lakhs / 100**. The Ratios tab is Rs Million = Cr x 10.
**Face value:** Rs 10 per share throughout FY22–FY26 — **no split, no bonus**.
**Dividend:** **NIL for every year FY22–FY26** — 100% earnings retention (Blackstone-owned;
"no dividend declared or paid during the year" — auditor's report). Modelled DPS = 0 throughout.
**Modelling basis:** STANDALONE. The one subsidiary, *Aadhar Sales & Services Pvt Ltd* (100%),
is a DSA sourcing arm — FY26 total assets Rs 8.95 Cr, revenue Rs 55.45 Cr; consolidated ≈
standalone (memo only).

Source PDFs (all local): AR 2022 / 2023 / 2024 / 2025 / 2026 (standalone Ind-AS statements +
RBI/NHB disclosure notes); Q1FY26 / Q2FY26 / Q3FY26 / Q4FY26 / Q1FY27 investor PPTs;
Q1FY27 earnings-call transcript (call held 31-Jul-2026).

FY23A–FY26A audited standalone actuals (hardcoded) + FY27E–FY30E forecast (driven).
FY22A opening balances (for FY23A averages) also hardcoded.

---

## 1. Standalone Balance Sheet (Rs Cr; AR2026 p188 FY26/FY25, AR2024 p127 FY24/FY23, AR2023 p112 FY22)

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|---|
| Cash & cash equivalents | 572.76 | 403.31 | 354.21 | 876.82 | 712.99 |
| Bank balances other than C&CE | 1,135.99 | 1,512.86 | 917.17 | 845.01 | 500.05 |
| Derivative financial instruments (asset) | 0.00 | 0.00 | 0.00 | 0.00 | 69.94 |
| Receivables | 5.19 | 7.97 | 19.53 | 25.28 | 27.02 |
| Housing & other loans (net of ECL) | 11,960.34 | 13,851.45 | 16,902.94 | 20,484.10 | 24,839.59 |
| Investments | 338.03 | 458.25 | 457.84 | 508.85 | 631.09 |
| Other financial assets | 245.34 | 258.85 | 265.60 | 347.49 | 416.53 |
| Current tax assets (net) | 22.47 | 7.42 | 10.24 | 11.05 | 11.06 |
| Property, plant & equipment | 20.81 | 24.75 | 29.99 | 31.51 | 34.69 |
| Right of use assets | 33.47 | 38.28 | 48.56 | 57.81 | 101.27 |
| Other intangible assets | 0.79 | 0.29 | 1.27 | 2.55 | 1.56 |
| Other non-financial assets | 37.16 | 49.72 | 78.36 | 25.80 | 44.11 |
| **Total assets** | **14,372.35** | **16,613.15** | **19,085.71** | **23,216.27** | **27,389.90** |
| Trade payables | 50.97 | 80.46 | 108.54 | 125.87 | 123.61 |
| Debt securities (NCDs) | 1,764.29 | 2,542.13 | 2,738.83 | 3,388.82 | 3,619.17 |
| Borrowings (other than debt securities) | 8,818.97 | 9,542.73 | 11,160.02 | 12,873.29 | 15,064.23 |
| Deposits | 7.99 | 3.12 | 1.18 | 0.54 | 0.46 |
| Subordinated liabilities | 83.34 | 65.47 | 59.59 | 59.77 | 59.92 |
| Derivative financial instruments (liab) | 0.00 | 0.00 | 0.00 | 14.67 | 0.00 |
| Other financial liabilities | 455.20 | 638.47 | 524.28 | 329.30 | 895.59 |
| Provisions | 12.87 | 16.44 | 22.11 | 29.83 | 44.83 |
| Deferred tax liabilities (net) | 15.31 | 9.44 | 2.15 | 2.13 | 5.63 |
| Other non-financial liabilities | 18.02 | 19.32 | 23.00 | 24.09 | 41.86 |
| Equity share capital (FV Rs 10) | 394.76 | 394.76 | 394.76 | 431.38 | 435.70 |
| Other equity | 2,750.63 | 3,300.81 | 4,051.25 | 5,936.58 | 7,098.90 |
| **Total equity** | **3,145.39** | **3,695.57** | **4,446.01** | **6,367.96** | **7,534.60** |

- **Total Borrowings** (Debt sec + Borrowings-other + Deposits + Subordinated) = FY22 10,674.59 /
  FY23 12,153.45 / FY24 13,959.62 / FY25 16,322.42 / FY26 18,743.78 Cr (BS carrying, ex accrued
  interest). Company "Capital Management" note (incl. accrued interest + book o/d) shows Total
  Borrowings FY23 12,153.45 / FY24 13,959.62 / FY25 16,443.40 / FY26 18,897.17 Cr.
- **Shares outstanding (Cr, FV Rs 10):** FY22 39.476 / FY23 39.476 / FY24 39.476 / FY25 43.138 /
  FY26 43.570. FY25 jump = IPO fresh issue (3.662 Cr new shares, ~Rs 1,043 Cr gross into equity
  capital Rs 36.62 Cr + securities premium Rs 1,006.34 Cr). FY26 +0.432 Cr = ESAR/ESOP exercise.
- **ECB / derivatives:** the derivative asset/liability (FY25 liab Rs 14.67 Cr, FY26 asset Rs 69.94
  Cr) is the CCIRS + FX-forward MTM on a USD External Commercial Borrowing (notional ~USD 95 mn
  = ~Rs 944 Cr at Jun-26), 100% hedged for full tenure (Board FX policy). ECB is ~5% of borrowings.
- **No public deposits of consequence** (Rs 0.46 Cr FY26 — legacy). **Subordinated debt** small
  and shrinking (Rs 59.92 Cr FY26) — Tier-II sub-debt raised Rs 36 Cr FY23 / Rs 24 Cr FY24 /
  Rs 12 Cr FY25 / Nil FY26. No perpetual debt ever.

## 2. Standalone Statement of Profit & Loss (Rs Cr; AR2026 p189 FY26/FY25, AR2024 p128 FY24/FY23, AR2023 p113 FY22)

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|---|
| Interest income | 1,538.29 | 1,776.28 | 2,269.33 | 2,718.99 | 3,243.90 |
| Fees & commission income | 37.91 | 55.59 | 111.16 | 199.35 | 210.75 |
| Net gain on fair value changes | 23.45 | 31.73 | 22.14 | 21.96 | 15.97 |
| Net gain on derecognition (direct-assignment upfront) | 92.96 | 130.43 | 120.90 | 167.05 | 201.67 |
| **Total revenue from operations** | **1,692.61** | **1,994.03** | **2,523.53** | **3,107.35** | **3,672.29** |
| Other income | 0.05 | 0.24 | 0.06 | 1.27 | 14.25 |
| **Total income** | **1,692.66** | **1,994.27** | **2,523.59** | **3,108.62** | **3,686.54** |
| Finance costs | 761.20 | 799.19 | 986.69 | 1,173.77 | 1,364.39 |
| Impairment on financial instruments (credit cost) | 48.71 | 49.21 | 41.23 | 57.07 | 67.58 |
| Employee benefits expense | 214.45 | 279.09 | 345.67 | 407.18 | 499.77 |
| Depreciation & amortisation | 13.25 | 16.49 | 20.98 | 25.24 | 32.02 |
| Other expenses | 87.95 | 129.74 | 169.79 | 271.55 | 301.12 |
| **Total expenses** | **1,125.56** | **1,273.72** | **1,564.36** | **1,934.81** | **2,264.88** |
| **Profit before tax & exceptional item** | **567.10** | **720.55** | **959.23** | **1,173.81** | **1,421.66** |
| Exceptional item | 0.00 | 25.00 | 0.00 | 0.00 | 15.92 |
| **Profit before tax** | **567.10** | **695.55** | **959.23** | **1,173.81** | **1,405.74** |
| Current tax | 125.13 | 156.83 | 217.98 | 249.20 | 308.07 |
| Deferred tax charge / (credit) | (2.68) | (5.86) | (7.26) | 12.50 | 2.18 |
| **Total tax** | **122.45** | **150.97** | **210.72** | **261.70** | **310.25** |
| **PAT (standalone)** | **444.65** | **544.58** | **748.51** | **912.11** | **1,095.49** |
| Other comprehensive income (net) | 0.53 | (0.03) | (0.10) | (4.67) | 4.66 |
| **Total comprehensive income** | **445.18** | **544.55** | **748.41** | **907.44** | **1,100.15** |
| EPS basic (Rs, FV 10) — as reported | 11.26 | 13.80 | 18.96 | 21.44 | 25.31 |
| EPS diluted (Rs) | 10.92 | 13.38 | 18.32 | 20.85 | 24.76 |

- **NII (Interest income − Finance costs):** FY22 777.09 / FY23 977.09 / FY24 1,282.64 / FY25
  1,545.22 / FY26 1,879.51 Cr.
- **Operating Expenditure (aggregate)** = Employee + Depreciation + Other = FY23 425.32 / FY24
  536.44 / FY25 703.97 / FY26 832.91 Cr.
- **PPOP** (company deck, standalone-equivalent; Rs Cr) FY25 ≈ 1,295 / FY26 ≈ 1,568 (deck INR
  Mn 12,950 / 15,680, consolidated presentation; regroups DA-upfront + investment income into
  "Total Income" and nets finance cost → "Net interest margin"). Model computes PPOP off the
  statutory lines and carries the deck figure as a memo.
- **Exceptional items:** **FY23 Rs 25.00 Cr** = one-time special bonus to employees (AR2023 note
  57). **FY26 Rs 15.92 Cr** (net of tax Rs 12.40 Cr) = past-service-cost on gratuity + compensated
  absences from the four Labour Codes notified 21-Nov-2025 (AR2026 note 59, booked in Q3FY26).
  Both are below the PBT line in the model (PL rows 43/44) with PBT-before-exceptional as the
  operating subtotal.
- **Effective tax rate** (Total tax / PBT): FY22 21.6% / FY23 21.7% / FY24 22.0% / FY25 22.3% /
  FY26 22.1% — below the 25.17% statutory rate on the s.36(1)(viii) NHB special-reserve deduction.
- **Dividend: NIL every year.** No dividend has been declared or paid in FY22–FY26.

## 3. AUM, Disbursement & Franchise (company presentation; PPT "AUM/Disbursement – By Product", AR MD&As)

| | FY22A | FY23A | FY24A | FY25A | FY26A | Q1FY27 |
|---|---|---|---|---|---|---|
| Gross AUM (Rs Cr) | ~14,300¹ | 17,223 | 21,121 | 25,531 | 30,571 | 31,364 |
| — Retail Home Loans (Rs Cr) | — | 13,459 | 15,795 | 18,818 | 22,205 | — |
| — Retail Other Mortgage / LAP (Rs Cr) | — | 3,764 | 5,326 | 6,713 | 8,366 | — |
| On-book net advances (BS Loans, Rs Cr) | 11,960 | 13,851 | 16,903 | 20,484 | 24,840 | 25,517² |
| Disbursements (Rs Cr) | ~4,800¹ | 5,903 | 7,072 | 8,192 | 9,556 | 2,036³ / 2,359³ |
| Branches (nos.) | ~340¹ | ~471¹ | ~490¹ | 580 | 626 | 628 |
| States / UTs | 20 | 20 | 20 | 20 | 22 | 22 |
| Live loan accounts | — | — | — | ~299,000 | ~336,000 | ~340,000 |
| Employees | — | — | — | — | ~5,600 | 5,671 |

¹ FY22 AUM/disbursement and FY22–FY24 branch counts are approximate (PPT product charts start
FY23; milestone slide gives FY24 "520+", FY25 "580", FY26 "626"). FY23/FY24 branch ~471/490
from the IPO prospectus vintage — **flagged as estimates**.
² Q1FY27 loan assets Rs 25,517 Cr (consol BS in PPT, INR 255,170 Mn).
³ Q1FY27 disbursement recognition switched from **cheque handover** (Rs 2,359 Cr, +19% YoY) to
**cheque realisation / clearance** (Rs 2,036 Cr) — one-time timing change, no P&L impact.

- **Product mix (FY26 / Q1FY27, on Gross AUM):** Home Loans 73% : Non-home (LAP) 27%. Retail
  home-loan segment = 72.6% of AUM (grew 18% FY26); non-home grew ~22%.
- **Borrower mix (Gross AUM):** Salaried 55% : Self-employed 45%. EWS/LIG share of AUM has
  fallen: FY22 80% → FY23 76% → FY24 71% → FY25 66% → **FY26 63%** (up-market drift).
- **Average ticket size ~Rs 10.9–11.0 lakh; average LTV ~60%** (on Gross AUM, outstanding basis).
- **AUM-vs-BS gap (off-book assigned / co-lent pool):** FY25 ≈ Rs 5,047 Cr, **FY26 ≈ Rs 5,645
  Cr** (AR2026 note 42c: AUM Rs 30,571 Cr, "Own Book" ex-EIR Rs 24,926 Cr). Direct assignment +
  co-lending with PSU/private banks; MRR 10% (assignment) / 20% (co-lending); 100% housing loans.
- **Geography (FY26, % of AUM):** Maharashtra 15 / Rajasthan 13 / UP 12 / MP 9 / TN 9 / Telangana
  7 / AP 5 / Karnataka 4 / Gujarat 11 / others 16. **No single state > 15% of AUM** — the most
  geographically diversified affordable HFC (contrast India Shelter's Rajasthan concentration).

## 4. Asset Quality (AR2026 note 39 stage tables p237-240; note 60.37 NPA movement p256; PPT ECL pages)

Stage-wise **gross carrying** (on-book, incl. loan-commitment ECL where noted; Rs Cr):

| | FY24A close (= 01-Apr-25) | FY25A | FY26A |
|---|---|---|---|
| Stage 1 gross | 16,305.37 | 19,677.39 | 24,099.42 |
| Stage 2 gross | 618.88 | 826.90 | 755.61 |
| Stage 3 gross (GNPA) | 186.90 | 222.84 | 274.83 |
| **Total gross carrying (ex EIR)** | **17,111.15** | **20,727.13** | **25,129.86** |
| Stage 1 ECL | 53.84 | 59.43 | 85.96 |
| Stage 2 ECL | 77.24 | 106.81 | 106.26 |
| Stage 3 ECL | 77.13 | 76.79 | 98.05 |
| **Total ECL** | **208.21** | **243.03** | **290.27** |
| Total ECL / gross carrying | 1.22% | 1.17% | 1.16% |

- **GNPA on AUM % (company headline):** FY23 1.16% / FY24 1.08% / FY25 1.05% / **FY26 1.08%**.
  **GNPA on own book %:** FY24 1.08% / FY25 1.08% / FY26 1.10%. NNPA on AUM %: FY23 0.8% / FY24
  0.7% / FY25 0.7% / FY26 0.8%. Includes ~Rs 8.9 Cr (0.01%) NPA ≤90 DPD classified per RBI IRACP.
- **NPA movement (AR2026 note 60.37, own book, Rs Cr):** Gross NPA FY24 186.90 → +157.98 −105.99
  → FY25 222.84 → +157.98 −105.99... (FY25: open 186.90 add 128.03 reduce 92.09 close 222.84;
  FY26: open 222.84 add 157.98 reduce 105.99 close 274.83). Net NPA FY24 109.77 → FY25 146.05 →
  FY26 176.78. NPA provision FY24 77.13 → FY25 76.79 → FY26 98.05. **Net NPA / Net Advances 0.71%
  FY25 and 0.71% FY26.**
- **PCR — Stage-3 ECL / Gross Stage 3:** FY25 34.5% / **FY26 35.7%** / Q1FY27 34.1%. Structurally
  low (~34–36%) — 100% residential-mortgage-secured, LTV ~60%; ECL covers only the post-realisation
  shortfall (same collateral logic as India Shelter — **do not "fix"**).
- **Credit cost:** P&L impairment FY22 48.71 / FY23 49.21 / FY24 41.23 / FY25 57.07 / FY26 67.58
  Cr ≈ **27 bps on AUM (FY26), ~30 bps on average gross advances**. Write-offs FY25 Rs 24.99 Cr /
  FY26 Rs 30.70 Cr (net of recoveries Rs 8.63 Cr). FY26 also Rs 10.05 Cr recovery from the last
  legacy developer-loan write-off (developer book now nil).
- **Sector-wise NPA (FY26, note 60.48):** Housing individuals 0.86% / Non-housing (LAP) individuals
  1.80%. No builder/corporate/project loans.
- **Restructured book:** negligible (COVID Resolution-Framework pool down to Rs 169.57 Cr / 0.6% of
  book at Mar-26, Stage-2, 10% provision). **No RBI/NHB asset-classification divergence** (note
  60.27). No gold / share collateral.
- **Q1FY27:** GNPA 1.31% (own book, −3 bps YoY); Stage 2 3.3% (−40 bps YoY); PCR-Stage 3 34.1%;
  collection efficiency 99%; BT-out 5% (one of the lowest in 8–10 quarters). Stage-1 ECL Rs 85.9
  Cr incl. a Rs 85 Cr management overlay.

## 5. Capital Adequacy (AR2026 note 40 p243; AR2024 note ~40 p169-170; AR2023 note ~40 p156)

| | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|---|
| Risk Weighted Assets (Rs Cr) | 7,024.32 | 8,339.13 | 10,779.36 | 13,138.85 | 16,251.57 |
| Net owned funds / Tier I Capital (Rs Cr) | 3,105.01 | 3,474.17 | 4,067.60 | 5,789.83 | 6,819.97 |
| Tier II Capital (Rs Cr) | 84.67 | 88.94 | 77.84 | 71.43 | 85.96 |
| **CRAR (%)** | **45.41** | **42.73** | **38.46** | **44.61** | **42.49** |
| CRAR – Tier I (%) | 44.20 | 41.66 | 37.74 | 44.07 | 41.96 |
| CRAR – Tier II (%) | 1.21 | 1.07 | 0.72 | 0.54 | 0.53 |
| Sub-debt raised as Tier II in year (Rs Cr) | — | 36.00 | 24.00 | 12.00 | Nil |
| Gross Debt/Equity (x) | 3.39 | 3.29 | 3.14 | 2.58 | 2.51 |
| Net Debt/Equity (x) | 2.81 | 2.77 | 2.85 | 2.31 | 2.40 |
| Liquidity Coverage Ratio (%) | — | — | — | 308.26 | 267.02 |

- **All capital-adequacy figures are DISCLOSED (Rs Cr), not derived** — Aadhar gives full RWA /
  Tier I / Tier II absolutes for every year (contrast India Shelter / PNB Housing).
- **RBI minimum CRAR 15%.** Aadhar runs at ~2.5–3x that — the FY24 dip to 38.46% (RWA +29% on
  book growth pre-IPO) then FY25 rebuild to 44.61% (IPO fresh issue Rs 1,000 Cr). Multi-year
  direction thereafter is **down** (44.61% → 42.49% FY26) as RWA compounds on ~20% growth against
  100% earnings retention but no top-up. Model drifts CRAR toward ~33–35% by FY30E (still >2x
  the minimum) — **no equity raise modelled or contemplated** (management, Q1FY27 call).
- **Principal-business criteria (RBI HFC, note 60.44):** housing finance 65.42% of net total
  assets; individual housing 65.42% (100% of housing finance is individual) — above the 60%/50%
  floors. **Single Ind AS 108 operating segment** — "Housing Finance business" (note 41).
- **Q1FY27:** CRAR Tier I 42.9% + Tier II 0.5% = 43.4%; net worth Rs 7,900 Cr (INR 79 bn).

## 6. Yield / Cost of Borrowing / Spread (PPT "Stable Spreads"; period-end, %)

| | FY22A | FY23A | FY24A | FY25A | FY26A | Q1FY27 |
|---|---|---|---|---|---|---|
| Portfolio yield % | 13.0 | 13.4 | 13.9 | 13.9 | 13.5 | 13.5 (exit) |
| Cost of borrowings % | 7.0 | 7.6 | 8.0 | 8.2 | 7.7 | 7.7 (exit) |
| Spread % | 6.0 | 5.8 | 5.9 | 5.7 | 5.8 | 5.8 |
| Incremental borrowing rate % | 5.9 | 7.1 | 8.0 | 8.4 | 7.8 | 7.3 |

- **Blended yield on AVERAGE net advances** (Interest income ÷ avg BS Loans): FY23 13.76% / FY24
  14.76% / FY25 14.55% / FY26 14.32% — runs ~40–90 bps above the "portfolio yield" metric (which
  is period-end and excludes amortised upfront). Used to calibrate the model's Interest-Income
  driver to ≈100% of the audited line for FY23A–FY26A.
- **Blended cost of funds** (Finance costs ÷ avg total borrowings): FY23 7.00% / FY24 7.56% /
  FY25 7.75% / FY26 7.78%.
- **Borrowing mix (Jun-26, % of borrowings):** Banks (term loans) 49% / NHB refinance 24% / NCD
  17% / ECB 7% / Others 3%. At Mar-22: Banks 60 / NHB 22 / NCD 17 / Others 1. NHB share rising.
  43 lender relationships. ECB = USD ~95 mn, fully hedged (CCIRS + FX-forward). 78% of borrowings
  and 73% of assets floating-rate; RPLR cut 15 bps eff. Feb-2026.
- **Company "Key Ratios" (deck, on avg total assets unless noted):** NIM/ATA 9.2% (FY26); Cost of
  funds 7.7%; Cost-to-Income 35.9% (FY23 38.1 → FY24 37.5 → FY25 36.4 → FY26 35.9 — falling);
  **RoA 4.4% FY26** (4.3% FY25, 4.2% FY24, 3.6% FY23) — all on PAT-ex-Labour-Code basis; **RoE
  15.9% FY26** (16.9% FY25*, 18.4% FY24, 16.5% FY23) — *FY25 net worth/RoE includes the IPO
  primary Rs 1,000 Cr (gross); RoE on a like basis lower.

## 7. Quarterly trend — company investor-deck presentation basis (Rs Cr; PPT "Consolidated P&L")

| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---|---|---|---|---|
| Interest on loans | 731.4 | 771.4 | 807.7 | 830.0 | 858.0 |
| Other interest & investment income | 33.5 | 32.0 | 29.2 | 24.9 | 34.6 |
| Non-interest income | 53.9 | 51.7 | 52.3 | 67.1 | 54.7 |
| Net gain on Direct Assignment (upfront) | 32.5 | 44.1 | 54.6 | 70.5 | 49.9 |
| Total income | 851.3 | 899.3 | 943.8 | 992.5 | 997.2 |
| Finance costs | 331.9 | 341.6 | 347.5 | 343.3 | 376.4 |
| Net interest margin (NII, deck) | 519.4 | 557.6 | 596.3 | 649.2 | 620.8 |
| Operating expenses | 187.5 | 201.7 | 203.1 | 240.8 | 225.5 |
| Pre-provision operating profit | 331.9 | 355.9 | 393.2 | 408.4 | 395.3 |
| Credit costs | 26.7 | 13.2 | 17.5 | 10.2 | 31.7 |
| Profit before tax & exceptional | 305.2 | 342.7 | 375.7 | 398.3 | 363.6 |
| Exceptional item | — | — | 15.9 | — | — |
| Profit before tax | 305.2 | 342.7 | 359.8 | 398.3 | 363.6 |
| Tax | 67.9 | 76.3 | 78.6 | 87.3 | 81.3 |
| **Profit after tax** | **237.3** | **266.5** | **281.2** | **310.9** | **282.4** |
| PAT ex-exceptional | 237.3 | 266.5 | 293.6 | 310.9 | 282.4 |
| EPS diluted (Rs) | 5.4 | 6.0 | 6.4 | 7.0 | 6.4 |
| GNPA (own book, %) | 1.34 / 1.40¹ | ~1.2 | 1.42 | 1.06 | 1.31 |
| NNPA (on AUM, %) | 0.9 | 0.9 | 1.0 | 0.9 | 0.9 |
| PCR – Stage 3 (%) | 32.5 | ~33 | 32.4 | 35.7 | 34.1 |
| Cost-to-Income (%) | 36.1 | 36.2 | 34.1 | 37.1² | 36.3² |
| CRAR (%, Tier I + II) | ~44 | — | — | 42.5 | 43.4 |
| RoE (%, annualised) | 14.7 | 15.7 | 16.5 | 17.1 | 14.7 |
| RoA (%, annualised) | 4.0 | 4.3 | 4.6 | 4.8 | 4.0 |

¹ Q1FY26 GNPA/AUM 1.34%, Stage-3b (own book) 1.40%.
² Q4FY26 / Q1FY27 cost-to-income incl. ~Rs 13.5–14.0 Cr/qtr fresh-ESOP charge (Jan-26 grant);
ex-ESOP 35.0% Q4FY26 / 34.1% Q1FY27.
- Q3FY26 carried the Rs 15.9 Cr Labour-Code exceptional (past-service cost); reported PAT Rs 281.2
  Cr, ex-exceptional Rs 293.6 Cr.

## 8. FY27 Guidance (Q1FY27 earnings call, 31-Jul-2026 — MD & CEO Rishi Anand / CFO Rajesh Viswanathan)

Management **re-iterated** its medium-term guidance:
- **AUM growth ~20%; PAT growth ~20%; disbursement growth ~17–18% for the full year** ("we are
  firm and stick with our medium-term guidance of 20% AUM growth, 20% profit growth, 17–18%
  disbursement growth"). Next 3 quarters: disbursement growth "upward of 20%".
- **Spread ≥ 5.5%** maintained ("we would be as a company with a spread of 5.5% upward") — Q1FY27
  book spread 5.8%; strategy is to **protect spread rather than chase yield** (tilt mix to
  emerging branches, stay disciplined on LAP, drive productivity/operating leverage).
- **Credit cost:** Q1FY27 elevated at 40–45 bps; **full year expected to settle ~23–25 bps** on
  the P&L as seasonal stress normalises.
- **Cost-to-Income:** further ~30–40 bps/yr improvement expected (dropped ~150 bps over the last
  2 years); ex-ESOP run-rate ~33–34%.
- **Branch additions ~45–50 for FY27** (only 5 in Q4FY26, 2 in Q1FY27 — calibrated, back-loaded
  to Q2–Q3).
- **RoA steady-state 4.3–4.4%; RoE target ~17%** "a couple of years down the line" (implies gentle
  balance-sheet re-levering from the current ~2.5x D/E).
- Cost of funds: exit 7.7% (Q1FY27 incremental 7.3%); NHB fresh draw Rs 746 Cr at 6.9%.
- **No equity raise contemplated** (CRAR ~43%). Positive ALM across all buckets; liquidity Rs
  2,371 Cr + undrawn sanctions Rs 991 Cr at Jun-26.
- Watch items: geopolitical (West Asia) impact on fuel-linked trades; monsoon on rural/semi-urban
  cash flows. NRI-linked exposure minimal.

## 9. Forecast drivers (FY27E–FY30E) — rationale

| Driver | FY27E | FY28E | FY29E | FY30E | Basis |
|---|---|---|---|---|---|
| Net advances growth | 20% | 19% | 18% | 17% | 20% AUM guidance, tapering off a larger base (FY26A on-book +21.3%) |
| Blended yield on avg advances | 14.10% | 13.90% | 13.70% | 13.50% | calibrated FY23A–26A 14.3–14.8%; RPLR-cut transmission, mix drift up-market caps downside; spread guided ≥5.5% |
| Blended CoF – borrowings-other | 7.55% | 7.45% | 7.35% | 7.25% | FY26A blended 7.78%; repo transmission + rising NHB/refi share |
| Cost of funds – Debt Securities (NCD) | 8.50% | 8.40% | 8.30% | 8.20% | NCD ~17% of borrowings; placed with MF/DFI |
| Fee & commission income growth | 12% | 11% | 10% | 10% | FY26A +5.7% off a big FY24/FY25 base build; tracks disbursement growth |
| Direct-assignment income growth | 14% | 12% | 12% | 11% | FY26A +20.7%; volatile P&L line; DA/co-lending pool grows with the book |
| Net gain on FV changes | Rs 18 Cr flat | | | | small, volatile treasury line (FY26A Rs 15.97 Cr) |
| Other income (% prior TA) | 0.03% | 0.03% | 0.03% | 0.03% | negligible (FY26A Rs 14.25 Cr, a one-off jump) |
| Target Cost / Net Total Income | 35.5% | 34.5% | 33.5% | 33.0% | FY26A 35.9% deck; mgmt "30–40 bps/yr"; ESOP headwind near-term |
| Credit cost (% avg gross advances) | 0.32% | 0.30% | 0.28% | 0.27% | FY26A ~30 bps; Q1FY27 elevated but FY guided to settle ~23–25 bps; kept slightly conservative |
| Effective tax rate | 22.5% | 22.5% | 23.0% | 23.0% | FY26A 22.1%; s.36(1)(viii) benefit persists |
| Dividend per share | 0.00 | 0.00 | 0.00 | 0.00 | NIL every year FY22–FY26; 100% retention (Blackstone) — held at zero |
| Total borrowings / net advances (x) | 0.80 | 0.82 | 0.84 | 0.86 | FY26A 0.755x; balance sheet re-levers gently toward peer D/E as CRAR normalises from 42.5% (no raise) |
| Investments (% of total borrowings) | 3.5% | 3.5% | 3.5% | 3.5% | FY26A 3.37% (SLR/LCR liquidity book) |
| Other Liabilities & Provisions (% of net advances) | 3.5% | 3.4% | 3.3% | 3.2% | FY26A 4.47% (FY26 spike in "other financial liabilities" — assignment/EIS payable timing); normalises |
| Other Assets (% of net advances) | 4.5% | 4.4% | 4.3% | 4.2% | FY26A 4.30% (bank bal + derivative MTM + receivables + other fin/non-fin + tax + ROU + intangibles) |
| Fixed Assets growth (% p.a.) | 10% | 9% | 8% | 8% | branch-network capex + ROU (lease) additions |
| RWA / Total Assets (x) | 0.60 | 0.61 | 0.62 | 0.63 | FY26A 0.593x; low (affordable-housing risk weights 35–50%) + equity-funded liquidity cushion; drifts up as book re-levers |
| Tier II annual increment (Rs Cr) | 5 | 5 | 5 | 5 | token — standard-asset ECL eligible portion; no sub-debt raise assumed |
| Disbursement growth | 18% | 17% | 17% | 16% | 17–18% FY27 guidance; supports the AUM build |
| Branch additions / yr | 48 | 50 | 50 | 45 | ~45–50 FY27 guidance, sustained |

**Cash & cash equivalents is the BS balancing plug** — CHECK row ties to 0.00 for every forecast
year. Equity share capital and share count held flat at FY26A (no raise, no split). Other equity
rolls prior + PAT − dividend (dividend = 0). Tier I rolls prior + PAT − dividend.
