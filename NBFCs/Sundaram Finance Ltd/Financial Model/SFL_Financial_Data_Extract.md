# Sundaram Finance Limited — Financial Data Extract
### Compiled for financial model build | Data pulled from local source PDFs only — no figures estimated or interpolated
### Compiled: 04-Sep-2026

**Source key used in citations:**
- `AR22` / `AR23` / `AR24` / `AR26` = Annual Report FY2021-22 / FY2022-23 / FY2023-24 / FY2025-26 (year ended 31-Mar)
- `Q1FY26 PPT` … `Q1FY27 PPT` = Investor "Performance Highlights" presentations
- `Q1FY26 Result` … `Q1FY27 Result` = SEBI Reg. 33/52 quarterly financial results filings (Standalone + Consolidated, limited review / audited)

**Important conventions:**
- All figures in **INR Crore** (Cr) unless stated. Source financial statements are natively reported in Rs Cr (rounded).
- Sundaram Finance's fiscal year runs Apr–Mar. FY26 = year ended 31-Mar-2026.
- **Primary modelling basis = STANDALONE** (the SFL vehicle/asset-finance NBFC — Commercial Vehicles, Cars, Construction Equipment, Tractors & Farm Equipment, used vehicles). This is the clean, consistently-classified entity across all years. **Consolidated is given as a memo only** — the SFL consolidation basis changed materially between FY24 and FY26 (Royal Sundaram General Insurance moved from a consolidated subsidiary-with-NCI to a Joint Venture accounted by the equity method; large "Share of profit from Associates" and "Non-Controlling Interest" lines in FY23/FY24 consolidated disappear by FY26), and the consolidated group also bundles a housing-finance company (Sundaram Home Finance), an AMC (Sundaram Asset Management) and a general insurer — businesses with very different economics from the core NBFC. The reference models for Northern Arc and Manappuram used the same "standalone-primary, consolidated-memo" convention.
- **No earnings-call transcript is published by Sundaram Finance** (unlike Manappuram / Northern Arc). The company also gives **no numeric forward guidance** — consistent with its deliberately low-key, conservative disclosure style. Forward drivers in the model are therefore calibrated to SFL's own multi-year history and the qualitative MD&A commentary, and are flagged as modelled judgement calls throughout.
- **`AR 2025.pdf` in the source folder is mis-filed** — it is the *Sundaram Home Finance* annual report (NHB-regulated HFC, CRAR 18.7%, dividend Rs 3.31/sh), **not** Sundaram Finance Ltd. FY25 standalone figures below are therefore taken from the **FY25 comparative columns of AR26** (audited, same classification as FY26), which is the higher-confidence source anyway.

---

## 1. Annual Standalone Profit & Loss (Rs Crore, audited Ind-AS)

| Particulars | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Interest Income | 3,394.46 | 3,472.07 | 4,524.57 | 5,648.15 | 6,597.98 |
| Lease Rental Income (Net) | 69.07 | 92.06 | 142.60 | 205.80 | 233.45 |
| Fees and Commission Income | 195.89 | 239.38 | 278.91 | 336.88 | 365.66 |
| Dividend Income | 94.02 | 134.67 | 346.41 | 168.08 | 292.61 |
| Income from other Services | 19.49 | 13.08 | 13.61 | 14.87 | 22.48 |
| Recovery of Bad Debts | 19.18 | 35.74 | 56.13 | 43.27 | 50.85 |
| Net gain on fair value changes | 77.92 | 59.17 | 117.71 | 103.39 | 116.72 |
| Net gain on derecognition (amortised-cost category) | — | — | — | — | 3.21 |
| **Total Revenue from Operations** | **3,870.03** | **4,046.17** | **5,479.94** | **6,520.44** | **7,682.96** |
| Other Income | 20.43 | 63.74 | 14.44 | 75.63 | 51.52 |
| **Total Income** | **3,890.46** | **4,109.91** | **5,494.38** | **6,596.07** | **7,734.48** |
| Finance Cost | 1,700.11 | 1,780.26 | 2,575.79 | 3,253.95 | 3,668.01 |
| Employee Benefits Expense | 414.46 | 447.04 | 548.53 | 643.04 | 723.12 |
| Administrative & Other Expenses | 207.83 | 234.86 | 267.83 | 227.77 | 253.10 |
| Depreciation & Amortisation | 72.64 | 93.54 | 131.75 | 168.12 | 189.18 |
| Impairment / Provisions on financial instruments | 318.52 | 134.25 | 273.81 | 241.51 | 457.67 |
| **Total Expenses** | **2,713.56** | **2,689.95** | **3,797.71** | **4,534.39** | **5,291.08** |
| Profit before exceptional items and tax | 1,176.90 | 1,419.96 | 1,696.67 | 2,061.68 | 2,443.40 |
| Exceptional item | — | — | +133.85 | — | −74.75 |
| **Profit before tax** | **1,176.90** | **1,419.96** | **1,830.52** | **2,061.68** | **2,368.65** |
| Current tax | 296.74 | 319.43 | 401.77 | 470.87 | 564.19 |
| Deferred tax | (23.25) | 12.22 | (25.26) | 48.16 | (29.71) |
| **Total Tax Expense** | **273.49** | **331.65** | **376.51** | **519.03** | **534.48** |
| **Profit After Tax (PAT)** | **903.41** | **1,088.31** | **1,454.01** | **1,542.65** | **1,834.17** |
| Other Comprehensive Income | (14.26) | (2.39) | 596.95 | 451.47 | 147.90 |
| Total Comprehensive Income | 889.15 | 1,085.92 | 2,050.96 | 1,994.12 | 1,982.07 |
| Basic & Diluted EPS (Rs) | 81.31 | 97.95 | 130.87 | 138.85 | 165.09 |
| Dividend per share (Rs) / rate | 20.00 / 200% | 27.00 / 270% | 30.00 / 300% | 35.00 / 350% | 40.00 / 400% |
| Dividend amount for the year (Rs Cr) | 222.21 | 299.98 | 333.30 | 388.86 | 444.42 |

Sources: FY22/FY23 — [AR23, Statement of Standalone P&L, p.119; AR24 FY23 comparative, p.135 (used for FY23 line classification — AR24 regroups FY23 sub-lines: Finance cost 1,780.26 vs AR23's 1,777.09, Employee 447.04 vs 445.06, Admin 234.86 vs 240.30 — same PAT, "regrouped to conform to current year classification")]. FY23/FY24 — [AR24, Statement of Standalone P&L, p.135]. FY25/FY26 — [AR26, Statement of Standalone P&L, p.142–143]. Dividend amount for the year — [AR26 "Financial Highlights", p.127].

**Exceptional items:** FY24 +Rs 133.85 Cr = pre-tax gain on sale of shares in Sundaram Finance Holdings Ltd (renamed TSF Investments Ltd); post-tax impact ~Rs 120.45 Cr [AR24 MD&A p.12; AR26 Financial Highlights footnote]. FY26 −Rs 74.75 Cr = incremental impact of the four new Labour Codes notified 21-Nov-2025 [AR26 Note 35, p.192].

### 1a. Interest Income detail (Note 27, Rs Cr)

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest on Loans (amortised cost) | 3,358.09 | 4,300.17 | 5,308.47 | 6,149.88 |
| Interest on Investments (amortised cost) | 62.61 | 126.06 | 187.13 | 259.30 |
| Interest on Deposits with Banks | 39.30 | 65.34 | 99.80 | 102.74 |
| Interest on Investments (FVTPL) | 12.07 | 33.00 | 52.75 | 86.06 |
| **Total** | **3,472.07** | **4,524.57** | **5,648.15** | **6,597.98** |

Source: [AR24 Note 27, p.180; AR26 Note 27, p.190].

### 1b. Finance Cost detail (Note 31, Rs Cr)

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest on Deposits | 289.58 | 377.04 | 458.65 | 489.31 |
| Interest on Term loans | 455.80 | 1,063.39 | 1,501.51 | 1,568.46 |
| Interest on Debt securities | 823.98 | 931.54 | 1,067.74 | 1,389.48 |
| Interest on Subordinated liabilities | 198.78 | 190.96 | 212.77 | 205.37 |
| Other interest expense & borrowing cost (incl. lease-liability interest) | 12.12 | 12.86 | 13.28 | 15.39 |
| **Total** | **1,780.26** | **2,575.79** | **3,253.95** | **3,668.01** |

Source: [AR24 Note 31, p.181; AR26 Note 31, p.191].

### 1c. Impairment / Provisions detail (Note 34 / RBI Note 44.09, Rs Cr)

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Provisions towards NPA (incl. write-offs) | — | — | 309.29 | 422.63 |
| Provisions for Standard assets | — | — | 1.25 | 32.91 |
| Provision for AIF investments | — | 69.61 | (69.03) | 0.11 |
| Provision for depreciation on Investments | (0.04) | 0.51 | (0.01) | 2.02 |
| Repossessed assets + Others | — | — | (0.47)+... | (4.15)+(0.46) |
| **Total Impairment (P&L line)** | **134.25** | **273.81** | **241.51** | **457.67** |

Sources: [AR24 Note 34, p.182; AR26 Note 34, p.192; AR26 RBI Note 44.09, p.228]. Note the FY25 Impairment line is *depressed* by a one-time Rs 69 Cr write-back of an Alternate Investment Fund (AIF) provision that had been taken in FY24; the underlying "Provisions towards NPA incl. write-offs" line rose FY25→FY26 (309→423). The FY26 P&L Impairment of Rs 457.67 Cr is the highest in the five-year window and reflects (a) ECL model refinement / machine-learning enhancement adopted in FY26, (b) the collections stress through most of FY26 from "fragile finances of some State Governments", and (c) higher standard-asset provisioning on a larger book.

---

## 2. Annual Standalone Balance Sheet (Rs Crore, audited Ind-AS) — summarised to model lines

| Line (model summary) | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| **Liabilities & Equity** | | | | | |
| Equity Share Capital | 111.10 | 111.10 | 111.10 | 111.10 | 111.10 |
| Other Equity (Reserves & Surplus) | 6,781.99 | 7,626.30 | 9,360.59 | 11,028.00 | 12,604.29 |
| **Net Worth** | **6,893.09** | **7,737.40** | **9,471.69** | **11,139.10** | **12,715.39** |
| Borrowings (Debt securities + Other borrowings + Deposits + Subordinated liabilities) | 27,829.79 | 32,754.94 | 40,876.89 | 47,320.11 | 54,590.38 |
| Other Liabilities & Provisions | 564.64 | 566.36 | 639.23 | 755.59 | 918.84 |
| **Total Liabilities & Equity** | **35,287.52** | **41,058.70** | **50,987.81** | **59,214.80** | **68,224.61** |
| **Assets** | | | | | |
| Loans (Net Advances) | 28,400.15 | 33,755.20 | 42,076.81 | 49,373.96 | 56,529.51 |
| Investments | 5,318.67 | 5,062.82 | 6,382.92 | 6,862.59 | 9,408.27 |
| Fixed Assets (Investment Property + PP&E + ROU + Intangibles + Assets held for sale) | 434.02 | 513.11 | 658.21 | 750.55 | 784.19 |
| Other Assets (Derivatives + Receivables + Other fin. assets + Tax assets + Other non-fin.) | 918.44* | 657.32 | 451.48 | 253.17 | 204.52 |
| Cash & Bank Balances (balancing item in forecast) | 617.13 | 1,070.25 | 1,418.39 | 1,974.53 | 1,298.12 |
| **Total Assets** | **35,287.52** | **41,058.70** | **50,987.81** | **59,214.80** | **68,224.61** |
| Interest-Earning Assets (Loans + Investments) | 33,718.82 | 38,818.02 | 48,459.73 | 56,236.55 | 65,937.78 |
| Shares outstanding (Cr, Rs 10 FV) | 11.1104 | 11.1104 | 11.1104 | 11.1104 | 11.1104 |

\*FY22 "Other Assets" includes the then-larger deferred-tax asset (185.10) and current-tax asset (264.00). Each of FY23A–FY26A ties **exactly** to reported Total Assets / Total Liabilities & Equity (verified — see build notes).

Borrowings sub-lines (audited BS):
| | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Debt securities | 13,751.20 | 13,721.13 | 13,334.13 | 16,245.96 | 20,591.65 |
| Borrowings (other than debt securities) | 7,363.11 | 11,986.91 | 19,349.98 | 22,131.48 | 24,986.62 |
| Deposits (on BS, incl. interest accrued) | 4,214.24 | 4,806.04 | 5,745.23 | 6,358.22 | 6,470.11 |
| Subordinated liabilities | 2,501.24 | 2,240.86 | 2,447.55 | 2,584.45 | 2,542.00 |

Sources: FY22/FY23 — [AR23 Standalone BS, p.118]. FY23/FY24 — [AR24 Standalone BS, p.134]. FY25/FY26 — [AR26 Standalone BS, p.142].

---

## 3. Capital Adequacy (Standalone, RBI Scale-Based Regulation) (Rs Crore)

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Tier I Capital | 5,871.58 | 6,983.98 | 8,240.36 | 9,554.84 |
| Tier II Capital | 1,679.21 | 1,549.97 | 1,456.87 | 1,051.32 |
| Total Capital | 7,550.79 | 8,533.95 | 9,697.23 | 10,606.16 |
| Risk Weighted Assets | 33,158.04 | 41,628.46 | 47,502.71 | 55,962.61 |
| **CRAR (%)** | **22.77** | **20.50** | **20.42** | **18.95** |
| Tier I CRAR (%) | 17.71 | 16.78 | 17.35 | 17.07 |
| Tier II CRAR (%) | 5.06 | 3.72 | 3.07 | 1.88 |
| Sub-debt counted as Tier II (Rs Cr) | 1,806.00 | 1,773.00 | 1,795.00 | 1,405.00 |
| RWA / Total Assets (%) | 80.76 | 81.64 | 80.22 | 82.02 |
| RBI minimum CRAR (%) | 15 | 15 | 15 | 15 |

Sources: [AR24 Note 44.01, p.183; AR26 Note 44.01, p.222]. RWA/Total-Assets is remarkably stable at ~81% across all four years. The CRAR decline FY23→FY26 (22.8% → 18.95%) reflects RWA compounding at ~19%/yr (loan growth) against Tier-I that grows only via retained profit (SFL pays out ~25–30% and has raised no fresh equity — share capital constant at Rs 111.10 Cr since FY13). Q1FY27A CRAR = 18.49% [Q1FY27 Result Annexure]. Leverage (Debt/Equity): FY26A 4.30x, Q1FY27A 4.17x [Q1FY27 Result].

---

## 4. Asset Quality — Standalone Ind-AS Stage 1/2/3 (Rs Crore, gross carrying amount incl. operating-lease receivables)

### 4a. Gross carrying amount

| Stage | FY22A (open. FY23) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Stage 1 | 26,575.24 | 32,665.67 | 40,909.33 | 47,602.77 | 54,705.10 |
| Stage 2 | 1,907.35 | 1,228.53 | 1,425.74 | 2,000.70 | 2,079.84 |
| Stage 3 | 638.55 | 576.51 | 545.69 | 742.42 | 865.01 |
| **Total gross** | **29,121.14** | **34,470.71** | **42,880.76** | **50,345.90** | **57,649.95** |
| Write-offs during the year | — | 260.40 | 220.27 | 221.25 | 322.04 |

### 4b. Expected Credit Loss (ECL) allowance

| Stage | FY22A (open. FY23) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Stage 1 ECL | 105.52 | 114.09 | 100.25 | 93.42 | 109.93 |
| Stage 2 ECL | 124.27 | 65.92 | 69.71 | 79.46 | 101.92 |
| Stage 3 ECL | 331.82 | 279.96 | 273.89 | 360.71 | 455.69 |
| **Total ECL** | **561.61** | **459.96** | **443.83** | **533.59** | **667.54** |

### 4c. Derived ratios & company-reported figures

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 3 % (gross carrying basis, this table) | 1.67% | 1.27% | 1.47% | 1.50% |
| **Company-reported Gross Stage 3 %** | **1.66%** | **1.26%** | **1.44%** | **1.44%** |
| **Company-reported Net Stage 3 %** | **0.86%** | **0.63%** | **0.75%** | **0.69%** |
| Stage 3 Coverage (Stage 3 ECL / Stage 3 gross) | 48.6% | 50.2% | 48.6% | 52.7% |
| Company-reported Stage 3 provision cover | — | — | 49% | 53% |
| Stage 1 coverage | 0.35% | 0.25% | 0.20% | 0.20% |
| Stage 2 coverage | 5.37% | 4.89% | 3.97% | 4.90% |
| Total ECL / gross loans | 1.33% | 1.04% | 1.06% | 1.16% |
| **RBI IRACP Gross NPA %** | — | — | 2.17% | 2.14% |
| **RBI IRACP Net NPA %** | — | — | 1.38% | 1.27% |
| Credit cost (P&L Impairment / avg gross loans) | — | 0.71% | 0.52% | 0.85% |

RBI IRACP Movement of NPAs [AR26 Note 44.14, p.229]: FY26 Gross NPA — opening 1,093.98, additions 948.59, reductions 809.97, closing **1,232.60**; Net NPA closing **725.27**; NPA provision closing 507.33. FY25 Gross NPA closing 1,093.98 (opening 857.26), Net NPA 687.24. The RBI-IRACP GNPA (2.1%) runs above the Ind-AS Stage 3 ratio (1.5%) because IRACP classifies the *whole borrower* as NPA on a 90-dpd trigger while Ind-AS Stage 3 is contract-level; the model's formal NPA line uses the Ind-AS Stage 3 build (audited note), with IRACP shown alongside as a memo.

Concentration [AR26 Notes 44.10–44.12]: top-20 depositors = 8.22% of deposits; top-20 borrowers = 3.24% of advances; a very granular retail book (CV 45.3%, Cars 26.6%, Construction Equipment 11.0%, Tractors & Farm Equipment 7.3%, Others 9.8% of the loan book by asset class as of Mar-26).

Sources: [AR24 Note 38.1, p.186–187; AR26 Note 38.1, p.195–196; AR26 Note 44.18 (IRACP vs Ind-AS), p.231–232]. Company GS3/NS3 series — [Q1FY27 PPT p.27 "Portfolio Quality"].

---

## 5. Disbursements, Receivables Under Management & AUM (Rs Crore)

SFL discloses **three** overlapping receivables metrics:

| Metric | FY22A | FY23A | FY24A | FY25A | FY26A | Q1FY27A (Jun-26) |
|---|---:|---:|---:|---:|---:|---:|
| Disbursements (annual / quarterly) | 13,275 | 20,966 | 26,163 | 28,405 | 32,321 | 8,947 (Q1, +22% YoY) |
| **Receivables Under Management (RUM, gross managed incl. off-book)** | 33,774 | 39,950 | 51,385 | 60,290 | **70,137** | 72,935 |
| **Assets Under Management (AUM — narrower PPT metric)** | 29,532 | 34,552 | 43,987 | 51,476 | **59,908** | 62,275 (+16.9% YoY) |
| On-book gross carrying amount (Stage 1+2+3, §4a) | 29,121 | 34,471 | 42,881 | 50,346 | 57,650 | — |
| On-book Loans, net (BS) | 28,400 | 33,755 | 42,077 | 49,374 | 56,530 | — |

AUM growth (YoY): FY23 +17.0%, FY24 +27.3%, FY25 +17.0%, FY26 +16.4%; RUM growth FY26 +16.3%. Disbursement growth: FY23 +57.9%, FY24 +24.8%, FY25 +8.6%, FY26 +13.8%; Q1FY27 +22.4%.

The RUM–vs–on-book-gross gap (~Rs 12,500 Cr at Mar-26) is the cumulative **securitised / assigned off-book pool**. FY26 securitisation & assignment raised Rs 4,450 Cr (FY24 Rs 3,191 Cr) [AR26 MD&A p.14]. The model drives the P&L/BS off **BS Loans (net advances)**; a separate AUM tab carries RUM and AUM as memo series plus an off-book roll-forward, deliberately not reconciled line-for-line to the audited balance sheet — same convention as the Northern Arc / Manappuram reference models.

Sources: [AR26 "Financial Highlights" p.127 (RUM); AR26 MD&A p.12–13 (disbursements, RUM); Q1FY27 PPT p.22–23 (AUM series, disbursement/AUM growth); Q4FY26 PPT p.-- (AUM Mar-26 59,908)].

Disbursement mix, Q1FY27 (Jun-26): by asset — MHCV 21.1% / Retail CV 18.0% / Cars 21.5% / Construction Equipment 10.9% / Tractors 6.8% / Commercial Lending & Others 21.7%; used assets = 22.8% of disbursements. By region — South 41.5% / North 23.2% / West 9.8% / East 4.0% / Commercial Lending & Others 21.5%. [Q1FY27 PPT p.24].

---

## 6. Funding profile (Standalone)

Total borrowings Mar-26 = Rs 54,590.38 Cr (BS sub-lines, §2): Debt securities Rs 20,591.65 Cr (37.7%), Bank/other borrowings Rs 24,986.62 Cr (45.8%), Deposits Rs 6,470.11 Cr (11.9%), Subordinated liabilities Rs 2,542.00 Cr (4.7%).

Deposit principal outstanding (excl. interest accrued): FY22 4,103.19, FY23 4,709.17, FY24 5,584.93, FY25 6,094.08, **FY26 6,216.24** [AR26 Financial Highlights p.127]. FY26 fresh deposits mobilised Rs 929.46 Cr; renewals Rs 2,374.34 Cr (78% of matured); net accretion Rs 122.15 Cr; ~2.1% of the balance sheet [AR26 MD&A p.13].

FY26 term funding raised: NCDs + long-term bank loans Rs 14,840 Cr; commercial paper issued Rs 7,900 Cr (max o/s Rs 6,055 Cr, year-end o/s Rs 3,750 Cr); securitisation / assignment Rs 4,450 Cr; consortium working-capital limits retained at Rs 3,500 Cr [AR26 MD&A p.14].

**Credit ratings (unchanged for years):** Long-term (Deposits / Debentures / Subordinated Debentures / Long-Term Bank Loans) = **"AAA" / Stable** from **both ICRA and CRISIL**; Commercial Paper / Short-Term Bank Loans = **"A1+"** from both. Fixed Deposits = "AAA" (Highest Credit Quality) from both. Migration of ratings during FY26: NIL. [AR26 MD&A p.14; AR26 Note 44.08, p.227].

---

## 7. Company-disclosed operating KPIs (Standalone)

| Metric | FY24A | FY25A | FY26A | Q1FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|
| Net Interest Income (Rs Cr) | — | 2,793 | 3,376 | 781 | 925 |
| Cost-to-Income ratio (%) | — | 30.80 | 28.71 | 29.84 | 30.70 |
| Return on Assets (%, company basis) | 3.0 (2.8 ex-exceptional) | 2.85 | 3.03 | 2.91 | 3.06 |
| Return on Equity / Return on Net Worth (%) | 17.5 | 16.3 | 17.5 | 16.7 | 17.7 |
| Core RoE (excl. investments in subsidiaries/group cos) (%) | 18.2 | 19.0 | 18.4 | 15.3 | 18.2 |
| Current collections (% of current demand) | — | — | — | — | 92 |
| Branches / Staff | — | — | ~780 / ~7,900 | 716 / 7,400 (Jun-25) | 790 / 8,000 (Jun-26) |

NII grew 21% in FY26 (2,793 → 3,376) and 19% YoY in Q1FY27 (781 → 925) [Q4FY26 PPT p.--; Q1FY27 PPT p.16]. FY26 profit from core operations +16%; Q1FY27 profit from operations +37% YoY [MD&A / Q1FY27 PPT p.18]. Sources: [AR26 MD&A p.12; Q1FY26–Q1FY27 PPTs, "Overall Highlights" + "Highlights" slides].

**No numeric forward guidance is given.** Qualitative FY27 posture from the AR26 MD&A / Q1FY27 PPT: (i) margin expansion to continue via "better pricing of risk and improving asset mix" and disciplined cost of borrowings anchored to the "AAA" rating; (ii) "prudent focus on asset-class mix as well as customer-segment mix to optimise margin"; (iii) cost-to-income to stay "best-in-class"; (iv) asset quality "industry-best", stabilising after the FY26 collections stress eased in Q4FY26; (v) auto-sector demand "favourable" for FY27 with record H1 volumes.

---

## 8. Quarterly trend — Standalone (Rs Crore unless %) 

| Metric | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26A |
|---|---:|---:|---:|---:|---:|---:|
| Disbursements | 7,310 | 8,113 | 8,847 | 8,051 | 8,947 | 32,321 |
| AUM (period-end) | 53,278 | 55,419 | 58,236 | 59,908 | 62,275 | 59,908 |
| Net Interest Income | 781 | 822 | 872 | 901 | 925 | 3,376 |
| Profit After Tax | 429 | 394 | 403 | 608 | 522 | 1,834 |
| EPS (Rs, not annualised) | 38.59 | — | — | 54.76 | 46.95 | 165.09 |
| Gross Stage 3 (%) | 1.91 | 2.03 | 1.91 | 1.44 | 1.71 | 1.44 |
| Net Stage 3 (%) | 1.08 | 1.13 | 1.06 | 0.69 | 0.88 | 0.69 |
| Stage 3 provision cover (%) | 44 | 45 | 45 | 53 | 49 | 53 |
| RBI IRACP Gross NPA (%) | 2.66 | 2.80 | 2.69 | 2.14 | 2.28 | 2.14 |
| RBI IRACP Net NPA (%) | 1.71 | 1.79 | 1.73 | 1.27 | 1.35 | 1.27 |
| Cost-to-Income (%) | 29.84 | ~29.4 | ~28.0 | ~27.6 | 30.70 | 28.71 |
| ROA (%, annualised) | 2.91 | ~2.5 | ~2.6 | ~3.6 | 3.06 | 3.03 |
| ROE (%, annualised) | 16.7 | ~15 | ~15 | ~21 | 17.7 | 17.5 |
| Net Worth (period-end) | 12,413 | — | — | 12,715 | 13,596 | 12,715 |
| CRAR (%) | 20.01 | — | — | 18.95 | 18.49 | 18.95 |
| Debt / Equity (x) | 3.93 | — | — | 4.30 | 4.17 | 4.30 |

Quarterly PAT derived from cumulative disclosures (H1FY26 823, 9MFY26 1,226, FY26 1,834; Q1FY26 429, Q4FY26 608 as directly stated) — Q2/Q3 are the cumulative differences and Q2/Q3 ratio figures marked "~" are H1/9M cumulative figures shown against the quarter. Sources: [Q1FY26–Q1FY27 PPTs; Q1FY27 Result Annexure].

---

## 9. Consolidated — memo only (Rs Crore)

| Metric | FY23A | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|
| Consolidated Loans (net) | 44,631.06 | 54,873.68 | 64,647.68 | 73,254.79 | — |
| Consolidated Total Assets | 56,075.85 | 64,276.04 | 75,336.67 | 85,795.41 | — |
| Consolidated PAT (attributable to owners) | 1,327.76 | 1,436.02 | 1,879.44 | 2,058.86 | 636 |
| Consolidated Net Worth | ~9,920 | 11,078.22 | 13,196.83 | 14,893.65 | 15,948 |
| Consolidated EPS (Rs) | 120.49 | 130.31 | 170.53 | 186.81 | 57.7 |
| Consolidated Book Value / share (Rs) | 900.2 | 1,005.3 | 1,197.4 | 1,351.3 | 1,446.8 |

**Consolidation-basis break (why standalone is the modelling entity):** the FY23/FY24 consolidated P&L carried a large "Share of Profit from Associates" line (Rs 335 Cr FY24) and a "Non-Controlling Interest" split (NCI net worth Rs 2,729 Cr at Mar-23), both of which vanish by FY26 as Royal Sundaram General Insurance moved to Joint-Venture (equity-method) accounting. The consolidated group also bundles **Sundaram Home Finance** (FY26 AUM Rs 19,909 Cr, PAT Rs 281.9 Cr, GS3 1.1%, CAR 18.7%), **Sundaram Asset Management** (FY26 AUM Rs 77,457 Cr, PAT Rs 174 Cr) and **Royal Sundaram GI** (FY26 GWP Rs 4,638 Cr, PAT Rs 107 Cr, combined ratio 115.5%) — none of which behave like the core vehicle-finance NBFC.

Consolidated component of net worth / Q1FY27 profit [Q1FY27 PPT p.34]: SFL standalone 13,596 / 522; Sundaram Home Finance 2,393 / 85; Sundaram AMC (consol) 483 / 51; other subsidiaries 87 / 1; Royal Sundaram GI (JV) 993 / 67; consolidation adjustments (1,604) / (90); **Total 15,948 / 636**.

Sources: [AR24 Consolidated BS/P&L p.246–248; AR26 Consolidated BS/P&L p.260–262; Q1FY27 PPT p.33–37].

---

## 10. Share data / market reference

- Shares outstanding: **11,11,03,860** (11.1104 Cr), face value Rs 10 — unchanged since FY13 (no equity raise, no buyback, no split).
- Shareholding (Jun-26): Promoters 37.2%, Mutual Funds & AIFs ~22.4%, FIIs/FPIs/NRIs ~6.0%, Banks/FIs/Insurers ~2.0%, Public ~32.4%. Largest single non-promoter holder: Nalanda India Equity Fund 3.62% [Q1FY27 PPT p.39].
- Book value per share (standalone): FY22 620.4, FY23 696.4, FY24 852.5, FY25 1,002.6, FY26 1,144.5, Jun-26 1,223.7.
- Market capitalisation (period-end, memo): Mar-24 25,548, Mar-25 45,983, Mar-26 50,824, Jun-26 ~48,614 Cr [Q1FY27 PPT p.12/22]. **No CMP is carried in the filings** — the Ratios tab's valuation block takes a manually-entered CMP (preserved across model rebuilds); set it for live P/E, P/BV.
- BSE 590071 / NSE SUNDARMFIN. Listed on NSE (equity); FDs are a public deposit programme.
