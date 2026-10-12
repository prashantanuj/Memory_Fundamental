# Mahindra & Mahindra Financial Services Limited — Financial Data Extract
### Compiled for financial model build | Data pulled from local source PDFs only — no figures estimated or interpolated
### Compiled: 06-Sep-2026

**Source key used in citations:**
- `AR22` / `AR23` / `AR24` / `AR25` / `AR26` = Annual Report FY2021-22 … FY2025-26 (year ended 31-Mar)
- `Q1FY26 PPT` … `Q1FY27 PPT` = Investor / Earnings Presentations
- `Q1FY26 Result` … `Q1FY27 Result` = SEBI Reg. 33/52 quarterly & annual financial-results filings (Standalone + Consolidated, audited / limited review)
- `Q1FY27 Call` = Q1 FY2027 earnings-call transcript (21-Jul-2026) + Bloomberg auto-summary

**Important conventions:**
- MMFSL reports its financial statements natively in **INR Crore (Cr)** — no restatement needed (unlike Muthoot). The `Ratios` tab of the model is in INR Million (Mn) = Cr × 10.
- Fiscal year Apr–Mar. FY26 = year ended 31-Mar-2026. Face value **Rs 2 / share**.
- **Primary modelling basis = STANDALONE** — the rural / semi-urban vehicle-finance NBFC (single reportable segment "financing" under Ind AS 108). **Consolidated is a memo only** — the group also contains Mahindra Rural Housing Finance (MRHFL, 98.43% — a proposed *merger* into the standalone entity is pending), Mahindra Insurance Brokers (MIBL, 100%), Mahindra Ideal Finance (MIFL, Sri Lanka, 58.2%), and the Mahindra Manulife AMC JV (49%). Same "standalone-primary, consolidated-memo" convention as the reference models.
- **`AR 2025.pdf` was not needed** — FY23A & FY24A come from the audited FY23 comparative + FY24 columns of `AR24`; FY25A & FY26A from the audited FY25 comparative + FY26 columns of `AR26` and `Q4FY26 Result`. All four historical years are on a consistent audited classification.
- MMFSL holds quarterly earnings calls and publishes transcripts. Q1FY27 guidance is summarised in §7.
- **Two one-off items in the historical P&L:** FY23A exceptional Rs (54.51) Cr = impairment on the MIFL (Sri Lanka) equity investment; FY26A exceptional Rs (117.33) Cr = one-time statutory impact of the new Labour Codes (net of tax Rs 87.80 Cr), plus a further Rs 22.72 Cr in employee-benefits expense.

---

## 1. Annual Standalone Profit & Loss (Rs Crore, audited Ind-AS)

| Particulars | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest income | 10,682.57 | 13,108.76 | 15,331.41 | 17,211.69 |
| Dividend income | — | — | 15.46 | 177.32 |
| Rental income | 72.68 | 115.46 | 153.45 | 174.86 |
| Fees, charges and commission income | 167.96 | 174.67 | 510.59 | 854.39 |
| Net gain on fair value changes | 5.59 | 5.25 | 6.14 | 27.33 |
| Net gain on derecognition (amortised cost) | — | — | 1.90 | — |
| **Total Revenue from Operations** | **10,928.80** | **13,404.14** | **16,018.95** | **18,445.59** |
| Other income | 127.29 | 158.28 | 55.74 | 54.69 |
| **Total Income** | **11,056.09** | **13,562.42** | **16,074.69** | **18,500.28** |
| Finance costs | 4,576.72 | 6,426.94 | 7,898.30 | 8,392.05 |
| Fees and commission expense | 80.24 | 109.90 | 97.84 | 139.87 |
| Impairment on financial instruments | 999.23 | 1,822.79 | 1,617.86 | 2,441.22 |
| Employee benefits expenses | 1,584.27 | 1,712.63 | 1,903.13 | 2,054.17 |
| Depreciation, amortisation & impairment | 187.23 | 228.71 | 273.42 | 342.68 |
| Other expenses | 875.82 | 905.98 | 1,136.87 | 1,340.33 |
| **Total Expenses** | **8,303.51** | **11,206.95** | **12,927.42** | **14,710.32** |
| **Profit before exceptional items & tax** | **2,752.58** | **2,355.47** | **3,147.27** | **3,789.96** |
| Exceptional items | (54.51) | — | — | (117.33) |
| **Profit Before Tax** | **2,698.07** | **2,355.47** | **3,147.27** | **3,672.63** |
| Current tax | 486.28 | 664.93 | 779.45 | 923.02 |
| Deferred tax | 227.47 | (69.08) | 22.78 | (34.89) |
| (Excess) / Short provision — earlier years | — | — | — | 2.27 |
| **Total Tax Expense** | **713.75** | **595.85** | **802.23** | **890.40** |
| **Profit After Tax (PAT)** | **1,984.32** | **1,759.62** | **2,345.04** | **2,782.23** |
| Other Comprehensive Income | (84.12) | 45.31 | 81.22 | 64.70 |
| Total Comprehensive Income | 1,900.20 | 1,804.93 | 2,426.26 | 2,846.93 |
| Basic EPS (Rs, FV Rs 2) | 16.09 | 14.26 | 18.43 | 20.35 |
| Diluted EPS (Rs) | 16.08 | 14.25 | 18.43 | 20.33 |
| Weighted-avg shares for basic EPS (Cr) | 123.36 | 123.44 | 127.21 | 136.73 |

Sources: FY23/FY24 — [AR24 "Standalone Statement of Profit and Loss", p.253]. FY25/FY26 — [AR26 "Standalone Statement of Profit and Loss", p.285; Q4FY26 Result "Audited Standalone Financial Results"]. FY25/FY26 weighted-avg share count and basic EPS restated for the bonus element of the FY26 rights issue [AR26 Note 34, p.335]. The model groups "Fees and commission expense" into "Other Expenses" (matching the company investor-deck P&L): model Other Expenses = audited Other expenses + Fees and commission expense = 956.06 / 1,015.88 / 1,234.71 / 1,480.20.

### 1a. Company investor-deck P&L reconciliation (Rs Cr) — ties to the model
| | FY24A | FY25A | FY26A |
|---|---:|---:|---:|
| Revenue from operations | 13,404 | 16,019 | 18,446 |
| Finance cost | 6,427 | 7,898 | 8,392 |
| NII (incl. fee/rental/dividend, ex "Other income") | 6,980 | 8,121 | 10,054 |
| + Other Income | 155 | 56 | 55 |
| Total Income (deck) | 7,135 | 8,176 | 10,108 |
| Total Opex (Emp + Other incl. fee-exp + Dep) | 2,957 | 3,411 | 3,877 |
| **PPOP** | **4,178** | **4,765** | **6,231** |
| Provisions & write-offs | 1,823 | 1,618 | 2,441 |
| PBT pre-exceptional | 2,355 | 3,147 | 3,790 |
| Exceptional | — | — | (117) |
| PBT | 2,355 | 3,147 | 3,673 |
| Tax | 596 | 802 | 890 |
| **PAT** | **1,760** | **2,345** | **2,782** |

Source: [Q4FY26 PPT p.29-30]. The model's PL tab reproduces every one of these lines to the rupee.

### 1b. Quarterly P&L (Rs Cr, standalone) — as company-reported
| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26A |
|---|---:|---:|---:|---:|---:|---:|
| Revenue from operations | 4,419 | 4,473 | 4,754 | 4,800 | 4,972 | 18,446 |
| Finance cost | 2,152 | 2,066 | 2,103 | 2,071 | 2,208 | 8,392 |
| Total Income (deck basis) | 2,285 | 2,423 | 2,661 | 2,739 | 2,766 | 10,108 |
| Total Opex | 932 | 924 | 1,003 | 1,018 | 1,010 | 3,877 |
| PPOP | 1,353 | 1,499 | 1,658 | 1,722 | 1,756 | 6,231 |
| Provisions & write-offs | 660 | 751 | 470 | 560 | 570 | 2,441 |
| Exceptional items | — | — | (117) | — | — | (117) |
| PBT | 693 | 748 | 1,070 | 1,161 | 1,186 | 3,673 |
| Tax | 164 | 178 | 260 | 288 | 288 | 890 |
| **PAT** | **530** | **569** | **810** | **873** | **899** | **2,782** |

Sources: [Q1FY26 PPT p.20; Q2FY26 PPT p.21-22; Q3FY26 PPT; Q4FY26 PPT p.28; Q1FY27 PPT p.28]. Q2FY26 = H1 − Q1 where a quarter was not stated directly.

---

## 2. Annual Standalone Balance Sheet (Rs Crore, audited Ind-AS) — summarised to model lines

| Line (model summary) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| **Liabilities & Equity** | | | | |
| Equity Share Capital (FV Rs 2) | 246.72 | 246.88 | 246.98 | 277.91 |
| Other Equity | 16,842.19 | 17,910.61 | 19,565.25 | 24,480.79 |
| **Net Worth** | **17,088.91** | **18,157.49** | **19,812.23** | **24,758.70** |
| Borrowings (Debt securities + Borrowings other than DS + Subordinated liabilities) | 69,421.26 | 85,050.43 | 101,469.32 | 106,138.83 |
| Deposits (public Fixed Deposits) | 5,524.60 | 7,174.74 | 11,404.15 | 14,196.03 |
| Other Liabilities & Provisions | 4,181.78 | 4,776.55 | 2,862.48 | 2,811.71 |
| **Total Liabilities & Equity** | **96,216.55** | **115,159.21** | **135,548.18** | **147,905.27** |
| **Assets** | | | | |
| Loans (Net Advances) | 79,454.73 | 99,195.18 | 116,214.02 | 130,160.14 |
| Investments | 9,988.62 | 9,650.82 | 10,400.48 | 6,820.37 |
| Fixed Assets (PP&E + CWIP + ROU + Intangibles + Intangibles-under-dev.) | 695.55 | 930.82 | 1,114.89 | 1,194.75 |
| Other Assets (Deriv. asset + Trade recv + Other fin. + Current-tax asset + Deferred-tax asset + Other non-fin.) | 3,245.59 | 2,693.28 | 2,282.92 | 2,389.53 |
| Cash & Bank Balances (balancing item in forecast) | 2,832.06 | 2,689.11 | 5,535.87 | 7,340.48 |
| **Total Assets** | **96,216.55** | **115,159.21** | **135,548.18** | **147,905.27** |
| Interest-Earning Assets (Loans + Investments) | 89,443.35 | 108,846.00 | 126,614.50 | 136,980.51 |
| Total Debt (Borrowings + Deposits) | 74,945.86 | 92,225.17 | 112,873.47 | 120,334.86 |
| Shares outstanding (Cr, period-end) | 123.36 | 123.44 | 123.49 | 138.955 |

Each FY23A–FY26A column ties **exactly** to reported Total Assets / Total Liabilities & Equity (verified with the `formulas` engine — BS CHECK = 0 all years).

Audited BS sub-lines used in the grouping (Rs Cr):
| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Debt securities (NCDs) | 24,745.07 | 26,725.94 | 26,204.83 | 26,539.06 |
| Borrowings other than debt securities (bank loans + offshore + CP + securitisation-assoc. liab.) | 41,234.06 | 54,318.83 | 69,734.92 | 74,240.03 |
| Subordinated liabilities | 3,442.13 | 4,005.66 | 5,529.57 | 5,359.74 |
| Deposits | 5,524.60 | 7,174.74 | 11,404.15 | 14,196.03 |
| Cash & cash equivalents | 249.75 | 311.07 | 1,666.56 | 391.22 |
| Bank balance other than cash | 2,582.31 | 2,378.04 | 3,869.31 | 6,949.26 |

**FY26 Rights Issue** [AR26 Note 39, p.350]: 15,44,41,240 equity shares of FV Rs 2 at **Rs 194/share** (premium Rs 192), aggregating **Rs 2,996.16 Cr**, ratio 1:8, record date 14-May-2025, allotted 09-Jun-2025. Increased equity share capital by Rs 30.89 Cr and securities premium by Rs 2,965.27 Cr; issue expenses Rs 7.60 Cr adjusted against premium. Parent Mahindra & Mahindra Ltd holding 52.16% → **52.49%** post-issue.

Funding mix by instrument (principal / FV basis, Mar-26) — [Q4FY26 PPT p.36 "Broad Based Liability Mix"], total ~Rs 1,17,902 Cr:
| Instrument | Rs Cr | % |
|---|---:|---:|
| NCDs (Listed Rs 21,391 + Retail Rs 3,230) | 24,621 | 20.9% |
| Bank / FI Loans | 55,640 | 47.2% |
| Fixed Deposits | 13,407 | 11.4% |
| Securitisation / Assignment | 12,818 | 10.9% |
| Commercial Paper / ICD / TREPS | 6,275 | 5.3% |
| Offshore Borrowings | 5,141 | 4.4% |

~40% of the book is floating-rate (Mar-26); 44% at Jun-26.

**Credit ratings** [Q4FY26 PPT p.56]: Long-term **CRISIL AAA/Stable, India Ratings IND AAA/Stable, CARE AAA/Stable, Brickwork BWR AAA/Stable** (NCD / bank facility / subordinated debt / fixed deposit); short-term **CRISIL A1+ / IND A1+**. AAA held through the cycle. FY26 cost of funds fell ~40 bp on RBI rate cuts + the rights issue.

Sources: FY23/FY24 — [AR24 "Standalone Balance Sheet", p.252]. FY25/FY26 — [AR26 "Standalone Balance Sheet", p.284; Q4FY26 Result "Audited Standalone Statement of Assets and Liabilities"; Q4FY26 PPT p.30-32].

---

## 3. Capital Adequacy (Standalone, RBI Scale-Based Regulation — NBFC "Upper Layer") (Rs Crore)

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Tier I Capital | 15,307.93 | 16,308.04 | 17,835.12 | 21,317.98 |
| Tier II Capital | 2,045.12 | 2,462.39 | 3,602.40 | 2,789.50 |
| **Total Capital** | **17,353.05** | **18,770.43** | **21,437.51** | **24,107.48** |
| Aggregate Risk Weighted Assets | 77,061.91 | 99,531.86 | 116,967.79 | 127,996.07 |
| **CRAR (%)** | **22.52** | **18.86** | **18.33** | **18.84** |
| Tier I ratio (%) | 19.87 | 16.39 | 15.25 | 16.66 |
| Tier II ratio (%) | 2.65 | 2.47 | 3.08 | 2.18 |
| RWA / Total Assets (%) | 80.1 | 86.4 | 86.3 | 86.5 |
| Debt / Equity (x) | 4.39 | 5.18 | 5.70 | 4.86 |
| Liquidity Coverage Ratio (%) | — | — | 277 | 224 |
| RBI minimum CRAR (%) | 15 | 15 | 15 | 15 |

Sources: FY23/FY24 — [AR24 Note 39 "Capital Management — Regulatory capital", p.307]. FY25/FY26 — [AR26 Note 38 "Analytical Ratios" + Note 40 "Capital Management", p.350-351]. From FY26 the RBI (Second Amendment Directions, 2026) requires deducting the last-3-years' average dividend from Tier I / owned funds — applied in the FY26 CRAR. Q1FY27A: CRAR 18.5%, Tier I 16.5%, D/E 5.00x [Q1FY27 PPT p.31].

**The capital story:** CRAR fell FY23→FY25 as the balance sheet re-levered post-COVID (Tier I troughed at 15.25%, just above the working floor); the **FY26 rights issue (Rs 2,996 Cr)** rebuilt it to 18.84%. Tier II *fell* 29% in FY26 on regulatory amortisation of ageing sub-debt. Management (Q1FY27 Call): Tier I 16.5%, D/E 5:1, comfortable levering to **"6+"** to lift ROE; **"no capital raise needed from shareholders for the next 6-8 quarters."**

---

## 4. Asset Quality — Standalone Ind-AS Stage 1/2/3 (Rs Crore, gross carrying amount)

### 4a. Combined Retail Loans (incl. Finance Lease) + SME Loans (incl. Bills of exchange) — gross carrying
| Stage | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 | 71,624.08 | 91,092.86 | 105,560.73 | 119,973.77 |
| Stage 2 | 4,873.28 | 5,140.78 | 6,509.25 | 6,386.69 |
| Stage 3 | 3,704.80 | 3,484.03 | 4,405.54 | 4,572.37 |
| **Total gross** | **80,202.16** | **99,717.67** | **116,475.52** | **130,932.83** |

### 4b. Combined ECL allowance by stage
| Stage | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 ECL | 549.67 | 594.98 | 576.01 | 730.22 |
| Stage 2 ECL | 520.41 | 589.19 | 602.37 | 513.56 |
| Stage 3 ECL | 2,197.71 | 2,198.08 | 2,255.52 | 2,679.36 |
| **Total ECL** | **3,267.79** | **3,382.25** | **3,433.91** | **3,923.14** |

### 4c. Derived ratios & company-reported figures
| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 3 % (this table's gross base) | 4.62% | 3.49% | 3.78% | 3.49% |
| **Company-reported Gross Stage 3 % (Business-Asset basis)** | **~4.5%** | **3.40%** | **3.69%** | **3.41%** |
| **Company-reported Net Stage 3 %** | — | **1.28%** | **~1.8%** | **1.44%** |
| Stage 3 Coverage / PCR (Stage 3 ECL / Stage 3 gross) | 59.3% | 63.1% | 51.2% | 58.6% |
| Company-reported PCR — Stage 3 | 59.5% | 63.2% | 51.2% | 58.6% |
| Company-reported PCR incl. Stage 1 & 2 | — | 97.4% | 78.4% | 86.0% |
| Stage 2 coverage | 10.7% | 11.5% | 9.3% | 8.0% |
| Total ECL / gross loans | 4.07% | 3.39% | 2.95% | 3.00% |
| Write-offs / End Losses (Rs Cr) | ~1,402 | 1,715 | 1,559 | 1,959 |
| Credit cost (P&L Impairment / avg BS gross loans) | — | 2.04% | 1.50% | 1.98% |
| Credit cost (P&L Impairment / avg total assets, company basis) | 1.0% | 1.7% | 1.3% | 1.7% |

**PCR dropped in FY25** (higher Stage-3 inflow, thinner fresh coverage) then was **rebuilt in FY26 via ~Rs 852 Cr of management overlays** (Rs 635 Cr in Q3FY26 + Rs 217 Cr in Q4FY26) plus a refreshed ECL model. The credit charge is dominated by **write-offs** (~1.3-1.5% of gross advances); the P&L *provision movement* is small (FY26 Rs 482 Cr, FY25 Rs 59 Cr). At Mar-26 Ind-AS provisioning (Rs 3,936 Cr) was **Rs ~1,572 Cr above the RBI IRACP requirement** (Rs 2,364 Cr).

Company "Credit Charge" split [Q4FY26 PPT p.34]: FY26 Stage-1 Rs 149 Cr + Stage-2 Rs (89) Cr + Stage-3 Rs 422 Cr = P&L provision Rs 482 Cr; + write-offs Rs 1,959 Cr = Rs 2,441 Cr total. FY25: Rs 59 Cr + Rs 1,559 Cr = Rs 1,618 Cr. FY24: Rs 108 Cr + Rs 1,715 Cr = Rs 1,823 Cr.

Q1FY27A: Gross Stage 3 3.45% / Net 1.50% / PCR 58.1% / credit cost 1.5% of avg total assets [Q1FY27 PPT p.9, p.27].

Sources: [AR24 Note 49.2 "Credit Risk — Retail / SME Loans" p.324-327; AR26 Note 49.2 p.373-375; Q4FY26 PPT p.24-27, p.33-36; Q1FY27 PPT p.9-11, p.25-27]. FY23A stage figures are the audited "as at 31-Mar-2023" balances inside the AR24 movement tables. FY23A GS3 ~4.5% and PCR ~59.5% are the company Business-Asset-basis figures [Q4FY26 PPT p.24, p.27]. FY23A write-off ~Rs 1,402 Cr = Retail Rs 1,394.84 + SME Rs 6.85 [AR24 Note 49.2].

---

## 5. Business-Asset (AUM), Disbursements & Operating Metrics (Rs Crore unless stated)

| Metric | FY23A | FY24A | FY25A | FY26A | Q1FY27A (Jun-26) |
|---|---:|---:|---:|---:|---:|
| Business-Asset AUM (Stage 1+2+3 gross incl. provisions) | ~82,770 | 102,597 | 119,673 | 134,096 | 137,449 |
| On-Book Net Advances (BS Loans) | 79,455 | 99,195 | 116,214 | 130,160 | 133,419 |
| AUM growth (%, YoY) | — | ~24% | 16.6% | 12.1% | +13% |
| Gross Disbursements | — | 56,208 | 57,900 | 61,118 | 15,564 (Q1) |
| Disbursement growth (%, YoY) | — | — | +3.0% | +5.6% | +22% |
| Collection efficiency (%) | 96 | 96 | 95 | 96 | 95 (Q1) |
| No. of offices / branches | 1,386 | 1,370 | 1,365 | 1,348 | ~1,348 |
| No. of employees | 26,329 | 26,662 | 25,261 | 22,637 | 22,662 |
| Consolidated group loan book (net) | — | 106,344 | 123,514 | 139,264 | — |
| Consolidated total lending AUM (MMFSL + MRHFL) | — | — | — | — | 146,623 |

**Disbursement history by quarter** [Q4FY26 PPT p.23]: FY26 Q1 12,808 / Q2 13,514 / Q3 17,612 / Q4 17,184 = 61,118. FY25 12,741 / 13,162 / 16,467 / 15,530 = 57,900. FY24 12,165 / 13,315 / 15,436 / 15,292 = 56,208.

**Product mix — % of standalone Business Assets** [Q4FY26 PPT p.21; Q1FY27 PPT p.21]:
| Asset class | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|
| Passenger vehicles | 39.3% | 40.6% | 41.3% | 41.5% |
| Commercial vehicles & construction equipment | 22.9% | 22.3% | 20.0% | 19.2% |
| Pre-owned vehicles | 13.1% | 12.8% | 12.5% | 12.3% |
| Tractors | 11.4% | 10.7% | 12.2% | 12.4% |
| SME | 4.7% | 5.1% | 6.0% | 6.2% |
| 3-Wheelers | 3.8% | 3.8% | 3.2% | 3.1% |
| Others (trade advances / PL / consumer / finance lease / implements) | 4.7% | 4.7% | 4.8% | 5.3% |
| *Contribution of M&M assets in Business Assets* | 44% | 44% | 46% | 46% |

FY26 disbursement mix: PV 40% / pre-owned 17% / CV&CE 17% / tractor 14% (+49% YoY, the growth driver) / SME 5% / 3-W 3% / others 3%.

---

## 6. Spread & RoA Tree (Standalone, company-disclosed %, of average total assets)

| Metric | FY25A | FY26A | Q4FY26 | Q1FY27A |
|---|---:|---:|---:|---:|
| Total Income / Average Assets | 12.8% | 13.1% | 13.2% | 13.1% |
| — Loan Income | 11.7% | 11.6% | 11.8% | 11.5% |
| — Fee, Investment & Other Income | 1.1% | 1.4% | 1.5% | 1.5% |
| Interest Cost / Average Assets | 6.3% | 5.9% | 5.7% | 5.8% |
| **Gross Spread / NIM (incl. other income)** | **6.5%** | **7.1%** | **7.5%** | **7.3%** |
| Overheads / Average Assets | 2.7% | 2.7% | 2.8% | 2.7% |
| Credit Losses & Provisions / Average Assets | 1.3% | 1.7% | 1.5% | 1.5% |
| Net Spread before Tax | 2.5% | 2.6% | 3.2% | 3.1% |
| **Net Spread after Tax / RoA** | **1.9%** | **2.0%** | **2.4%** | **2.4%** |

FY24A RoA 1.7%, Cost-to-Income 41.4%; FY23A RoA 2.3% (a low-leverage COVID-recovery year), Cost-to-Income 42.1%.

| Ratio | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| RONW (avg net worth), % | 12.1 | 10.0 | 12.4 | 12.5 |
| Cost-to-Income, % | 42.1 | 41.4 | 41.7 | 38.4 |
| Book Value per Share (Rs) | ~139 | 147 | 160.4 | 178.1 |
| Dividend % (of Rs 2 FV) / DPS (Rs) | 300 / 6.00 | 315 / 6.30 | 325 / 6.50 | 375 / 7.50 |

Sources: [Q4FY26 PPT p.12, p.26-32; Q1FY27 PPT p.11, p.26-31; AR26 "10-Years at a Glance" p.83; AR26 MD&A p.152-153].

---

## 7. Management commentary & guidance — Q1FY27 Earnings Call (21-Jul-2026)

- **AUM CAGR guidance: 16–18% for the franchise over FY26–FY31.** Core mobility (wheels) compounds ~12%; new non-wheels businesses (SME / mortgages / personal loans) 30%+. Q1FY27 AUM +13% YoY (wheels +11–12%, non-wheels +28–30%, off a small base). Management stuck to the 16–18% *CAGR* (not a single-year number) repeatedly.
- **NIM: medium-term target "anything above 7% or 7.1%".** Saw "stress in FY24 and FY25"; recovering on product composition, pricing, fee income and a beneficial cost of funds (helped by last year's rights issue). FY26A 7.1%, Q1FY27A 7.3%.
- **Cost of funds:** fell ~40 bp in FY26 (RBI rate cuts + rights issue); +10 bp QoQ in Q1FY27 on elevated borrowing rates. "No steep hike expected — only incremental borrowings are affected." Carrying an enhanced ~Rs 5,500 Cr liquidity buffer (a denominator drag on loan-income %).
- **Credit cost: through-cycle guidance 1.3–1.7%** (of avg total assets); current ~1.5%, within range. FY26 built ~Rs 852 Cr of management overlays. **GS2+GS3 target < 10%** (FY26A 8.2%, Q1FY27A 8.3%). Lower forward flows from GS3; AI-augmented collections (12+ vernacular bots, Samur.AI at 45% CPC coverage).
- **Opex: 2.5–2.7% of average assets** for the traditional book; opex growth to lag loan growth. "We will not compromise on credit costs to cut opex." Headcount broadly flat 2–3 yrs; productivity from the Udaan phygital / digital stack (Rs 31,500 Cr disbursed through it in FY26, ~40% STP).
- **ROA: path from 2.0% → 2.2% → cross-cycle 2.5%.** "Sub-2% ROA does not do the franchise justice" (the FY24 message). Q1FY27A 2.4%. **No fiscal-year ROA guidance given.** F31 milestones: RoA 2.2–2.5%, PPC 3.2–3.5, GS2+GS3 < 10%.
- **Capital:** Tier I 16.5% (Q1FY27); D/E 5:1, comfortable levering to "6+" for ROE. **"No capital raise needed from shareholders for the next 6–8 quarters."** FY26 rights issue Rs 2,996 Cr already done.
- **Structure:** proposal to **merge the housing subsidiary (MRHFL) into the standalone entity** being put to both boards by Q2FY27 — update next quarter. Co-lending live in PV with one bank (not yet material). **IRDAI insurance-commission rules** a watch item on fee income. Consolidated PAT Q1FY27 +75% YoY to Rs 927 Cr.

---

## 8. Quarterly trend — Standalone (Rs Crore unless %)

| Metric | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26A |
|---|---:|---:|---:|---:|---:|---:|
| PAT | 530 | 569 | 810 | 873 | 899 | 2,782 |
| PPOP | 1,353 | 1,499 | 1,658 | 1,722 | 1,756 | 6,231 |
| Business-Asset AUM (period-end) | 122,008 | — | 128,965 | 134,096 | 137,449 | 134,096 |
| Gross Stage 3 (%) | 3.8 | — | 3.8 | 3.41 | 3.45 | 3.41 |
| Net Stage 3 (%) | — | — | — | 1.44 | 1.50 | 1.44 |
| PCR — Stage 3 (%) | 51.4 | — | 53.0 | 58.6 | 58.1 | 58.6 |
| Credit cost (% avg total assets, ann.) | 1.9 | — | 1.5 | 1.5 | 1.5 | 1.7 |
| CRAR (%) | 20.6 | 19.5 | — | 18.8 | 18.5 | 18.8 |
| Tier I (%) | 17.9 | 16.9 | — | 16.7 | 16.5 | 16.7 |
| Debt / Equity (x) | 4.75 | 4.99 | — | 4.86 | 5.00 | 4.86 |
| RoA (%, ann.) | 1.6 | — | — | 2.4 | 2.4 | 2.0 |
| RoNW (%, ann.) | 9.8 | 10.3 | — | — | 14.3 | 12.5 |
| Net Worth (period-end) | — | — | — | 24,759 | 25,675 | 24,759 |
| EPS (Rs, not annualised) | 4.07 | — | — | — | 6.47 | 20.35 |

Sources: [Q1FY26–Q1FY27 PPTs, Result Annexures; Q4FY26 PPT p.28-36; Q1FY27 PPT p.26-32].

---

## 9. Consolidated — memo only (Rs Crore)

| Metric | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|
| Consolidated Revenue from operations | 15,797 | 18,463 | 21,005 | 5,718 |
| Consolidated Total Income (deck) | 9,011 | 10,115 | 12,153 | — |
| Consolidated PAT | 1,943 | 2,261 | 2,861 | 927 |
| Consolidated Loans (net) | 106,344 | 123,514 | 139,264 | — |
| Consolidated Total Assets | 123,716 | 144,106 | 158,644 | 167,922 |
| Consolidated Net Worth (incl. NCI) | 19,975 | 21,573 | 26,692 | — |

**Subsidiary snapshot, FY26A** (Rs Cr; stake):
- **Mahindra Rural Housing Finance (MRHFL, 98.43%)** — net loan book 8,320 (+21%), Total income 1,175, **PAT 58 (vs −228 FY25)**, GS3 2.39% (vs 8.65%), NS3 0.75%. Sharp turnaround. *Merger into MMFSL standalone proposed by Q2FY27.*
- **Mahindra Insurance Brokers (MIBL, 100%)** — net premium 4,590 (+14%), Total income 1,497, **PAT 114 (+28%)**. Upstreams the ~Rs 177 Cr dividend income in the MMFSL P&L.
- **Mahindra Ideal Finance (MIFL, Sri Lanka, 58.2%)** — loan book LKR 26,946 Mn (~Rs 806 Cr, +89%), PAT LKR 478 Mn (~Rs 14 Cr, +250%), GS3 1.7% (incl. gold loans). The FY23A exceptional Rs 54.51 Cr impairment was on this stake (Sri Lanka crisis) — since recovered.
- **Mahindra Manulife AMC JV (MMIMPL/MMTPL, 49%/51%)** — average AUM 31,828 (+19%), PAT 4 (vs −10 FY25).
- **Mahindra Finance USA LLC (49%)** — wholesale JV with De Lage Landen (M&M-vehicle financing in the US).

MMFSL standalone = **~93% of consolidated loan book** and **~97% of consolidated PAT**. Modelled standalone only.

Sources: [Q4FY26 PPT p.39-48; Q1FY27 PPT p.13, p.34-38; Q4FY26 Result "Audited Consolidated"].

---

## 10. Share data / market reference

- Shares outstanding period-end: FY23 123.36 Cr → FY24 123.44 Cr → FY25 123.49 Cr → **FY26 138.955 Cr** (FV Rs 2). The FY26 jump is the **1:8 rights issue** (15.44 Cr new shares at Rs 194, Jun-2025); ESOP/RSU exercises add only ~0.02–0.16 Cr/yr.
- Promoter: **Mahindra & Mahindra Ltd holds 52.49%** (Mar-26). FII ~32.1%, MFs & DIIs ~9.4%, non-institutions ~6.0%. Top public holders: LIC, SBI MF, HDFC MF, HDFC Life, SBI Life.
- Book value per share (standalone): FY23 ~Rs 139 / FY24 Rs 147.0 / FY25 Rs 160.4 / FY26 **Rs 178.1** / Jun-26 Rs 184.7.
- **No CMP in the filings** — a Q4FY26 slide references MMFSL market cap ~Rs 413 bn (23-Apr-2026) and parent M&M ~Rs 3.79 trillion. The Ratios tab valuation block takes a manual CMP in `Ratios!B3` (preserved across model rebuilds); default placeholder Rs 285.
- BSE 532720 / NSE M&MFIN. CIN L65921MH1991PLC059642. Incorporated 01-Jan-1991; Systemically Important **Deposit-Accepting NBFC** since 04-Sep-1998; classified **NBFC – Upper Layer** under Scale-Based Regulation; NBFC-Investment and Credit Company (NBFC-ICC).

---

## 11. Model build notes

- **9 tabs**, order: Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy. Cols B–E = FY23A–FY26A audited (hardcoded), F–I = FY27E–FY30E driven. All tabs Rs Cr except **Ratios** (Rs Mn = Cr × 10).
- **BS Cash & Bank is the balancing plug** — CHECK row = 0.00 every forecast year (verified with the `formulas` engine).
- **Deposits shown as a separate BS line** from wholesale Borrowings (MMFSL is deposit-taking, unlike Muthoot/Manappuram/Northern Arc).
- **Segment Profile** carries the blended-yield build (drives PL Interest Income for FY27E-30E; calibrated to 100.0% of audited for FY24A-26A) and the six-instrument cost-of-funds build (drives PL Finance Costs; calibrated to 99.8–100.0%). Single Ind AS 108 segment — the tab also holds the product-mix memo and the company Spread & RoA tree.
- **Exceptional-items line** in the P&L (FY23A MIFL impairment −54.51; FY26A Labour Codes −117.33) — separate Du Pont line on the Ratios tab.
- **EPS**: model shows both PAT / weighted-avg shares (reproduces the filed basic EPS 16.09 / 14.26 / 18.43 / 20.35) and PAT / period-end shares (model convention). They diverge only in FY26A (mid-year rights issue).
- **Historical ties verified** (`formulas` engine): BS Total Assets tie to the rupee all 4 years; BS CHECK = 0; PAT ties exactly (1984.32 / 1759.62 / 2345.04 / 2782.23); CRAR 22.52 / 18.86 / 18.33 / 18.84; Tier I% 19.87 / 16.39 / 15.25 / 16.66; Cost-to-Income 42.1 / 41.4 / 41.7 / 38.4; BVPS 138.5 / 147.1 / 160.4 / 178.2; RoNW 11.6 / 10.0 / 12.4 / 12.5; GS3%/PCR company-reported rows tie; zero Excel error values. `formulas` key format: `'[Mahindra & Mahindra Financial Services - Financial Model.xlsx]SHEETNAME'!A1` — filename original case, sheet name UPPERCASED.
- **Forecast stance (FY27E-30E):** AUM growth 14% → 15%; blended yield ~13.9% → 13.75% (gentle compression); blended CoF ~7.2% → 7.3%; NIM (incl. other income) ~7.1–7.3%; credit cost 1.5–1.7% of avg gross advances (inside the 1.3–1.7%-of-avg-total-assets guidance); RoA ~2.4% easing to ~2.2%; ROE ~14–15%; **CRAR drifts 18.8% → ~15.5%** with no equity raise modelled (management: none needed for 6–8 quarters) — a capital raise is the enabler for sustained 16–18% CAGR beyond the window. The **MRHFL merger is NOT modelled**.
