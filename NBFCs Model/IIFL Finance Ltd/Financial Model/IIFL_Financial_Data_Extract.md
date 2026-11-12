# IIFL Finance Limited — Financial Data Extract
### Compiled for financial model build | Data pulled from local source files only — no figures estimated or interpolated
### Compiled: 06-Sep-2026

**Source key used in citations:**
- `AR24` / `AR26` = Integrated Annual Report FY2023-24 / FY2025-26 (year ended 31-Mar). `AR25` not needed — FY23A & FY24A come from the audited FY23 comparative + FY24 columns of AR24; FY25A & FY26A from the audited FY25 comparative + FY26 columns of AR26.
- `Databook` = "IIFL Finance Databook Q1FY27_Final.xlsx" (company-published quarterly databook; standalone + consol + HFC + Samasta P&L, loan growth, asset quality, capital position, biz update — FY18-Q1FY27).
- `Q1FY27 PPT` = "IIFL Finance Q1FY27 PPT.pdf" (investor presentation, results for quarter ended 30-Jun-2026, dated 22-Jul-2026). Also Q2FY26/Q3FY26/Q4FY26 PPTs available.
- `Call Summary` = "IIFL Finance Ltd Earnings Call Summary.pdf" (Bloomberg auto-summary of the Q1FY27 earnings call, 22-Jul-2026).

**Important conventions:**
- IIFL reports natively in **INR Crore (Cr)**. Fiscal year Apr-Mar. FY26 = year ended 31-Mar-2026. **Face value Rs 2 / share.**
- **PRIMARY MODELLING BASIS = STANDALONE** (per user instruction — strict house-pattern consistency with Northern Arc / Manappuram / MMFSL). Standalone IIFL Finance Ltd = the **gold-loan-dominated NBFC** (~91-93% gold by AUM) plus a small secured-MSME/LAP book, a run-off digital/personal book, and legacy CRE / capital-market lines. **Consolidated is a MEMO ONLY** (Ratios, Segment Profile §7, Executive Summary) — the group also contains **IIFL Home Finance Ltd (IIFL HFC, ~98.7% subsidiary)** and **IIFL Samasta Finance Ltd (microfinance, ~99% subsidiary)**, each detailed on the Segment Profile / Disbursement-AUM tabs per user instruction (full 3-entity + vertical build).
- **THE standalone story = the RBI gold-loan embargo.** On **4-Mar-2024** RBI (u/s 45L(1)(b)) barred IIFL Finance from sanctioning/disbursing new gold loans and from assigning/securitising/selling existing gold loans, citing LTV breaches, cash-limit breaches, assaying/auction deviations and opacity of charges [AR24 Note 42, p.327]. The embargo was **lifted 19-Sep-2024**. Standalone gold AUM collapsed Rs 24,693 Cr (Q4FY24) → Rs 10,797 Cr (Q2FY25) then rebuilt to Rs 52,581 Cr (FY26) / Rs 58,406 Cr (Q1FY27). FY25A standalone PAT was a **loss of Rs (409.57) Cr** (incl. a Rs (586.50) Cr exceptional — see below); FY26A recovered to Rs +1,153.52 Cr.
- **FY25A exceptional item Rs (586.50) Cr** = a 100% provision on Security Receipts (SRs). The Company held AIF investments maturing Jun-2024; requested in-specie distribution of underlying SPV debentures (Mar-2024); assigned those debentures to an ARC; SR book value on the same underlying as of 30-Sep-2024 was Rs 586.50 Cr. To comply with the spirit of the RBI 19-Dec-2023 AIF circular (100% provision if not liquidated within 30 days) management provided 100% [AR26 Note 35, p.364].
- **FY25 capital raise:** rights issue of 4,23,94,270 equity shares at Rs 300 (Rs 298 premium) = **Rs 1,271.83 Cr**, allotted 17-May-2024 [AR24 Note 26(viii), p.298]. Share count 38,15,48,435 (Mar-24) → 42,45,16,570 (Mar-25) → 42,52,89,575 (Mar-26; ESOP only) [AR26 Note 25].
- **Q1FY27:** Moody's assigned **Ba3 issuer rating** (stable); US$500 mn social-bond issuance; Board approved an enabling resolution for a **proposed equity raise** — parent (standalone) CRAR is "at the edge" (management, Q1FY27 call). New RBI gold-loan framework (income assessment; consumption LTV cap 75%, income-generating can exceed 75%) live this quarter.
- IIFL holds quarterly earnings calls; only a Bloomberg auto-summary is in the local set (§7).

---

## 1. Annual STANDALONE Profit & Loss (Rs Crore, audited Ind-AS)

| Particulars | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest income | 3,468.42 | 4,348.34 | 3,777.80 | 6,438.86 |
| Dividend income (from subsidiaries) | 87.58 | 132.02 | 2.19 | 121.98 |
| Fees and commission income | 62.73 | 124.07 | 159.48 | 151.69 |
| Net gain on fair value changes | 91.82 | — | 126.70 | — |
| Net gain on derecognition of fin. instruments (FVTOCI) — interest strip on assignment | 348.06 | — | — | 735.41 |
| **Total revenue from operations** | **4,058.61** | **4,604.43** | **4,066.17** | **7,447.94** |
| Other income | 30.08 | 45.00 | 13.99 | 19.17 |
| **Total Income** | **4,088.69** | **4,649.43** | **4,080.16** | **7,467.11** |
| Finance costs | 1,455.96 | 1,717.21 | 1,848.72 | 3,273.29 |
| Net loss on fair value changes | — | 226.16 | — | 20.25 |
| Net loss on derecognition of fin. instruments (FVTOCI) | — | 166.77 | 379.12 | — |
| Impairment on financial instruments (credit cost) | 285.53 | 378.71 | 456.50 | 705.59 |
| Employee benefits expenses | 672.38 | 723.29 | 759.73 | 1,076.06 |
| Depreciation, amortisation and impairment | 124.77 | 134.90 | 136.98 | 163.14 |
| Other expenses | 507.33 | 572.41 | 463.38 | 722.69 |
| **Total Expenses** | **3,045.97** | **3,919.45** | **4,044.43** | **5,961.02** |
| **Profit before exceptional items & tax** | **1,042.72** | **729.98** | **35.73** | **1,506.09** |
| Exceptional items | — | — | (586.50) | — |
| **Profit Before Tax** | **1,042.72** | **729.98** | **(550.77)** | **1,506.09** |
| Current tax | 117.53 | 188.91 | 77.39 | 243.28 |
| Deferred tax | 119.70 | (41.45) | (218.59) | 105.89 |
| Current tax relating to previous periods | — | (2.26) | — | 3.40 |
| **Total tax expense** | **237.23** | **145.20** | **(141.20)** | **352.57** |
| **Profit After Tax (PAT)** | **805.49** | **584.78** | **(409.57)** | **1,153.52** |
| Other Comprehensive Income | 20.82 | (7.94) | (3.06) | 13.39 |
| Total Comprehensive Income | 826.31 | 576.84 | (412.63) | 1,166.91 |
| Basic EPS (Rs, FV Rs 2) | 21.20 | 15.35 | (9.80) | 27.14 |
| Diluted EPS (Rs) | 21.04 | 15.16 | (9.80) | 26.91 |
| Weighted-avg shares for basic EPS (Cr) | — | — | 41.7786 | 42.5054 |

Sources: FY23/FY24 — [AR24 "Standalone Statement of Profit and Loss", p.279 (report p.257)]. FY25/FY26 — [AR26 "Standalone Statement of Profit & Loss", p.245 (report p.309)]. Interest-income split [AR26 Note 26.1 p.356; AR24 Note 27.1 p.299]. Finance-cost split [AR26 Note 29 p.357]. Exceptional [AR26 Note 35 p.364]. Tax recon / ETR [AR26 Note 36 p.364: ETR FY26 23.41%, FY25 25.64%; statutory rate 25.17%]. EPS / wtd-avg shares [AR26 Note 37 p.365; FY25 basic=diluted due to anti-dilution].

**Model P&L line grouping (mirrors reference models):**
- Interest Income (row) = audited "Interest income".
- Finance Costs (row) = audited "Finance costs".
- Fee & Other Income block = Fees & commission income + Net gain on derecognition (assignment interest strip) + Net gain on FV changes (net of the loss line) + Dividend income + Other income. Net FV: FY23 +91.82 / FY24 −226.16 / FY25 +126.70 / FY26 −20.25. Net derecognition: FY23 +348.06 / FY24 −166.77 / FY25 −379.12 / FY26 +735.41.
- Impairment / Credit Cost (row) = audited "Impairment on financial instruments".
- Opex = Employee + Depreciation + Other expenses.
- Exceptional Items (row): FY25A only, Rs (586.50) Cr.

### 1a. Databook standalone P&L cross-check (MIS format, Rs Cr) — [Databook 'PnL-Stand']
NII (Interest income − Interest expense): FY23 2,012.46 / FY24 2,646.26 / FY25 1,929.08 / FY26 3,165.57.
"Core PBT" (pre-FV, pre-exceptional): FY23 950.90 / FY24 971.27 / FY25 (90.97) / FY26 1,526.34.
Operating profit (pre-provision, pre-FV): FY23 1,236.43 / FY24 1,349.98 / FY25 365.53 / FY26 2,231.93.
Loan losses & provision: FY23 (285.53) / FY24 (378.71) / FY25 (456.50) / FY26 (705.59) — ties to audited impairment line.

### 1b. STANDALONE quarterly P&L (Rs Cr) — [Databook 'PnL-Stand' + Q1FY27 PPT p.28]
| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26A |
|---|---:|---:|---:|---:|---:|---:|
| Interest income | 1,248.56 | 1,490.63 | 1,722.22 | 1,977.44 | 2,261.52 | 6,438.86 |
| Interest expense | (701.42) | (758.40) | (828.56) | (984.91) | (1,036.76) | (3,273.29) |
| Total income (deck basis) | 768.88 | 995.16 | 1,127.97 | 1,301.80 | 1,307.79 | 4,193.82 |
| Operating expense | (423.29) | (513.58) | (529.34) | (495.69) | (497.58) | (1,961.89) |
| PPOP (pre-FV) | 345.59 | 481.58 | 598.63 | 806.11 | 810.21 | 2,231.93 |
| Loan losses & provision | (182.50) | (211.60) | (168.47) | (143.01) | (153.98) | (705.59) |
| Net gain/(loss) on FV changes | 15.26 | 13.55 | (27.26) | (21.80) | (51.34) | (20.25) |
| PBT | 178.35 | 283.53 | 402.90 | 641.30 | 604.88 | 1,506.09 |
| PAT | 132.77 | 210.72 | 301.11 | 508.90 | 467.10 | 1,153.52 |
| Basic EPS (Rs, not annualised) | 3.13 | 4.96 | 7.08 | 11.97 | 10.98 | 27.14 |
Note: Q4FY26 PBT Rs 641.30 Cr includes Rs 121.98 Cr subsidiary dividend income (PBT-before-dividend Rs 519.3 Cr). Q1FY27 PAT Rs 467.1 Cr (+252% YoY).

---

## 2. Annual STANDALONE Balance Sheet (Rs Crore, audited Ind-AS) — summarised to model lines

| Line (model summary) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| **Liabilities & Equity** | | | | |
| Equity Share Capital (FV Rs 2) | 76.09 | 76.31 | 84.90 | 85.06 |
| Other Equity | 5,038.82 | 5,519.60 | 6,422.20 | 7,475.65 |
| **Net Worth** | **5,114.91** | **5,595.91** | **6,507.10** | **7,560.71** |
| Debt Securities | 5,194.09 | 4,340.46 | 11,360.00 | 15,384.97 |
| Borrowings (other than debt securities) | 10,526.89 | 13,966.67 | 11,297.94 | 19,613.66 |
| Subordinated liabilities | 1,659.51 | 1,703.77 | 1,866.22 | 3,741.37 |
| **Borrowings (Total Debt)** | **17,380.49** | **20,010.90** | **24,524.16** | **38,740.00** |
| Lease liability / finance-lease obligation | 352.22 | 382.13 | 351.27 | 417.30 |
| Other Liabilities & Provisions (deriv. liab + payables + other fin. liab + current-tax liab + provisions + other non-fin. liab) | 1,235.31 | 1,458.86 | 731.68 | 2,915.71 |
| **Total Liabilities & Equity** | **24,083.82** | **27,588.13** | **32,114.54** | **49,634.21** |
| **Assets** | | | | |
| Loans (Net Advances) | 14,685.83 | 18,426.84 | 22,866.99 | 38,135.72 |
| Investments | 3,779.69 | 5,156.58 | 5,457.57 | 5,844.41 |
| Fixed Assets (PP&E + CWIP + ROU + investment property + intangibles + intangibles-under-dev.) | 799.07 | 604.40 | 1,388.02 | 1,392.77 |
| Other Assets (deriv. asset + trade & other recv + other fin. assets + current-tax asset + deferred-tax asset + other non-fin. assets + assets-held-for-sale) | 1,591.24 | 1,228.07 | 1,062.14 | 2,338.92 |
| Cash & Bank Balances (Cash & cash equiv. + bank balance other) — *balancing item in forecast* | 3,170.94 | 1,830.50 | 1,360.61 | 1,922.98 |
| **Total Assets** | **24,083.82** | **27,588.13** | **32,114.54** | **49,634.21** |
| Interest-Earning Assets (Loans + Investments) | 18,465.52 | 23,583.42 | 28,324.56 | 43,980.13 |
| Total Debt (Debt sec + Borrowings + Sub-debt) | 17,380.49 | 20,010.90 | 24,524.16 | 38,740.00 |
| Shares outstanding (Cr, period-end) | 38.0430 | 38.1548 | 42.4517 | 42.5290 |

Sources: FY23/FY24 — [AR24 "Standalone Balance Sheet", p.278 (report p.256)]. FY25/FY26 — [AR26 "Balance Sheet", p.244 (report p.308)]. Each column ties **exactly** to reported Total Assets. Total-debt / gearing cross-check [AR26 Note 38D p.373: total debt Rs 38,740.00 Cr FY26 / Rs 24,524.16 Cr FY25; D/E 5.12x FY26, 3.77x FY25].

Audited BS sub-lines used in the "Fixed Assets" and "Other Assets" / "Other Liabilities" groupings (Rs Cr):
- FY26: Cash & cash equiv 1,322.39; Bank bal other 600.59; Deriv asset 424.49; Trade recv 25.94; Other recv 22.08; Other fin assets 1,079.66; Current-tax asset 186.62; Deferred-tax asset 185.14; Investment property 868.70; PP&E 148.87; CWIP 5.75; Intangibles-under-dev 0.08; ROU 363.71; Other intangibles 4.58; Other non-fin assets 415.48. Deriv liab 0.60; Trade payables 166.19; Lease liab 417.30; Other fin liab 2,499.89; Current-tax liab 79.70; Provisions 93.46; Other non-fin liab 76.36.
- FY25: Cash 528.23; Bank bal other 832.38; Deriv asset 50.25; Trade recv 49.37; Loans 22,866.99; Investments 5,457.57; Other fin assets 364.62; Current-tax asset 148.76; Deferred-tax asset 295.54; Investment property 868.70; PP&E 129.13; CWIP 22.29; Intangibles-under-dev 0.88; ROU 339.38; Other intangibles 6.17; Other non-fin assets 154.28.
- FY24: Cash 863.92; Bank bal other 966.58; Deriv asset 157.69; Trade recv 42.27; Other recv 29.65; Loans 18,426.84; Investments 5,156.58; Other fin assets 734.12; Current-tax asset 154.05; Deferred-tax asset 75.92; Investment property 293.70; PP&E 132.35; CWIP 51.83; ROU 363.98; Intangibles-under-dev 0.17; Other intangibles 4.12; Other non-fin assets 134.36. Deriv liab 30.92; Trade payables 140.33; Finance-lease obl 382.13; Other fin liab 1,296.20; Current-tax liab 2.83; Provisions 38.82; Other non-fin liab 90.09.
- FY23: Cash 1,763.87; Bank bal other 1,407.07; Deriv asset 172.37; Trade recv 66.51; Other recv 15.47; Loans 14,685.83; Investments 3,779.69; Other fin assets 867.02; Current-tax asset 225.77; Deferred-tax asset 31.80; Investment property 293.70; PP&E 147.79; CWIP 27.02; ROU 328.23; Intangibles-under-dev 0.38; Other intangibles 2.95; Other non-fin assets 260.50; Assets-held-for-sale 7.85. Deriv liab 33.14; Trade payables 131.89; Finance-lease obl 352.22; Other fin liab 895.81; Current-tax liab 29.63; Provisions 52.75; Other non-fin liab 92.98.

**Model note:** "Fixed Assets" folds investment property (a large Rs 868.70 Cr line at Mar-26 — a Mumbai office building bought FY25 for Rs 575 Cr) into the fixed-asset block. "Lease liability" is grouped into Other Liabilities & Provisions (kept out of Total Debt, consistent with the AR gearing note). Cash & Bank = Cash & cash equivalents + Bank balance other than cash & cash equivalents.

---

## 3. STANDALONE Asset Quality — Ind AS staging (Rs Crore)

### 3a. On-book EAD by stage — the model's stage base [AR26 Note 38A.6 "Credit grading details" p.369; AR24 Note 38A.3 EAD recon p.311]
| | FY23A (Mar-23) | FY24A (Mar-24) | FY25A (Mar-25) | FY26A (Mar-26) |
|---|---:|---:|---:|---:|
| Stage 1 EAD (principal) | 13,174.92 | 16,049.17 | 22,037.63 | 36,816.73 |
| Stage 2 EAD (principal) | 691.64 | 1,140.00 | 574.03 | 746.21 |
| Stage 3 EAD (principal) = GNPA (Ind AS) | 181.32 | 653.22 | 423.67 | 428.12 |
| **Total on-book EAD** | **14,047.88** | **17,842.37** | **23,035.33** | **37,991.06** |
| Implied Gross Stage 3 % | 1.29% | 3.66% | 1.84% | 1.13% |

(FY25/FY26 "credit grading" totals 23,035.33 / 37,991.06; EAD-reconciliation closing totals are 22,546.27 / 37,119.92 = the Databook "Loan book" line. Small diff = "Others" (interest) component. Model uses the stage % on BS Net Advances as the gross base, per reference-model convention.)

### 3b. Gross carrying amount by stage (amortised-cost book only) [AR26 Note 38A.1 p.366-367; AR24 Note 38A.1 p.309]
| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 | 9,519.40 | 15,930.36 | 16,620.09 | 27,117.57 |
| Stage 2 | 728.11 | 1,297.91 | 574.02 | 746.20 |
| Stage 3 | 181.33 | 653.24 | 423.69 | 506.87 |
| Total (amortised cost) | 10,428.83 | 17,881.50 | 17,617.80 | 28,370.65 |
(The FVTOCI loan book — Rs ~9,619 Cr gross at Mar-26, mostly gold held for assignment — is not staged in this note; its NPA is negligible. This is why the total-book GNPA runs lower than the amortised-cost-book Stage-3 %.)

### 3c. ECL loss allowance by stage (principal + "others") [AR26 Note 38A.3 p.367; AR24 Note 38A.3 p.310]
| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 ECL (principal + others) | 331.14 + 43.02 | 188.02 + 23.96 | 113.25 + 16.40 | 176.50 + 22.49 |
| Stage 2 ECL | 16.30 + 2.15 | 32.83 + 11.30 | 35.91 + 4.23 | 19.12 + 3.24 |
| Stage 3 ECL | 91.64 + 0 | 320.24 + 0 | 269.81 + 0 | 208.04 + 0 |
| **Total ECL allowance** | **439.08 + 45.17 = 484.25** | **541.09 + 35.26 = 576.35** | **418.97 + 20.63 = 439.60** | **403.66 + 25.73 = 429.39** |
| Management overlay in total ECL | n/a | 108.80 | 2.38 | 0.22 |
| Stage-3 coverage (PCR, S3 ECL / S3 gross-carrying) | 50.5% | 49.0% | 63.7% | 41.0% |
| Total ECL / on-book EAD | 3.45% | 3.23% | 1.91% | 1.13% |
| Write-offs (contractual amt o/s, net of recovery) | 355.15 | 279.32 | 604.34 | 715.10 |

Sources: write-offs [AR26 Note 38A.4 p.369; AR24 Note 38A.4 p.311].

### 3d. Company-reported standalone GNPA/NNPA (memo) [Q1FY27 PPT p.24; Databook 'Biz update (Entity-wise)']
GNPA %: FY22 ~2.9 / FY23 ~1.9 / FY24 ~3.3 / FY25 ~1.9 / FY26 ~1.6 / Q1FY27 1.3. NNPA %: FY24 ~1.3 / FY25 ~0.7 / FY26 ~0.7 / Q1FY27 0.6. Databook 'Biz update (Entity-wise)' IIFL-Finance-standalone GNPA%: FY23 1% / FY24 4% / FY25 2% / FY26 1% / Q1FY27 1%.

---

## 4. STANDALONE Capital Adequacy (RBI, NBFC) [Databook 'Capital Position'; AR statutory %]

| | FY23A | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|
| Tier I Capital (Net Owned Funds, Rs Cr) | 2,442.31 | 3,046.46 | 4,073.71 | 4,885.26 | 5,239.99 |
| Tier II Capital (Rs Cr) | 1,432.39 | 1,524.54 | 1,390.18 | 2,233.77 | 2,069.24 |
| Total Capital (Rs Cr) | 3,874.70 | 4,571.00 | 5,463.89 | 7,119.03 | 7,309.23 |
| Total Risk Weighted Assets (Rs Cr) | 19,010.97 | 24,250.50 | 29,562.44 | 39,911.44 | 42,820.03 |
| Tier I CRAR % | 12.85% | 12.56% | 13.78% | 12.24% | ~12.24% |
| Tier II CRAR % | 7.53% | 6.29% | 4.70% | 5.60% | ~4.83% |
| **Total CRAR %** | **20.38%** | **18.85%** | **18.48%** | **17.84%** | **17.07%** (PPT "17.1%") |
| Liquidity Coverage Ratio (qtr-end) | 193.50% | 192.47% | 180.62% | 207.17% | — |
| D/E (gearing, Total Debt / Net Worth) | 3.40 | 3.58 | 3.77 | 5.12 | ~5.6 |

Sources: absolutes [Databook 'Capital Position', standalone block]. Statutory % [AR24 Note 41(xii) p.327: FY24 CRAR 18.85% (T1 12.56%, T2 6.29%), FY23 20.38% (T1 12.85%, T2 7.53%); AR26 Note 41(xii) p.384 + Note 48(i) p.398: FY26 17.84% (T1 12.24%, T2 5.60%), FY25 18.48% (T1 13.78%, T2 4.70%)]. Databook absolutes reconcile to the AR statutory percentages to <5bp every year.
- **FY26: Rs 600 Cr perpetual debt (PDI, 9.90%) raised → counts in Tier I** (12.28% of Tier I) [AR26 Note 48(i) p.398]. Sub-debt as Tier II Rs 3,017.07 Cr (FY26) / Rs 1,784.40 Cr (FY25).
- **Parent CRAR is "at the edge"** (Q1FY27 call). Board approved enabling resolution for fresh equity (QIP / subsidiary stake sale / perpetual & sub debt / co-lending capital relief). No raise is modelled in the base case → forecast standalone CRAR drifts toward ~15-16% as the book re-levers (the binding growth constraint).

---

## 5. STANDALONE AUM, Disbursements, Off-book & Product Mix [Databook 'Loan growth', 'Biz update'; Q1FY27 PPT p.27, p.32]

### 5a. Standalone Loan AUM (Rs Cr, period-end)
| | FY22 | FY23A | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|---:|
| Standalone AUM (total) | 21,108.58 | 25,573.46 | 29,250.05 | 27,508.36 | 57,604.24 | 63,170.27 |
| — Gold Loan | 16,228.02 | 20,733.26 | 23,354.10 | 21,021.89 | 52,581.07 | 58,405.95 |
| — MSME (secured LAP + unsecured + supply-chain) | 1,015.84 | 1,524.27 | 3,653.28 | 5,479.34 | 4,409.64 | 4,143.16 |
| — Personal Loan (run-off, discontinued) | 867.84 | 987.22 | 887.61 | 238.82 | 47.36 | 24.89 |
| — Commercial Real Estate (run-off) | 2,354.98 | 1,887.07 | 1,046.87 | 159.47 | 163.01 | 169.29 |
| — Capital Market | 641.85 | 441.57 | 308.16 | 608.88 | 403.16 | 426.93 |
| BS Loan book (Ind-AS, on-book, net) | 14,047.88 | 40,101.87* | 17,842.49 | 22,546.27 | 37,119.92 | 39,853.91 |
*Databook 'Loan growth' FY23 "Loan Book (Ind AS)" row shows a consol figure in that cell — use the standalone BS Loans from §2 (Rs 14,685.83 Cr FY23A) as the on-book base.

### 5b. Off-book (assigned + co-lending + securitised) — standalone [Q1FY27 PPT p.22]
Q1FY27 standalone off-book Rs 23,316 Cr = 37% of AUM (DA Rs 15,295 Cr + co-lending Rs 9,225 Cr). Consol off-book Rs 40,531 Cr = 35% of AUM. Gold co-lending re-established under RBI CLM-1 + CAM in Q1FY27 (5 partners, Rs 4,000 Cr fresh lines).

### 5c. Gold-loan operating metrics [Databook 'Biz update']
Branches: FY23 2,653 / FY24 2,752 / FY25 2,833 / FY26 2,887 / Q1FY27 3,000-3,049. Gold tonnage (MT): FY23 59.2 / FY24 59.56 / FY25 41.33 / FY26 61.68 / Q1FY27 64.31. Gold portfolio yield: FY23 18% / FY24 19% / FY25 18% / FY26 18% / Q1FY27 18.57-19%. Gold ATS: ~Rs 0.86-1.17 lakh. LTV ~70%.

### 5d. Standalone yield / cost / spread [Q1FY27 PPT p.30; Databook 'Biz update (Entity-wise)']
Portfolio yield %: FY22 16.4 / FY23 17.8 / FY24 19.3 / FY25 18.1 / FY26 18.1 / Q1FY27 18.5. Cost of borrowing %: FY22 8.7 / FY23 10.1 / FY24 8.2 / FY25 8.8 / FY26 ~9.3 / Q1FY27 ~9.4 (consol CoB Q1FY27 9.05%, −33 bp YoY per call). Spread %: FY26 ~9 / Q1FY27 9.1. Standalone borrowings (Rs Cr, incl. int. accrued, ex-IndAS): FY22 16,317 / FY23 16,719 / FY24 19,609 / FY25 24,349 / FY26 37,894 / Q1FY27 42,460. Borrowing mix Q1FY27 ≈ Debentures 40% / Term Loan 29% / Securitisation & others 31% / Refinance <1%.

### 5e. Standalone disbursements (gold, Rs Cr) [Databook 'Biz update']
FY-level gold disbursements not cleanly annualised in the databook; quarterly gold disbursements Q1FY26 14,074 / Q2FY26 18,088 / Q3FY26 24,519 / Q4FY26 25,484 / Q1FY27 19,082. (Embargo quarters Q4FY24 8,264 → Q1FY25 0 → Q2FY25 1,299.)

---

## 6. SUBSIDIARY / CONSOLIDATED MEMO

### 6a. IIFL Home Finance Ltd (IIFL HFC, ~98.7% owned) [Databook 'PnL-Home Finance'; Q1FY27 PPT p.28-38]
| Rs Cr | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|---:|
| AUM | 23,617 | 28,512 | 35,499 | 39,732 | 40,075 | 41,540 |
| Loan book (BS) | 15,669 | 18,055 | 23,282 | 25,214 | 25,503 | 27,191 |
| PAT | 593.44 | 768.12 | 1,016.55 | 976.50 | 763.39 | 185.51 |
| PBT (pre-exceptional) | 762.40 | 1,004.29 | 1,314.35 | 1,255.01 | 997.14 | 239.06 |
| GNPA % | ~3.1 | ~2.1 | ~1.5 | ~1.5 | 1.2 (→1.46 Q1FY27) | 1.46 |
| CRAR % | 30.5 | 47.3 | 42.8 (43 per Databook) | 47.2 | 41.7 | 41.7 |
| ROE % | 14.0 | 17.6 | 16.9 | 9.1 (FY25 hit) | 9.8/… | — |
Product mix: Home Loan ~79-80% (yield 10.50%), MSME-Secured/LAP ~19% (yield 15.76%), Affordable Project/Construction Finance ~2% (yield 15.07%). Home-loan ATS Rs 16.6-17.3 lakh. Prime home lending cut entirely FY26 (no margin); micro-LAP running off. **FY27 guidance: 17-18% AUM growth, >30% disbursement growth.** Databook 'Capital Position' HFC: Tier I NOF FY26 7,115.01, Tier II 377.92, Total 7,492.93, RWA 17,781.41.

### 6b. IIFL Samasta Finance Ltd (microfinance, ~99% owned) [Databook 'PnL-Samasta'; Q1FY27 PPT p.40]
| Rs Cr | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|---:|
| AUM | 6,484 | 10,552 | 14,211 | 11,101 | 10,501 | 10,813 |
| Loan book (BS) | 5,773 | 7,999 | 9,709 | 7,186 | 7,469 | 7,947 |
| PAT (pre-NCI) | 50.60 | 128.18 | 503.05 | 20.39 | 21.30 | 61.21 |
| Total Income | 624.83 | 1,166.53 | 1,887.61 | 1,690.78 | 1,343.96 | 403.49 |
| Loan losses & provision | (237.30) | (455.28) | (415.94) | (767.17) | (565.68) | (60.91) |
| GNPA % | ~3 | ~2 | ~2 | ~5 | ~4 | 3.3 |
| CRAR % | 18 | 17 | 24 | 32 | 27 (24.9 Q1FY27) | 24.9 |
MFI-sector stress crushed FY25 (PAT collapsed 503→20) and FY26. MFI ~80% of Samasta book; MSME-Secured ~13%. Yield ~24-25%. Databook 'Capital Position' Samasta: Tier I NOF FY26 1,378.90, Tier II 381.57, Total 1,760.47, RWA 6,633.20. **Management open to a partial stake sale / strategic divestment of microfinance to release parent capital** (Q1FY27 call).

### 6c. CONSOLIDATED (memo) [AR26 consol P&L p.373 / BS p.372; Databook 'PnL-Consol', 'Balance Sheet'; Q1FY27 PPT p.9-14]
| Rs Cr | FY23A | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|
| Consol AUM | 64,637.64 | 78,959.88 | 78,341.24 | 108,180.32 | 115,523.46 |
| Consol on-book loan book | 40,101.87 | 50,833.49 | 54,945.90 | 70,091.84 | 74,992.13 |
| Interest income | 7,365.95 | 9,838.63 | 9,504.29 | 11,753.72 | 3,723.37 (qtr) |
| Total Income (statutory) | — | — | 10,237.07 | 13,373.83 | — |
| PBT (after exceptional) | 2,112.51 | 2,571.91 | 707.01 | 2,408.58 | 928.63 (qtr) |
| PAT pre-NCI | 1,607.54 | 1,974.22 | 578.16 | 1,816.70 | 713.12 (qtr) |
| PAT post-NCI (owners) | 1,500.29 | 1,763.54 | 378.77 | 1,660.80 | 675.07 (qtr) |
| Basic EPS (Rs) | 39.49 | 46.29 | 9.07 | 39.07 | 15.87 (qtr) |
| Net worth (owners) | 8,992.06 | 10,636.99 | 12,412.19 | 13,919.96 | 14,623.19 |
| NCI | 1,210.08 | 1,419.45 | 1,542.78 | 1,699.13 | 1,744.59 |
| Total assets | 53,002.79 | 62,421.16 | 67,644.17 | 89,059.04 | 92,853.07 |
| Consol GNPA % | ~2.2 | ~2.3 | ~2.3/1.8 | 1.5 | 1.6 |
| Consol NNPA % | ~1.1 | ~1.1 | ~1.1 | 0.7 | 0.8 |
| Consol PCR % (incl. all stages) | — | — | — | ~93 | 94 |
| Consol CRAR % (computed) | — | — | — | ~25.3 | 24.3 |
| Consol ROA % | ~3.3 | ~3.4 | ~0.9 | ~3.7 | 3.1 |
| Consol ROE % | ~20.6 | ~19.9 | ~3.4 | ~18.4 | 19.5 |
Consol FY25 exceptional Rs (586.50) Cr (same SR provision). Consol debt FY26: 20,747.97 + 43,098.95 + 5,328.96 = 69,175.88.

---

## 7. MANAGEMENT COMMENTARY & GUIDANCE (Q1FY27 earnings call, 22-Jul-2026) [Call Summary; Q1FY27 PPT p.4, p.25]

- **Consolidated FY27 targets:** ~25% AUM growth; credit cost 1.5-1.7%; ROA 3.1-3.3%; ROE 16-20%; off-book mix 35-40%. *"Equity raise amount will have impact."*
- **3-year plan (FY28-FY29):** ~20% AUM CAGR; credit cost 1.0-1.2%; ROA 3.6-3.8%; ROE 18-20%; off-book ~40%. Sharp credit-cost decline expected as the **micro-LAP portfolio** (the problem book, in HFC) is worked down.
- **ROA bridge:** +50-60 bp post-tax expected — 40-50 bp from credit costs, 20-30 bp from opex + NIM. Margins broadly **stable**.
- **Gold loans:** margins stable despite new large-NBFC entrants (aggressive on yield/LTV); focus on small-ticket where rates are fair. **Gold yields +40-50 bp in the quarter** (new originations at higher rates; 6-24 month book). New RBI gold framework fully implemented; income-generating gold-loan product launched (Udyam-based).
- **Cost of borrowing** 9.13% (−3 bp QoQ, −33 bp YoY); $500 mn dollar-bond issuance slightly raised fully-hedged cost; FCNR liquidity expected to ease rates. Enhanced liquidity buffer carried (drag on loan income).
- **Opex/AUM** 3.3-3.4% (consol); **500 new branches** planned this year (partially offsets AI operating leverage). AI ("Project PACE"): 15-25% people productivity, 8-20% opex reduction, 10-40% loss prevention over 2-3 yrs (wide ranges, "black box"). Fixed costs grew only ~2% QoQ.
- **Capital:** parent CRAR **"at the edge"** — Board enabling resolution for fresh equity. Options: QIP; secondary sale / strategic divestment of microfinance (Samasta has recovered — "suitable time"); co-lending capital relief; perpetual debt (Tier-I up to 50% of equity). Prefers to raise equity at reasonable valuations; "not desperate."
- **HFC:** 17-18% AUM growth, >30% disbursement growth FY27; onboarding NIM +68-70 bp over two quarters; portfolio yield falling as micro-LAP runs off; prime lending stopped.
- **Standalone product policy:** unsecured lending (unsecured BL + personal loans) **discontinued**; no new products in the standalone entity besides secured MSME LAP.
- **Other:** outstanding income-tax demand Rs 475 Cr (appeal filed with CIT); RBI held repo at 5.25% (Jun, neutral), FY27 growth outlook 6.6%, inflation 5.1%.

---

## 8. FORECAST DRIVER SUMMARY (FY27E-FY30E) — standalone, all MODELLED, calibrated to FY23A-26A history + §7 guidance

| Driver | FY27E | FY28E | FY29E | FY30E | Rationale |
|---|---:|---:|---:|---:|---|
| Net Advances growth (%) | 22% | 18% | 16% | 15% | Gold-led; standalone AUM +10% QoQ Q1FY27; consol guide ~25% FY27 then ~20% CAGR; standalone book still normalising post-embargo, tapering as base grows and capital binds |
| Blended yield on avg advances (%) | 18.3 | 18.1 | 17.9 | 17.7 | FY26A ~18.0-18.3; gold yields +40-50 bp on new RBI framework offset by competition; gentle compression |
| Blended cost of funds (%) | 9.2 | 9.0 | 8.9 | 8.8 | FY26A ~9.2-9.4; −33 bp YoY trend, FCNR liquidity easing, partly offset by $ bond; broadly flat-to-lower |
| Fee & other income growth (%) | 12 | 12 | 11 | 10 | Assignment interest-strip income is lumpy (FY26 Rs 735 Cr spike as gold assignment resumed); normalised growth off a high base; dividend income held at FY26 Rs ~122 Cr flat |
| Credit cost (% of avg gross advances) | 1.6 | 1.4 | 1.3 | 1.2 | FY26A ~1.9% of on-book EAD; consol guide 1.5-1.7% FY27 → 1.0-1.2% FY28-29; gold collateralised so structurally low; standalone digital/PL book run-off removes the tail |
| Cost-to-income envelope (opex % of avg assets) | ~4.4 | ~4.2 | ~4.0 | ~3.9 | Standalone opex/avg-AUM ~5% (FY26) easing toward ~3.9% on AI operating leverage + gold scale (500 branches a partial offset) |
| Effective tax rate (%) | 25.0 | 25.0 | 25.0 | 25.0 | ~ statutory 25.17%; FY26A 23.41% (dividend/80JJAA shields) |
| Dividend per share (Rs) | 4.00 | 4.50 | 5.00 | 5.50 | FY23A/FY24A/FY26A all Rs 4.00; FY25A nil (loss); modest step-up as PAT recovers (~15-18% payout) |
| Tier I flow-through (% of PAT−div) | 88 | 88 | 88 | 88 | Intangibles + >10%-of-owned-fund subsidiary investment deducted from Tier I; **no equity raise modelled** |
| RWA / Total Assets (x) | 0.86 | 0.86 | 0.86 | 0.86 | FY26A RWA 39,911 / assets 49,634 = 80.4%; on gross-up of off-book & re-leverage → ~0.86; gold is 100% RW |

**Model output (verified with the `formulas` engine):** FY27E Net Advances Rs 46,526 Cr / PAT Rs 1,538 Cr / EPS Rs 36.16 / ROAA 2.81% / ROAE 18.7% / CRAR 16.75%. FY30E Net Advances Rs 73,237 Cr / PAT Rs 2,384 Cr / EPS Rs 56.05 / ROAA 2.65% / ROAE 17.5% / CRAR 17.05%. Standalone AUM Rs 72,696 Cr (FY27E) → Rs 109,309 Cr (FY30E). At the modelled ~15-22% growth pace, ~88% earnings retention roughly HOLDS CRAR ~16.7-17.1% but Tier I stays thin (~12-13.5%); **a standalone equity raise (proposed, not modelled) is the key upside/assumption risk — it would fund the faster (25%+) growth management targets.**

**Verification (build_iifl_model.py + `formulas` ExcelModel):** BS CHECK = 0.00 all 8 years; 0 Excel error cells; PL PAT / PBT / Total Income tie exactly to the audited FY23A-FY26A filings; reported basic EPS ties (21.22 / 15.36 / (9.80) / 27.14 vs filed 21.20 / 15.35 / (9.80) / 27.14); CRAR and Tier I tie exactly (20.38 / 18.85 / 18.48 / 17.84 % ; 12.85 / 12.56 / 13.78 / 12.24 %); Segment-Profile yield build ties model=audited 100.0% FY24A-FY26A and the cost-of-funds build ties to within ~0.1%; Asset-Quality bottom-up Total ECL (484.4 / 576.3 / 439.7 / 429.3) ties the audited allowance (484.25 / 576.35 / 439.60 / 429.39) within ~0.1%.

---

## 9. KEY JUDGEMENT FLAGS (for the Executive Summary tab)
1. **Standalone-only basis** understates the franchise: consol AUM (Rs 1.08 lakh Cr) is ~2x standalone; IIFL Home Finance (Rs 40,075 Cr AUM, ~Rs 763 Cr PAT FY26) and IIFL Samasta (Rs 10,501 Cr AUM) are memo-only here. Segment Profile §7 carries the full 3-entity build.
2. **RBI gold embargo (Mar-Sep 2024)** makes FY24A-FY25A a broken series — FY25A is a reported loss. Growth rates off FY25A/FY26A are optically huge (FY26A AUM +109%). Forecast normalises to ~15-22%.
3. **FY25A Rs 586.50 Cr exceptional** (SR 100% provision) is non-recurring — excluded from the forecast.
4. **Assignment interest-strip income** (P&L "net gain on derecognition", Rs 735 Cr FY26A vs Rs −379 Cr FY25A) is highly volatile and embargo-sensitive — modelled as a normalised growth line, a key swing factor.
5. **Capital is the binding constraint.** Standalone CRAR 17.84% (Tier I 12.24%) FY26A, "at the edge" per management, Rs 600 Cr PDI already used. Base case models **no raise** → CRAR drifts to ~16% by FY30E. A QIP / Samasta stake sale would reset this.
6. **Dividend income from subsidiaries** (Rs 121.98 Cr FY26A, in standalone P&L) — lumpy upstreaming; held flat in the forecast.
7. Consolidated is memo-only (Ratios, Segment Profile §7, Exec Summary).
