# PNB Housing Finance Ltd (PNBHF) — Financial Data Extract

Source PDFs (all local, `D:\AI Work\NBFCs\PNB Housing Finance Ltd\`):
- Annual Reports FY22 / FY23 / FY24 / FY25 / FY26 (`Annual Reports\PNB Housing Finance Ltd AR 20XX.pdf`) — standalone Ind-AS audited financial statements + Directors' Report + MD&A
- Quarterly Results Q1FY26, Q2FY26, Q3FY26, Q4FY26, Q1FY27 (`Quaterly Result\...pdf`) — SEBI board-outcome filings with standalone + consolidated interim results, Reg. 52(4) ratio disclosures, and (Q1FY27) a Security Cover Annexure I with a full standalone asset/liability breakup
- `Quarterly PPT\` folder is EMPTY — no investor-presentation deck available for PNBHF (unlike the Cholamandalam/Bajaj/Sundaram models), so quarterly AUM/segment colour is sourced from the Annual Report MD&A + the two Earnings Call PDFs in the parent folder instead
- `PNB Housing Finance Ltd Earnings Call 2026805....pdf` and `...Earnings Call Summary.pdf` — Q1FY27 (Jun-26 quarter) call, management commentary
- `PNB Housing Finance- Model.xlsm` in the parent folder is a **pre-existing third-party/broker model** (tabs: Ratios, PL, BS, Asset Quality, Yield-Cost, quarterly, Loan Book, Operational, Quarterly Charts, Capital Adequacy, CRISIL 1 Yr Transition Matrix, Reliance Valuation Sheet) — NOT built by this workflow and NOT used as a data source; kept untouched. This build creates an independent model in `Financial Model\` following the house 9-tab format.

Standalone is the modelling basis (PNBHF's own subsidiary, PHFL Home Loans and Services Ltd, is a small captive DSA and Pehel Foundation is a non-profit CSR arm — consolidated is a memo only, PAT differs from standalone by only ~1-2%). Rs Crore on every tab except Ratios (Rs Million = Cr × 10). Company reports natively in Rs Crore.

PNB Housing is an **NBFC-HFC** (Housing Finance Company), regulated by the RBI (post the Aug-2019 transfer of HFC regulation from NHB to RBI; RBI Housing Finance Companies Directions, 2025, and the Nov-2025 RBI omnibus directions now apply). It does NOT report Ind-AS 108 operating segments — every quarterly filing states "there are no separate reportable segments" (Note 2/3 in each result) — so, like Sundaram Finance, the Segment Profile tab is built on a single blended-yield + instrument-level cost-of-funds basis, with the Retail/Corporate and Prime/Emerging-Markets/Affordable book-mix carried as MD&A-disclosed memo detail rather than an Ind-AS 108 segment P&L.

**IMPORTANT company-specific gotcha — segment naming changed over time.** FY23/FY24 MD&A discusses only **Retail** (with **Prime** + **Roshni/Affordable** sub-verticals) vs **Corporate**. The Company carved a separate **Emerging Markets** vertical out of Prime starting Q4FY24 / FY25, so FY25A/FY26A MD&A uses a 3-way retail split (**Prime / Emerging Markets / Affordable**) that has no FY23A/FY24A equivalent — do not treat the FY25A-26A 3-way AUM split as comparable to FY23A-24A Prime-vs-Roshni figures.

**Leadership**: Girish Kousgi was MD & CEO through the FY22-FY26 turnaround (2023 rights issue, corporate-book run-down, retail pivot, rating upgrades to AA+). The Q1FY27 board-outcome filing (04-Aug-2026) is signed by **Ajai Kumar Shukla, Managing Director & CEO (DIN 11358498)** — a leadership change occurred between the AR26 publication and the Q1FY27 result; not otherwise explained in the source PDFs.

**Two different "coverage" metrics — do not conflate.** (1) The Reg. 52(4) "**Provision Coverage Ratio**" disclosed every quarter (35-39% range) is the true PCR = Stage-3 ECL / Gross Stage-3 (GNPA). (2) The AR2023/AR2024 Directors' Report "**overall ECL provision coverage**" (2.42% FY23, discussed similarly for FY24) is a DIFFERENT ratio = Total ECL provision / Total loan book (i.e. Total-Provision/Total-Asset in the Key-Financial-Ratios table) — do not read the low single-digit "ECL provision coverage" as PCR. Same gotcha family as the Bajaj Finance model.

**RBI/NHB divergence disclosure**: AR2026 Note 36.39 (consolidated notes) discloses an RBI/NHB assessment of FY23 GNPA at Rs 3,211.53 Cr vs Rs 2,271.36 Cr reported by the Company (divergence Rs 940.17 Cr; adjusted PAT Rs 1,012.60 Cr vs reported Rs 1,056.27 Cr) [AR26 p448]. Not incorporated into the model (a disclosure item, not a restatement), flagged for reference.

---

## 1. Standalone Balance Sheet (Rs Cr)

FY26A and FY25A are the Company's own primary Balance Sheet (Q4FY26 result, "Standalone Statement of Assets and Liabilities", audited) [Q4FY26 Result p13-14]. FY24A and FY23A are from AR2024 Note 45 "Maturity analysis of assets and liabilities" (Notes to Standalone Financial Statements) [AR2024 p286-287], whose "Total" column for each line item is the audited Balance Sheet figure (cross-checked: Total Assets ties to the Note-45 Total(c) row to the rupee, and the FY24A Note-45 Total Assets less the off-balance-sheet loan-commitment memo item of Rs 621.95 Cr reconciles exactly to the Note 36.38 Ind-AS gross-less-ECL of Rs 64,826.71 Cr, i.e. Rs 64,826.71 − 621.95 = Rs 64,204.76 Cr = BS Loans).

| Rs Cr | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Cash & cash equivalents | 3,667.41 | 2,141.77 | 2,097.35 | 2,482.92 |
| Bank balance other than above | 25.16 | 356.86 | 1,367.99 | 756.07 |
| Derivative financial instruments | 660.04 | 135.01 | — | 270.41 |
| Trade + other receivables | 0.01 | 52.15 | 50.26 | 47.27 |
| Loans (net of ECL) | 57,908.53 | 64,204.76 | 74,767.57 | 86,557.96 |
| Investments | 3,188.02 | 4,345.26 | 3,380.76 | 2,776.92 |
| Other financial assets | 754.64 | 569.80 | 346.53 | 288.65 |
| **Total financial assets** | **66,203.81** | **71,805.61** | **82,010.46** | **93,180.20** |
| Current tax assets (net) | 251.57 | 163.36 | 1.29 | — |
| Deferred tax assets (net) | 145.55 | 127.49 | 170.76 | 23.01 |
| Investment property | 0.52 | 0.51 | 0.51 | 0.51 |
| PPE | 66.05 | 66.47 | 81.79 | 83.36 |
| Right-of-use assets | 65.53 | 123.09 | 132.59 | 157.38 |
| Capital work-in-progress | 0.08 | 5.43 | 4.67 | 1.38 |
| Intangible assets under development | 3.08 | 9.82 | 11.47 | 4.62 |
| Other intangible assets | 13.75 | 16.37 | 23.96 | 32.07 |
| Other non-financial assets | 55.02 | 53.06 | 59.03 | 50.93 |
| **Total non-financial assets** | **601.15** | **565.60** | **486.07** | **353.26** |
| **TOTAL ASSETS** | **66,804.96** | **72,371.21** | **82,496.53** | **93,533.46** |
| Trade payables | 44.47 | 47.44 | 24.63 | 14.49 |
| Debt securities | 3,994.09 | 7,851.93 | 8,573.45 | 9,270.38 |
| Borrowings other than debt securities | 31,174.70 | 28,666.95 | 35,555.02 | 43,543.17 |
| Deposits | 17,213.96 | 17,758.17 | 17,641.55 | 18,055.39 |
| Subordinated liabilities | 1,238.35 | 739.49 | 539.59 | 329.66 |
| Other financial liabilities | 1,943.98 | 2,163.29 | 3,030.83 | 2,885.01 |
| **Total financial liabilities** | **55,609.55** | **57,227.27** | **65,415.19** | **74,102.24** |
| Current tax liabilities | — | — | — | 10.43 |
| Provisions | 17.39 | 19.78 | 20.58 | 31.85 |
| Other non-financial liabilities | 225.45 | 191.79 | 227.06 | 163.14 |
| **Total non-financial liabilities** | **242.84** | **211.57** | **247.64** | **205.42** |
| **TOTAL LIABILITIES** | **55,852.39** | **57,438.84** | **65,662.83** | **74,307.66** |
| Equity share capital | 168.86* | 259.54* | 259.93 | 260.55 |
| Other equity | 10,783.71* | 14,672.83* | 16,573.77 | 18,965.25 |
| **NET WORTH (equity)** | **10,952.57** | **14,932.37** | **16,833.70** | **19,225.80** |

\* FY23A/FY24A equity share capital derived from disclosed share count (16,88,61,868 sh and 25,95,43,696 sh respectively, both FV Rs 10) [AR2023 Rights Issue disclosure, AR2024 p65]; Other Equity is the balancing residual (Net Worth − Equity Share Capital) since the primary BS equity split wasn't separately extracted for these two years — Net Worth itself ties exactly to the audited Note 45 total.

**Regulatory vs accounting Net Worth**: the Key-Financial-Ratios "Net worth" used for CRAR/leverage purposes is a *regulatory* net worth (deducts DTA/certain intangibles) and runs slightly below the accounting BS equity above — FY24A regulatory Rs 14,794 Cr vs accounting Rs 14,932.37 Cr (~1% gap); FY25A regulatory Rs 16,863.13 Cr vs accounting Rs 16,833.70 Cr (these two are close/consistent); FY26A regulatory Rs 19,219.13 Cr vs accounting Rs 19,225.80 Cr. The model's BS tab carries the accounting figure; the Ratios/Capital Adequacy tabs use the regulatory figure where the source explicitly quotes CRAR/leverage off it.

---

## 2. Standalone Profit & Loss (Rs Cr)

FY26A/FY25A: AR2026 MD&A "Financial performance" table [AR26 p67] for the NII/Fee-income/Opex/Impairment grouping, cross-checked against the Q4FY26 result's own standalone P&L line items for Interest Income and Finance Costs [Q4FY26 Result p9] (small ~Rs 10-15 Cr regrouping differences between the two exist and are noted). FY24A/FY23A: AR2024 MD&A "Financial performance" + "Key financial ratios" tables [AR2024 p66], which restate FY23A EPS for the FY24 rights issue (Rs 53.21 vs the AR2023-original Rs 62.01 pre-adjustment).

| Rs Cr | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest Income | n/a (own-year not isolated; AR24 comparative NII used) | n/a | 7,241.23 | 8,028.57 |
| Finance Costs | n/a | n/a | 4,552.55 | 5,001.53 |
| Net Interest Income (NII) | 2,345.55 | 2,516.07 | 2,749.63 | 3,109.77 |
| Fee & Commission Income (net) | 271.74 | 260.55 | 350.50 | 383.24 |
| Other Income | 2.33 | 7.01 | 26.30 | 0.52 |
| Gross Income | 2,619.62 | 2,783.63 | 3,140.23 | 3,504.79 |
| Operating Expenditure | 519.78 | 658.61 | 798.88 | 909.08 |
| Impairment on assets held for sale | 47.65 | — | — | — |
| Operating Profit (PPOP) | 2,052.19 | 2,125.02 | 2,327.53 | 2,584.45 |
| Impairment of Fin. Instruments & Write-offs | 691.28 | 171.12 | (158.24) | (386.15) |
| Profit Before Tax | 1,360.91 | 1,953.90 | 2,485.77 | 2,970.60 |
| Profit After Tax | 1,046.00 | 1,508.01 | 1,936.14 | 2,291.24 |
| Other Comprehensive Income | 77.06 | (16.25) | (69.66) | 146.51 |
| Total Comprehensive Income | 1,123.06 | 1,491.76 | 1,866.48 | 2,437.75 |
| Basic EPS (Rs) | 53.21* | 58.37 | 74.52 | 88.01 |

\* FY23A EPS as restated in the AR2024 comparative (post rights-issue share count); AR2023's own contemporaneous disclosure was Rs 62.01 (pre-restatement).

**Interest Income / Finance Costs for FY23A/FY24A** (needed as the model's own P&L line items, not just the NII net) are backed out from the Q4FY26 filing's own standalone P&L for FY25A/FY26A only; FY23A/FY24A Interest Income and Finance Costs are modelled as NII + a Finance-Cost estimate calibrated from the Key-Financial-Ratios "Average Cost of Borrowing" × average borrowings (see Segment Profile tab methodology) rather than taken from an isolated disclosed line — flagged as a build convention in the workbook note (mirrors how the reference models handle years where the exact gross P&L line isn't separately isolated in the extracted source set).

### Key financial ratios (company-disclosed)

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Average Yield | 10.28% | 10.35% | 10.05% | 9.77% |
| Average Cost of Borrowing | 7.47% | 8.01% | 7.86% | 7.57% |
| Spread | 2.81% | 2.34% | 2.19% | 2.20% |
| NIM | 3.73% | 3.74% | 3.70% | 3.68% |
| Gross Margin | 4.06% | — | 4.11% | 4.04% |
| Cost-to-Income | 19.13%** | 22.83% | 24.58% | 24.80% |
| Return on Asset | 1.61% | 2.20% | 2.55% | 2.66% |
| Return on Equity | 9.98% | 10.90% | 12.19% | 12.73% |
| Total Provision/Total Asset | 2.42% | 1.91% | 1.48% | 1.05% |
| Gearing (x) | 4.87 | 3.68 | 3.70 | 3.70 |
| Book Value Per Share (Rs) | 652.26 | 577* | 649 | 738 |
| CRAR | 24.43% | 29.26% | 29.38% | 27.26% |
| Tier I | 22.40% | 27.90% | 28.39% | 26.89% |
| Tier II | 2.03% | 1.36% | 0.99% | 0.37% |
| Risk-Weighted Assets (Rs Cr) | 42,289 | 48,508 | ~59,398 (derived) | ~71,478 (derived) |
| Net Worth (Rs Cr, regulatory) | 11,014 | 14,794* | 16,863.13 | 19,219.13 |

\* post Rights Issue. \** AR2023's own contemporaneous FY23 figure was 18.67% (consolidated table) vs the AR2024 restated comparative of 19.13% (standalone table) — model uses the AR2024 comparative for FY23A/FY24A consistency.

Sources: AR2023 p60-61 (FY23A vs FY22A) [AR2023]; AR2024 p66 (FY24A vs FY23A) [AR2024]; AR2026 p67 (FY26A vs FY25A) [AR2026].

---

## 3. AUM, Loan Book, Disbursements & Segment Mix (Rs Cr)

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Assets Under Management (AUM) | 66,617 | 71,243 | 80,397 | 90,921 |
| Total Loan Assets | 59,273 | 65,358 | 75,765 (derived) | 87,347 |
| Retail Loan Assets | 55,471 | ~63,306 (derived, =Loan Assets − Corporate) | 74,802 | 86,946 |
| Corporate Loan Book | 3,802 | 2,052 | 963 | 401 |
| Retail % of Loan Assets | 94% | 97% | 98.7% (derived) | 99.54% |
| Disbursements | 14,965 | 17,583 | 21,972 | 26,548 |
| Retail Disbursements | ~14,815 (99% of total) | ~17,407 (99%) | n/a | 26,213 |
| Retail Disbursement % of Total | 99% | 99% | — | 98.74% |
| Sanctions (Rs Cr / no. of loans) | 23,564 / 71,839 | n/a | n/a | n/a (1,27,055 loans sanctioned FY26) |
| Branches | 189 | 300 | 355 | 392 |

FY26A retail sub-segment loan assets (the NEW 3-way Prime / Emerging Markets / Affordable split, not comparable to FY23A-24A Prime-vs-Roshni): Prime Rs 51,953 Cr (+9% YoY), Emerging Markets Rs 26,820 Cr (+21% YoY), Affordable (Roshni) Rs 8,153 Cr (+61% YoY) [AR26 p68]. Individual housing loans = 68% of the retail portfolio; salaried customers = 59% of retail. Emerging Markets + Affordable together = 48% of retail disbursements, 40% of retail loan assets.

FY24A affordable-vertical detail: Roshni (launched Q4FY23) reached a loan book of Rs 1,790 Cr within 15 months, ~160 dedicated branches [AR2024 p33].

Sources: AR2023 Directors' Report p67-68; AR2024 Directors' Report + p33 CEO letter; AR2026 Directors' Report p84-85 + MD&A p68 [AR2023, AR2024, AR2026].

---

## 4. Asset Quality

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Gross NPA (GNPA) % | 3.83% | 1.50% | 1.08% | 0.93% |
| Net NPA (NNPA) % | 2.76% | 0.95% | 0.69% | 0.57% |
| Retail GNPA % | 2.57% | n/a | n/a | n/a |
| Corporate GNPA % | 22.25% | n/a | Nil | Nil |
| Retail NNPA % | 1.74% | n/a | n/a | n/a |
| Corporate NNPA % | 18.24% | n/a | Nil | Nil |
| "ECL provision coverage" (= Total ECL/Total Loans, NOT PCR) | 2.42% (retail 1.74%, corp 12.28%) | n/a | n/a | 1.05% (retail 1.04%, corp 1.60%) |
| **Provision Coverage Ratio (true PCR = Stage-3 ECL/GNPA)** | ~27.9% (derived from GNPA-NNPA gap) | 37.35% (Note 36.38) | ~35-36% (derived) | 38.28% (Reg. 52(4), Mar-26) |
| Credit Cost (bps, incl. write-offs net of recovery) | 107 bps | 25 bps | (21) bps | (45) bps |
| Peak GNPA (FY22A, for reference) | 8.13% | — | — | — |

**FY24A Ind-AS Stage 1/2/3 detail** (Note 36.38, IRACP-vs-Ind-AS-109 comparison table) [AR2024 p279], Rs Cr:

| | Gross Carrying | ECL Provision | Net Carrying |
|---|---:|---:|---:|
| Stage 1 (Standard) | 62,523.09 | 564.70 | 61,958.39 |
| Stage 2 (Standard, SMA) | 1,946.56 | 317.07 | 1,629.49 |
| Subtotal performing | 64,469.65 | 881.77 | 63,587.88 |
| Stage 3 core NPA (Substandard + Doubtful) | 984.68 | 367.80 | 616.88 |
| Other items (loan commitments etc., off-BS) | 624.94 | 2.99 | 621.95 |
| **Total** | **66,079.27** | **1,252.56** | **64,826.71** |

PCR (FY24A) = 367.80 / 984.68 = **37.35%**. GNPA% = 984.68 / (66,079.27 − 624.94) = 1.50% (ties to MD&A). NNPA% = 616.88 / (65,454.33 − 367.80) = 0.95% (ties to MD&A).

Recoveries from the written-off pool: Rs 100 Cr (FY24A, referenced), Rs 336 Cr (FY25A), Rs 332 Cr (FY26A). SARFAESI auctions: 98 properties (FY23A), 282 (FY24A), 4,845 auctioned / 670 sold (FY26A, Rs 236.31 Cr outstanding / Rs 217.1 Cr sale value).

Sources: AR2023 p68 [AR2023]; AR2024 p279, p65-66 [AR2024]; Q4FY26 Result p14-15 (Reg. 52(4)) [Q4FY26 Result]; AR2026 p68, p85 [AR2026].

---

## 5. Capital Adequacy

| Rs Cr | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Tier I Capital (absolute) | 9,472.7* | 13,533.7* | ~16,863 (derived ≈ regulatory Net Worth) | ~19,219 (derived ≈ regulatory Net Worth) |
| Tier II Capital (absolute) | 858.5* | 659.7* | ~592 (derived) | ~265 (derived) |
| Total Capital | 10,331.2* | 14,193.4* | ~17,455 (derived) | ~19,484 (derived) |
| Risk-Weighted Assets (RWA) | 42,289 (audited) | 48,508 (audited) | ~59,398 (derived) | ~71,478 (derived) |
| CRAR | 24.43% | 29.26% | 29.38% | 27.26% |
| Tier I % | 22.40% | 27.90% | 28.39% | 26.89% |
| Tier II % | 2.03% | 1.36% | 0.99% | 0.37% |

\* FY23A/FY24A Tier I/Tier II absolute values back-solved from the audited RWA (Rs 42,289 Cr / Rs 48,508 Cr) [AR2023 p61, AR2024 p66] × the disclosed Tier I%/Tier II%; cross-checks to CRAR exactly. FY25A/FY26A: no explicit RWA Rs Cr figure was located in the extracted MD&A pages (only percentages disclosed), so RWA is derived by treating Tier I Capital ≈ regulatory Net Worth (a reasonable approximation for PNBHF, which carries no disclosed AT1/perpetual instruments) and solving RWA = Tier I (abs) / Tier I%; the resulting Tier II% and CRAR% both reproduce the disclosed percentages to within rounding, supporting the approximation. Flagged as DERIVED, not audited, for FY25A-26A.

RBI minimum CRAR for HFCs: 15% of total risk-weighted assets [AR2026 p85].

Q1FY27A reference (quarter-end, standalone, Reg. 52(4)): CRAR 28.26%, LCR 146.17%, Net Worth Rs 19,797.69 Cr, Debt-Equity 3.72x [Q1FY27 Result p15].

---

## 6. Borrowings & Funding Mix

| Rs Cr / % | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Total Outstanding Borrowings | 53,651 | 55,057 | 62,310 | 71,199 |
| Deposits (incl. accrued interest) | 17,247.90 | 17,758.17 (BS) | 17,641.97 | 18,055.44 |
| Loan from Banks % | 42.2% | 40.2% | n/a (see below) | n/a |
| NHB Refinance % | 5.7% | 9.2% | 13.56% | 14.36% |
| Term Loans % | (incl. in Banks, above) | (incl. in Banks) | 37.69% | 39.20% |
| NCDs % | 9.8% | 9.6% | 9.49% | 10.58% |
| ECBs % | 10.2% | 2.6% | 5.81% | 7.60% |
| CPs % | 0% (nil) | 6.0% | 5.14% | 2.90% |
| Deposits % | 32.1% | 32.3% | 28.31% | 25.36% |

Note the FY23A/FY24A mix uses a "Loan from Banks" bucket (bank term loans) while FY25A/FY26A splits this into "Term Loans" as its own line — a presentation change, not a real mix shift; both are bank-sourced term borrowing. Gearing 4.87x (FY23A) → 3.68x (FY24A, rights issue) → 3.70x (FY25A/26A, steady).

Fresh resources raised: Rs 24,451 Cr (FY23A), Rs 55,430 Cr excl. deposits (FY26A). NCDs raised in the year: Rs 2,230 Cr (FY25A), Rs 2,325 Cr (FY26A). SLR investments Rs 2,680.06 Cr book value (FY26A). Average daily LCR 179.48% (FY26A). Credit ratings: AA+ (Stable) from CRISIL/ICRA/CARE/India Ratings through FY26A (India Ratings upgraded during FY26); deposit rating upgraded to AAA (Stable) by CARE on 7-May-2026 (post FY26A year-end).

Sources: AR2023 p68 [AR2023]; AR2024 p34 chart [AR2024]; AR2026 p85-86 [AR2026].

---

## 7. Dividend

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Dividend per share (Rs, FV Rs 10) | Nil (capital conservation) | Nil (inferred; not located explicitly — recapitalisation phase post rights issue) | 5.00 | 8.00 |

Source: AR2023 p64 ("your directors have not recommended any dividend for the year") [AR2023]; AR2026 Directors' Report p85 (FY26 Rs 8/share; "previous year dividend declared was Rs 5/- per equity share") [AR2026].

---

## 8. Quarterly Trend — Standalone (Rs Cr, as company-disclosed)

| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|
| Interest Income | 1,968.26 | 2,007.97 | 2,009.98 | 2,042.36 | 2,127.54 |
| Total Revenue from Operations | 2,063.88 | 2,167.91 | 2,109.57 | 2,169.86 | 2,252.50 |
| Finance Cost | 1,234.69 | 1,267.34 | 1,253.13 | 1,246.37 | 1,339.03 |
| Total Expenses | 1,385.08 | 1,367.72 | 1,443.00 | 1,314.69 | 1,540.78 |
| Profit Before Tax | 685.53 | 803.80 | 668.75 | 845.72 | 714.59 |
| Profit After Tax | 531.73 | 626.49 | 520.96 | 648.70 | 554.50 |
| Net Worth (period-end) | 17,466.60 | 17,970.63 | 18,516.18 | 19,225.80 | 19,797.69 |
| GNPA % | 1.06% | 1.04% | 1.04% | 0.93% | 0.95% |
| NNPA % | 0.69% | 0.69% | 0.68% | 0.57% | 0.58% |
| Provision Coverage Ratio % | 35.30% | 34.17% | 34.72% | 38.28% | 39.38% |
| CRAR % | 29.68% | 29.80% | 29.46% | 27.26% | 28.26% |
| Debt-Equity Ratio (x) | 3.71 | 3.62 | 3.62 | 3.70 | 3.72 |
| Liquidity Coverage Ratio % | 229.14% | 195.02% | 193.93% | n/a (not disclosed standalone) | 146.17% |

All figures cross-validated: every quarter's prior-quarter comparative column in the NEXT quarter's filing matches the originally reported figure exactly (e.g. Q3FY26's Interest Income of 2,009.98 reappears identically as the "Q3FY26" comparator column in the Q4FY26 filing).

Q1FY27 balance-sheet detail (from the Security Cover Annexure I, standalone) [Q1FY27 Result p20]: Total Assets Rs 95,024.55 Cr; Gross Loans/Book Debts Rs 88,859.52 Cr; Cash & equivalents Rs 1,457.20 Cr; Investments Rs 3,196.03 Cr; Total Borrowings Rs 75,458.13 Cr split — Term loans (secured) Rs 43,224.84 Cr, Deposits (unsecured) Rs 17,642.70 Cr, NCDs (this-certificate + other) Rs 11,032.27 Cr, Term loans (unsecured) Rs 1,760.00 Cr, Subordinated debt Rs 39.67 Cr.

Sources: Q1FY26 through Q1FY27 Result PDFs, standalone P&L + Reg. 52(4) disclosure pages in each [Q1FY26 Result, Q2FY26 Result, Q3FY26 Result, Q4FY26 Result, Q1FY27 Result].

---

## 9. Reference / Corporate Data

- NSE: PNBHOUSING / BSE: 540173. CIN: L65922DL1988PLC033856.
- FV per share: Rs 10. Shares outstanding ~26.06 Cr (FY26A, post-ESOP allotments).
- Promoter: Punjab National Bank (PNB) — 28.15% post the FY24 (Apr-2023) rights issue [AR2023 p65]; PNB subscribed Rs 498.75 Cr of the Rs 2,493.76 Cr rights issue (9,06,81,828 shares at Rs 275/share, oversubscribed ~1.21x).
- CMP (reference, manual field): **Rs 1,176** (NSE, 04-Sep-2026; 52-week range Rs 729.6-1,211.5; market cap ~Rs 29,875 Cr) [WebSearch, Trendlyne/INDmoney, 04-Sep-2026 — not a filed source, refresh for a live quote].
- MD & CEO: Girish Kousgi (through the FY22-FY26 turnaround) → Ajai Kumar Shukla (as of the Q1FY27 Aug-2026 board outcome).

---

## Build conventions (mirrors the Cholamandalam / Bajaj / Sundaram reference models)

- FY23A-FY26A hardcoded audited standalone actuals; FY27E-FY30E every line individually driven.
- BS Cash & Bank is the FY27E-30E balancing plug; CHECK row must = 0.00.
- Segment Profile: single blended-yield build (Section 2) + 4-instrument cost-of-funds build — NHB Refinance / Term Loans+Banks / Deposits / Market Instruments (NCD+CP+ECB+Subordinated) — calibrated to reproduce audited Interest Income / Finance Costs.
- Asset Quality: Stage 1/2/3 build off BS Loans as the gross-advances proxy (same convention as the other models — BS Loans is net-of-ECL, so absolute Rs figures run ~1-2% below true Ind-AS gross carrying, but the GNPA/NNPA/PCR PERCENTAGES tie to the disclosed ratios).
- No dividend / bonus / stock-split events during FY23A-FY26A other than the FY24 rights issue (already reflected in the FY24A opening share count) and the FY25A/FY26A resumption of cash dividends.
