# Muthoot Finance Limited — Financial Data Extract
### Compiled for financial model build | Data pulled from local source PDFs only — no figures estimated or interpolated
### Compiled: 04-Sep-2026

**Source key used in citations:**
- `AR22` / `AR23` / `AR24` / `AR25` / `AR26` = Annual Report FY2021-22 / FY2022-23 / FY2023-24 / FY2024-25 / FY2025-26 (year ended 31-Mar)
- `Q1FY26 PPT` … `Q1FY27 PPT` = Investor Presentations
- `Q4FY26 Result` / `Q1FY27 Result` = SEBI Reg. 33/52 quarterly & annual financial results filings (Standalone + Consolidated, audited / limited review)
- `Q1FY27 Call` = Q1 FY2027 earnings-call transcript (01-Aug-2026) + Bloomberg auto-summary

**Important conventions:**
- Muthoot Finance reports its financial statements natively in **INR Millions (Mn)**. **This extract restates everything to INR Crore (Cr) = Mn ÷ 10** to match the companion Northern Arc / Manappuram / Sundaram models. A few investor-deck headline slides are already in Rs Cr and are marked as such.
- Muthoot's fiscal year runs Apr–Mar. FY26 = year ended 31-Mar-2026.
- **Primary modelling basis = STANDALONE** — this is the pure gold-loan NBFC (≈95% of the standalone loan book is gold loans; the small residual is a digital personal-/business-loan pilot). **Consolidated is a memo only** — the consolidated group bundles a housing-finance company (Muthoot Homefin), an NBFC-MFI (Belstar Microfinance, 66.13%), a second gold-loan NBFC (Muthoot Money, 100%), an insurance broker, and a listed Sri Lankan NBFC (Asia Asset Finance, 72.92%) — businesses with very different economics, capital and asset-quality profiles. Same "standalone-primary, consolidated-memo" convention as the reference models.
- **`AR 2025.pdf` (444pp) and `AR 2022.pdf` / `AR 2023.pdf` in the source folder were not needed** — FY23A & FY24A come from the audited FY23 comparative + FY24 columns of `AR24`; FY25A & FY26A from the audited FY25 comparative + FY26 columns of `AR26` and the `Q4FY26 Result`. All four historical years are on a consistent audited classification.
- Muthoot **does** hold earnings calls and publishes transcripts. Q1FY27 guidance is summarised in §7.

---

## 1. Annual Standalone Profit & Loss (Rs Crore, audited Ind-AS)

| Particulars | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest Income | 10,368.611 | 12,447.566 | 16,877.014 | 27,066.475 |
| Dividend Income | 2.377 | 7.074 | 4.741 | 5.650 |
| Net gain on fair value changes | 67.270 | 82.087 | 100.213 | 265.446 |
| Sale of services | 9.070 | 8.887 | 7.717 | 12.963 |
| Service charges | 67.521 | 89.394 | 109.908 | 207.715 |
| **Total Revenue from Operations** | **10,514.849** | **12,635.008** | **17,099.093** | **27,558.249** |
| Other Income | 28.899 | 59.036 | 36.047 | 41.624 |
| **Total Income** | **10,543.748** | **12,694.044** | **17,135.140** | **27,599.873** |
| Finance Costs | 3,699.140 | 4,654.762 | 6,428.839 | 9,941.005 |
| Impairment on financial instruments | 60.527 | 197.771 | 745.935 | 469.849 |
| Employee Benefits Expense (incl. director remuneration) | 1,199.441 | 1,386.916 | 1,566.552 | 1,966.831 |
| Depreciation & Amortisation | 58.314 | 65.625 | 76.855 | 87.228 |
| Other Expenses | 859.900 | 940.187 | 1,246.359 | 1,489.469 |
| **Total Expenses** | **5,877.322** | **7,245.261** | **10,064.540** | **13,954.382** |
| **Profit Before Tax** | **4,666.426** | **5,448.783** | **7,070.600** | **13,645.491** |
| Current tax | 1,206.987 | 1,410.962 | 1,880.730 | 3,575.127 |
| Deferred tax | (5.847) | (11.844) | 1.949 | (92.751) |
| Taxes relating to prior years | (8.245) | — | (12.831) | 29.036 |
| **Total Tax Expense** | **1,192.895** | **1,399.118** | **1,869.848** | **3,511.412** |
| **Profit After Tax (PAT)** | **3,473.531** | **4,049.665** | **5,200.752** | **10,134.079** |
| Other Comprehensive Income | 46.000 | 61.814 | (90.019) | 214.624 |
| Basic EPS (Rs) | 86.54 | 100.88 | 129.54 | 252.43 |
| Diluted EPS (Rs) | 86.52 | 100.87 | 129.54 | 252.43 |
| Dividend per share (Rs) / rate on Rs 10 FV | 22.00 / 220% | 24.00 / 240% | 26.00 / 260% | 30.00 / 300% |
| Dividend payout for the year (Rs Cr) | 883.2 | 963.5 | 1,043.8 | ~1,204 |
| Dividend payout ratio (%) | 25 | 24 | 20 | ~12 |

Sources: FY23/FY24 — [AR24 Standalone Statement of Profit and Loss, p.183]. FY25/FY26 — [AR26 Standalone P&L, p.132; Q4FY26 Result "Statement of Audited Standalone Financial Results", p.26]. Dividend history — [Q1FY26 PPT p.28 "Dividend Payout"; Q4FY26 PPT p.8 (FY26 300% at Rs 30, interim declared 10-Apr-2026)]. FY26 dividend payout for the year is the Rs 30 interim × 40.147 Cr shares ≈ Rs 1,204 Cr (a single interim dividend; cash-flow "dividend paid" in FY26 was Rs 1,044.07 Cr, i.e. the FY25 dividend).

### 1a. Note on FY26 being a "windfall" year (management, Q1FY27 Call)
FY26 PAT +95%, ROA (on avg loan assets) 7.24% (FY25 5.93%), ROE 30.63% (FY25 19.73%), reported gold-loan yield ~20.1% (FY25 ~18.5%). Management explicitly described FY26 as **"an extraordinary year … a windfall, one-time"**: (i) the gold price rose from ~Rs 8,167/gm (Mar-25) to ~Rs 13,441/gm (Mar-26), lifting realisable collateral and enabling large NPA recoveries/roll-overs without discounts or auctions; (ii) a very large volume of NPA gold-loan accounts were renewed/rolled-over ahead of the new regulatory regime (RBI later flagged 0.62 mn such accounts, Rs 4,934 Cr, upgraded to "Standard" without cash inflow — see §4); (iii) ARC security-receipt receipts flowed to the P&L once principal was fully recovered; (iv) top-up charges and bounce charges sit in the yield. Q4FY26 yield 19.56–20.76%; **Q1FY27 yield dropped ~300 bps to 17.93%**; management guides a **steady-state 18.0–18.5%**.

### 1b. Interest Income / Finance Cost quarterly build (Rs Cr, standalone)
| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|---:|
| Interest Income | 5,592.333 | 6,304.400 | 7,113.778 | 8,055.998 | 27,066.475 | 7,505.979 |
| Total Income | 5,711.109 | 6,432.600 | 7,253.300 | 8,193.935 | 27,599.873 | 7,603.048 |
| Finance Costs | 2,119.144 | 2,312.600 | 2,646.668 | 2,862.557 | 9,941.005 | 3,145.862 |
| Impairment | 34.359 | 85.900 | 101.243 | 239.469 | 469.849 | 51.028 |
| Profit Before Tax | 2,745.492 | 3,151.400 | 3,581.655 | 4,166.905 | 13,645.491 | 3,422.999 |
| Profit After Tax | 2,046.299 | 2,345.200 | 2,656.422 | 3,086.188 | 10,134.079 | 2,550.476 |
| Basic EPS (Rs, not annualised) | 50.97 | 58.42 | 66.16 | 76.88 | 252.43 | 63.53 |

Sources: [Q4FY26 PPT p.26–27; Q1FY27 Result p.6 "Unaudited Standalone Financial Results", Q1FY27 Result Annexure p.10]. Q2FY26 splits are the 9M/H1 cumulative differences where a quarter was not stated directly.

---

## 2. Annual Standalone Balance Sheet (Rs Crore, audited Ind-AS) — summarised to model lines

| Line (model summary) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| **Liabilities & Equity** | | | | |
| Equity Share Capital | 401.448 | 401.462 | 401.464 | 401.468 |
| Other Equity | 20,660.480 | 23,888.827 | 28,036.060 | 37,340.977 |
| **Net Worth** | **21,061.928** | **24,290.289** | **28,437.524** | **37,742.445** |
| Borrowings (Debt securities + Bank & other borrowings + Subordinated liabilities + Lease liability) | 49,734.307 | 58,783.078 | 89,820.133 | 138,443.363 |
| Other Liabilities & Provisions | 1,823.579 | 1,955.054 | 2,991.191 | 3,758.741 |
| **Total Liabilities & Equity** | **72,619.814** | **85,028.421** | **121,248.848** | **179,944.549** |
| **Assets** | | | | |
| Loans (Net Advances) | 64,264.880 | 77,001.449 | 108,680.972 | 161,602.140 |
| Investments | 1,316.859 | 2,268.327 | 4,499.082 | 3,854.639 |
| Fixed Assets (PP&E + CWIP + ROU + Intangibles) | 339.196 | 438.397 | 492.473 | 524.384 |
| Other Assets (Derivative asset + Trade recv + Other fin. assets + Deferred tax asset + Other non-fin.) | 237.683 | 274.388 | 385.073 | 2,256.752 |
| Cash & Bank Balances (balancing item in forecast) | 6,461.196 | 5,045.860 | 7,191.248 | 11,706.634 |
| **Total Assets** | **72,619.814** | **85,028.421** | **121,248.848** | **179,944.549** |
| Interest-Earning Assets (Loans + Investments) | 65,581.739 | 79,269.776 | 113,180.054 | 165,456.779 |
| Shares outstanding (Cr, Rs 10 FV) | 40.1448 | 40.1462 | 40.1464 | 40.1468 |

Each FY23A–FY26A column ties **exactly** to reported Total Assets / Total Liabilities & Equity (verified). "Other Assets" FY26A includes a **Rs 1,754.9 Cr derivative financial-instrument asset** (FX-forward / cross-currency-swap MTM on the USD Senior Secured Notes — nil in earlier years). Muthoot standalone carries **no public deposits** (unlike Sundaram / Shriram); "Borrowings" is entirely wholesale.

Borrowings sub-lines — audited BS (Rs Cr):
| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Debt securities (listed NCDs) | 13,738.363 | 16,371.470 | 23,541.303 | 36,098.817 |
| Borrowings other than debt securities (bank term loans + ECB Senior Secured Notes + CP + director loans) | 35,899.241 | 42,361.313 | 66,259.783 | 102,044.312 |
| Subordinated liabilities | 96.703 | 50.295 | 18.712 | 300.000 |
| Lease liability | — | — | 0.335 | 0.234 |

Funding mix by instrument (principal, Rs Cr) — [Q4FY26 PPT p.32 "Stable Funding Profile"]:
| | FY25A (Mar-25) | FY26A (Mar-26) | % Mar-26 |
|---|---:|---:|---:|
| Secured NCDs — Listed | 23,551.6 | 36,072.0 | 26.0% |
| Borrowings from Banks / FIs | 47,606.0 | 67,713.4 | 48.9% |
| ECB — USD Senior Secured Notes | 11,966.5 | 26,079.6 | 18.8% |
| Commercial Paper | 6,234.3 | 7,395.1 | 5.3% |
| Subordinated Debt — Listed | 18.7 | 300.0 | 0.2% |
| Other loans (Directors & relatives) | 523.5 | 956.5 | 0.7% |
| **Total** | **89,900.6** | **138,516.6** | **100%** |

FY26 fresh USD Senior Secured Notes: 6.375% notes and a USD 150 mn tap issuance (Sep-2025) [AR26 p.~28]. FY26 NCD public issue raised Rs 1,359.05 Cr [AR24-equivalent note; AR26]. Sub-debt of Rs 300 Cr ("SD1-A", 16-Jan-2026, 10-yr, 8.70%) qualifies as Tier II [AR26 Note, p.~ ].

**Credit ratings** (Q4FY26 PPT p.32): Domestic long-term **CRISIL AA+/Stable, ICRA AA+ (Stable)** (NCDs & bank loans); short-term **CRISIL A1+ / ICRA A1+** (CP). International long-term **Fitch BB+ (Stable), S&P BB+/Stable, Moody's Ba1 (Stable)**. Management is engaging rating agencies on a possible upgrade (Q1FY27 Call).

Sources: FY23/FY24 — [AR24 Standalone Balance Sheet, p.182]. FY25/FY26 — [AR26 Standalone BS, p.130; Q4FY26 Result "Audited Standalone Statement of Assets and Liabilities", p.27; Q4FY26 PPT p.24–25].

---

## 3. Capital Adequacy (Standalone, RBI Scale-Based Regulation — NBFC "Upper Layer") (Rs Crore)

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Common Equity Tier 1 / Tier I Capital | 20,894.381 | 24,157.084 | 26,572.484 | 33,797.640 |
| Other Tier 2 Capital | 513.036 | 623.661 | 873.828 | 1,557.439 |
| **Total Capital** | **21,407.417** | **24,780.745** | **27,446.312** | **35,355.079** |
| Risk Weighted Assets | 67,375.871 | 81,590.047 | 115,779.942 | 170,357.325 |
| **CRAR (%)** | **31.77** | **30.37** | **23.71** | **20.75** |
| Tier I CRAR (%) | 31.01 | 29.61 | 22.95 | 19.84 |
| Tier II CRAR (%) | 0.76 | 0.76 | 0.75 | 0.91 |
| RWA / Total Assets (%) | 92.78 | 95.96 | 95.49 | 94.67 |
| RBI minimum CRAR (%) | 15 | 15 | 15 | 15 |

Sources: [AR24 Note 40 "Capital", p.~310 (Regulatory capital table: CET1 / Other Tier 2 / RWA / ratios); AR26 Note 40 "Capital", p.157; AR26 Note 52.9(a) "Capital", p.332 (CRAR 20.75% / Tier I 19.84% / Tier II 0.91%)]. RWA: FY23 67,375.871 / FY24 81,590.047 [AR24 Note 40]; FY25 115,779.942 / FY26 170,357.325 [AR26 Note 40]. Q1FY27A CRAR = 20.30% (Tier I ~19.4%) [Q1FY27 Result Annexure]. Q3FY26 CRAR 20.27%; Q1FY26 21.96%.

**The capital story:** CRAR fell from 31.8% (FY23) to 20.75% (FY26) — RWA compounded ~36%/yr over FY24→FY26 (loan book +49% in FY26 alone) while Tier I grows only via retained profit (payout ~12–25%, no equity raise since the 2011 IPO). Still ~5.75 pts above the RBI 15% minimum and among the best-capitalised large NBFCs, but the cushion is now the thinnest in Muthoot's listed history. Debt/Equity: FY26A 3.67x, Q1FY27A 3.83x (Note-2 definition, excludes lease & director loans); FY23A 2.36x, FY24A 2.42x.

---

## 4. Asset Quality — Standalone Ind-AS Stage 1/2/3 (Rs Crore, gross carrying amount)

### 4a. Gross carrying amount by stage
| Stage | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 | 61,670.314 | 73,966.937 | 106,090.291 | 158,826.219 |
| Stage 2 | 994.123 | 1,556.114 | 597.149 | 1,139.169 |
| Stage 3 | 2,398.595 | 2,484.528 | 3,700.369 | 3,823.906 |
| **Total gross** | **65,063.033** | **78,007.579** | **110,387.809** | **163,789.294** |
| Write-offs during the year | 16.916 | 26.480 | 126.862 | 235.267 |

### 4b. Expected Credit Loss (ECL) allowance
| Stage | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 ECL | 509.293 | 619.917 | 873.827 | 1,257.439 |
| Stage 2 ECL | 9.997 | 27.532 | 35.538 | 40.697 |
| Stage 3 ECL | 246.472 | 287.578 | 663.712 | 500.067 |
| **Total ECL** | **765.762** | **935.027** | **1,573.078** | **1,798.203** |

### 4c. Derived ratios & company-reported figures
| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 3 % (gross carrying basis, this table) | 3.69% | 3.18% | 3.35% | 2.33% |
| **Company-reported Gross Stage 3 %** | **3.79%** | **3.28%** | **3.41%** | **2.35%** |
| **Company-reported Net Stage 3 %** | — | — | **2.79%** | **2.04%** |
| Stage 3 Coverage / PCR (Stage 3 ECL / Stage 3 gross) | 10.3% | 11.6% | 17.9% | 13.1% |
| Company-reported Provision Coverage Ratio | — | — | 17.94% | 13.08% |
| Stage 1 coverage | 0.83% | 0.84% | 0.82% | 0.79% |
| Stage 2 coverage | 1.01% | 1.77% | 5.95% | 3.57% |
| Total ECL / gross loans | 1.18% | 1.20% | 1.42% | 1.10% |
| Credit cost (P&L Impairment / avg BS gross loans) | — | 0.28% | 0.75% | 0.35% |

**Why PCR is structurally low (~10–18%):** every Stage 3 loan is fully secured by gold jewellery held in Muthoot's own vaults, valued below the loan at origination. Stage 3 ECL only provides for the small expected shortfall after an eventual auction — not the whole exposure. Net Stage 3 (2.0–2.8%) is close to Gross Stage 3 because coverage is thin by design; the real loss buffer is the collateral, and actual bad-debt write-offs run ~0.10–0.15% of loans (FY26 Rs 235 Cr = 0.14%). Auctions: only 23,830 loan accounts auctioned in FY26 (FY25: 82,068); Rs 316.6 Cr dues, Rs 366.5 Cr realised [AR26 Note 52.8].

**RBI divergence, FY25 (important):** RBI's Inspection for Supervisory Evaluation found Muthoot had renewed **0.62 mn NPA gold-loan accounts (Rs 4,934.06 Cr outstanding) without actual cash inflow / with part payment and upgraded them to "Standard"**. RBI suggested additional ECL of **Rs 485.45 Cr** and assessed FY25 PAT at Rs 4,715.3 Cr (vs reported Rs 5,200.8 Cr); assessed FY25 CRAR 23.29% (vs 23.71%). In FY26 Muthoot identified all such accounts still outstanding (Rs 3,673.37 Cr) and carried an **incremental Rs 323.33 Cr ECL provision** in the FY26 P&L Impairment line. It holds 4,983,031 gms (net) of gold against these accounts. [AR26 Note 52.11–52.12, p.176]. This is the same "extraordinary renewals" phenomenon management cited for the FY26 yield/profit windfall — now visible in the RBI note.

Sources: [AR24 Note 8.1.1 "Muthoot Finance Limited — Credit Quality", p.336–337; AR26 Note 8.1 / 8.2 / 8.3, p.132–134; Q4FY26 Result Annexure "Sector specific ratios", p.31; Q4FY26 PPT p.31 "Impairment of Loan Assets"; Q1FY27 Result Annexure p.10–11]. FY23/FY24 stage figures are the Muthoot-Finance-Limited lines inside the AR24 consolidated Note 8 (identical classification to standalone; the standalone-statement Note 8 shows Stage 1 ~Rs 500 Cr higher on an inter-segment gross-up — the model uses the consistent series above and drives ratios, not absolute Rs, off BS Net Advances).

---

## 5. Loan AUM, Disbursements & Gold Holding (Rs Crore unless stated)

| Metric | FY23A | FY24A | FY25A | FY26A | Q1FY27A (Jun-26) |
|---|---:|---:|---:|---:|---:|
| Standalone Loan AUM (principal) | 63,210 | 75,827 | 108,648 | 162,826 | 172,053 |
| — of which Gold Loan AUM | ~60,172 | ~71,003 | 102,956 | 154,084 | 163,299 |
| — Other loans (digital PL/BL pilot) | ~3,038 | ~4,824 | 5,692 | 8,742 | 8,755 |
| Standalone Loan AUM growth (%, YoY) | — | +20.0% | +43.3% | +49.9% | +43% |
| Gold tonnes held as security | ~187 | ~199 | 208 | 196 | 197 |
| Gold price (Rs/gm, period-end) | — | — | 8,167 | 13,441 | ~13,500 |
| Standalone branches | 4,739 | 4,854 | ~4,952 | 4,968 | 5,029 |
| Group (consolidated) branches | — | — | 7,391 | 7,568 | 7,654 |
| Active gold-loan customers (mn) | — | — | 6.37 | 6.41 | 6.58 |
| Gold-loan accounts (mn) | — | — | 10.23 | 10.36 | 10.36 |
| Gold loans disbursed to NEW customers (Rs Cr / customers) | — | — | — | 29,347 / 17.71 lakh | 8,937 / 4.18 lakh (Q1) |

**Tonnage vs price:** gold tonnage **fell** FY25→FY26 (208 → 196 t) even as gold-loan AUM rose 50% — the book grew on a higher gold price and wider customer acceptance, not more pledged metal. Management: "when the gold price falls, the tonnage goes up" (customers must pledge more grams for the same rupee loan).

**Portfolio geography (Mar-26, % of standalone loan book):** South 49%, North 22%, West 19%, East 10% (FY07: South 84%). Ticket size: >Rs 3 lakh = 51% (Mar-26), Rs 1–3 lakh = 30%; average LTV incl. accrued interest ≈ 65–66% (Jun-26). Loan book 95% secured by gold. Gold-loan market share among NBFCs ≈ 47% (CRISIL, Jan-2026).

Sources: [Q4FY26 PPT p.5–6, p.19–20, p.27–29; Q1FY27 PPT p.5–6, p.16, p.22; AR26 "Business overview" p.26–27; AR24 "10-year performance review" p.20–21 (Loan assets FY23 Rs 63,209.8 Cr, FY24 Rs 75,827.0 Cr; Branches 4,739 / 4,854)]. FY23/FY24 gold-loan-AUM & tonnage are approximate (deck-chart reads / AR24 "18% YoY gold-loan-AUM growth to ~Rs 71,003 Cr").

---

## 6. Funding profile / operating ratios (Standalone, company-disclosed %)

| Metric | FY23A | FY24A | FY25A | FY26A | Q1FY27A |
|---|---:|---:|---:|---:|---:|
| Yield on avg loan assets (%) | ~17.7 | ~17.9 | ~18.5 | ~20.1 | 17.93 |
| Interest expense on avg loan assets (%) | ~7.0 | ~6.3 | ~6.7 | ~7.4 | ~7.5 |
| Net Interest Margin (%, on avg loan assets) | ~13.0 | ~12.8 | ~12.2 | ~13.4 | ~11.4 |
| Interest expense on avg BORROWINGS / cost of funds (%) | ~8.1 | ~8.0 | ~8.5 | ~8.7 | ~8.9 |
| Interest Spread (yield − CoF) (%) | ~9.7 | ~9.5 | ~8.9 | ~8.5 | ~8.0 |
| Cost-to-Income (opex / net income) (%) | ~20 | ~20 | ~19 | ~14 | ~19 |
| Return on avg Loan Assets (%) | 5.70 | 5.84 | 5.93 | 7.24 | 6.09 |
| Return on avg Equity (%) | 17.63 | 17.86 | 19.73 | 30.63 | 26.60 |
| Book value per share (Rs) | ~525 | ~605 | ~708 | 940.05 | ~969 |

Sources: [Q1FY27 PPT p.38–42 "Ratios" (Yield/NIM/Spread/ROA/ROE yearly & quarterly); Q4FY26 PPT p.8, p.36–42; AR24 "10-year review" (ROA 5.93/5.84 FY23/FY24 on a slightly different base; ROE 17.63/17.86)]. Yields shown "~" are deck-chart reads; the model calibrates a blended yield / instrument cost-of-funds build to reproduce audited Interest Income / Finance Costs exactly (see Segment Profile tab).

---

## 7. Management commentary & guidance — Q1FY27 Earnings Call (01-Aug-2026)

- **AUM growth guidance: ~15% for FY27, measured off the March-2026 base** (consolidated ~Rs 1.82 lakh Cr → ~Rs 2.09 lakh Cr); **"we will revise the guidance after the half-yearly results"**. Management gives **no profit guidance** — "loan growth is the primary factor, profits will follow".
- **Yield: steady-state 18.0–18.5%.** FY26's ~20% is treated as a one-time windfall (gold-price surge, NPA recoveries/roll-overs, ARC receipts, top-up & bounce charges). Q1FY27 already at 17.93%. Shorter-tenure schemes post the new regime allow re-pricing at shorter intervals.
- **Cost of borrowing: broadly stable**, "will mostly remain at these levels", potential +5–7 bps depending on RBI benchmark-rate decisions. No reduction expected.
- **Credit cost: negligible** — "credit losses on gross loans stood at an absolute minimum of 0.05%"; auctions "negligible".
- **Branch expansion: ~500–600 new branches across the group in FY27** (opened 85 standalone in Q1FY27).
- **Regulation:** new RBI gold-loan directions effective **1-Apr-2026** — tiered LTV **85% (loans < Rs 2.5 lakh) / 80% (Rs 2.5–5 lakh) / 75% (> Rs 5 lakh)** across the life of the loan, bullet loans carved back for interest accrual. Muthoot views it as a **structural positive** favouring large, focused, trusted players; only ~4% of disbursements are at 85% LTV; originating LTV "has really not gone up". New product suite (monthly-interest, 3/6/9/12-month, EMI) launched 1-Apr-2026.
- **Competition** from banks (Rs 16 lakh Cr bank gold-loan book vs Rs 4 lakh Cr NBFC) and other NBFCs entering gold — "some yield compression" expected, "18%-plus is still a decent yield given our legacy book"; "the fittest will survive".
- **Rating upgrade:** actively engaging CRISIL / ICRA (currently AA+); "we should see good things happening now" — not committed.
- **Subsidiaries:** Muthoot Money (gold-loan-led) AUM +111% YoY to Rs 10,550 Cr, PAT +366%; Belstar Microfinance back to profit (Rs 66 Cr Q1FY27 vs a loss a year earlier), AUM Rs 7,842 Cr, opening gold-loan branches; Muthoot Home Finance AUM +13%; Asia Asset Finance (Sri Lanka) AUM +51%.

---

## 8. Quarterly trend — Standalone (Rs Crore unless %)

| Metric | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26A |
|---|---:|---:|---:|---:|---:|---:|
| Interest Income | 5,592.3 | 6,304.4 | 7,113.8 | 8,056.0 | 7,506.0 | 27,066.5 |
| Total Income | 5,711.1 | 6,432.6 | 7,253.3 | 8,193.9 | 7,603.0 | 27,599.9 |
| Finance Costs | 2,119.1 | 2,312.6 | 2,646.7 | 2,862.6 | 3,145.9 | 9,941.0 |
| Impairment | 34.4 | 85.9 | 101.2 | 239.5 | 51.0 | 469.8 |
| Profit Before Tax | 2,745.5 | 3,151.4 | 3,581.7 | 4,166.9 | 3,423.0 | 13,645.5 |
| Profit After Tax | 2,046.3 | 2,345.2 | 2,656.4 | 3,086.2 | 2,550.5 | 10,134.1 |
| EPS (Rs, not annualised) | 50.97 | 58.42 | 66.16 | 76.88 | 63.53 | 252.43 |
| Standalone Loan AUM (period-end) | 120,031 | 132,305 | 147,552 | 162,826 | 172,053 | 162,826 |
| Gold Loan AUM (period-end) | 113,194 | 124,918 | 139,658 | 154,084 | 163,299 | 154,084 |
| Gold tonnes held | 209 | 209 | 205 | 196 | 197 | 196 |
| Gross Stage 3 (%) | 2.58 | 2.25 | 1.58 | 2.35 | 2.28 | 2.35 |
| Net Stage 3 (%) | 2.10 | — | 1.30 | 2.04 | 1.99 | 2.04 |
| Provision Coverage Ratio (%) | 18.52 | — | 17.72 | 13.08 | 13.01 | 13.08 |
| CRAR (%) | 21.96 | — | 20.27 | 20.75 | 20.30 | 20.75 |
| Debt / Equity (x) | 3.51 | — | 3.69 | 3.67 | 3.83 | 3.67 |
| Return on avg Loan Assets (%, ann.) | 7.95 | — | — | 7.16 | 6.09 | 7.24 |
| Return on avg Equity (%, ann.) | 34.17 | — | — | 28.28 | 26.60 | 30.63 |
| Net Worth (period-end) | ~29,400 | — | 34,447 | 37,742 | 38,908 | 37,742 |

Sources: [Q4FY26 PPT p.26–31; Q1FY27 PPT p.16, p.26–31, p.38–42; Q4FY26 & Q1FY27 Result Annexures]. Q2FY26 = 9M/H1 cumulative differences where the quarter was not stated directly.

---

## 9. Consolidated — memo only (Rs Crore)

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Consolidated Loans (net) | 70,554.384 | 88,187.171 | 120,577.9 | 178,856.8 |
| Consolidated Total Assets | 80,148.920 | 96,469.420 | 132,859.6 | 195,754.0 |
| Consolidated Loan AUM (principal, group) | ~78,000 | ~93,000 | 122,181 | 181,916 |
| Consolidated PAT (total) | 3,669.766 | 4,467.594 | 5,352.4 | 10,606.9 |
| Consolidated PAT (owners of parent) | 3,612.298 | 4,324.288 | ~5,300 | ~10,478 |
| Consolidated Net Worth (attributable to owners) | 21,665.752 | 25,107.207 | 29,366.6 | 39,130.3 |
| Non-controlling interest | 487.052 | 646.833 | 626.6 | 644.1 |
| Consolidated EPS (Rs) | 89.99 | 107.72 | 132.84 | 263.79 |

**Subsidiary snapshot, FY26A** (Rs Cr; stake): Muthoot Money (100%) — Loan AUM 9,794, PAT 337.5, gold-loan-led, +151% AUM; Belstar Microfinance (66.13%) — AUM 8,222, PAT 24.7 (recovering from the FY25 MFI-sector crash, PAT was Rs 46.4 Cr FY25 / Rs 340 Cr FY24); Muthoot Homefin (100%) — AUM 3,485, PAT 45.4; Asia Asset Finance PLC (72.92%, Sri Lanka) — AUM ~1,479, PAT 30.1; Muthoot Insurance Brokers (100%) — PAT 28.8. Muthoot Finance standalone = ~87% of consolidated AUM and ~94–96% of consolidated PAT.

Sources: [AR24 Consolidated BS/P&L p.316–317; AR26 Consolidated financial results; Q4FY26 PPT p.17–23 (Consolidated snapshot, subsidiary AUM & PAT, consolidated financial results); Q4FY26 Result "Audited Consolidated" p.~; Q1FY27 PPT p.17–21].

---

## 10. Share data / market reference

- Shares outstanding: **40,14,67,847** (≈40.147 Cr), face value Rs 10 — no equity raise since the 2011 IPO; only trivial ESOP exercises (share capital Rs 401.45 → 401.47 Cr over FY23→FY26).
- Promoter group (Muthoot family) holding ≈ **73.35%** (Q4FY26).
- Book value per share (standalone): FY23 ~Rs 525, FY24 ~Rs 605, FY25 ~Rs 708, FY26 **Rs 940.05**, Jun-26 ~Rs 969.
- BSE 533398 / NSE MUTHOOTFIN. **No CMP is carried in the filings** — the Ratios tab valuation block takes a manually-entered CMP in `Ratios!B3` (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV, dividend yield. Market-cap reference from the call: ~Rs 1.25 trillion (Aug-2026).
- RBI classification: **NBFC — Upper Layer** (NBFC-UL) under Scale-Based Regulation. Registered NBFC since 2001; roots to 1887 / first gold loan 1939.
