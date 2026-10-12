# Bajaj Housing Finance Ltd — Financial Data Extract (source-cited)

Company: **Bajaj Housing Finance Limited** — NSE: BAJAJHFL / BSE: 544252. CIN U65922PN2008PLC132228.
RBI-registered **Housing Finance Company (HFC)**, classified **NBFC-Upper Layer** under RBI Scale-Based
Regulation. **Non-deposit-taking.** Registered with National Housing Bank since Sep-2015; commenced lending
Jul-2017. Listed 16-Sep-2024. **86.70% held by Bajaj Finance Ltd** (itself a subsidiary of Bajaj Finserv Ltd).

Reports natively in **Rs Crore**. Modelling basis = **STANDALONE** (BHFL has **no subsidiaries** — it is itself
a subsidiary; there is no consolidated BHFL entity). Single Ind AS 108 operating segment ("financing"), single
geographical segment (domestic). Built following the house 9-tab NBFC pattern (Northern Arc / Manappuram /
Aadhar Housing reference). Ratios tab is Rs Million (= Cr × 10); every other tab Rs Crore.

FY23A–FY26A audited standalone Ind-AS actuals (hardcoded) + FY27E–FY30E forecast (driven). FY22A opening
balances also hardcoded (for the FY23A averages).

All page numbers are **PDF page numbers** in the local source files
(folder `D:\AI Work\NBFCs\Bajaj Housing Finance Ltd\`).

Sources used:
- `Annual Reports\...AR 2026.pdf` (18th AR, FY2025-26) — standalone BS PDF p.190-191; standalone P&L p.192-193;
  SOCIE p.194-197; loans/stage note 9 p.209-212; investments note 10 p.212; borrowings notes 16/17 p.218-220;
  deposits note 18 p.222-223; other-equity note 23 p.227-229; income notes 24-30 p.230-231; finance-cost note 31
  p.231; impairment note 33 / opex notes 34-35 p.232; exceptional-item note 36 p.233-234; EPS note 37 p.234;
  segment note 38 p.234; CRAR note 48 p.245; analytical ratios note 49 p.245; PBC note p.212; dividend
  (Directors' Report) p.128.
- `Annual Reports\...AR 2024.pdf` (16th AR, FY2023-24) — standalone BS PDF p.117-118; standalone P&L p.119-120;
  loans/stage note 9 p.136-138; CRAR note 45 p.165.
- `Annual Reports\...AR 2023.pdf` (15th AR, FY2022-23) — standalone BS (FY22 comparative) PDF p.78-79;
  standalone P&L (FY22 comparative) p.80-81.
- `Quarterly PPT\...Q1FY27 PPT.pdf` (29-Jul-2026) — executive summary p.3-7; 9-year snapshot p.11; quarterly
  snapshot p.23; key trends charts p.24-25; borrowing-mix history p.27; sustainability ratios (CRAR/leverage) p.29;
  AUM mix p.31; product pages p.32-36; asset-quality trends p.38; product-level NPA p.39; product-level stagewise
  provisioning p.40; **FY27 management assessment p.42-43**.
- `Quarterly PPT\...Q4FY26 PPT.pdf` — quarterly snapshot p.20 (Q4FY26 detail).
- `Quarterly PPT\...Q2FY26 PPT.pdf` p.19; `...Q3FY26 PPT.pdf` p.20 — Q2/Q3 FY26 quarterly snapshots.
- `Bajaj Housing Finance Ltd Earnings Call 2026729 ...pdf` + `...Earnings Call Summary.pdf` — Q1FY27 call
  (29-Jul-2026).

---

## 1. STANDALONE BALANCE SHEET (Rs Cr, audited Ind-AS)

### As filed — AR2023 p.78-79 (FY22), AR2024 p.117-118 (FY23, FY24), AR2026 p.190-191 (FY25, FY26)

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Cash & cash equivalents | 407.03 | 93.88 | 63.86 | 61.63 | 161.80 |
| Bank balances other than cash | 0.14 | 14.99 | 0.15 | 0.15 | 3.80 |
| Derivative financial instruments (asset) | – | 1.37 | 11.66 | 41.22 | – |
| Trade & other receivables | 1.88 | 1.95 | 13.36 | 21.88 | 27.80 |
| **Loans (net of ECL)** | **46,482.07** | **62,113.89** | **79,300.75** | **99,512.86** | **1,23,745.05** |
| Investments | 1,248.27 | 2,000.91 | 1,938.57 | 2,533.32 | 2,502.21 |
| Other financial assets | 253.93 | 301.94 | 284.07 | 363.46 | 440.18 |
| Current tax assets (net) | 9.08 | 3.97 | 31.09 | 75.53 | 25.27 |
| Deferred tax assets (net) | 15.58 | – | 50.94 | 44.14 | 56.35 |
| PP&E | 78.09 | 84.92 | 87.50 | 100.34 | 110.95 |
| Intangible assets under development | 1.46 | 0.31 | 0.87 | 0.52 | 0.15 |
| Other intangible assets | 19.11 | 28.07 | 35.36 | 40.23 | 43.12 |
| Other non-financial assets | 10.44 | 7.94 | 8.91 | 13.47 | 30.37 |
| **Total assets** | **48,527.08** | **64,654.14** | **81,827.09** | **1,02,808.75** | **1,27,147.05** |
| Derivative financial instruments (liability) | – | – | 0.83 | – | 61.58 |
| Trade payables | 36.41 | 45.93 | 57.61 | 76.46 | 126.10 |
| Other payables | 38.17 | 73.04 | 82.75 | 104.29 | 155.92 |
| **Debt securities** (NCD + CP) | **16,489.15** | **19,914.92** | **26,645.33** | **39,765.70** | **51,014.71** |
| **Borrowings (other than debt securities)** | **24,493.17** | **33,654.70** | **42,299.73** | **42,268.61** | **52,642.08** |
| **Deposits** (inter-corporate deposits only) | **510.00** | **175.77** | **184.26** | **37.61** | **47.20** |
| Other financial liabilities | 174.42 | 211.62 | 234.14 | 489.54 | 367.32 |
| Current tax liabilities (net) | 20.06 | 16.17 | 25.93 | 37.69 | 73.03 |
| Provisions | 4.05 | 15.63 | 35.64 | 47.29 | 70.53 |
| Deferred tax liabilities (net) | – | 28.27 | – | – | – |
| Other non-financial liabilities | 20.29 | 14.90 | 27.37 | 34.76 | 65.79 |
| **Equity share capital** (FV Rs 10) | **4,883.33** | **6,712.16** | **6,712.16** | **8,328.15** | **8,328.66** |
| **Other equity** | **1,858.03** | **3,791.03** | **5,521.34** | **11,618.65** | **14,194.13** |
| **Net worth** | **6,741.36** | **10,503.19** | **12,233.50** | **19,946.80** | **22,522.79** |
| **Total liabilities & equity** | **48,527.08** | **64,654.14** | **81,827.09** | **1,02,808.75** | **1,27,147.05** |

**Model bucketing** (mirrors the Aadhar Housing template):
- **Fixed Assets** = PP&E + intangibles under dev + other intangibles → FY22 98.66 / FY23 113.30 / FY24 123.73 / FY25 141.09 / FY26 154.22
- **Other Assets** (ex cash/loans/investments/fixed) = bank-bal-other + derivative asset + receivables + other fin. assets + current-tax assets + deferred-tax assets + other non-fin. assets → FY22 291.05 / FY23 332.16 / FY24 400.18 / FY25 559.85 / FY26 583.77
- **Other Liabilities & Provisions** = derivative liab + trade/other payables + other fin. liab + current-tax liab + provisions + deferred-tax liab + other non-fin. liab → FY22 293.40 / FY23 405.56 / FY24 464.27 / FY25 790.03 / FY26 920.27
- All five columns tie to reported Total Assets **to the rupee** (verified). Cash is the FY27E-30E balancing plug.

Notes:
- **FV Rs 10 throughout — NO split, NO bonus.** Equity share capital: FY22 4,883.33 → **FY25 8,328.15** (rights
  issue to BFL 3-Apr-2024: 1,10,74,19,709 shares at Rs 10 + Rs 8.06 premium = Rs 2,000 Cr; **IPO 16-Sep-2024**:
  fresh issue 50,85,71,428 shares at Rs 70 = Rs 3,560 Cr, of which Rs 508.57 Cr to capital + Rs 3,051.43 Cr to
  securities premium; plus a Rs 42,85,71,428-share OFS by BFL) → FY26 8,328.66 (+41,87,918 ESOP-trust shares
  11-Apr-2025, less 36,72,613 shares held in trust). **FY23→FY24 capital flat** at 6,712.16 (rights issue was
  3-Apr-2024, i.e. FY25). Weighted-avg basic shares [AR2026 note 37]: FY26 8,32,85,17,918 (≈832.85 Cr);
  FY25 8,09,21,76,495 (≈809.22 Cr). Period-end shares = Equity share capital ÷ 10.
- EPS basic as reported: FY22 1.45 / FY23 1.88 / FY24 2.58 / FY25 2.67 / FY26 3.07 (FV Rs 10). Diluted = basic
  (rounds to same).
- "Loans" note [AR2026 p.209-210; AR2024 p.136-137]: **gross carrying** (term loans, gross of ECL, net of EIR):
  FY23 62,639.26 / FY24 79,824.92 / FY25 1,00,090.72 / FY26 1,24,475.05. ECL: FY23 525.37 / FY24 524.17 /
  FY25 577.86 / FY26 730.00. Effective 1-Apr-2025 BHFL reclassified Rs 54,128.76 Cr of home loans from FVOCI
  to Amortised Cost ("Hold to collect and sell" → "Hold to collect") to preserve HFC Principal Business Criteria.
- **Deposits line = only inter-corporate deposits** (Rs 47.20 Cr FY26). BHFL is a **non-deposit-taking HFC** —
  no retail/public deposits, **no subordinated / Tier-II debt, no ECB, no perpetual debt.** Funding = Debt
  Securities (NCD + CP) + Borrowings-other (bank term loans + NHB refinance + WCDL/CC + securitisation).
- Derivative liability Rs 61.58 Cr FY26 = MTM on Rs 3,500 Cr notional INR interest-rate swaps (fair-value hedge
  of fixed-rate NCDs) [AR2026 note 7 p.208]. Sits in model "Other Liabilities & Provisions".
- FY25 "Other financial liabilities" Rs 489.54 Cr was elevated on "Payable to assignment partners" Rs 318.87 Cr
  (Rs 166.91 Cr FY26) — assignment-settlement timing. Modelled to normalise.
- Principal Business Criteria [AR2026 p.212]: 60.88% of (total assets net of intangibles) in housing finance
  (FY25 63.28%); 50.45% in individual housing finance (FY25 51.72%) — both just above the 60% / 50% HFC minimums.

---

## 2. STANDALONE PROFIT & LOSS (Rs Cr, audited Ind-AS)

### As filed — AR2023 p.80-81 (FY22), AR2024 p.119-120 (FY23, FY24), AR2026 p.192-193 (FY25, FY26)

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Interest income | 3,481.75 | 5,269.24 | 7,202.36 | 8,986.15 | 10,511.61 |
| Fees & commission income | 81.85 | 86.22 | 138.23 | 201.18 | 297.11 |
| Net gain on fair value changes | 58.97 | 112.04 | 133.20 | 164.26 | 86.33 |
| Sale of services | 142.02 | 50.29 | 52.48 | 32.84 | 20.57 |
| Income on derecognised (assigned) loans | – | 134.80 | 53.08 | 143.73 | 195.35 |
| Other operating income | 2.12 | 12.14 | 37.96 | 25.82 | 36.23 |
| **Total revenue from operations** | **3,766.71** | **5,664.73** | **7,617.31** | **9,553.98** | **11,147.20** |
| Other income | 0.42 | 0.71 | 0.40 | 0.35 | 3.09 |
| **Total income** | **3,767.13** | **5,665.44** | **7,617.71** | **9,554.33** | **11,150.29** |
| Finance costs | 2,155.31 | 3,211.32 | 4,692.61 | 5,979.26 | 6,759.39 |
| Fees & commission expense | 4.68 | 14.03 | 11.71 | 11.93 | 13.09 |
| Impairment on financial instruments (net; credit cost) | 181.07 | 123.50 | 60.88 | 58.45 | 190.68 |
| Employee benefits expense | 348.94 | 435.14 | 465.63 | 483.63 | 559.21 |
| Depreciation & amortisation | 25.76 | 33.40 | 39.60 | 41.15 | 47.33 |
| Other expenses | 91.51 | 147.99 | 185.96 | 209.68 | 247.43 |
| **Total expenses** | **2,807.27** | **3,965.38** | **5,456.39** | **6,784.10** | **7,817.13** |
| Profit before exceptional items & tax | 959.86 | 1,700.06 | 2,161.32 | 2,770.23 | 3,333.16 |
| Exceptional item (New Labour Codes past-service cost) | – | – | – | – | 13.14 |
| **Profit before tax** | **959.86** | **1,700.06** | **2,161.32** | **2,770.23** | **3,320.02** |
| Current tax | 250.40 | 399.80 | 509.00 | 619.53 | 767.95 |
| Deferred tax charge / (credit) | (0.16) | 42.46 | (78.90) | 13.16 | (8.27) |
| Tax adjustment of earlier years | – | – | – | (25.36) | – |
| **Total tax expense** | **250.24** | **442.26** | **430.10** | **607.33** | **759.68** |
| **Profit after tax** | **709.62** | **1,257.80** | **1,731.22** | **2,162.90** | **2,560.34** |
| Other comprehensive income (net of tax) | (0.48) | 4.15 | (0.91) | 11.09 | (19.22) |
| EPS basic — as reported (Rs, FV 10) | 1.45 | 1.88 | 2.58 | 2.67 | 3.07 |

**"NTI" (Net Total Income) = Total Income − Finance Costs** (company definition, PPT p.48 & 9-yr snapshot).
BHFL's **"Operating Expenses" INCLUDE the Fees & Commission Expense** line (loan-portfolio-management / credit-
guarantee costs) alongside employee + depreciation + other expenses. PPOP = NTI − Opex; PBT-bx = PPOP − Impairment.
- Model Opex FY26 = 559.21 + 47.33 + 247.43 + 13.09 = **867.06** (PPT "Operating Expenses 867") ✓
- Model NTI FY26 = 11,150.29 − 6,759.39 = **4,390.90** (PPT "NTI 4,391") ✓; PPOP = 4,390.90 − 867.06 = 3,523.84
  (PPT "PPOP 3,524") ✓; PBT-bx = 3,523.84 − 190.68 = 3,333.16 ✓; PBT = 3,333.16 − 13.14 = 3,320.02 ✓
- Model NTI FY25 4,390.90→3,575.07 (PPT 3,575) ✓; FY24 2,925.10 (PPT 2,909 — PPT nets the Rs 11.71 Cr F&C
  expense and small regroupings); FY23 2,454.12 (PPT 2,444). Minor FY23/FY24 presentation gap flagged on a PL memo row.
- **Exceptional item** [AR2026 note 36 p.233-234]: FY26 Rs 13.14 Cr one-time increase in gratuity past-service
  cost from the 21-Nov-2025 consolidation of 29 labour laws into 4 Labour Codes (Ind AS 19). Below a
  PBT-before-exceptional subtotal. **No BHFL-share-sale gain in BHFL's own P&L** (the OFS gains sit in the
  *parent* Bajaj Finance P&L). Forecast exceptional = 0.
- **Presentation change** [AR2026 note 29/33]: recoveries against written-off loans moved from "Other operating
  income" to "Impairment on financial instruments" **across all periods** — Rs 13.46 Cr (FY26) / Rs 21.63 Cr
  (FY25). AR2026's FY25 comparatives are on the NEW basis; AR2024 (FY23/FY24) are on the OLD basis. Amounts
  small (unlike Bajaj Finance's ~Rs 800 Cr). Model uses each year's P&L as filed.
- Interest income split FY26 [AR2026 note 24 p.230]: on loans 10,325.67; on investments 183.01; on deposits 2.47;
  other 0.46. (FY25: on loans 8,801.71; investments 159.11; deposits 24.99; other 0.34.) Net of interest on
  credit-impaired assets Rs 29.95 Cr FY26 / Rs 25.37 Cr FY25.
- **Finance costs split** [AR2026 note 31 p.231]: FY26 — on debt securities 3,582.74; on borrowings-other
  3,169.20; on deposits 3.08; on lease liability 3.85; other 0.52 → 6,759.39. FY25 — debt securities 2,582.28;
  borrowings-other 3,385.85; deposits 7.46; lease 3.45; other 0.22 → 5,979.26.
- Fees & commission income FY26 [note 25]: distribution income 214.02; service & admin charges 40.45;
  foreclosure income 42.64.
- Impairment FY26 [note 33]: on loans 189.30 (incl. bad debts written off Rs 23.68 Cr, net of recoveries
  Rs 13.46 Cr); on other assets 1.38.
- Effective tax rate: FY26 759.68/3,320.02 = **22.88%**; FY25 607.33/2,770.23 = 21.92% (incl. a Rs 25.36 Cr
  earlier-year credit); FY24 430.10/2,161.32 = 19.90% (Rs 78.90 Cr deferred-tax credit); FY23 26.01%. Statutory
  25.168%; the s.36(1)(viii) NHB special-reserve deduction lowers the effective rate.
- **Single Ind AS 108 segment** [AR2026 note 38 p.234]: *"The Company is engaged primarily in the business of
  financing and accordingly there are no separate reportable segments as per Ind AS 108… operates in a single
  geographical segment i.e. domestic."* No segment P&L. Segment Profile tab = product/borrower mix memo +
  blended-yield build + two-instrument cost-of-funds build.
- **Dividend: NIL for every year FY22A–FY26A.** *"Board has not recommended any dividend for FY2026"*
  [AR2026 Directors' Report p.128]. SOCIE [AR2026 p.194-197] shows no dividend outflow — retained earnings
  accumulate less the 20% NHB s.29C statutory-reserve transfer. Modelled DPS = 0 throughout FY27E-30E.

---

## 3. STANDALONE ASSET QUALITY — Ind-AS Stage 1/2/3 (Rs Cr)

### Gross carrying & ECL by stage — AR2026 p.210-211; AR2024 p.137-138

| | FY22A (open) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Stage 1 gross | 46,199.61 | 62,142.02 | 79,319.31 | 99,483.07 | 1,23,691.78 |
| Stage 2 gross | 603.69 | 359.91 | 290.00 | 320.65 | 453.10 |
| Stage 3 gross (GNPA, Ind-AS) | 146.36 | 137.33 | 215.61 | 287.00 | 330.17 |
| **Total gross carrying** | **46,949.66** | **62,639.26** | **79,824.92** | **1,00,090.72** | **1,24,475.05** |
| Stage 1 ECL | 259.95 | 359.66 | 319.15 | 333.60 | 400.75 |
| Stage 2 ECL | 128.17 | 78.37 | 67.58 | 71.34 | 131.89 |
| Stage 3 ECL | 79.47 | 87.34 | 137.44 | 172.92 | 197.36 |
| **Total ECL** | **467.59** | **525.37** | **524.17** | **577.86** | **730.00** |
| Net Stage 3 | 66.89 | 49.99 | 78.17 | 114.08 | 132.81 |
| Amounts written off in year | – | 52.71 | 45.79 | 22.21 | 37.14 |
| **GNPA %** (Stage 3 / gross) | 0.31% | 0.22% | 0.27% | 0.29% | 0.27% |
| **NNPA %** (net Stage 3 / net advances) | 0.14% | 0.08% | 0.10% | 0.11% | 0.11% |
| **PCR** (Stage 3 ECL / Stage 3 gross) | 54.3% | 63.6% | 63.7% | 60.25% | 59.78% |
| Stage-2 coverage | 21.2% | 21.8% | 23.3% | 22.25% | 29.11% |
| Total ECL / gross carrying | 1.00% | 0.84% | 0.66% | 0.58% | 0.59% |

- 9-year snapshot key ratios [Q1FY27 PPT p.11] reconcile: Gross NPA FY23 0.22% / FY24 0.27% / FY25 0.29% /
  FY26 0.27%; Net NPA 0.08 / 0.10 / 0.11 / 0.11%; PCR 64 / 64 / 60 / 60%.
- **One of the lowest GNPAs among large HFCs** — book is ~100% mortgage-secured (LTV-backed), Home Loans ~54%,
  LAP ~23%, Lease Rental Discounting ~10% (near-zero NPA), Developer Finance ~11%. PCR ~60% is by design (secured
  collateral) — NOT a gap to "fix". Do not use total-ECL/GNPA (that ratio ≈ 220% because BHFL carries heavy
  Stage-1 standard-asset provisions) — PCR row = **Stage-3 ECL / Stage-3 gross**.
- Q1FY27 [PPT p.38-40]: GNPA 0.29%, NNPA 0.12%, Stage-2 0.32% (Rs 416 Cr), Stage-3 PCR 58.53%; loan losses
  Rs 16 Cr (credit cost 5 bps annualised, vs 15 bps Q1FY26). Product-level GNPA Q1FY27: Home Loans 0.34%,
  LAP 0.62%, LRD 0.00%, Developer Finance 0.12%, Other loans 1.11%.
- No RBI/NHB IRACP-vs-Ind-AS asset-classification divergence disclosed. No gold / share / unsecured-retail book
  of any size (unsecured "Other loans" Rs 1,729 Cr FY26 = ~1.4% of loans).
- Credit cost (P&L Impairment / avg gross advances): FY23 0.22% → FY24 0.08% → FY25 0.06% → FY26 **0.17%**
  ("loan loss to avg loan assets" per 9-yr snapshot: FY23 0.21 / FY24 0.06 / FY25 0.07 / FY26 0.17%).

---

## 4. STANDALONE CAPITAL ADEQUACY (RBI HFC / Scale-Based Regulation, NBFC-UL) — FULLY DISCLOSED

### CRAR note — AR2024 p.165 (FY23, FY24); AR2026 p.245 (FY25, FY26)

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Tier I capital (Rs Cr) | 10,184.74 | 11,857.24 | 19,456.12 | 21,994.67 |
| Tier II capital (Rs Cr) | 359.66 | 348.45 | 367.09 | 444.93 |
| **Total capital (Rs Cr)** | **10,544.40** | **12,205.69** | **19,823.21** | **22,439.60** |
| **Risk-weighted assets (Rs Cr)** | **45,901.75** | **57,351.83** | **70,188.39** | **99,906.32** |
| Tier I CRAR (%) | 22.19% | 20.67% | 27.72% | 22.01% |
| Tier II CRAR (%) | 0.78% | 0.61% | 0.52% | 0.45% |
| **Total CRAR (%)** | **22.97%** | **21.28%** | **28.24%** | **22.46%** |

- **Every figure disclosed in Rs Cr** (contrast the Bajaj Finance / PNB Housing / India Shelter models where RWA
  is derived). Model reproduces reported CRAR exactly off the disclosed Tier I / Tier II / RWA.
- 9-yr CRAR series [Q1FY27 PPT p.11]: FY18 45.12 / FY19 25.81 / FY20 25.15 / FY21 21.33 / FY22 19.71 / FY23 22.97 /
  FY24 21.28 / **FY25 28.24** / FY26 22.46%. Leverage (total assets / equity): FY23 6.16 / FY24 6.69 / FY25 5.15 /
  FY26 5.65×. Capital infusion [p.11 footnote]: Rs 2,500 Cr FY23 (from BFL); Rs 2,000 Cr rights (3-Apr-2024) +
  Rs 3,560 Cr IPO fresh issue (16-Sep-2024) → the FY25 CRAR spike to 28.24%. **None since** (FY26 nil).
- RWA / total assets: FY23 0.710× / FY24 0.701× / FY25 0.683× / **FY26 0.786×** — the FY26 jump reflects the
  FVOCI→amortised-cost loan reclassification and a mix shift toward LAP / Developer Finance / LRD (higher risk
  weights than small individual home loans).
- Q1FY27 [PPT p.29]: Total CRAR 21.59% (Tier I 21.17%); leverage 5.8×; debt-to-equity 4.8×; net worth Rs 23,234 Cr.
  Regulatory minimum CRAR 15%.
- Tier I roll-forward check: FY25 Tier I 19,456.12 + FY26 PAT 2,560.34 = 22,016.46 vs FY26 actual 21,994.67
  (−21.79 Cr ESOP/OCI/intangible noise). Forecast Tier I = prior + PAT − dividend (dividend = 0).

---

## 5. FUNDING PROFILE (STANDALONE)

### Borrowing instrument balances — period-end (Rs Cr) [BS + AR2026 notes 16/17 p.218-220]

| Instrument | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Debt securities (NCD + CP) | 16,489.15 | 19,914.92 | 26,645.33 | 39,765.70 | 51,014.71 |
| Borrowings other than debt securities | 24,493.17 | 33,654.70 | 42,299.73 | 42,268.61 | 52,642.08 |
| Deposits (inter-corporate) | 510.00 | 175.77 | 184.26 | 37.61 | 47.20 |
| **Total borrowings** | **41,492.32** | **53,745.39** | **69,129.32** | **82,071.92** | **1,03,703.99** |

- FY26 debt securities [note 16]: secured NCDs 43,657.89 + unsecured NCDs 1,813.03 + commercial paper 5,543.79.
  FY26 borrowings-other [note 17]: bank term loans 40,902.92 + CC/OD 274.24 + WCDL 1,050.36 + **NHB refinance
  10,340.88** + securitisation-associated liabilities 73.68. **No ECB, no subordinated/Tier-II debt.** NHB
  refinance drawn Rs 3,789.34 Cr in FY26 (Rs 2,893.75 Cr FY25) at ~5.25–8.45%. CP rate 6.36–7.45% (FY26).
- **Borrowing mix (period-end)** [Q1FY27 PPT p.27]: Mar-22 Banks 59.0 / NCD 30.1 / CP 9.6 / NHB 0.0 / ICD 1.2 →
  Mar-24 Banks 51.3 / NCD 34.7 / CP 3.8 / NHB 9.9 → Mar-26 Banks 40.8 / NCD 43.9 / CP 5.3 / NHB 10.0 / ICD 0.0 →
  Jun-26 Banks 38.3 / NCD 46.5 / CP 5.3 / NHB 9.8. NCD share rising, bank share falling.
- **Cost of funds** [Q1FY27 PPT p.6, p.25]: Q1FY27 7.2% (Q4FY26 7.3%, Q1FY26 7.7%); incremental CoF moderating.
  Implied blended CoF (finance costs / avg total borrowings): FY23 6.74% / FY24 7.64% / FY25 7.91% / FY26 7.28%.
- **Portfolio yield** (company exit basis) [PPT p.25]: Q1FY25 9.8% → Q4FY25 9.7% → Q1FY26 9.5% → Q4FY26 8.9% →
  Q1FY27 8.9%. **Gross spread** (yield − CoF): ~1.7–1.9% (Q1FY27 1.7%). **NIM** (total income − finance cost /
  avg loan assets): Q1FY25 3.9% → Q4FY26 3.8% → Q1FY27 3.7%.
- **Credit ratings**: **CRISIL AAA/Stable** & **India Ratings AAA/Stable** long-term; **CRISIL A1+** & **IND A1+**
  short-term — the highest possible domestic ratings [AR2026 Chairman's letter p.37; PPT p.27].
- Implied 2-instrument CoF build (model): rate on **Debt Securities** set at a plausible level (FY23 7.10 → FY26
  7.75, easing in forecast); rate on **Borrowings-other + deposits** **back-solved** each year so
  rate × avg balance reproduces the audited Finance Costs line exactly → implied BO rates FY23 6.52 / FY24 7.60 /
  FY25 7.80 / FY26 6.83%.

---

## 6. AUM, DISBURSEMENT & FRANCHISE (standalone, as disclosed)

### AUM (Rs Cr) [9-yr snapshot, Q1FY27 PPT p.11]

| | FY18 | FY19 | FY20 | FY21 | FY22A | FY23A | FY24A | FY25A | FY26A | Q1FY27 |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| AUM | 3,570 | 17,562 | 32,705 | 38,871 | 53,322 | 69,228 | 91,370 | 1,14,684 | **1,40,706** | 1,49,624 |
| PAT | 10 | 110 | 421 | 453 | 710 | 1,258 | 1,731 | 2,163 | **2,560** | 715 |

- AUM 4-yr CAGR (FY22A–FY26A) ~27.5%; 9-yr CAGR 58%. Off-book (assigned / co-lent) pool ≈ AUM − BS Loans:
  FY26 = 140,706 − 123,745 = **~16,961 Cr** (~12% of AUM). Q1FY27 AUM Rs 1,49,624 Cr (+24% YoY), Loan Assets
  Rs 1,31,162 Cr.
- **AUM mix Mar-26 / Jun-26** [Q1FY27 PPT p.31]: Home Loans 54.1% / LAP 23.1% / LRD 11.4% / Developer Finance
  10.3% / Others 1.1%. Product AUM Jun-26: Home Loans Rs 80,865 Cr, LAP Rs 15,445 Cr, LRD Rs 34,604 Cr,
  Developer Finance Rs 17,002 Cr, Other Rs 1,708 Cr.
- **Disbursements** (Rs Cr): Q1FY26 14,651 / Q4FY26 17,506 / **Q1FY27 19,509** (+33% YoY) [PPT p.5]. Full-year
  history is an **approximate memo** (product-mix charts start FY23; PPT does not print an annual disbursement
  series) — modelled ≈ FY23 34,300 / FY24 44,700 / FY25 44,900 / FY26 59,800 Cr (flagged as estimates).
- Geographic coverage Q1FY27: 20 States/UTs, 224 branches, 182 locations; full-time headcount 2,025 (Jun-26).
- Structure: 3 business verticals — Retail (Prime), Retail (Near-Prime & Affordable = "Sambhav"), Commercial
  (LRD + Developer Finance). Sambhav SBU (launched FY26) targets 20% of home-loan originations medium-term.

---

## 7. QUARTERLY — BHFL STANDALONE (company-disclosed snapshot, Rs Cr)

| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|
| AUM (period-end) | 1,20,420 | 1,26,749 | 1,33,412 | 1,40,706 | 1,49,624 |
| Loan assets (period-end) | 1,05,954 | 1,13,059 | 1,17,305 | 1,23,745 | 1,31,162 |
| Interest income | 2,493 | 2,614 | 2,697 | 2,707 | 2,856 |
| Interest expense | 1,606 | 1,658 | 1,734 | 1,762 | 1,888 |
| Net interest income | 887 | 956 | 963 | 945 | 968 |
| Fees & commission income | 58 | 69 | 79 | 94 | 105 |
| Net gain on FV changes | 38 | 28 | 13 | 7 | 23 |
| Sale of services + income on derecognised loans | 18 | 25 | 90 | 83 | 68 |
| Others | 8 | 19 | 8 | 12 | 11 |
| **Net Total Income (NTI)** | 1,009 | 1,097 | 1,153 | 1,141 | 1,175 |
| Operating expenses | 214 | 214 | 219 | 220 | 230 |
| Pre-provisioning operating profit | 795 | 883 | 934 | 921 | 945 |
| Loan losses & provisions | 38 | 50 | 56 | 55 | 16 |
| Profit before exceptional item & tax | 757 | 833 | 878 | 866 | 929 |
| Exceptional item | – | – | 13 | – | – |
| Profit before tax | 757 | 833 | 865 | 866 | 929 |
| Profit after tax | 583 | 643 | 665 | 669 | 715 |
| EPS basic (Rs) | 0.70 | 0.77 | 0.80 | 0.80 | 0.86 |
| Opex to NTI | 21.2% | 19.6% | 19.0% | 19.2% | 19.6% |
| Credit cost (loan loss / avg loan assets, ann.) | 0.15% | 0.18% | 0.19% | 0.19% | 0.05% |
| RoA (ann., on avg loan assets) | 2.3% | 2.3% | 2.3% | 2.3% | 2.3% |
| RoE (ann., on avg equity) | 11.6% | 12.2% | 12.3% | 12.2% | 12.5% |
| GNPA | 0.30% | 0.26% | 0.27% | 0.27% | 0.29% |
| NNPA | 0.13% | 0.12% | 0.11% | 0.11% | 0.12% |
| Stage-3 PCR | 56.25% | 55.64% | 58.76% | 59.78% | 58.53% |
| CRAR | — | — | 22.69% | 22.46% | 21.59% |

Sources: Q1FY27 PPT p.23 (Q1FY26, Q1FY27) & trend charts p.24-25/38; Q2FY26 PPT p.19 (Q2FY26 & H1 detail);
Q3FY26 PPT p.20 (Q3FY26); Q4FY26 PPT p.20 (Q4FY26). The snapshot P&L grouping differs slightly from the audited
statutory P&L on the PL tab (nets some regroupings) — carried as-disclosed for trend visibility.

---

## 8. GUIDANCE & MANAGEMENT COMMENTARY — FY27

### FY27 Management Assessment [Q1FY27 PPT p.42-43, earnings call 29-Jul-2026]

| # | Key indicator | FY26 assessment | FY26 actual | **FY27 assessment** |
|---|---|---|---|---|
| 1 | AUM growth | 21–23% | 23% | **21–23%** |
| 2 | NIM moderation | 15–20 bps | 7 bps | **20–25 bps** |
| 3 | Opex to NTI | 20–21% | 19.7% | **19–20%** |
| 4 | GNPA | 35–40 bps | 27 bps | **30–35 bps** |
| 5 | Credit cost | 15–20 bps | 17 bps | **10–15 bps** |
| 6 | Provision coverage ratio | 50–60% | 59.78% | **50–60%** |
| 7 | Return on assets | 2.0–2.2% | 2.3% | **2.1–2.3%** |
| 8 | Leverage | 5.5–6× | 5.6× | **5.8–6.3×** |
| 9 | Return on equity | 11–12% | 12.1% | **12–13%** |

- Commentary: home-loan industry grew only 9.4% in FY26 (vs 11–12% expected); competitive intensity from banks
  (CASA-funded, lower-priced) "largely unchanged"; portfolio attrition moderating in Q1FY27. Geopolitical factors
  (oil / inflation / volatile money-market borrowing cost) flagged as the swing risk. Stable-rate regime limits
  upward repricing → NIM compression continues; company leans on **Sambhav (near-prime/affordable) up-yield mix**,
  operating leverage (opex/NTI 19–20%) and scale to protect returns.
- **Structural constraint on RoE**: BHFL retains 100% of earnings (nil dividend) but gears the balance sheet only
  slowly, so RoE is stuck ~12–13% despite ~2.3% RoA — leverage of only ~5.6× (D/E 4.8×) vs a bank-like ~8–10×.
  RoE only lifts materially if leverage rises toward the internal 8× threshold or a large dividend / buyback
  begins — neither modelled. This is the mirror image of the parent's guidance corridor.

---

## 9. MODEL FORECAST DRIVERS (FY27E–FY30E) — modelled judgement, calibrated to the above

| Driver | FY27E | FY28E | FY29E | FY30E | Basis |
|---|---:|---:|---:|---:|---|
| Net advances (BS Loans) growth | 22% | 20% | 19% | 18% | FY26A on-book +24.3%; AUM guidance 21–23%, tapering as base compounds |
| Blended yield on avg net advances | 9.15% | 9.00% | 8.90% | 8.85% | FY26A ~9.42%; guided NIM −20–25 bps FY27, then broadly stable |
| Cost of funds — Debt Securities | 7.55% | 7.45% | 7.40% | 7.35% | FY26A ~7.75%; NCD share rising, slight repo-cycle easing |
| Cost of funds — Borrowings-other + deposits | 6.85% | 6.80% | 6.78% | 6.75% | FY26A back-solved 6.83%; NHB refinance share (~10%) at ~6–7% |
| Credit cost (impairment / avg gross advances) | 0.16% | 0.16% | 0.17% | 0.18% | Guidance 10–15 bps; modelled a touch above as the book seasons |
| Opex to NTI | 19.6% | 19.4% | 19.2% | 19.1% | Guidance 19–20%; AI / operating-leverage story |
| Effective tax rate | 22.9% | 23.0% | 23.0% | 23.0% | FY26A 22.88%; s.36(1)(viii) NHB reserve keeps it below the 25.17% statutory |
| Fee & commission income growth | 20% | 16% | 14% | 12% | FY26A +47.7% (big base build on distribution / insurance cross-sell) |
| Income on derecognised (assigned) loans growth | 12% | 10% | 10% | 10% | Volatile P&L swing line; capped by HFC PBC (limited assignment room) |
| Net gain on FV changes (Rs Cr, absolute) | 90 | 95 | 100 | 105 | Small, volatile treasury line held ~flat |
| Sale of services growth | 5% | 5% | 5% | 5% | Assigned-portfolio servicing fee; shrinking line |
| Other operating / other income (% of prior assets) | 0.03% | 0.03% | 0.03% | 0.03% | Negligible |
| Dividend per share | 0 | 0 | 0 | 0 | **BHFL has never paid a dividend** |
| Borrowings / net advances multiple | 0.855× | 0.865× | 0.875× | 0.885× | FY26A 0.838×; re-lever toward pre-IPO ~0.87×, D/E ~5.1→6.1×, within the 5.8–6.3× leverage guidance |
| Other Liab & Provisions (% of net advances) | 0.70% | 0.68% | 0.66% | 0.65% | FY26A 0.74% (assignment-payable timing normalising) |
| Investments (% of total borrowings) | 2.4% | 2.4% | 2.4% | 2.4% | FY26A 2.41% (SLR / LCR liquidity book) |
| Other Assets (% of net advances) | 0.47% | 0.46% | 0.45% | 0.45% | FY26A 0.47% |
| Fixed Assets growth | 8% | 8% | 7% | 7% | Branch / IT capex + lease ROU |
| RWA / total assets multiplier | 0.80× | 0.80× | 0.81× | 0.81× | FY23–FY25 ~0.68–0.71×; FY26A 0.786× post loan-reclassification / mix shift |
| Tier II annual increment (Rs Cr) | 20 | 20 | 20 | 20 | Standard-asset ECL eligible in Tier II, grows with the book |
| Tier I roll | prior + PAT − dividend (= prior + PAT) | | | | Nil dividend → Tier I compounds at the full retained-earnings rate |

No exceptional items forecast. No equity raise modelled (management: CRAR 21.6% at Q1FY27, well above the 15%
minimum). Cash & cash equivalents is the BS balancing plug; CHECK row = 0.00 every forecast year.
