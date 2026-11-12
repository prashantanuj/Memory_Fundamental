# Aptus Value Housing Finance India Ltd — Financial Data Extract

Source of record: **local source PDFs only** — FY2022–FY2026 Annual Reports (standalone + consolidated
Ind‑AS statements and RBI/NHB disclosure notes), the Q1FY26–Q1FY27 quarterly result PDFs, and the
Q1FY27 earnings‑call transcript (01‑Aug‑2026). The quarterly *PPT* decks are image‑only (no extractable
text) — headline quarterly figures are taken from the quarterly *result* PDFs instead.

Aptus reports natively in **₹ Lakhs**. Every hardcode in the build script is restated to **₹ Crore**
(= lakhs ÷ 100). All model tabs are ₹ Crore **except `Ratios`** which is ₹ Million (= ₹ Cr × 10).

---

## 0. THE MODELLING‑BASIS DECISION — CONSOLIDATED IS PRIMARY (deviation from the house standalone default)

Every companion model (Northern Arc, Manappuram, Aadhar, India Shelter, …) is built **standalone‑primary**.
**Aptus is built CONSOLIDATED‑primary** — a deliberate, company‑specific deviation — because:

* Aptus is *"one company with two businesses"* (Chairman, Q1FY27 call): the listed parent
  **Aptus Value Housing Finance India Ltd** (NBFC‑HFC, home loans + quasi‑home/LAP) **plus** its
  **100%** subsidiary **Aptus Finance India Pvt Ltd** (NBFC‑ICC, acquired 18‑Sep‑2015 — business
  loans / LAP to the self‑employed that cannot sit inside the HFC under the NHB principal‑business
  criterion).
* The subsidiary is **not** a stub. FY26 (AOC‑1, AR2026 p349): total assets ₹3,793.90 Cr,
  turnover ₹730.69 Cr, **PAT ₹275.34 Cr**, net worth ₹942.69 Cr. That is **~29% of consolidated PAT**
  and **~28% of the consolidated loan book** — far too large to relegate to a memo (contrast India
  Shelter's dormant sub, or Aadhar's tiny DSA arm).
* **All** company guidance, the investor decks, the AR "Financial Capital" review and the entire
  Q1FY27 earnings call are presented **consolidated**. A standalone model would not reconcile to any
  management number.
* Management will start disclosing **HFC and NBFC separately** in the investor presentation "from
  September 2026 onwards" (Q1FY27 call) — i.e. after this model's source set.

**Standalone is carried as a memo** (PL/BS tabs, Section "Memo: Standalone vs Consolidated").
Intra‑group items eliminated on consolidation: parent's loan to the sub (₹120 Cr o/s FY26, down from
₹340 Cr FY25), interest thereon (₹23.23 Cr FY26), corporate‑guarantee commission (₹0.82 Cr), and the
sub's dividend to the parent. Consolidated PAT ₹942.94 Cr ≈ standalone ₹692.87 Cr + sub ₹275.34 Cr −
~₹25 Cr eliminations.

---

## 1. CONSOLIDATED BALANCE SHEET (₹ Cr; ÷100 from ₹ Lakh)

FY26/FY25: AR2026 p279 (Consolidated Balance Sheet). FY24/FY23: AR2024 p230. FY22 opening: AR2023 p213.

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|--:|
| Cash & cash equivalents | 405.20 | 446.79 | 336.13 | 302.59 | 563.32 |
| Bank balances other than cash | 40.74 | 13.22 | 14.06 | 121.16 | 27.42 |
| Loans (net of ECL) | 5,078.75 | 6,592.31 | 8,528.37 | 10,630.27 | 11,929.52 |
| Investments | 101.65 | 51.47 | 51.47 | 52.92 | 240.15 |
| Other financial assets | 20.55 | 28.36 | 16.11 | 37.73 | 196.11 |
| **Total financial assets** | 5,646.89 | 7,132.15 | 8,946.15 | 11,144.66 | 12,956.52 |
| Current tax assets (net) | 0.00 | 5.09 | 4.02 | 8.20 | 0.00 |
| Deferred tax assets (net) | 22.64 | 19.70 | 25.40 | 22.06 | 0.15 |
| Property, plant & equipment | 3.07 | 3.71 | 5.05 | 7.53 | 8.07 |
| Intangible assets | 0.28 | 0.84 | 1.31 | 1.01 | 1.22 |
| Right‑of‑use assets | 7.60 | 10.72 | 15.56 | 26.16 | 30.02 |
| Other non‑financial assets | 1.50 | 1.76 | 1.68 | 2.24 | 10.50 |
| Assets held for sale | 1.57 | 2.32 | 5.45 | 31.55 | 41.18 |
| **Total non‑financial assets** | 37.15 | 44.13 | 58.47 | 98.74 | 91.14 |
| **TOTAL ASSETS** | **5,684.04** | **7,176.28** | **9,004.61** | **11,243.41** | **13,047.66** |
| Trade payables | 20.47 | 8.74 | 3.47 | 3.55 | 19.79 |
| Debt securities (NCDs) | 410.25 | 390.05 | 289.46 | 1,292.29 | 1,350.49 |
| Borrowings (other than debt securities) | 2,310.38 | 3,396.01 | 4,895.54 | 5,554.55 | 6,523.18 |
| Lease liabilities | 7.80 | 9.76 | 14.62 | 26.24 | 30.10 |
| Other financial liabilities | 20.47 | 21.88 | 20.75 | 33.22 | 35.93 |
| Current tax liabilities (net) | 3.11 | 0.00 | 0.00 | 0.00 | 5.91 |
| Provisions | 4.10 | 4.62 | 7.47 | 7.40 | 15.43 |
| Other non‑financial liabilities | 5.89 | 5.89 | 5.39 | 9.50 | 6.79 |
| Equity share capital (FV ₹2) | 99.38 | 99.61 | 99.78 | 99.96 | 100.15 |
| Other equity | 2,816.78 | 3,239.73 | 3,668.14 | 4,216.69 | 4,959.89 |
| **TOTAL EQUITY** | **2,916.16** | **3,339.33** | **3,767.92** | **4,316.65** | **5,060.04** |

Model BS groups: **Total Borrowings = Debt securities + Borrowings‑other** (no deposits, no
subordinated/perpetual debt — ever). **Other Liabilities & Provisions** = everything else non‑equity
non‑borrowing (trade payables + lease liab + other fin liab + current‑tax + provisions + other
non‑fin) — FY26A ₹113.95 Cr and ties Total Assets to the rupee. **Fixed Assets = PP&E + Intangibles +
ROU**. **Other Assets** = bank‑balances‑other + other‑fin + current‑tax + DTA + other‑non‑fin +
assets‑held‑for‑sale. **Cash & cash equivalents is the FY27E–30E balancing plug** (CHECK row = 0.00).

FY22A PP&E/Intangibles/ROU/other‑non‑fin split is approximate (AR2023 two‑column layout); the
FY22A total non‑financial assets ₹37.15 Cr and Total Assets ₹5,684.04 Cr are exact.

---

## 2. CONSOLIDATED STATEMENT OF PROFIT & LOSS (₹ Cr; ÷100 from ₹ Lakh)

FY26/FY25: AR2026 p280. FY24/FY23: AR2024 p231 (FY23 shown **as restated in AR2024** — Other income
and Impairment each grossed up ~₹4.6 Cr vs AR2023 presentation; PBT/PAT unchanged). FY22: AR2023 p214.

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|--:|
| Interest income | 791.67 | 1,058.40 | 1,319.86 | 1,669.58 | 1,943.80 |
| Fees & commission income | 17.69 | 26.46 | 41.14 | 56.85 | 58.65 |
| Net gain on fair value changes | 5.33 | 8.49 | 4.17 | 7.67 | 17.36 |
| Net gain on derecognition (Direct Assignment upfront) | 0.00 | 0.00 | 0.00 | 16.31 | 172.44 |
| **Total revenue from operations** | 814.68 | 1,093.36 | 1,365.18 | 1,750.41 | 2,192.24 |
| Other income | 25.53 | 40.28 | 51.67 | 47.99 | 53.24 |
| **Total Income** | 840.22 | 1,133.64 | 1,416.84 | 1,798.40 | 2,245.48 |
| Finance costs | 208.59 | 275.91 | 387.86 | 540.51 | 648.45 |
| Impairment on financial instruments (credit cost) | 34.47 | 38.76 | 29.17 | 28.32 | 61.51 |
| Employee benefits expense | 84.36 | 121.31 | 148.92 | 177.06 | 230.48 |
| Depreciation & amortisation | 6.61 | 7.21 | 9.31 | 12.06 | 13.28 |
| Other expenses | 26.17 | 36.72 | 48.43 | 65.61 | 80.61 |
| **Total expenses** | 360.20 | 479.92 | 623.69 | 823.56 | 1,034.33 |
| **Profit before tax** | 480.02 | 653.72 | 793.16 | 974.84 | 1,211.16 |
| Current tax | 115.51 | 147.73 | 186.98 | 220.25 | 246.32 |
| Deferred tax charge / (credit) | (5.63) | 2.98 | (5.72) | 3.34 | 21.90 |
| **Total tax expense** | 109.88 | 150.71 | 181.26 | 223.59 | 268.21 |
| **Profit for the year** | 370.14 | 503.01 | 611.90 | 751.25 | 942.94 |
| Other comprehensive income (net) | (0.12) | (0.12) | 0.06 | (0.01) | (0.03) |
| EPS — basic (₹, FV ₹2) | 7.58 | 10.11 | 12.27 | 15.04 | 18.84 |
| EPS — diluted (₹) | — | 10.08 | 12.21 | 15.01 | 18.84 |

PPOP, PBT and PAT are **computed** in the model from the hardcoded line items and cross‑checked against
the reported subtotals (memo rows) — tie is exact to ≤ ₹0.01 Cr of 2‑dp rounding.
Company "PPOP" (deck, AR2026 p8/p21): FY25 ₹975 Cr, FY26 ₹1,211 Cr — carried as a memo row.
Company "Net Income Margin" (deck): FY25 ₹1,258 Cr, FY26 ₹1,597 Cr (= Total Income − Finance costs;
i.e. incl. DA‑upfront + FV + other income) — a different grouping from the model's NII.

**FY26 employee cost** carries a one‑time gratuity plan‑amendment (New Labour Codes past‑service cost
₹3.74 Cr + current‑service‑cost step‑up) booked inside "Employee benefits expense" — **not** broken out
as an exceptional (too small; ~₹5–6 Cr). No exceptional items in any year — the model has **no
exceptional‑item row**.

---

## 3. SEGMENT / YIELD & FUNDING PROFILE

**No Ind AS 108 segments.** AR2026 note 32/41: *"the Company has identified a single business
segment … there are no separate reportable segments in accordance with Ind AS 108."* → the model uses
a single **blended‑yield build** (drives PL Interest Income FY27E–30E) + a two‑instrument
**cost‑of‑funds build** (drives PL Finance Costs), each calibrated to reproduce the audited P&L to
~100% for FY23A–FY26A — the same method as the PNB Housing / India Shelter / Aadhar single‑segment
models.

### 3a. Company‑disclosed yield / CoB / spread / NIM — 6‑year (AR2026 p21, consolidated basis)

| | FY22 | FY23 | FY24 | FY25 | FY26 |
|---|--:|--:|--:|--:|--:|
| Yield on Advances (%) | 16.9 | 17.0 | 17.3 | 17.4 | 17.2 |
| Cost of Borrowings (%) | 7.7 | 8.1 | 8.6 | 8.7 | 8.3 |
| Net Interest Spread (%) | 9.2 | 8.9 | 8.7 | 8.7 | 8.9 |
| NIM to Average Assets (%) | 13.7 | 13.9 | 13.4 | 13.0 | 13.3 |
| Opex to Assets (%) | 2.53 | 2.75 | 2.70 | ~2.7 | ~2.7 |
| ROA (PAT) (%) | 8.01 | 8.44 | 8.00 | 7.7 | 7.9 |
| ROE (%) | 14.45 | 16.34 | 17.25 | 18.8 | 20.1 |

CoB fell 40 bps FY25→FY26 on the **AA (Stable)** rating upgrade (from AA‑) by both ICRA and CARE in
FY26. 80% of customers self‑employed → pricing power; spread resilient 8.7–9.2% across the rate cycle.

### 3b. Model blended‑yield calibration (on AVERAGE net advances = BS Loans)

Implied yields (Interest income ÷ avg net advances): FY23A 18.14% · FY24A 17.46% · FY25A 17.43% ·
FY26A 17.23%. (Runs ~40–110 bps above the company "yield on advances" metric because the model works
off the *average net‑of‑ECL carrying* book vs the company's period‑end gross‑AUM basis.)
FY27E–30E held ~17.0% → ~16.4%: gentle compression as management "rationalises pricing of certain
lending segments" (Q1FY27 call) offset by rising average ticket size and the AA‑rating CoB benefit
protecting spread.

### 3c. Model cost‑of‑funds calibration (two instruments: Debt Securities / Borrowings‑other)

Blended CoF (Finance costs ÷ avg total borrowings): FY23A 8.48% · FY24A 8.65% · FY25A 8.98% ·
FY26A 8.81%. Debt‑Securities (NCD) rate set ~8.7–9.0%; Borrowings‑other rate back‑solved to reproduce
the audited Finance Costs to ~100%. FY27E–30E glide ~10–20 bps/yr lower — incremental CoB 8.0%
(Q1FY27 call), fresh NHB refinance applied for ₹500 Cr at effective ~7.9%, undrawn bank sanctions
7.9–8.25%, 66% of borrowings floating (35% repo‑linked, 31% MCLR‑linked).

### 3d. Borrowing mix (consolidated, Jun‑26 [Q1FY27 call] / Mar‑26 [AR2026 p60])

| | Banks | NHB | NCD | Securitisation + DA |
|---|--:|--:|--:|--:|
| Mar‑26 | 57% | 9% | 16% | 18% |
| Jun‑26 | 60% | ~8% | 14% | 18% |

Q1FY27 raised ~₹876 Cr (term loans + securitisation + DA). Total liquidity Jun‑26 ₹1,933 Cr incl.
₹1,257 Cr un‑availed bank sanctions; positive ALM across all buckets.

---

## 4. DISBURSEMENTS · AUM · FRANCHISE (consolidated)

AR2024 p37 "Financial Highlights" (FY20–FY24) + AR2026 p8 KPI page (FY25–FY26) + Q1FY27 call.

| | FY20 | FY21 | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY27 |
|---|--:|--:|--:|--:|--:|--:|--:|--:|
| Gross AUM (₹ Cr) | 3,183 | 4,068 | 5,180 | 6,738 | 8,722 | 10,865 | 13,107 | 13,648 |
| Disbursements (₹ Cr) | 1,280 | 1,298 | 1,641 | 2,395 | 3,127 | 3,604 | 4,009 | 1,053 |
| Branches (nos.) | 175 | 190 | 208 | 231 | 262 | 300 | 339 | 372 |
| Employees (nos.) | — | — | ~1,400 | — | ~2,900 | 3,351 | 3,807 | — |
| Customers (nos.) | 43,987 | 58,069 | 83,565 | 1,07,146 | 1,33,499 | 1,61,597 | 1,87,889 | ~2,00,000 |

AUM 5‑yr CAGR (FY21–FY26) ~26%; PAT 5‑yr CAGR ~29%. On‑book net advances FY26 ₹11,929.52 Cr → the
**AUM‑vs‑BS gap ₹1,177 Cr** (FY26) is the off‑book direct‑assignment / securitisation pool; Q1FY27 the
gap was ₹957 Cr (= AUM ₹13,648 − on‑book ₹12,691; also reduced by ECL provision + unrecognised
processing fees). Q1FY27 disbursements +36% YoY (July +25% YoY). 6 states + 1 UT (TN 92 branches,
AP 124, Telangana 68, Karnataka 36, Maharashtra & Odisha 19 new). 1,000 connectors across 333
branches (8% of Q1FY27 disbursement). Aptus **exited the sub‑₹7 lakh ticket** from ~Jul‑2025.

---

## 5. ASSET QUALITY (consolidated)

### 5a. GNPA / NNPA / PCR

| | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY27 |
|---|--:|--:|--:|--:|--:|--:|
| GNPA (%, company) | 1.19 | 1.15 | 1.07 | 1.19 | 1.52 | 1.70 |
| NNPA (%, company) | 0.88 | 0.86 | 0.80 | ~0.90 | 1.15 | 1.29 |
| Stage‑3 PCR (%) | — | 25.6 | 25.7 | 25.7 | 25.4 | ~25 |
| 30+ DPD (%) | — | — | — | — | 6.21 | 6.87 |

**PCR is a structurally low ~25%** — 100% of Stage 3 is secured by residential/commercial mortgage
(LTV at origination well below 50%), so the ECL only covers the post‑realisation shortfall. **Do NOT
"fix" this** — it mirrors the India Shelter / Muthoot‑gold collateral logic; contrast a bank's ~70%.

FY26/Q1FY27 uptick is the **NBFC (subsidiary) book**: Q1FY27 credit cost — HFC 0.24% (in line with
HFC peers), NBFC 1.4%. Blended collection efficiency 98.52% (HFC ~99.5%, NBFC ~97.5%). Management
attributes the Jun‑26 spike to a month‑end timing miss in the NBFC that reversed in July;
"consolidated asset quality should be assessed in the context of the portfolio mix."

### 5b. Consolidated Ind‑AS Stage table (gross carrying / loss allowance, ₹ Cr)

AR2026 p333/p334 (FY26/FY25); AR2024 p233 (FY24/FY23).

| | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Stage 1 (0–30 DPD) gross | 6,268.19 | 8,092.79 | 10,092.38 | 11,251.94 |
| Stage 2 (31–90) gross | 317.97 | 429.69 | 509.78 | 613.76 |
| Stage 3 (90+) gross | 76.94 | 91.56 | 128.65 | 188.66 |
| **Total gross carrying** | 6,663.10 | 8,614.04 | 10,730.81 | 12,054.36 |
| Stage 1 ECL | 37.26 | 37.68 | 45.51 | 32.66 |
| Stage 2 ECL | 13.81 | 24.46 | 21.94 | 44.31 |
| Stage 3 ECL | 19.73 | 23.53 | 33.08 | 47.88 |
| **Total ECL** | 70.79 | 85.67 | 100.54 | 124.84 |
| Loan mix — Housing : LAP/non‑housing | 56 : 44 | 53 : 47 | 52 : 48 | 50 : 50 |

Consol GNPA on gross carrying: FY23 1.15% · FY24 1.06% · FY25 1.20% · FY26 1.57%. Total ECL / gross:
FY23 1.06% · FY24 0.99% · FY25 0.94% · FY26 1.04%. Stage 1 ECL was *drawn down* (0.30%→~0.24% of
Stage 1) as repayment behaviour improved; Stage 2 coverage raised as Stage 2 grew — Q1FY27 call.
Aggressive **write‑off at 500+ DPD** (≈530): drives the low ~20% effective tax rate (write‑offs are
tax‑deductible) and means credit cost is mostly write‑off, not incremental provision.

### 5c. Standalone (HFC parent) asset quality — memo

Standalone GNPA (₹ Cr, note 46.23): FY23 60.56 → FY24 72.14 → FY25 92.18 → FY26 112.51.
Standalone NNPA / net advances: FY24 0.78% · FY25 0.88% · FY26 0.96%. Standalone Stage‑3 PCR
~25.6% (FY26 ₹28.77 Cr ÷ ₹112.51 Cr). No RBI/NHB asset‑classification divergence disclosed; no
restructured book of any size; no gold / share collateral.

---

## 6. CAPITAL ADEQUACY (regulatory — HFC parent basis; the only CRAR Aptus discloses)

AR2026 p229/p328 (identical figures in the standalone RBI note and the consolidated section — RBI
CRAR for an HFC is a **standalone regulatory** computation). AR2024 p107 note 46.2.

| ₹ Cr | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Tier I capital | 2,956.71 | 3,258.38 | 3,600.24 | 4,113.26 |
| Tier II capital | 30.23 | 26.47 | 11.88 | 0.00 |
| **Total capital** | 2,986.94 | 3,284.85 | 3,612.12 | 4,113.26 |
| Risk‑weighted assets | 3,860.10 | 4,498.08 | 5,065.31 | 5,790.26 |
| CRAR — Tier I (%) | 76.60 | 72.44 | 71.08 | 71.04 |
| CRAR — Tier II (%) | 0.78 | 0.59 | 0.23 | 0.00 |
| **CRAR (%)** | **77.38** | **73.03** | **71.31** | **71.04** |

RWA for FY23A/FY24A is **derived** (= Total capital ÷ CRAR); FY25A/FY26A RWA is **disclosed**
(₹5,06,531 / ₹5,79,026 lakh, AR2026 p229). CRAR is **>4× the 15% RBI minimum** (RBI HFC Directions,
2025; NHB registration; HFCs may borrow up to 12× NOF). Tier II is only eligible standard‑asset ECL
(no sub‑debt / no perpetual debt ever). **No equity raised since the Aug‑2021 IPO** — net‑worth growth
is 100% internally generated. Management (AR2026 p22 + Q1FY27 call): "22–24% AUM growth guidance for
FY27 **without near‑term equity raising**."

**Forecast (FY27E–30E):** regulatory Tier I rolled forward = prior + consolidated PAT − dividends
(a mild *overstatement* vs the parent‑only figure, since ~29% of PAT is earned in the sub and does not
flow to parent NOF until up‑streamed — flagged; immaterial to any conclusion at a 71% starting CRAR).
RWA grows with a multiplier of Total Assets (~0.45–0.50×). Model CRAR eases from 71% toward ~45–48%
by FY30E on modest re‑levering — still ~3× the RBI minimum, so **no raise is modelled**.

---

## 7. QUARTERLY TREND (consolidated, ₹ Cr) — from the quarterly RESULT PDFs

Q2FY26/Q3FY26 impairment is derived (Total expenses less the four disclosed expense lines).

| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|--:|--:|--:|--:|--:|
| Interest income | 469.53 | 472.71 | 488.48 | 513.07 | 529.16 |
| Fees & commission | 13.48 | 15.13 | 14.89 | 15.14 | 16.48 |
| Net gain on FV changes | 5.68 | — | — | 2.56 | 5.65 |
| Net gain on derecognition (DA) | 43.56 | — | — | 31.57 | 48.997 |
| Total revenue from operations | 520.26 | 544.04 | 553.60 | 574.34 | 600.29 |
| Other income | 9.88 | — | — | 18.78 | 10.37 |
| **Total Income** | 530.14 | 553.69 | 568.53 | 593.12 | 610.65 |
| Finance costs | 160.43 | 165.01 | 162.49 | 160.51 | 169.68 |
| Impairment (credit cost) | 10.59 | 18.09 | 16.90 | 15.93 | 21.49 |
| Employee benefits | 50.44 | 53.06 | 64.88 | 62.10 | 64.01 |
| Depreciation | 3.13 | 3.20 | 3.38 | 3.57 | 3.49 |
| Other expenses | 20.01 | 20.06 | 17.09 | 23.45 | 22.90 |
| **Total expenses** | 244.60 | 259.42 | 264.75 | 265.56 | 281.56 |
| **Profit before tax** | 285.55 | 294.26 | 303.78 | 327.56 | 329.09 |
| Total tax | 66.30 | 67.71 | 67.59 | 66.61 | 68.15 |
| **Profit after tax** | 219.25 | 226.55 | 236.19 | 260.95 | 260.94 |
| EPS — basic (₹) | 4.39 | 4.54 | 4.72 | 5.22 | 5.21 |
| GNPA (%) | 1.49 | — | — | 1.52 | 1.70 |
| 30+ DPD (%) | — | — | — | 6.21 | 6.87 |
| CRAR (%) | — | — | — | 71.04 | ~71 |

Q1FY27 PAT +19% YoY; AUM +21% YoY to ₹13,648 Cr; disbursements +36% YoY to ₹1,053 Cr; spread 9%
(CoB 8%); NIM 13%; opex/AUM 2.7%; ROA 7.8%; ROE 20.4%.

---

## 8. DIVIDEND HISTORY

Standalone retained‑earnings movement (AR2026 p215; AR2024 p92; AR2023 p133 — dividend *paid* during
the year, ₹ Cr): FY22A **0.00** · FY23A **99.60** · FY24A **199.40** · FY25A **224.68** · FY26A
**225.08**. On ~49.7–50.1 Cr shares (FV ₹2) → **DPS ≈ ₹0 / 2.00 / 4.00 / 4.50 / 4.50**. FY26 = two
interim dividends, no final (AR2026 p60). NHB Act s.29C requires ≥20% of net profit to Special Reserve
*before* any dividend. Payout on **consolidated** PAT: FY23 19.8% · FY24 32.6% · FY25 29.9% · FY26
23.9% (on standalone PAT FY26 32.5%). **Forecast DPS ₹5.00 → ₹6.50**, payout held ~26–30% of consol
PAT (a modest step‑up; Aptus is deeply over‑capitalised and generates far more capital than it can
deploy at 22–24% growth).

---

## 9. FY27 GUIDANCE (Q1FY27 earnings call, 01‑Aug‑2026) — drives the FY27E–30E assumption rows

| Driver | Guidance | Model FY27E–30E |
|---|---|---|
| AUM growth | **22–24%** ("firm … medium‑term") | Net advances +22% → +19% |
| Gross spread | **~9%**, stable; CoB → 8% | Blended yield 17.0%→16.4%, CoF glide −10/20 bps/yr |
| NIM (to assets) | **~13%** | Output ~13% (model) |
| Opex / AUM | **2.6–2.8%** (Q1 2.7%) | Cost‑to‑NTI target ~33–35% ≈ opex/AUM ~2.7% |
| Credit cost | **0.5% ± 10 bps** for FY27 (Q1 ~0.6%) | 0.55%→0.45% of avg gross advances |
| Effective tax | ~20% (write‑off‑driven, "will continue") | 20.5%→21.5% |
| Branch adds | **60–70 in FY27** (33 in Q1) | +55 / 50 / 45 / 40 per year |
| ROA / ROE | RoA ~7.8–7.9% · **RoE >20%** | Output RoA ~7%, RoE ~17–18% (drifts as book re‑levers off the cash‑heavy base) |
| DA upfront margin | **12–15%** of off‑book (from ~23% now, was ~40%) | DA income growth muted / declining |
| Capital | No near‑term equity raise | No raise modelled; CRAR 71%→~46% |
| Product | Evaluating new lending products **in the NBFC only** (won't touch HFC principal‑business criterion / ROA / ROE) | Not separately modelled |

---

## 10. MARKET / GOVERNANCE REFERENCE

* **BSE 543335 / NSE APTUS.** FV **₹2** (no split or bonus in the FY22–FY26 window). CIN
  L65922TN2009PLC073881. Registered office Chennai. IPO Aug‑2021.
* Promoter: **M. Anandan** (Executive Chairman, ex‑Cholamandalam) + promoter group hold **23.9%**
  (AR2026 p4). Large institutional holders historically include WestBridge/Westbridge AIF, Malabar,
  Steadview, chess/Madison — not in the source PDFs at position level; not modelled.
* MD: **P. Balaji**. Executive Director & CBO: **C.T. Manoharan**. CFO: **Sanjay Mittal**.
* Regulator: **Reserve Bank of India** (NBFC‑HFC; RBI HFC Directions, 2025); registered with NHB;
  non‑deposit‑taking.
* Credit rating (Mar‑26): **ICRA AA (Stable)** and **CARE AA (Stable)** — both upgraded from AA‑ in
  FY26 (AR2026 p60).
* One subsidiary: **Aptus Finance India Pvt Ltd** — 100%, NBFC‑ICC, acquired 18‑Sep‑2015.

---

## 11. VERIFICATION CHECKLIST (run after every build with the `formulas` engine)

`ExcelModel().loads(...).finish().calculate()` — confirm:
1. `BS!CHECK` row = 0.00 for every FY27E–FY30E column (historical ±0.01 rounding shows 0).
2. Zero Excel error values anywhere in the workbook.
3. Historical **EPS** ties to the filings: 7.58 / 10.11 / 12.27 / 15.04 / 18.84 (consol basic, FV ₹2).
4. Historical **PBT / PAT** computed rows tie to the reported memo rows (≤ ₹0.01 Cr).
5. Model **Net Total Income** (NII + non-interest income) ties the company deck "Net Income Margin":
   FY25A 1,258 · FY26A 1,597 (model 1,257.89 / 1,597.04). Reported gross Total Income (II + fees + FV +
   DA + other income) = 1,133.64 / 1,416.84 / 1,798.40 / 2,245.48 and is reproduced by summing the
   hardcoded PL line items.
6. **BS** each historical column ties to reported **Total Assets** (7,176.28 / 9,004.61 / 11,243.41 /
   13,047.66) to the rupee.
7. **CRAR** model row reproduces the reported CRAR (77.38 / 73.03 / 71.31 / 71.04%).
8. Segment Profile yield & CoF calibration ratio 99.9–100.1% for FY23A–FY26A.
9. `formulas` key format: `'[Aptus Value Housing Finance - Financial Model.xlsx]SHEETNAME'!A1`
   (filename original case, sheet name UPPERCASED).
