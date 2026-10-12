# Tata Capital Ltd — Financial Data Extract

Source documentation for **`build_tatacap_model.py`** / **`Tata Capital Ltd - Financial Model.xlsx`**.
Built **09-Sep-2026**, following the house NBFC-model pattern (Northern Arc / Manappuram reference build).

All figures **Rs Crore**, **standalone**, **Ind-AS**, unless stated. Ratios tab only is Rs Million (= Rs Cr × 10).
NSE: **TATACAP** / BSE: **544574**. Listed 13-Oct-2025.

---

## 0. The entity & TWO mergers — why the column basis is what it is

Tata Capital's reporting entity changed **twice** across the model window. This is a Piramal-class
reconstruction; column B (FY23A) is a partial-restatement "skeleton+" column.

1. **TCFSL + TCCL → TCL** (common control, pooling of interests).
   - TCL was a **Systemically Important Core Investment Company (CIC)** — a pure holding company —
     until this scheme. Erstwhile **Tata Capital Financial Services Ltd (TCFSL)** (the wholly-owned
     NBFC-ICC / Upper-Layer operating company) and **Tata Cleantech Capital Ltd (TCCL)** were
     **amalgamated into TCL**. **Appointed Date 1-Apr-2023; Effective Date 1-Jan-2024.** TCL
     surrendered its CIC CoR, took an NBFC-ICC CoR, and **continues as an Upper Layer NBFC (NBFC-UL)**.
     [AR2024 Board Report p.~1746-1766; Note 49]
   - Common control ⇒ pooling ⇒ **FY23 comparative in AR2024 restated** on the merged basis for the
     P&L and Balance Sheet. **BUT the RBI-format disclosures (CRAR, IRACP/stage-wise asset quality)
     for FY23 were NOT restated** — they still show the erstwhile CIC parent (CRAR **64.34%\***, stage-1
     gross Rs 453.72 Cr only). So FY23A P&L/BS are usable; FY23A asset-quality & capital-adequacy
     rows are left **n/a (flagged)**.

2. **TMFL → TCL** (NOT common control — Ind AS 103 acquisition accounting).
   - **Tata Motors Finance Ltd (TMFL)** (Tata Motors' captive CV/PV financier) **amalgamated into TCL**.
     Board approved 4-Jun-2024; **Appointed Date 1-Apr-2024; Effective 8-May-2025.** Share-exchange
     ratio **37 TCL shares (Rs 10) per 100 TMFL shares** → **18,38,67,495 TCL shares** issued to
     TMF Holdings. [AR2026 Note 56 / SHARE CAPITAL p.~2575; Note on business combination]
   - Not common control ⇒ **prior periods NOT restated**. FY25 onward includes TMFL; **FY24 does not**.
     ⇒ **FY24A → FY25A is a basis change** (≈ Rs 30-35k Cr of stressed CV/PV book + its elevated
     credit cost enter in FY25A). Acquired loans carried at fair value (Ind AS 103); LMS still at
     original carrying value, so write-offs run partly "outside" the P&L impairment line
     (Rs 470.64 Cr extra FY26, Rs 619.42 Cr FY25 written off against acquired-loan FV adjustment).

3. **IPO** — fresh issue **21,00,00,000** shares + OFS 26,58,24,280 (Tata Sons + IFC) @ **Rs 326**
   (Rs 10 FV + Rs 316 premium); total issue **Rs 15,512 Cr** (4th-largest Indian IPO at the time);
   opened 6-Oct-2025, listed 13-Oct-2025. RBI-mandated listing for NBFC-UL (short extension granted).
   Also a **rights issue** 5,10,74,292 shares @ Rs 343 on 18-Jul-2025 (≈ Rs 1,752 Cr).
   FY26 share-capital additions total **44,49,41,787** shares (Rs 444.94 Cr FV).

**Column map:** B = **FY23A** (merged TCFSL+TCCL+TCL, restated P&L/BS; AQ/CRAR n/a) ·
C = **FY24A** (merged, pre-TMFL) · D = **FY25A** (+ TMFL from 1-Apr-24 — *basis change*) ·
E = **FY26A** (fully merged, post-IPO/rights) · F–I = **FY27E–FY30E** (forecast).

**Modelling basis = STANDALONE** (house default). The one material subsidiary **Tata Capital
Housing Finance Ltd (TCHFL)**, ~100%-owned, is a **memo** (Quarterly tab + Segment Profile). This is
*not* an Aptus/Piramal-style consolidated exception: TCL standalone is itself the RBI-regulated
NBFC-UL, a complete large NBFC (~63% of consol AUM, ~66% of consol PAT FY26), with 4 full years of
audited standalone detail. All investor-PPT **headline KPIs are consolidated** — flagged throughout
where they diverge from the standalone model output (standalone GNPA ~2.6% vs consol 2.0%, etc.).

---

## 1. Standalone P&L (Rs Cr)

| Line | FY23A | FY24A | FY25A | FY26A | Source |
|---|---|---|---|---|---|
| Interest income | 8,276.39 | 11,513.89 | 19,203.46 | 20,704.19 | AR24 p319; AR25 p339; AR26 p176 (Note 24) |
| Dividend income | 79.49 | 122.86 | 85.80 | 158.69 | |
| Rental income | 278.71 | 209.18 | 286.89 | 464.80 | Note 25 (operating-lease + branch co-share) |
| Fees & commission income | 434.05 | 712.45 | 1,231.80 | 1,314.50 | Note 26 (FY25 per AR26 restate; AR25 showed 1,233.81) |
| Net gain on FV changes | 1,102.33 | 177.67 | 335.74 | 224.62 | Note 27 |
| Net gain on derecognition (at cost) | – | 553.80 | 539.73 | 2.53 | investment measured at cost |
| Net gain on derecognition (amortised-cost fin instr) | – | – | 200.87 | 182.17 | assignment/securitisation |
| **Total Revenue from operations** | 10,170.97 | 13,289.85 | 21,884.29 | 23,051.50 | (FY25 per AR26) |
| Other income | 3.00 | 19.26 | 55.79 | 37.88 | Note 28 |
| **Total Income** | 10,173.97 | 13,309.11 | 21,940.08 | 23,089.38 | |
| Finance costs | 4,557.38 | 6,645.67 | 10,889.48 | 11,022.86 | Note 29 (FY26: borr 6,086.74 + debt-sec 4,221.32 + sub 658.97 + lease 23.17 + other 32.66) |
| Impairment on financial instruments | 552.01 | 748.45 | 3,071.63 | 2,951.39 | Note 31 (FY26: S3&POCI 595.36 + write-off-net-recov 2,413.19 + S1&2 (64.76) + inv 2.98 + deriv 6.79 + TR (2.17)) |
| Employee benefit expenses | 969.21 | 1,385.37 | 2,327.79 | 2,253.01 | Note 30 (FY25 per AR26; AR25 showed 2,327.16) |
| Depreciation, amortisation & impairment | 197.93 | 243.67 | 340.42 | 483.10 | Note 11 |
| Other expenses | 848.13 | 1,077.32 | 1,935.38 | 2,085.51 | Note 32 (FY25 per AR26; AR25 showed 1,936.01) |
| **Total expenses** | 7,124.66 | 10,100.48 | 18,564.70 | 18,795.87 | |
| **PBT before exceptional** | 3,049.31 | 3,208.63 | 3,375.38 | 4,293.51 | |
| Exceptional items [charge/(credit)] | – | – | – | **36.15** | AR26 Note 56 — one-time New Labour Codes past-service cost |
| **PBT** | 3,049.31 | 3,208.63 | 3,375.38 | 4,257.36 | |
| Current tax | 801.33 | 786.58 | 758.52 | 1,089.35 | |
| Deferred tax | (73.12) | (70.40) | 22.58 | (33.13) | |
| **Total tax** | 728.21 | 716.18 | 781.10 | 1,056.22 | |
| **PAT** | **2,321.10** | **2,492.45** | **2,594.28** | **3,201.14** | |
| OCI | 1,849.10 | 265.29 | (187.46) | 189.37 | FY23 OCI dominated by Rs 2,326.51 Cr FVTOCI equity gain |
| **EPS — basic & diluted (Rs, FV 10)** | 6.47 | 6.78 | 6.60 | 7.77 | Note 33 |
| Wtd-avg shares — Basic (Cr) | 358.89 | 367.65 | 393.19 | 411.99 | Note 33 |

**Consolidated cross-check (as reported):** Total income FY25 28,369.87 / FY26 31,582.62;
PAT (owners) FY25 3,655.02 / FY26 4,890.91; consol Basic EPS FY25 9.32 / FY26 11.76.
Consol PPT P&L (incl. Motor Finance): NII FY25 10,694 → FY26 12,667; Net total income 12,978 → 15,597;
Opex 5,404 → 5,973; PPOP 7,574 → 9,624; provisions 2,806 → 3,023; PBT 4,768 → 6,602;
PAT ex-non-recurring 3,542 → 4,879. Cost-to-income 41.6% → 38.3%; credit cost 1.4% → 1.2%;
RoA 1.7% → 2.0%; RoE 12.3% → 12.9%.

**Dividend:** **NIL FY23A–FY25A.** First-ever dividend **FY26A: Re 0.57/share** (final), ~7.56%
standalone payout. 45-IC reserve transfer Rs 631.20 Cr FY26 (Rs 631.20 also FY25 order of magnitude).
Model: 0% payout FY27E, ~10% FY28E–30E (nascent policy — judgement call).

---

## 2. Standalone Balance Sheet (Rs Cr)

| Line | FY23A | FY24A | FY25A | FY26A | Source |
|---|---|---|---|---|---|
| Cash & cash equivalents | 2,265.99 | 4,886.95 | 6,546.72 | 2,911.55 | AR24 p317; AR25 p337; AR26 p175 |
| Bank balances other | 237.77 | 98.33 | 670.26 | 3.30 | (AR25 FY25 795.14 pre-AR26-restate) |
| Derivative fin. instr. (asset) | 184.45 | 192.44 | 473.13 | 2,170.57 | FY26 large — cross-currency-swap MTM on the USD book |
| Trade + other receivables | 53.27 | 129.70 | 96.92 | 147.90 | |
| **Loans (net)** | **80,390.34** | **1,06,436.92** | **1,55,623.56** | **1,84,474.77** | Note 7 |
| Investments | 12,009.68 | 9,492.97 | 11,500.66 | 11,239.92 | Note 8 (mostly equity in subs/JV/assoc + treasury G-sec/MF) |
| Other financial assets | 356.40 | 449.43 | 957.63 | 1,114.48 | Note 9 (incl. EIS on assignment) |
| Non-financial assets (total) | 1,303.70 | 2,026.37 | 4,223.06 | 4,829.07 | curr-tax, **DTA** (1,410.36 FY26), PP&E (2,084.74), CWIP, intangibles, ROU, other |
| **Total Assets** | **96,801.60** | **1,23,713.11** | **1,80,091.94** | **2,06,891.56** | (FY25 per AR26; AR25 showed 1,80,237.27) |
| Debt securities | 35,088.16 | 39,065.71 | 51,807.61 | 56,403.63 | Note 14 (FY26: priv NCD 42,691.92 + public NCD 725.33 + unsec NCD 2,026.43 + CP 7,153.37 + MTN 3,806.58) |
| Borrowings (other than debt sec.) | 37,738.40 | 54,687.05 | 87,204.94 | 97,675.26 | Note 15 (FY26: bank TL 51,846.50 + ECB-bank 22,266.70 + TL-others 13,136.28 + ECB-others 591.65 + unsec bank TL 677.01 + WCDL 8,118.41 + ICD 1,038.71) |
| Subordinated liabilities | 5,920.63 | 7,161.55 | 8,325.37 | 7,489.49 | Note 16 (FY26: sub-NCD 6,553.95 + perpetual-NCD 714.73 + CRPS 220.81) |
| Lease liabilities | 133.39 | 210.47 | 312.00 | 281.08 | |
| **Borrowings (model total, incl. lease)** | **78,880.58** | **1,01,124.78** | **1,47,649.92** | **1,61,849.46** | ex-lease: 78,747.19 / 1,00,914.31 / 1,47,337.92 / 1,61,568.38 |
| Other liabilities & provisions (model) | ~2,050 | ~2,050 | 2,240.55 | 3,657.60 | deriv-liab + trade payables + other fin liab + curr-tax-liab + provisions + other non-fin |
| Equity share capital | 3,560.12 | 3,746.41 | 3,799.93 | 4,244.87 | Note 21 — FV Rs 10; period-end shares 356.01 / 374.64 / 379.99 / **424.49** Cr |
| Shares pending for issuance | 71.65 | – | 4,162.76 | – | FY25 = TMFL merger consideration (issued FY26) |
| Instruments entirely equity in nature | – | – | 1,808.00 | 1,203.00 | perpetual debt classified as equity (PDI) |
| Other equity | 11,109.71 | 15,706.01 | 18,182.83 | 33,564.72 | (FY25 per AR26; AR25 showed 18,328.15) |
| **Net Worth (model = share cap + shares-pending + PDI + other equity)** | **14,741.48** | **19,452.42** | **27,953.52** | **39,012.59** | ties to reported Total Equity |

Model summary lines: **Cash & Bank is the balancing plug** for FY27E–30E → CHECK = 0.00.
FY24A/FY25A/FY26A tie to reported Total Assets to the rupee (FY25 on AR26 restated basis).
FY23A ties by construction.

Company-quoted **D/E** (consol, PPT): 6.3x (Q4FY24) → 5.1x (Q3FY26, post-IPO) → 5.3x (Q4FY26/Q1FY27).
Consolidated **Total Borrowings**: Mar-23 86,220 → Mar-24 1,13,336 → Mar-25 2,08,415 → Mar-26 2,35,977
→ Jun-26 2,45,487 Cr. Consol **Net Worth** (owners) Mar-26 45,861 Cr (+ NCI 1,246).

---

## 3. Asset Quality — standalone on-book loans, Ind-AS Stage 1/2/3 gross (Rs Cr)

RBI IRACP-comparison tables [AR24 p497 (FY23\*/FY24); AR25 p531/536 (FY24/FY25); AR26 p330-331 (FY25/FY26)].
**FY23A\* = CIC parent only (Stage-1 gross Rs 453.72 Cr) — NOT restated for the merger → model shows n/a.**

| | FY24A (Mar-24) | FY25A (Mar-25) | FY26A (Mar-26) |
|---|---|---|---|
| Stage 1 gross | 1,05,675.51 | 1,52,592.47 | 1,81,132.11 |
| Stage 2 gross | 1,719.49 | 3,360.33 | 2,970.90 |
| Stage 3 gross (GNPA) | 1,870.42 | 3,721.75 | 4,925.89 |
| **Total gross (ex EIR)** | **1,09,265.42** | **1,59,674.55** | **1,89,028.90** |
| Loss allowance — Stage 1 & 2 | 1,166.68 | 1,683.26 | 1,595.98 |
| Loss allowance — Stage 3 | 1,465.93 | 2,181.00 | 2,776.36 |
| **GNPA %** (S3 gross / total gross) | 1.71% | 2.33% | 2.61% |
| **NNPA %** (S3 net / net loans, Reg-52) | 0.37% | 0.98% | 1.15% |
| **PCR %** (S3 allowance / S3 gross) | 78.4% | 58.6% | 56.4% |
| Credit cost % (PL impairment / avg gross loans) | ~0.79% | ~2.29%† | ~1.62% |

† FY25A credit-cost spike = TMFL stressed CV/PV book entering + its front-loaded ECL. Standalone
GNPA (2.6% FY26) sits **above** the company-reported **consolidated** GNPA (2.03%) because the
low-NPA TCHFL home-loan book (~0.7% GNPA) dilutes the consolidated ratio and Motor Finance
(~8% GNPA) is the standalone drag ("1.5% GNPA / 0.5% NNPA excluding Motor Finance", Q1FY27).

**Consolidated asset quality (PPT, incl. Motor Finance):** GNPA 2.1%→2.2%→2.2%→2.0%→1.9%
(Jun-25→Jun-26); NNPA 1.0%→0.8%; PCR (S3) 53.9%→56.9%. Total provisions Rs 4,639→5,148 Cr.
Motor Finance GNPA 5.9%→7.9%, PCR 32%→37%. Retail-ex-MF GNPA 2.3%, Home loans 0.7%, SME 0.6%,
Corporate 0.1%.

---

## 4. Capital Adequacy — standalone (RBI Scale-Based Regulation)

| | FY23A\* | FY24A | FY25A | FY26A | Source |
|---|---|---|---|---|---|
| CRAR (%) | 64.34\* | 16.72% | 16.80% | **18.96%** | AR24 p~37513; AR25 p41984; AR26 p331 (FY25 per AR26 restate; AR25 showed 16.91%) |
| Tier I (%) | NA | 11.86% | 12.69% | 15.85% | |
| Tier II (%) | NA | 4.86% | 4.11% | 3.11% | |

\* FY23A = erstwhile CIC parent basis — **not comparable**; model shows n/a and rolls the ratio
forward only from FY24A. RBI minimum CRAR for NBFC-UL = **15%**; management targets **200–250 bps
above** mandated CET-1 thresholds (Q1FY27 call).
Tier II sub-debt raised: Rs 1,491 Cr (FY24) · Rs 1,165 Cr (FY25) · Nil (FY26).
FY26 IPO fresh issue (Rs 6,846 Cr) + rights (Rs 1,752 Cr) rebuilt Tier I from 12.7% → 15.9%.
Consol D/E guidance → 6.2–6.3x (housing 7.2–7.3x, NBFC 5.5–5.6x). "Well capitalised till
June–September 2028" ⇒ next equity raise ≈ H1 FY29 — model puts one **Rs 12,000 Cr raise in FY29E**.

---

## 5. Segments — Ind AS 108 (standalone), Rs Cr — memo only

Three segments: **Financing Activity** (~96%), **Investment Activity**, **Others** (advisory / wealth /
distribution / operating lease). One geography (India). [AR24 p426; AR26 p262]

| Segment Revenue | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|
| Financing Activity | 8,558.31 | 11,967.90 | 20,480.63 | 22,210.37 |
| Investment Activity | 1,244.36 | 911.20 | 1,020.28 | 227.01 |
| Others | 369.24 | 427.23 | 428.08 | 627.60 |
| Unallocated (tax refund int.) | 2.06 | 2.78 | 11.09 | 24.40 |

| Segment Result (PBT) | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|
| Financing Activity | 1,923.12 | 2,308.86 | 2,561.29 | 3,973.94 |
| Investment Activity | 997.78 | 719.47 | 738.61 | 172.37 |
| Others | 126.34 | 177.52 | 64.39 | 122.80 |

Segment Assets FY26: Financing 1,96,486.30 · Investment 6,109.22 · Others 2,145.56 · Unallocated 2,150.48.

Model treats TCL as **effectively single-segment** (Financing Activity ≈ whole company); the
blended-yield and instrument-cost-of-funds builds on the Segment Profile tab drive PL Interest
Income / Finance Costs, calibrated to the audited totals.

### Consolidated business-line Net AUM (Rs Cr) — non-GAAP MIS, reference memo [Q1FY27 PPT p.19-20]

| | Mar-25 | Mar-26 | Jun-26 |
|---|---|---|---|
| Retail (excl. Motor Finance) | 1,15,405 | 1,36,280 | 1,43,035 |
| — Home loans (TCHFL) | 38,230 | 44,203 | 46,052 |
| — Loan against property | 28,519 | 38,812 | 41,250 |
| — Personal / Business loans | 23,334 | 25,053 | 26,202 |
| — CEQ / Two-Wheeler | 14,347 | 14,129 | 14,351 |
| — Other Retail | 10,974 | 14,083 | 15,181 |
| SME | 56,148 | 75,965 | 80,567 |
| Corporate | 25,389 | 39,640 | 42,456 |
| **Total excl. Motor Finance** | 1,96,942 | 2,51,885 | 2,66,057 |
| Motor Finance | 33,513 | 25,390 | 24,445 |
| **Total consolidated Net AUM** | **2,30,455** | **2,77,275** | **2,90,502** |

Consol Net AUM history: Mar-23 ~1,16,944 · Mar-24 ~1,57,875 · Mar-25 2,30,455 · Mar-26 2,77,275 ·
Jun-26 2,90,502. Retail+SME = 85.4% of Net AUM (target 85–88%). Unsecured retail 10.3%.

---

## 6. Quarterly — Consolidated (incl. Motor Finance), as reported (Rs Cr) [Q2–Q4FY26 & Q1FY27 PPTs]

TMFL merger effective 8-May-2025 ⇒ **Q1FY26 is the first combined quarter**; earlier quarters not comparable.

| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---|---|---|---|---|
| Net AUM | 2,37,508 | 2,43,896 | 2,60,698 | 2,77,275 | 2,90,502 |
| Gross loans | 2,33,399 | 2,39,960 | 2,57,140 | 2,73,392 | 2,86,381 |
| Net loans | 2,28,579 | 2,34,991 | 2,51,890 | 2,68,203 | 2,81,083 |
| Net interest income | 2,866 | 3,006 | 3,318 | 3,477 | 3,571 |
| Fee income | 576 | 663 | 668 | 701 | 692 |
| Investment income | 184 | 105 | 66 | (32) | 193 |
| Net total income | 3,626 | 3,774 | 4,052 | 4,146 | 4,455 |
| Operating expense | 1,335 | 1,497 | 1,555 | 1,586 | 1,621 |
| PPOP | 2,291 | 2,277 | 2,497 | 2,560 | 2,835 |
| Loan losses & provisions | 909 | 773 | 759 | 582 | 676 |
| PBT | 1,383 | 1,503 | 1,738 | 1,978 | 2,159 |
| PAT (owners) | 990 | 1,097 | 1,257 | 1,502 | 1,547 |
| Cost-to-income % | 36.8% | 39.7% | 38.4% | 38.3% | 36.4% |
| Credit cost % (ann., avg net loans) | 1.6% | 1.3% | 1.2% | 0.9% | 1.0% |
| RoA % (ann.) | 1.8% | 1.9% | 2.1% | 2.3% | 2.3% |
| RoE % (ann.) | 12.5% | 13.0% | 13.1% | 13.9% | 13.7% |
| Gross Stage 2 | 4,734 | 4,544 | 4,243 | 3,621 | 3,633 |
| Gross Stage 3 | 4,788 | 5,369 | 5,747 | 5,541 | 5,494 |
| GNPA % | 2.1% | 2.2% | 2.2% | 2.0% | 1.9% |
| NNPA % | 1.0% | 1.1% | 1.0% | 0.9% | 0.8% |
| PCR % (Stage 3) | 53.9% | 52.8% | 53.6% | 56.2% | 56.9% |
| Avg cost of borrowings % | ~7.8 | 7.2 | 7.1 | 7.1–7.4 | 7.3 |

**TCHFL (material subsidiary):** Net AUM Q4FY25 67,252 → Q4FY26 86,653 (+29%) → Q1FY27 89,416 (+24% YoY).
PAT FY25 1,499 → FY26 1,842 (+23%); Q1FY27 532 (+29% YoY). Q1FY27: RoA 2.5%, RoE 18.4%,
cost-to-income 30%, NNPA 0.3%, credit cost 0.05%, ~350 branches.

---

## 7. FY27E–FY30E forecast drivers & management guidance

### 7a. Explicit FY28 Guidance slide [Q1FY27 PPT p.41 — consolidated, incl. Motor Finance]
| Metric | Guidance |
|---|---|
| AUM CAGR (FY25–28E) | **23% – 25%** |
| Cost-to-income | **33% – 34%** |
| Credit cost | **< 1.0%** |
| Net NPA | **< 1.0%** |
| PAT CAGR (FY25–28E) | **> 30%** |
| RoA | **2.5% – 2.7%** |
| Return on Equity | **17% – 18%** |

### 7b. Q1FY27 earnings-call colour (28-Jul-2026)
- FY27 consol AUM growth **23–25%**, "on track"; Motor Finance book to resume growth Q2/Q3 FY27.
- Cost of funds **+8–10 bps** for FY27 (average increase); **NIM +~10 bps** for FY27 (yields rise
  faster than CoF; unsecured book to outgrow the overall book by Q3/Q4). Policy-rate moves passed on,
  not in guidance.
- RoA path: 2.3% now (consol incl. MF) / 2.5% ex-MF → **2% by FY28** (Rajiv) / "current 2.3% → guided
  2.6%" (Rakesh); **⅔ of the delta from margin, ⅓ from operating leverage**; credit-cost upside "a bonus".
- Opex: "3–4 bps on the OpEx" cost-to-assets improvement per year to FY28; Q1 opex +21% YoY distorted
  by appraisal-cycle change (+16% normalised).
- Capital: operate **200–250 bps above** mandated CET-1; consol D/E → **6.2–6.3x**; "well capitalised
  till **June–September 2028**".
- **Yogloans (gold loan)** acquisition — ~88.6% stake, up to Rs 318 Cr pre-money + **Rs 93 Cr primary
  infusion**; AUM ~Rs 708 Cr / 162 branches / 32k customers (Mar-26); plan **+500 branches, > Rs 4,000
  Cr book in 2.5–3 yrs**. Regulatory approval expected end-CY26. *Not separately modelled* (small).
- Micro-housing AUM +100% FY27, +50–60% FY28 (TCHFL); microfinance JLG, kept < 2% of book.
- Funding: USD 400m Reg-S bond (3.5-yr, T-bill +107 bps); **S&P upgraded to BBB** (from BBB-);
  domestic AAA (CRISIL/ICRA/CARE); foreign borrowings **12.6%** of total (consol).

### 7c. Model driver choices (standalone basis — documented on each tab)
- **On-book net advances growth:** FY27E **20%**, FY28E 18%, FY29E 17%, FY30E 15% (standalone; consol
  guidance is 23–25% but standalone excludes the faster-growing TCHFL book and the recovering MF book
  is a standalone drag near-term). FY23A–26A actual CAGR 32% (distorted by both mergers).
- **Blended yield on loans:** calibrated to reproduce audited interest income (FY25A ~13.9%,
  FY26A ~11.6% on avg gross loans — the FY25 base is inflated by a part-year TMFL denominator);
  held ~flat-to-+10bps forward per the "yields rise faster than CoF" guidance.
- **Blended cost of funds:** instrument build (NCD/CP+MTN · Bank loans+WCDL · ECB/foreign ·
  Sub/Perpetual) calibrated to audited finance costs (FY25A ~8.7%, FY26A ~7.1% on avg borrowings);
  FY27E +8–10 bps then broadly flat.
- **Credit cost (standalone, % avg gross loans):** FY27E **1.55%**, easing to **1.30%** by FY30E
  (consol guidance < 1.0%; standalone runs ~50–60 bps higher on the Motor Finance drag, narrowing
  as MF normalises).
- **Cost-to-income (opex / net revenue):** glide from ~FY26A level toward the **33–34%** FY28 target,
  held ~33% thereafter.
- **Tax rate:** 24.8% effective (FY26A normalised), held.
- **Dividend payout:** 0% FY27E; **10%** FY28E–30E (nascent policy, Re 0.57 FY26A ≈ 7.6% — judgement call).
- **Equity raise:** one **Rs 12,000 Cr** primary raise in **FY29E** (per "capitalised till Jun–Sep 2028");
  otherwise Net Worth = prior + PAT − dividend, shares flat at FY26A 424.49 Cr except the FY29E raise.
- **Borrowings:** sized so Cash & Bank (the BS plug) stays positive and grows sensibly; ≈ 4.3–4.7x
  net advances, consistent with the D/E-toward-6x guidance on a standalone (lower-levered) basis.

---

## 8. Sourcing notes / caveats

- PDFs parsed with `pdfplumber` (`extract_text(x_tolerance=1.5, layout=True)`), page-cached to text.
- Quarterly PPT text extraction interleaves a "COLOR PALETTE" sidebar — numbers verified against the
  tabular "Consolidated Financial Performance" pages.
- FY25A appears on two bases: AR2025 (as first reported) and AR2026 (restated after TMFL PPA
  finalisation) — model uses the **AR2026** figures for FY25A (Total Assets 1,80,091.94 not
  1,80,237.27; Other equity 18,182.83 not 18,328.15; CRAR 16.80% not 16.91%).
- FY23A asset-quality & capital-adequacy rows: deliberately **blank/n.a.** — the RBI-format
  disclosures were not restated from the CIC parent basis (flagged, not fabricated).
- No standalone disbursement time-series is disclosed; consol AUM history and indexed disbursement
  trends only — so the AUM build is driven off the loan book, not a disbursement roll-forward.
- Yogloans (gold loan) and the FY27 micro-housing acceleration are TCHFL / small-ticket items not
  separately modelled in the standalone build; noted on the Executive Summary tab.
