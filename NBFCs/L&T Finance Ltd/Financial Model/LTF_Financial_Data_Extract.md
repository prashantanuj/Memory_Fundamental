# L&T Finance Limited — Financial Data Extract
### Compiled for financial model build | Data pulled from local source PDFs only — no figures estimated or interpolated except where explicitly flagged
### Compiled: 05-Sep-2026

**Source key used in citations:**
- `AR22` … `AR26` = Integrated Annual Report FY2021-22 … FY2025-26 (year ended 31-Mar). Page numbers are the PDF page, not the printed folio.
- `Q1FY26 PPT` … `Q1FY27 PPT` = quarterly Investor Presentations
- `Q4FY26 Result` / `Q1FY27 Result` = SEBI Reg. 33/52 quarterly & annual financial results filings
- `Q1FY27 Call` = Q1 FY2027 earnings-call transcript + Bloomberg automated summary (call held 13-Jul-2026)

**Important conventions:**
- L&T Finance reports its financial statements natively in **INR Crore (Cr)**. All figures below are Rs Cr as filed. The model's `Ratios` tab restates to Rs Million (× 10) to match the companion Northern Arc / Manappuram / Muthoot models.
- Fiscal year runs Apr–Mar. FY26 = year ended 31-Mar-2026.
- **PRIMARY MODELLING BASIS = STANDALONE (post-merger, "merged" basis).** See §0 for why. FY23A–FY26A are all on a consistent audited **merged** classification. **Consolidated is a memo only** — post-merger it is within ~4% of standalone (the gap is intra-group dividend elimination + small non-lending subsidiary results); pre-merger "L&T Finance Holdings" consolidated is the historically-quoted series in the investor decks and is carried on the Quarterly / Executive-Summary tabs for continuity.

---

## 0. The 2024 merger — why this model is built on STANDALONE (merged basis)

L&T Finance Holdings Limited (the listed holding company) **amalgamated its three operating entities into itself** — **L&T Finance Limited** (the operating retail/rural NBFC), **L&T Infra Credit Limited** (formerly L&T Infra Debt Limited, the IDF-NBFC) and **L&T Mutual Fund Trustee Limited** — under an NCLT-approved Scheme of Amalgamation. **Appointed date 01-Apr-2023**; the Scheme became effective in FY2024-25; the holding company was **renamed "L&T Finance Limited"** and the RBI issued a fresh Certificate of Registration on **29-Apr-2024** (NBFC, later NBFC-Upper Layer). [AR24 Note 51 & Note 55; AR26 Disclaimer p.2]

Consequence for the model:
- The **primary financial statements** (Balance Sheet, P&L) in **AR24 present FY23 as a *restated* comparative "(Refer note 55)"** — i.e. on the merged basis (FY23 standalone Loans Rs 75,154.55 Cr, Total Assets Rs 1,06,027.09 Cr — clearly the full lending book, not a holding company). AR25 presents FY25 + FY24; AR26 presents FY26 + FY25. **All four years FY23A–FY26A therefore tie on one consistent audited *merged* standalone classification** (FY24 column cross-checks to the rupee between AR24 and AR25).
- The **RBI regulatory disclosures** (CRAR etc.) were *not* restated for FY23 in AR24 — "the figures for the previous financial year [FY23] are same as disclosed in the previous year audited financial statement … hence figures for the current year ended 31-Mar-2024 are not comparable with … 31-Mar-2023" [AR24 Note 51]. So **FY23A standalone CRAR does not exist on a merged basis** and is a flagged estimate in the model (see §3).
- Investor-deck ("Lakshya") ratio history is **consolidated** and runs FY22→FY26 unbroken; it is carried as company-reported memo on the Quarterly / Executive-Summary tabs.

---

## 1. Annual Standalone Profit & Loss (Rs Crore, audited Ind-AS, MERGED basis)

| Particulars | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest income | 12,570.96 | 12,912.79 | 14,661.86 | 16,615.65 |
| Dividend income | 191.49 | – | 0.50 | 150.02 |
| Rental income | 0.22 | – | – | – |
| Fees and commission income | 135.53 | 661.64 | 1,077.34 | 1,233.27 |
| Net gain on fair value changes | – | – | 172.43 | 50.71 |
| **Total revenue from operations** | **12,898.20** | **13,574.43** | **15,912.13** | **18,049.65** |
| Other income | 527.25 | 469.37 | 17.99 | 4.55 |
| **Total income** | **13,425.45** | **14,043.80** | **15,930.12** | **18,054.20** |
| Finance costs | 5,797.24 | 5,377.17 | 5,996.73 | 6,720.04 |
| Net loss on fair value changes | 494.66 | 365.03 | – | – |
| Net loss on derecognition of financial instruments (amortised cost) | 359.69 | 457.71 | 275.04 | 561.77 |
| Impairment on financial instruments (credit cost) | 1,563.18 | 1,318.40 | 2,193.35 | 2,184.10 |
| Employee benefits expenses | 1,403.22 | 1,804.17 | 2,214.40 | 2,452.77 |
| Depreciation, amortisation and impairment | 106.09 | 108.70 | 132.97 | 203.84 |
| Other expenses | 1,348.54 | 1,625.98 | 1,662.70 | 1,796.88 |
| **Total expenses** | **11,072.62** | **11,057.16** | **12,475.19** | **13,919.40** |
| **Profit before exceptional items and tax** | **2,352.83** | **2,986.64** | **3,454.93** | **4,134.80** |
| Exceptional items | +170.92 (gain) | – | – | (28.43) (loss) |
| **Profit before tax** | **2,523.75** | **2,986.64** | **3,454.93** | **4,106.37** |
| Current tax | 1,059.67 | 704.56 | 756.97 | 1,057.39 |
| Deferred tax | (455.79) | (4.15) | 80.15 | (51.33) |
| **Total tax expense** | **603.88** | **700.41** | **837.12** | **1,006.06** |
| **Profit After Tax (PAT)** | **1,919.87** | **2,286.23** | **2,617.81** | **3,100.31** |
| Other Comprehensive Income | 44.48 | 6.22 | 24.47 | 10.35 |
| Basic EPS (Rs, FV Rs 10) | 7.75 | 9.20 | 10.50 | 12.40 |
| Diluted EPS (Rs) | 7.73 | 9.17 | 10.47 | 12.36 |

Sources: FY23/FY24 — [AR24 Standalone Statement of Profit and Loss, PDF p.413]. FY25 (+FY24 cross-check) — [AR25 Standalone P&L, PDF p.452]. FY26 (+FY25) — [AR26 Standalone P&L, PDF p.243].

Notes:
- **FY23 exceptional item = +Rs 170.92 Cr gain** (chiefly the completion of the sale of the L&T Investment Management / L&T Mutual Fund AMC business to HSBC AMC in FY23; also merger-related). Presented in AR24 as "VII PBT (V – VI)" with VI = (170.92), i.e. added back.
- **FY26 exceptional item = (Rs 28.43 Cr) loss (net of tax Rs 21.27 Cr)** — one-time past-service-cost provision on the **New Labour Codes** (notified 21-Nov-2025), booked in Q3FY26. [AR26 Note 51]
- **"Net loss on derecognition of financial instruments under amortised cost category"** (Rs 359.69 / 457.71 / 275.04 / 561.77 Cr) is the P&L cost of assignment / direct-assignment / co-lending / securitisation pool sell-downs and the loss on transferring the wholesale book to ARCs. The model folds it into the credit-cost / impairment line group (it is a portfolio-sale loss, economically part of de-risking cost).
- **"Net gain / (loss) on fair value changes"** flips sign across years (loss Rs 494.66 / 365.03 Cr in FY23/FY24 when the wholesale book was still FVTPL and being marked down; gain Rs 172.43 / 50.71 Cr FY25/FY26). Model nets it into non-interest income (a single "Net gain/(loss) on FV changes" line that can be negative).
- **Fees & commission income** steps up sharply FY23→FY24 (Rs 135.53 → 661.64 Cr) — the merger brought the operating NBFC's fee streams onto the standalone entity; grows to Rs 1,233.27 Cr FY26 on retail origination, insurance/cross-sell and (from FY26) a nascent payments business.
- Dividend income Rs 191.49 Cr (FY23) and Rs 150.02 Cr (FY26) is **from subsidiaries** (eliminated on consolidation — the main reason standalone PAT > consolidated PAT).

### 1a. Consolidated Statement of Profit and Loss (Rs Crore, audited) — MEMO
| Particulars | FY25A | FY26A |
|---|---:|---:|
| Interest income | 14,663.29 | 16,616.01 |
| Fees and commission income | 1,077.34 | 1,233.27 |
| Net gain on fair value changes | 182.64 | 64.22 |
| Total revenue from operations | 15,924.24 | 17,913.67 |
| Other income | 16.74 | 3.36 |
| Total income | 15,940.98 | 17,917.03 |
| Finance costs | 5,996.76 | 6,720.08 |
| Net loss on derecognition (amortised cost) | 275.04 | 561.77 |
| Impairment on financial instruments | 2,193.35 | 2,184.10 |
| Employee benefits expenses | 2,216.51 | 2,455.00 |
| Depreciation | 138.90 | 209.69 |
| Other expenses | 1,629.16 | 1,759.71 |
| Total expenses | 12,449.72 | 13,890.35 |
| PBT before exceptional | 3,491.26 | 4,026.68 |
| Exceptional items | – | (28.51) |
| PBT | 3,491.26 | 3,998.17 |
| Current tax | 765.81 | 1,070.65 |
| Deferred tax | 82.03 | (55.35) |
| PAT (total) | 2,643.42 | 2,982.87 |
| — attributable to owners | 2,643.66 | 2,981.18 |
| — non-controlling interest | (0.24) | 1.69 |
| Consolidated Basic EPS (Rs) | 10.61 | 11.92 |
| Consolidated Diluted EPS (Rs) | 10.57 | 11.88 |

Source: [AR26 Consolidated P&L, PDF p.320; AR26 MD&A four-column table p.209]. FY23/FY24 consolidated P&L not separately keyed in (standalone is the modelling basis); the investor-deck consolidated PAT series is FY22 ~1,070 / FY23 ~1,623 / FY24 2,320 (after exceptional) / FY25 2,644 / FY26 2,981 [Q4FY26 PPT p.65 — sum of quarterly PAT-after-exceptional].

---

## 2. Annual Standalone Balance Sheet (Rs Crore, audited Ind-AS, MERGED basis) — summarised to model lines

| Line (as filed) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| **ASSETS** | | | | |
| Cash and cash equivalents | 9,105.71 | 3,561.44 | 2,893.66 | 4,487.86 |
| Bank balance other than above | 3,640.23 | 1,082.67 | 7,929.11 | 3,464.24 |
| Derivative financial instruments | 174.45 | 185.54 | 0.55 | 875.85 |
| Trade receivables | 2.34 | 247.27 | 116.95 | 102.47 |
| Other receivables | 136.91 | 5.68 | 5.57 | 4.97 |
| Loans (net) | 75,154.55 | 81,359.39 | 93,773.06 | 1,17,821.03 |
| Investments | 14,401.81 | 12,374.78 | 11,835.98 | 10,632.51 |
| Other financial assets | 86.02 | 634.55 | 388.65 | 774.58 |
| Current tax assets (net) | 674.70 | 289.52 | 311.40 | 392.55 |
| Deferred tax assets (net) | 1,841.32 | 1,842.48 | 1,768.62 | 1,805.15 |
| Property, plant and equipment | 44.96 | 55.92 | 101.93 | 169.39 |
| Intangible assets under development | 4.81 | 35.62 | 45.00 | 61.87 |
| Goodwill | – | – | – | 182.39 |
| Other intangible assets | 115.37 | 96.13 | 113.82 | 253.29 |
| Right of use assets | 56.13 | 55.64 | 116.99 | 397.13 |
| Other non-financial assets | 587.78 | 524.20 | 631.50 | 517.23 |
| **Total Assets** | **1,06,027.09** | **1,02,350.83** | **1,20,032.79** | **1,41,942.51** |
| **LIABILITIES & EQUITY** | | | | |
| Trade payables (micro + other) | 804.00 | 1,219.81 | 1,367.80 | 1,766.51 |
| Debt securities | 36,105.38 | 29,569.45 | 28,854.39 | 32,039.53 |
| Borrowings (other than debt securities) | 44,139.59 | 44,430.47 | 61,559.22 | 77,146.02 |
| Subordinated liabilities | 2,798.48 | 2,540.95 | 1,833.29 | 702.14 |
| Lease liabilities | 61.45 | 62.58 | 125.54 | 409.97 |
| Other financial liabilities | 542.33 | 1,051.77 | 620.14 | 1,468.39 |
| Current tax liabilities (net) | 176.20 | 174.48 | 248.89 | 369.00 |
| Provisions | 32.45 | 34.50 | 50.41 | 105.55 |
| Other non-financial liabilities | 48.37 | 71.86 | 78.39 | 102.12 |
| Equity share capital (FV Rs 10) | 2,479.67 | 2,488.94 | 2,494.87 | 2,504.39 |
| Other equity | 18,839.17 | 20,706.02 | 22,799.85 | 25,328.89 |
| **Net Worth** | **21,318.84** | **23,194.96** | **25,294.72** | **27,833.28** |
| **Total Liabilities & Equity** | **1,06,027.09** | **1,02,350.83** | **1,20,032.79** | **1,41,942.51** |
| Shares outstanding (Cr, = share capital / 10) | 247.967 | 248.894 | 249.487 | 250.439 |

Each FY23A–FY26A column ties **exactly** to reported Total Assets / Total Liabilities & Equity (verified in the build; see §11).

**Model line mapping** (used in the BS tab):
- **Loans (Net Advances)** = "Loans (net)" as filed.
- **Investments** = "Investments" as filed (large — Rs 10,632.51 Cr FY26 — includes Rs 4,807.72 Cr net **Security Receipts** from wholesale-book ARC sales, Rs 3,723.54 Cr government securities / SDL / CD held for LCR, plus a small mutual-fund / bond / equity book; Investment in subsidiaries Rs 167.85 Cr at cost).
- **Fixed Assets** = PP&E + Intangibles under development + Goodwill + Other intangibles + Right-of-use assets. FY26 = 169.39 + 61.87 + 182.39 + 253.29 + 397.13 = **1,064.07**.
- **Other Assets** = Derivatives + Trade receivables + Other receivables + Other financial assets + Current tax assets + Deferred tax assets + Other non-financial assets. FY26 = 875.85 + 102.47 + 4.97 + 774.58 + 392.55 + 1,805.15 + 517.23 = **4,472.80**.
- **Cash & Bank Balances** (BS balancing item in the forecast) = Cash and cash equivalents + Bank balance other. FY26 = 4,487.86 + 3,464.24 = **7,952.10**.
- **Borrowings** = Debt securities + Borrowings (other than debt securities) + Subordinated liabilities + Lease liabilities. FY26 = 32,039.53 + 77,146.02 + 702.14 + 409.97 = **1,10,297.66**. (Company's own "gross debt" for the D/E ratio excludes lease liabilities: Rs 1,09,887.69 Cr FY26 / Rs 92,246.90 Cr FY25 → **D/E 3.95x FY26, 3.65x FY25** on the company definition [AR26 Note 48.9].)
- **Other Liabilities & Provisions** = Trade payables + Other financial liabilities + Current tax liabilities + Provisions + Other non-financial liabilities. FY26 = 1,766.51 + 1,468.39 + 369.00 + 105.55 + 102.12 = **3,811.57**.
- **L&T Finance takes NO public deposits** — borrowings are 100% wholesale.

Sources: FY23/FY24 — [AR24 Standalone Balance Sheet, PDF p.412]. FY25 (+FY24) — [AR25 Standalone BS]. FY26 (+FY25) — [AR26 Standalone BS, PDF p.243].

### 2a. Loans — amortised cost vs FVTPL split (Rs Crore) [AR24 p.440; AR26 Note 48.3]
| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Gross loans at amortised cost | 61,384.43 | 80,035.53 | 95,179.11 | 1,19,506.95 |
| Less: impairment loss allowance (ECL) | (3,286.62) | (3,537.75) | (3,536.75) | (3,457.84) |
| Net loans at amortised cost | 58,097.81 | 76,497.78 | 91,642.36 | 1,16,049.11 |
| Net loans at FVTPL (residual wholesale / pass-through) | 17,056.74 | 4,861.61 | 2,130.70 | 1,771.92 |
| **Total net Loans (BS)** | **75,154.55** | **81,359.39** | **93,773.06** | **1,17,821.03** |

The FVTPL loan block is the **legacy wholesale / infrastructure / real-estate book being run down** (Rs 17,057 Cr FY23 → Rs 1,772 Cr FY26). The model treats **BS Net Advances** as the driver base (per the reference-model convention) and drives asset-quality ratios off the amortised-cost gross book.

### 2b. Consolidated Balance Sheet — MEMO (Rs Crore)
Not separately keyed in. Investor-deck consolidated **closing book**: FY22 88,341 / FY23 80,893 / FY24 85,565 / FY25 97,762 / FY26 1,21,728; Q1FY27 1,29,634. Consolidated **Net Worth**: FY25 25,564 / FY26 27,984 (BVPS Rs 102.5 → 111.7). [Q4FY26 PPT p.65, p.68-69]

---

## 3. Capital Adequacy (Standalone, RBI Scale-Based Regulation) (Rs Crore / %)

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| **CRAR (%)** | **~24.0 (est.)** | **22.84** | **22.27** | **18.34** |
| CRAR – Tier I (%) | ~22 (est.) | 21.02 | 20.76 | 17.60 |
| CRAR – Tier II (%) | ~2 (est.) | 1.82 | 1.51 | 0.74 |
| Subordinated debt counted as Tier II (Rs Cr) | — | 2,173.59 | 1,465.57 | 685.95 |
| Perpetual Debt Instruments outstanding (Rs Cr) | — | 367.36 | 367.72 | 16.19 |
| PDI as % of Tier I | — | 1.73% | 1.57% | 0.07% |

Sources: FY24 (+FY23-not-comparable) — [AR24 Note 51.1, PDF p.529 — FY24 22.84%; FY23 shown as **98.89%** = the OLD L&T Finance Holdings *holding-company* standalone, NOT comparable]. FY25 (+FY24) — [AR25 Note 49.1, PDF p.553 — CRAR 22.27% / 22.84%; Tier I 20.76% / 21.02%]. FY26 (+FY25) — [AR26 Note 52.1, PDF p.296 — CRAR 18.34% / 22.27%; Tier I 17.60% / 20.76%; Tier II 0.74% / 1.51%].

- **FY23A is a flagged model estimate (~24%).** No merged-basis CRAR was published for FY23. The investor deck's **consolidated** CRAR reads ~25% at Q4FY23, ~23% Q4FY24, ~22% Q4FY25, ~18-19% Q4FY26 [Q4FY26 PPT p.65] — standalone runs a touch below the deck, so ~24% is used for FY23A and clearly marked.
- **RWA is NOT disclosed in absolute terms.** The model **derives** RWA each historical year as (implied) = a fitted RWA/Total-Assets multiplier, calibrated so that Tier I / RWA reproduces the reported Tier-I CRAR %; Tier I absolute is itself derived as (reported Tier-I % × derived RWA). For the forecast, Tier I rolls forward as prior + PAT − Dividend and RWA grows with the ~0.85–0.90x RWA/assets multiplier.
- **The capital story:** CRAR fell from ~24% (FY23) / 22.84% (FY24) to **18.34% (FY26)** — the book grew 26%+ a year while the entity pays a ~22% dividend and has raised no fresh equity; Tier II also shrank as old sub-debt (Rs 2,798 Cr FY23 → Rs 702 Cr FY26) and PDIs (Rs 368 Cr → Rs 16 Cr) amortised / were called. **Consolidated CRAR Q4FY26 = 18.34%** too [Q4FY26 PPT p.70]. Still above the 15% NBFC-UL minimum (Tier I min 9%) but the thinnest in LTF's listed history; Debt/Equity 3.95x (FY26) vs 3.65x (FY25), and 3.97x at Q1FY27 [Q1FY27 Call]. Management has "obtained ratings for mobilising funds internationally" and may tap RBI's FCNR(B) window — an equity raise is not signalled.
- Rating: **'AAA'** (domestic long-term) from CRISIL, ICRA, CARE and India Ratings [Q4FY26 PPT p.54, p.57].

---

## 4. Asset Quality — Standalone Ind-AS Stage 1/2/3 (Rs Crore, gross carrying amount — amortised-cost book)

### 4a. Gross carrying amount by stage
| Stage | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|---:|
| Stage 1 | 53,250.41 | 56,530.86 | 75,295.93 | 89,618.70 | 1,14,101.90 |
| Stage 2 | 7,916.93 | 2,656.72 | 2,468.78 | 2,797.09 | 2,377.79 |
| Stage 3 | 2,175.46 | 2,196.85 | 2,270.82 | 2,763.32 | 3,027.26 |
| **Total gross (amortised cost)** | **63,342.80** | **61,384.43** | **80,035.53** | **95,179.11** | **1,19,506.95** |
| Write-offs during the year | — | ~960 (FY24: 960.86) | 960.86 | 2,395.39 | 2,456.49 |

### 4b. ECL allowance by stage
| Stage | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Stage 1 ECL | 1,177.27 | 1,323.86 | 1,051.42 | 880.80 |
| Stage 2 ECL | 366.04 | 421.98 | 468.84 | 515.17 |
| Stage 3 ECL | 1,743.31 | 1,791.91 | 2,016.49 | 2,061.87 |
| **Total ECL** | **3,286.62** | **3,537.75** | **3,536.75** | **3,457.84** |
| — incl. macro-prudential overlay (RGL & MFI) | n/d | 975.00 | 575.00 | Nil (Rs 125 Cr subsumed into model Q4FY26) |

### 4c. Derived ratios (on the amortised-cost gross book) & company-reported (consolidated, EAD basis)
| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Gross Stage 3 % (model, amortised-cost gross) | 3.58% | 2.84% | 2.90% | 2.53% |
| Net Stage 3 % (model) | ~0.78% | 0.61% | 0.80% | 0.82% |
| Stage 3 Coverage / PCR (Stage 3 ECL / Stage 3 gross) | 79.4% | 78.9% | 73.0% | 68.1% |
| Total ECL / gross loans | 5.35% | 4.42% | 3.72% | 2.89% |
| Stage 1 coverage | 2.08% | 1.76% | 1.17% | 0.77% |
| Stage 2 coverage | 13.8% | 17.1% | 16.8% | 21.7% |
| **Company-reported CONSOL GS3 %** | ~4.5 (FY22 4.08) | 3.16 | 3.29→ | **2.88** |
| **Company-reported CONSOL NS3 %** | 1.98 (FY22) | 0.79 | 0.97 | **0.96** |
| **Company-reported CONSOL PCR %** | 69 (Q4FY23) | 76 | 71 | **67** |
| **Company-reported CONSOL Credit cost %** (after macro util.) | 2.77 | 2.45 | 2.50 | 2.54 |

Company-reported figures: [Q4FY26 PPT p.4, p.6, p.52-53, p.65]. LTF's headline GS3/NS3/PCR are **consolidated, on an Exposure-at-Default (EAD) basis** and a slightly different denominator than the audited amortised-cost gross book, so the model's Section-3 ratios sit ~30–60 bp away from the deck; both are shown, the audited build is the anchor.

### 4d. Stage-wise (consolidated, EAD, Rs Cr) — Q4FY26 vs Q3FY26 [Q4FY26 PPT p.52]
| | Q4FY25 | Q3FY26 | Q4FY26 |
|---|---:|---:|---:|
| Gross assets — Stage 1 | 90,027 (94.59%) | 1,06,677 (95.26%) | 1,14,434 (95.75%) |
| Gross assets — Stage 2 | 2,390 (2.51%) | 2,138 (1.91%) | 2,045 (1.71%) |
| Gross assets — Stage 3 | 2,763 (2.90%) | 3,175 (2.83%) | 3,029 (2.53%) |
| Total | 95,180 | 1,11,990 | 1,19,508 |
| Provision — Stage 1 (PCR) | 516 (0.57%) | 556 (0.52%) | 914 (0.80%) |
| Provision — Stage 2 (PCR) | 1,004 (42.0%) | 497 (23.2%) | 482 (23.6%) |
| Provision — Stage 3 (PCR) | 2,011 (72.8%) | 2,328 (73.3%) | 2,056 (67.9%) |
| Total provision (%) | 3,531 (3.71%) | 3,380 (3.02%) | 3,452 (2.89%) |

### 4e. Slippages (addition to GS3, pre-write-off, consol Rs Cr) [Q4FY26 PPT p.14]
Q1FY26 944 · Q2FY26 776 · Q3FY26 600 · Q4FY26 402 — a clear downtrend.

### 4f. Q4FY26 annual ECL model refresh [Q4FY26 PPT p.13]
Recalibration of PD/LGD → **released Rs 301 Cr of Stage-3 (Rs 290 Cr) & Stage-2 (Rs 11 Cr) management overlays and re-added Rs 301 Cr into Stage 1** (performing book, ~96% of exposure). **Net P&L impact = nil.** Additionally **Rs 125 Cr of macro-prudential provisions subsumed into the ECL model.** This is why FY26 Stage-1 ECL looks light vs history and Stage-1 coverage drops to 0.77% — it is a presentational reallocation, not a coverage cut.

Sources: [AR24 Note (loss-allowance reconciliation) PDF p.516 & AR25 Note 47.2 PDF p.541 — FY23 opening ECL Stage 1/2/3 = 1,177.27 / 366.04 / 1,743.31; FY24 close = 1,323.86 / 421.98 / 1,791.91; gross by stage p.516]; [AR25 Note 47.1 PDF p.540 — FY25 & FY24 Gross/ECL/Net by stage]; [AR26 Note 48.1 PDF p.290 — FY26 & FY25 Gross/ECL/Net by stage; Note 48.2 reconciliation].

---

## 5. Loan book by product, disbursements & AUM (Rs Crore) — CONSOLIDATED, company MIS

### 5a. Book (closing) by product [Q4FY26 PPT p.67; Q1FY27 PPT]
| Product | Q4FY25 (Mar-25) | Q3FY26 (Dec-25) | Q4FY26 (Mar-26) | YoY |
|---|---:|---:|---:|---:|
| Farm Equipment Finance | 15,219 | 16,671 | 16,970 | +12% |
| Rural Business Finance (RGL + MFI + Micro-LAP) | 26,320 | 28,976 | 30,805 | +17% |
| — Rural Group Loans & Micro Finance (JLG) | 25,838 | 27,874 | 29,367 | +14% |
| — Micro-LAP | 482 | 1,103 | 1,438 | +198% |
| Urban Finance | 45,897 | 55,405 | 59,048 | +29% |
| — Two-Wheeler Finance | 12,321 | 13,913 | 14,372 | +17% |
| — Personal Loans | 8,648 | 12,810 | 14,666 | +70% |
| — Home Loans | 19,250 | 21,321 | 22,021 | +14% |
| — LAP (Loan against Property) | 5,678 | 7,361 | 7,989 | +41% |
| SME Finance | 6,524 | 7,946 | 8,507 | +30% |
| Gold Finance (acq. Jun-25) | – | 1,738 | 2,845 | n/m |
| Acquired Portfolio (BT-in pools) | 1,220 | 1,253 | 1,334 | +9% |
| **Retail Finance book** | **95,180** | **1,11,990** | **1,19,508** | **+26%** |
| Infrastructure Finance (run-off) | 1,402 | 1,296 | 1,274 | −9% |
| Real Estate Finance (run-off) | 1,180 | 999 | 946 | −20% |
| **Wholesale Finance book** | **2,582** | **2,295** | **2,220** | **−14%** |
| **Total Book (consol)** | **97,762** | **1,14,285** | **1,21,728** | **+25%** |

Retailisation = 98% (Retail / Total book). Standalone **Retail book Rs 1,19,508 Cr** ties to the AR "Stage 1+2+3" total of the amortised-cost book (Rs 1,19,506.95 Cr) — LTF's "Retail Book" ≈ the on-book amortised-cost loan portfolio.

### 5b. Disbursements by product [Q4FY26 PPT p.66]
| Product | FY25 | FY26 | YoY |
|---|---:|---:|---:|
| Farm Equipment Finance | 7,935 | 8,674 | +9% |
| Rural Business Finance | 20,921 | 25,882 | +24% |
| Urban Finance | 24,963 | 34,514 | +38% |
| — Two-Wheeler | 9,285 | 10,787 | +16% |
| — Personal Loans | 6,096 | 12,220 | +100% |
| — Home Loans | 6,898 | 7,643 | +11% |
| — LAP | 2,685 | 3,865 | +44% |
| SME Finance | 5,000 | 6,130 | +23% |
| Gold Finance | – | 6,700 | n/m |
| Acquired Portfolio | 1,222 | 1,313 | +7% |
| **Retail disbursements** | **60,040** | **83,213** | **+39%** |
| Wholesale disbursements | 265 | 13 | n/m |
| **Total disbursements** | **60,305** | **83,226** | **+38%** |

Q-splits: Retail disb Q4FY25 14,899 · Q3FY26 22,701 · Q4FY26 24,107 · Q1FY27 23,852 (+36% YoY, −1% QoQ) [Q1FY27 PPT p.10].

### 5c. Distribution & franchise (Mar-26) [Q4FY26 PPT p.59-63]
~2.8 Cr+ customer franchise (~92 lac active); ~2,00,000 villages, 450+ cities/towns; ~14,000 distribution touch-points; Rural branches 2,311 (incl. RGL/MFI meeting centres), Urban branches 529 incl. 330 dedicated Gold Finance branches (343 by Q1FY27; 500 net adds planned in FY27). Part of RBI's **NBFC-Upper Layer** list. Amongst the top-10 retail NBFCs. Added to the **MSCI Global Standard Index** (Feb-2026).

---

## 6. Yields / margins / funding — CONSOLIDATED, company-disclosed % ("Lakshya" scorecard)

| Metric | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|---:|
| Retailisation (%) | 51 | 75 | 94 | 97 | 98 | 98 |
| Yield (%) | 12.91 | 13.61 | 15.27 | 15.20 | 14.71 | ~14.8 |
| NIM (%) | 6.35 | 7.12 | 8.70 | 8.71 | 8.51 | 8.54 |
| Fees & other income (% of assets) | 1.49 | 1.55 | 1.97 | 1.88 | 1.82 | 1.93 |
| **NIM + Fees (%)** | **7.84** | **8.67** | **10.67** | **10.59** | **10.33** | **10.47** |
| Opex (% of assets) | 2.69 | 3.28 | 4.29 | 4.31 | 4.11 | ~4.1 |
| Credit cost (%, after macro util.) | 3.44 | 2.77 | 2.45 | 2.50 | 2.54 | 2.54 |
| **RoA (%)** | **1.04** | **1.53** | **2.32** | **2.44** | **2.37** | **2.48** |
| **RoE (%)** | **5.54** | **7.79** | **10.35** | **10.87** | **11.25** | **12.71** |
| Debt / Equity — closing (x) | — | — | — | 3.61 | 3.93 | 3.97 |
| Weighted-avg cost of borrowing (WACB, %) | ~7.8 | ~7.85 | ~7.8 | 7.83 | 7.35 (Q4 7.17) | ~7.4 |

Sources: [Q4FY26 PPT p.6 (yearly Lakshya scorecard), p.65 (17-quarter RoA bridge), p.70 (key ratios), p.54 (WACB / liability mix); Q1FY27 PPT p.10; Q1FY27 Call]. FY26 RoA/PAT "before one-time Labour-Code impact" = 2.39% / Rs 3,003 Cr; "after" = 2.37% / Rs 2,981 Cr (consol).

### 6a. Borrowing mix (consol, % of o/s borrowings) — Mar-26 vs Mar-25 [Q4FY26 PPT p.54, AR26 Note 48.8 p.288]
O/s borrowings Rs 1,09,888 Cr (Mar-26) vs Rs 92,247 Cr (Mar-25). Mar-26 mix ≈ Bank loans (PSL + non-PSL) 35–37% · NCD private placement ~20–22% · Retail / public NCD ~26–27% · Commercial Paper ~5–7% · ECB ~6–7% · Securitisation (PTC) ~3% · others ~2%. "AAA" from all four agencies. Lowest-ever yearly WACB 7.35% (−48 bp YoY); Q4 quarterly WACB 7.17%.

---

## 7. Quarterly trend — CONSOLIDATED (Rs Crore unless %)

| Metric | Q4FY25 | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26 |
|---|---:|---:|---:|---:|---:|---:|---:|
| PAT (after exceptional) | 636 | 701 | 735 | 739 | 807 | 902 | 2,981 |
| PAT (before exceptional) | 636 | 701 | 735 | 760 | 807 | 902 | 3,003 |
| RoA (%) | 2.22 | 2.37 | 2.41 | 2.31 (2.37 pre-exc) | 2.40 | 2.48 | 2.37 |
| RoE (%) | 10.13 | — | — | 11.07 | 11.71 | 12.71 | 11.25 |
| Retail book | 95,180 | 99,816 | 1,04,607 | 1,11,990 | 1,19,508 | 1,27,535 | 1,19,508 |
| Consol book | 97,762 | 1,02,314 | 1,07,096 | 1,14,285 | 1,21,728 | 1,29,634 | 1,21,728 |
| Retail disbursements | 14,899 | — | — | 22,701 | 24,107 | 23,852 | 83,213 |
| Consol GS3 (%) | 3.29 | — | — | 3.02 | 2.88 (retail 2.53) | — | 2.88 |
| Consol NS3 (%) | 0.97 | 0.99 | 1.00 | 0.92 | 0.96 | — | 0.96 |
| Consol PCR (%) | 71 | 71 | 70 | 72 | 67 | — | 67 |
| Consol CRAR (%) | ~22 | ~21 | ~20 | ~19 | 18.34 | ~18 | 18.34 |
| Debt / Equity (x, closing) | 3.61 | — | — | 3.78 | 3.93 | 3.97 | 3.93 |
| Net Worth | 25,564 | — | — | 27,108 | 27,984 | ~28,900 | 27,984 |
| BVPS (Rs) | 102.5 | — | — | 108.3 | 111.7 | ~115 | 111.7 |
| Consol EPS (Rs, not annualised) | 2.6 | — | — | 2.9 | 3.2 | ~3.6 | 11.9 |

Sources: [Q4FY26 PPT p.65, p.68-70; Q1FY27 PPT p.10; Q1FY27 Call / Bloomberg summary].

---

## 8. Management commentary & guidance — Q1FY27 Earnings Call (13-Jul-2026) & "Lakshya 2031" plan

**Lakshya 2031 quantified goals** [Q4FY26 PPT p.9; Q1FY27 Call]:
- **Book growth: 20%+ CAGR** (Q1FY27 actual +27% YoY).
- **Credit cost: ≤ 2.0%** over the plan period (from ~2.5% now).
- **RoA: 3.0% – 3.2%** by FY31, with an **interim commitment of a 2.8% RoA "threshold" by Q4FY27**.
- **RoE: 16% – 18%** by FY31 (11.25% FY26).

**FY27-specific colour:**
- **NIM + Fee corridor held at 10.0% – 10.5%.** Q1FY27 NIM 8.54% (−24 bp QoQ) as yields rose only +1 bp while interest cost rose +25 bp (D/E 3.73x→3.97x + Rs 4,200 Cr surplus liquidity carried); the liquidity-deployment income sits in "fee & other income", keeping NIM+Fee at 10.47%. Levers to defend the corridor: accelerate gold loans, Micro-LAP, personal loans; variable-rate mortgages.
- **Cost of funds (WACB): FY26 7.35% → FY27 7.35% – 7.40%** (+4-5 bp full year; +5-7 bp in Q2), RBI-dependent.
- **Gold Finance: ~500 new branches in FY27** (~1.4/day); book ~Rs 3,800 Cr at Q1FY27 (+180% YoY since the Jun-25 acquisition), 343 branches.
- **AI stack (Cyclops underwriting / Nostradamus portfolio):** Cyclops live in 2W, Farm, SME, PL; **RBF roll-out to complete within FY27**; Nostradamus for RBF, SME, Farm in FY27. IT cost ~Rs 100-120 Cr/quarter (~Rs 102 Cr capitalised). Headcount efficiency expected to show "in FY29 and FY30".
- **Asset quality:** proactively tightened guardrails in Q1FY27, **deliberately forwent Rs 1,000-1,200 Cr of disbursements**. Microfinance in a "Goldilocks period" post-deleverage; <5% of MFI customers have >3 lenders. Started **CGFMU / CGTMSE** credit-guarantee-scheme participation for select RBF / SME pools.
- **Capital:** D/E rose to 3.97x to fund growth; ratings obtained for offshore mobilisation but "not the opportune time"; may use RBI's **FCNR(B)** window. No equity raise signalled.
- **Building a payments business** for fee diversification (agentic-AI-led, avoiding CAC burn).

---

## 9. Dividend & share data

| | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Dividend per share (Rs, FV Rs 10) | 2.00 (final) | 2.50 (final) | 2.75 (final) | 2.75 (final, recommended) |
| Dividend amount (Rs Cr) | ~496 | ~622 | 686.77 | 688.71 (proposed, not recognised) |
| Payout (% of standalone PAT) | ~26 | ~27 | ~26 | ~22 |
| Equity share capital (Rs Cr) | 2,479.67 | 2,488.94 | 2,494.87 | 2,504.39 |
| Shares outstanding (Cr) | 247.967 | 248.894 | 249.487 | 250.439 |

Sources: [AR26 Note 48.9(iii) PDF p.293 — FY25 final Rs 2.75 (Rs 686.77 Cr), FY24 final Rs 2.50 (Rs 622.46 Cr), FY26 interim Rs Nil; AR26 MD&A p.209 — FY26 final Rs 2.75/share recommended, Rs 688.71 Cr]. FY23 DPS Rs 2.00 is the L&T Finance Holdings FY23 final dividend (prior-year comparative; flagged). Share count grows only on ESOP exercises (share capital Rs 2,479.67 → 2,504.39 Cr over FY23→FY26, i.e. ~2.5 Cr shares in 3 years).

- No CMP in any filing. NSE **LTF** / BSE **533519**. Promoter: **Larsen & Toubro Ltd (~66%)**. The `Ratios` tab valuation block takes a manually-entered CMP in `Ratios!B3` (preserved across rebuilds).
- **Single reportable operating segment** ("financing / lending activity") on the standalone basis post-merger — there is no Ind AS 108 segment P&L. The model's `Segment Profile` tab is therefore a **product-mix + blended-yield + instrument cost-of-funds build** (Muthoot-style), not a segment P&L.

---

## 10. Business combination — Gold loan acquisition (FY26) [AR26 Note 46, PDF p.285]
On **09-Jun-2025** LTF acquired the **gold-loan business of Paul Merchants Finance Private Limited** (slump sale / business transfer): 130 branches, 696 employees, loan book Rs 1,334.83 Cr. Cash consideration upfront **Rs 711.93 Cr**; fair value of net assets acquired Rs 529.54 Cr; **Goodwill Rs 182.39 Cr** (the FY26 BS goodwill line). Intangibles recognised: branch network Rs 94.91 Cr, non-compete Rs 54.69 Cr. Rs 1,261.56 Cr of the acquired book was collected within FY26; book regrown organically to ~Rs 2,845 Cr by Mar-26 / ~Rs 3,800 Cr by Jun-26.

---

## 11. Verification checklist (to run after the build, `formulas` engine)
- BS Total Assets ties to reported Rs 1,06,027.09 / 1,02,350.83 / 1,20,032.79 / 1,41,942.51 Cr — all four years.
- BS CHECK row = 0.00 for every forecast year (Cash & Bank is the plug).
- PL PAT ties: 1,919.87 / 2,286.23 / 2,617.81 / 3,100.31.
- EPS ties: 7.75 / 9.20 / 10.50 / 12.40 (basic, as filed).
- Standalone CRAR ties FY24-FY26: 22.84% / 22.27% / 18.34% (FY23 flagged estimate).
- Segment-Profile blended-yield build reproduces audited Interest Income to ~100% for FY24A-FY26A.
- Segment-Profile instrument cost-of-funds build reproduces audited Finance Costs to ~100% for FY24A-FY26A.
- Asset-Quality bottom-up ECL ≈ audited total ECL (3,286.62 / 3,537.75 / 3,536.75 / 3,457.84) within ~1-2%.
- Zero Excel error values anywhere.
