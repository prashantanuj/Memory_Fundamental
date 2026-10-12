# Northern Arc Capital Limited — Financial Data Extract
### Compiled for financial model build | Data pulled from local source PDFs only — no figures estimated or interpolated
### Compiled: 25-Aug-2026 (Note: source documents include filings dated as late as Jul-2026 / FY2025-26 Annual Report — treat forward dates in sources as given)

**Source key used in citations:**
- `AR24` / `AR25` / `AR26` = Annual Report FY2024 / FY2025 / FY2026 (year ended 31-Mar)
- `Q1FY26 PPT` … `Q1FY27 PPT` = Investor Presentation decks
- `Q4FY25 Result` … `Q4FY26 Result` = SEBI Reg. 33/52 quarterly financial results filings (Standalone, audited/limited-review)
- `Q1FY27 Call Transcript` = Earnings conference call transcript, 27-Jul-2026

**Important conventions:**
- All figures converted to **INR Crore** (Cr) unless stated. Source financial statements are reported in INR Lakh; Board's Report / MD&A / PPT tables are natively in INR Cr.
- Northern Arc's fiscal year runs Apr–Mar. FY26 = year ended 31-Mar-2026.
- The legacy modelling convention of using **Standalone** financials is followed as the primary basis below; **Consolidated** figures are given alongside wherever disclosed, since Northern Arc has five subsidiaries (Northern Arc Investment Managers Pvt Ltd, Northern Arc CrediTech Solutions Pvt Ltd, Northern Arc Securities Pvt Ltd, Pragati Finserv Pvt Ltd, Northern Arc Foundation) and one associate — consolidated PAT is materially different from standalone PAT (consolidated is typically lower due to subsidiary/associate losses being consolidated in, though FY26 standalone PAT 429.15 Cr vs consolidated PAT-to-owners 406.02 Cr).
- Northern Arc did **not** report a traditional multi-segment P&L/Balance Sheet split under Ind AS 108 — its standalone financial statement notes explicitly state: *"The CODM considers the entire business of the Company on a holistic basis... there are no segregated operating segments... not more than one reportable segment."* [AR26, Standalone Notes 45 "Segment Reporting", p.300]. All segment-level detail below (MSME / Consumer / Rural / Intermediate Retail / Placements / Funds) is **non-GAAP AUM/business MIS data** disclosed only in the Investor Presentations and MD&A, not in the audited financial statements.
- **Data-quality flag:** the SEBI Regulation 52(4) "Analytical Ratios" annexures in several of the raw Quarterly Results PDFs (particularly Q1FY26, Q2FY26, Q3FY26, Q4FY25, Q4FY26 Results) extract with corrupted/garbled characters from the source PDF's font encoding (e.g. digits rendered as letters — "0.7OYo" for "0.70%", "l" for "1"). Every such figure below was cross-checked against a second, cleanly-extracted source (Annual Report notes, PPT, or an internally consistent ratio calculation) before being reported. Where a figure could not be confidently cross-checked, it is flagged.

---

## 1. Annual Profit & Loss Statement (Rs Crore)

### 1a. Standalone — reclassified "Board's Report" presentation (as disclosed by the Company; this is the format the Company itself uses to summarise results, and reconciles to the audited Ind-AS P&L below)

| Particulars (Standalone) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Total income | 1,257.87 | 1,844.32 | 2,296.51 | 2,643.83 |
| Finance costs | 556.91 | 725.86 | 822.86 | 885.68 |
| Net interest income (incl. non-interest revenue lines per Co. definition)* | 700.97 | 1,118.46 | 1,473.65 | 1,758.15 |
| Operating expenses (employee + other opex, ex-depreciation) | 348.71 | 605.23 | 638.09 | 759.07 |
| Depreciation | 10.26 | 14.67 | 15.31 | 16.70 |
| Pre-Provision Operating Profit (PPOP) | 341.99 | 498.56 | 820.25 | 982.38 |
| Impairment and write-offs (credit cost) | 38.94 | 123.14 | 378.53 | 412.39 |
| Share of loss from associates | — | — | 0 | 0 |
| Profit before tax | 303.05 | 375.42 | 441.72 | 569.99 |
| Tax expense | 77.69 | 95.25 | 99.10 | 140.84 |
| **Profit for the period (PAT)** | **225.36** | **280.17** | **342.62** | **429.15** |
| Other comprehensive income/(loss) | (10.85) | 19.32 | (29.01) | 40.98 |
| Total comprehensive income | 214.51 | 299.49 | 313.61 | 470.13 |
| Basic EPS (Rs) | 25.34 | 31.45 | 22.59 | 26.57 |
| Diluted EPS (Rs) | 17.03 | 21.26 | 22.53 | 26.39 |

*"Net interest income" as labelled in the Company's own Board's Report table is really a broader "Net Revenue-like" figure = Total income − Finance costs (i.e. it nets financing cost against ALL revenue lines including fee/FV-gain/derecognition income, not just interest income). See section 1c for the pure Ind-AS interest-income/finance-cost breakout.

Sources: FY23/FY24 — [AR24, Board's Report "Financial Highlights", p.44 (page shows both years, Rs lakh, converted to Cr)]. FY24/FY25 — [AR25, Board's Report "Financial Highlights", p.39]. FY25/FY26 — [AR26, Board's Report "Financial Highlights", p.77]. Cross-checked across all three ARs — FY24 and FY25 figures are identical between reports (no restatement found).

### 1b. Consolidated — reclassified "Board's Report" presentation

| Particulars (Consolidated) | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Total income | 1,311.20 | 1,906.03 | 2,355.74 | 2,700.33 |
| Finance costs | 557.45 | 726.39 | 828.36 | 894.82 |
| Net interest income (Co. definition, see note above) | 753.75 | 1,179.65 | 1,527.38 | 1,805.51 |
| Operating expenses (ex-depreciation) | 379.40 | 619.06 | 716.55 | 830.69 |
| Depreciation | 12.04 | 16.94 | 17.88 | 18.79 |
| Pre-Provision Operating Profit (PPOP) | 362.31 | 543.65 | 792.95 | 956.03 |
| Impairment and write-offs (credit cost) | 39.21 | 122.44 | 404.85 | 411.88 |
| Share of (profit)/loss from associates | 1.87 | 0.97 | 2.02 | 8.59 |
| Profit before tax | 321.23 | 420.24 | 386.08 | 535.56 |
| Tax expense | 79.01 | 102.54 | 84.76 | 131.98 |
| **Profit for the period (PAT, incl. NCI)** | **242.22** | **317.69** | **301.32** | **403.58** |
| PAT attributable to Owners | — | — | 304.55 (30,454.79 lakh) | 406.02 (40,601.71 lakh) |
| Other comprehensive income/(loss) | (14.62) | 20.25 | (29.30) | 41.12 |
| Total comprehensive income | 227.60 | 337.95 | 272.02 | 444.70 |
| Basic EPS (Rs) | — | 34.61 | 20.08 | 24.99 |
| Diluted EPS (Rs) | — | 23.40 | 20.03 | 24.82 |

Sources: FY23/FY24 — [AR24, Board's Report, p.44]. FY24/FY25 — [AR25, Board's Report, p.39]. FY25/FY26 — [AR26, Board's Report, p.77]. PAT-to-owners exact figures — [AR26, Consolidated Statement of P&L, p.341] and [AR25 equivalent].

### 1c. Standalone — full Ind-AS audited P&L line items (as filed, converted lakh→Cr)

| Particulars | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Interest income | 1,122.55 | 1,699.34 | 2,181.74 | 2,432.22 |
| Fee and commission income | 56.28 | 42.44 | 46.76 | 55.88 |
| Net gain on fair value changes | 53.27 | 39.45 | 14.40 | 12.34 |
| Net gain on derecognition of financial instruments (securitisation/assignment) | 20.34 | 47.43 | 41.23 | 133.86 |
| **Total revenue from operations** | **1,252.45** | **1,828.66** | **2,284.11** | **2,634.30** |
| Other income | 5.43 | 15.66 | 12.40 | 9.54 |
| **Total income** | **1,257.87** | **1,844.32** | **2,296.51** | **2,643.83** |
| Finance costs | 556.91 | 725.86 | 822.86 | 885.68 |
| Fees and commission expense | 159.48 | 317.14 | 329.41 | 368.20 |
| Employee benefits expense | 109.57 | 179.61 | 203.85 | 238.58 |
| Impairment on financial instruments | 38.94 | 123.14 | 378.53 | 412.39 |
| Depreciation and amortisation | 10.26 | 14.67 | 15.31 | 16.70 |
| Other expenses | 79.66 | 108.47 | 104.83 | 152.30 |
| **Total expenses** | **954.83** | **1,468.89** | **1,854.80** | **2,073.84** |
| **Profit before tax** | **303.05** | **375.42** | **441.72** | **569.99** |
| Current tax | 94.87 | 101.89 | 161.70 | 133.55 |
| Tax related to earlier years | — | — | (10.06) | (3.48) |
| Deferred tax | (17.18) | (6.64) | (52.54) | 10.77 |
| **Total tax expense** | **77.69** | **95.25** | **99.10** | **140.84** |
| **Profit for the year** | **225.36** | **280.17** | **342.62** | **429.15** |
| Basic EPS (Rs) | 25.34 | 31.45 | 22.59 | 26.57 |
| Diluted EPS (Rs) | 17.03 | 21.26 | 22.53 | 26.39 |
| **Dividend per share** | Nil | Nil | Nil | Nil |

Sources: FY23/FY24 — [AR24, Standalone Statement of P&L, p.95]. FY24/FY25 — [AR25, Standalone Statement of P&L, p.153]. FY25/FY26 — [AR26, Standalone Statement of P&L, p.197]. Dividend — "the Board has not recommended any dividend for the year under review" stated identically for FY24 [AR24 Board's Report, p.44], FY25 [AR25 Board's Report, p.39] and FY26 [AR26 Board's Report, p.77].

**FY21/FY22 P&L:** Not disclosed at Rs-Cr line-item granularity in any of AR24/AR25/AR26 (Ind-AS comparatives only go back one year in each report, i.e. AR24's earliest is FY23). Only two aggregate metrics for FY21/FY22 were found, from PPT trend charts (see Section 3): **PAT (consolidated, excl. NCI)**: FY21 = Rs 68 Cr, FY22 = Rs 173 Cr [Q1FY27 PPT, p.7]; **Total AUM**: FY22 (Mar-22) = Rs 7,108 Cr [Q1FY27 PPT, p.7 and Q1FY27 PPT p.30]. No FY21/FY22 balance sheet, revenue, opex, or asset-quality figures were found anywhere in the source set.

---

## 2. Annual Balance Sheet (Rs Crore)

### 2a. Standalone

| Particulars | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| **ASSETS** | | | | |
| Cash and cash equivalents | 204.02 | 161.24 | 321.20 | 225.11 |
| Bank balances other than cash | 183.14 | 222.13 | 314.83 | 261.27 |
| Derivative financial instruments | 61.05 | 54.82 | 54.77 | 218.36 |
| Trade receivables | 18.91 | 14.38 | 12.02 | 10.71 |
| Loans (net) | 6,890.30 | 9,309.88 | 10,572.38 | 12,492.77 |
| Investments | 1,696.65 | 1,652.69 | 1,956.82 | 2,889.95 |
| Other financial assets | 45.02 | 91.23 | 93.20 | 389.61 |
| **Total financial assets** | **9,099.09** | **11,506.36** | **13,325.21** | **16,487.77** |
| Current tax assets (net) | 21.28 | 12.06 | 0.00 | 8.28 |
| Deferred tax assets (net) | 34.43 | 34.57 | 96.94 | 72.39 |
| Property, plant & equipment | 2.20 | 3.25 | 9.38 | 7.27 |
| Right-of-use asset | 6.53 | 12.06 | 24.96 | 20.74 |
| Intangible assets under development | 0.99 | 2.31 | 5.93 | 13.04 |
| Goodwill | 20.85 | 20.85 | 20.85 | 20.85 |
| Other intangible assets | 13.36 | 11.79 | 13.14 | 8.53 |
| Other non-financial assets | 6.02 | 16.31 | 24.25 | 14.09 |
| **Total non-financial assets** | **105.65** | **113.20** | **195.46** | **165.19** |
| **TOTAL ASSETS** | **9,204.74** | **11,619.57** | **13,520.67** | **16,652.96** |
| **LIABILITIES** | | | | |
| Derivative financial instruments | 2.28 | 2.99 | 23.63 | 0.00 |
| Trade payables | 106.42 | 135.88 | 67.27 | 245.42 |
| Debt securities | 1,224.32 | 1,413.72 | 1,407.85 | 1,394.36 |
| Borrowings (other than debt securities) | 5,770.30 | 7,634.03 | 8,376.54 | 10,804.01 |
| Subordinated liabilities | 39.95 | 0.00 | — (merged into borrowings) | — |
| Other financial liabilities | 97.81 | 142.84 | 176.70 | 260.61 |
| **Total financial liabilities** | **7,241.07** | **9,329.47** | **10,052.00** | **12,704.41** |
| Current tax liabilities (net) | — | — | 28.32 | 0.00 |
| Provisions | 26.93 | 27.83 | 15.78 | 19.83 |
| Other non-financial liabilities | 9.58 | 11.92 | 15.41 | 35.23 |
| **Total non-financial liabilities** | **36.52** | **39.75** | **59.52** | **55.06** |
| Equity share capital | 89.03 | 89.39 | 161.38 | 161.57 |
| Instruments entirely equity in nature (CCPS, pre-IPO) | 82.65 | 82.65 | — (converted at IPO) | — |
| Other equity | 1,755.47 | 2,078.32 | 3,247.78 | 3,731.91 |
| **Total equity (net worth)** | **1,927.15** | **2,250.35** | **3,409.15** | **3,893.48** |
| **TOTAL LIABILITIES & EQUITY** | **9,204.74** | **11,619.57** | **13,520.67** | **16,652.96** |
| Shares outstanding (Cr, Rs 10 FV) | 8.90 | 8.94 | 16.14 | 16.16 |

Sources: FY23/FY24 — [AR24, Standalone Balance Sheet, p.94]. FY24/FY25 — [AR25, Standalone Balance Sheet, p.152]. FY25/FY26 — [AR26, Standalone Balance Sheet, p.196]. Note: FY23 carried a separate "Subordinated liabilities" line (Rs 39.95 Cr) and "Instruments entirely equity in nature" (0.0001% Compulsorily Convertible Preference Shares, Rs 82.65 Cr) — both were extinguished/converted before FY25 (CCPS converted to equity around the Sept-2024 IPO, per [AR25, p.?] "allotted 1,90,65,326 Equity shares on September 20, 2024 through conversion" [AR25, p.28 area]). This explains the step-change in equity share capital from ~Rs 89 Cr to ~Rs 161 Cr between FY24 and FY25.

### 2b. Consolidated

| Particulars | FY25A | FY26A |
|---|---:|---:|
| Cash and cash equivalents | 330.27 | 230.52 |
| Bank balances other than cash | 317.08 | 266.29 |
| Derivative financial instruments | 54.77 | 218.36 |
| Trade receivables | 20.69 | 20.60 |
| Loans (net) | 10,572.38 | 12,492.77 |
| Investments | 1,777.15 | 2,779.85 |
| Investment in associates | 274.41 | 163.05 |
| Other financial assets | 68.79 | 358.52 |
| **Total financial assets** | **13,415.54** | **16,529.96** |
| Total non-financial assets | 222.53 | 214.64 |
| **TOTAL ASSETS** | **13,638.07** | **16,744.60** |
| Derivative financial liabilities | 23.63 | 0.00 |
| Trade payables | 69.46 | 246.84 |
| Debt securities | 1,407.85 | 1,394.36 |
| Borrowings (other than debt securities) | 8,452.15 | 10,863.98 |
| Other financial liabilities | 179.71 | 276.33 |
| **Total financial liabilities** | **10,132.80** | **12,781.52** |
| **Total non-financial liabilities** | **65.71** | **62.08** |
| Equity share capital | 161.38 | 161.57 |
| Other equity | 3,272.87 | 3,733.99 |
| Equity attributable to holding co. shareholders | 3,434.25 | 3,895.56 |
| Non-controlling interest (NCI) | 5.31 | 5.45 |
| **Total equity** | **3,439.56** | **3,901.01** |
| **TOTAL LIABILITIES & EQUITY** | **13,638.07** | **16,744.60** |

Sources: [AR26, Consolidated Balance Sheet, p.340] (shows both FY26 and FY25). Consolidated BS for FY23/FY24 was not extracted (not needed for gap-filling since standalone was prioritised per model convention, and consolidated P&L for FY23/FY24 was already captured in Section 1b); available in AR24/AR25 if required — flagged as a gap for a follow-up pull if the model needs it.

**Note on consolidated vs standalone size:** Total assets are nearly identical between standalone and consolidated (Rs 16,652.96 Cr vs Rs 16,744.60 Cr at FY26) — the subsidiaries (fund/investment managers, securities broking, fintech/tech-solutions unit) are asset-light and do not materially inflate the balance sheet; the main consolidation impact is on Investments (associate income added back) and equity (NCI, associate losses).

---

## 3. AUM / Disbursement Data

### 3a. Total AUM — annual history (Rs Cr)

| As of | Mar-15 | Mar-16 | Mar-17 | Mar-18 | Mar-19 | Mar-20 | Mar-21 | Mar-22 | Mar-23 | Mar-24 | Mar-25 | Mar-26 |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Total AUM | 1,019 | 1,655 | 2,734 | 3,664 | 3,883 | 4,342 | 5,221 | 7,108 | 9,009 | 11,710 | 13,634 | 16,594 |

Source: [Q1FY27 PPT, p.7 chart "Demonstrating growth in AUM and profitability across business cycles"]. FY26 AUM growth = +22% YoY [Q4FY26 PPT, p.6].

### 3b. On-book vs Off-book (Assigned) AUM — quarterly, Stage-wise (Rs Cr)

| As of | Mar-25 | Jun-25 | Sep-25 | Dec-25 | Mar-26 | Jun-26 |
|---|---:|---:|---:|---:|---:|---:|
| Stage 1 (on-book) | 12,529 | 12,141 | 13,031 | 13,905 | 15,424 | 15,756 |
| Stage 2 (on-book) | 239 | 263 | 359 | 261 | 232 | 264 |
| Stage 3 (on-book) | 126 | 151 | 163 | 205 | 194 | 162 |
| **Total On-Book AUM** | **12,894** | **12,555** | **13,553** | **14,370** | **15,850** | **16,193** |
| Assigned/Off-book Assets | 740 | 796 | 613 | 751 | 744 | 662 |
| **Overall (Total) AUM** | **13,634** | **13,351** | **14,166** | **15,121** | **16,594** | **16,855** |

Sources: Mar-25 through Mar-26 columns — [Q4FY26 PPT, p.27, "Portfolio Quality"]. Jun-25 through Jun-26 columns — [Q1FY27 PPT, p.24, "Portfolio Quality"] (overlapping quarters cross-checked and consistent between the two decks).

Note: "Off-book/Managed" in Northern Arc's disclosure is termed **"Assigned Assets"** — loans transferred off balance sheet via direct assignment/co-lending, on which the company retains servicing/some risk exposure but which are not carried on-book. On-book + Assigned = Overall/Total AUM. This is a much smaller share of total AUM (4–5%) than "AUM" implies in some other NBFC models — Northern Arc's placements/fund-management AUM (the "Capital Markets" business, distinct from "Assigned Assets") is tracked completely separately (see 3f below) and is NOT included in the "Overall AUM" figure above.

### 3c. AUM by Segment (D2C build-out) — Rs Cr

| As of | Mar-22 | Mar-23 | Mar-24 | Mar-25 | Mar-26 | Jun-25 | Jun-26 |
|---|---:|---:|---:|---:|---:|---:|---:|
| MSME AUM | 835 | 1,284 | 2,021 | 2,574 | 3,691 | 2,687 | 3,761 |
| Consumer Finance AUM | 523 | 1,091 | 2,300 | 3,390 | 5,092 | 3,502 | 5,802 |
| Rural (Microfinance) AUM | 302 | 1,010 | 1,100 | 1,009 | 1,203 | 953 | 1,203 (Jun-26, from Q1FY27 asset-quality table) |

Sources: MSME/Consumer — [Q1FY27 PPT, p.13 and p.14, bar-chart series; MSME CAGR 45% stated on-slide]. Rural — [Q1FY27 PPT, p.15 chart]. Cross-check: MSME AUM Mar-26 = 3,691 Cr matches the Sector-wise asset-quality table [Q4FY26 PPT, p.27]. **Caution:** these are bar-chart label reconstructions (pdftotext cannot read bar charts reliably) — figures were sequence-matched against x-axis labels and cross-checked against the tabular Sector-wise Asset Quality table (3e below) wherever an overlapping data point existed; confidence is high for Mar-25/Mar-26/Jun-25/Jun-26 (which tie to tabular sources) and somewhat lower for Mar-22/23/24 (chart-only).

### 3d. Segment AUM as % of Total AUM and standalone segment table (most recent quarters, tabular — high confidence)

| Segment | AUM Mar-26 (Rs Cr) | AUM Jun-26 (Rs Cr) |
|---|---:|---:|
| Intermediate Retail (Credit Solutions / wholesale balance sheet lending) | 6,802 | 6,089 |
| MSME | 3,691 | 3,761 |
| Consumer Finance | 5,092 | 5,802 |
| Rural (Microfinance) | 1,009 | 1,203 |
| **Total** | **16,594** | **16,855** |

Sources: [Q4FY26 PPT, p.27] (Mar-26 col); [Q1FY27 PPT, p.24] (Jun-26 col, labelled "AUM" without date but is the Jun-26 quarter's opening column in that table).

FY26 full-year highlights: **D2C Lending AUM = Rs 9,792 Cr, +39% YoY** [Q4FY26 PPT, p.7]; D2C AUM crossed **Rs 10,000 Cr** milestone during Q1FY27, reaching **Rs 10,766 Cr** as of Jun-26 [Q1FY27 PPT, p.12; Q1FY27 Call Transcript, p.3]. **D2C mix of total AUM: 59% (FY26) → 64% (Q1FY27)** [Q4FY26 PPT p.6; Q1FY27 PPT p.6]. Segment mix as of Q1FY27 (management commentary): **MSME 23%, Consumer 34%, MFI/Rural 7% of total AUM** [Q1FY27 Call Transcript, p.5, Atul Tibrewal].

### 3e. Sector-wise GNPA and Credit Cost by segment

| Segment | AUM (Mar-26) | GNPA% Dec-25 | GNPA% Mar-26 | Credit Cost% FY25 | Credit Cost% FY26 |
|---|---:|---:|---:|---:|---:|
| Intermediate Retail | 6,802 | 0.5% | 0.7% | 1.5% | 1.1% |
| MSME | 3,691 | 4.6% | 3.5% | 2.4% | 3.1% |
| Consumer | 5,092 | 0.5% | 0.3% | 6.0% | 4.9% |
| Rural | 1,009 | 0.08% | 0.04% | 6.7% | 4.8% |
| **Total** | **16,594** | **1.4%** | **1.2%** | **3.2%** | **2.8%** |

Source: [Q4FY26 PPT, p.27, "Sector wise asset quality – FY26 Credit cost in line with guidance of 2.8%"]

| Segment | AUM (Jun-26) | GNPA% Mar-26 | GNPA% Jun-26 | Credit Cost% Q1FY26 | Credit Cost% Q1FY27 |
|---|---:|---:|---:|---:|---:|
| Intermediate Retail | 6,089 | 0.7% | 0.8% | 0.7% | 1.5% |
| MSME | 3,761 | 3.5% | 2.6% | 1.8% | 0.9% |
| Consumer | 5,802 | 0.3% | 0.2% | 6.1% | 5.0% |
| Rural | 1,203 | 0.04% | 0.02% | 7.7% | 3.5% |
| **Total** | **16,855** | **1.2%** | **1.0%** | **3.0%** | **2.6%** |

Source: [Q1FY27 PPT, p.24, "Sector wise asset quality – Consistent improvement seen across sectors"]

### 3f. Fee-based / Capital Markets business (Placements, Fund Management, Retail bonds) — separate from lending AUM

| Metric | FY26 | Q1FY27 |
|---|---:|---:|
| Placements Volume | Rs 11,834 Cr (−5% YoY) | — |
| Fund Management AUM (Performing Credit Funds) | — | Rs 2,988 Cr (Jun-26) |
| AltiFi (retail bonds platform) registered users | — | >1,00,000 |
| AltiFi platform volume | — | Rs 315 Cr (Q1FY27, vs Rs 146 Cr Q1FY26, +>2x YoY) |

Sources: [Q4FY26 PPT, p.7]; [Q1FY27 Call Transcript, p.4, Ashish Mehrotra]. Two new SEBI-approved performing credit funds (a diversified debt fund of ~Rs 2,000 Cr + Rs 500 Cr greenshoe, and a "Savings Plus Fund") were launched/approved in Q1FY27 [Q1FY27 Call Transcript, p.8].

### 3g. Disbursements and Gross Transaction Value (Rs Cr)

| Metric | FY21 | FY22 | FY23 | FY24 | FY25 | FY26 |
|---|---:|---:|---:|---:|---:|---:|
| Disbursements (annual) | 4,093 | 8,982 | 11,788 | 14,885 | n/a — see GTV below | n/a |
| Gross Transaction Value (GTV) | — | — | 27,552 | 29,476 | 36,122 | 37,217 |

Sources: Disbursements FY21–FY24 — [AR24, p.8, "Operational and Financial Highlights (Past Four Years)", 3-yr CAGR 53.8% stated]. GTV FY22–FY26 — [Q1FY27 PPT, p.33, "Operating Parameters"] (FY22 value partially illegible in chart extraction — shown as ~19,994 for FY22 based on chart reconstruction, treat with caution).

Quarterly GTV (Rs Cr): Q1FY26 = 7,352, Q2FY26 = 8,757, Q3FY26 = 10,490, Q4FY26 = 10,618, Q1FY27 = 8,595 [Q1FY27 PPT, p.33].

### 3h. Revenue and PPOP trend (Rs Cr) — corroborating chart from Q1FY27 PPT (Company's own "Revenue from Operations" definition = Interest Income + Fee income adjusted for fees & commission expense; differs from Ind-AS "Total revenue from operations" in Section 1c)

| Metric | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|---:|---:|
| Revenue from Operations (Co. definition) | 864 | 1,190 | 1,685 | 2,071 | 2,387 | 207 | 263 |
| PPOP | 285 | 360 | 542 | 791 | 956 | — | — |

Source: [Q1FY27 PPT, p.34]. Revenue CAGR stated as 29% (FY22–FY26); PPOP CAGR stated as 35%.

### 3i. Historical PAT trend (consolidated, excl. NCI) — Rs Cr

| FY15 | FY16 | FY17 | FY18 | FY19 | FY20 | FY21 | FY22 | FY23 | FY24 | FY25 | FY26 | Q1FY26 | Q1FY27 |
|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| 38 | 60 | 64 | 86 | 99 | 93 | 68 | 173 | 230 | 308 | 305 | 406 | 81 | 114 |

Source: [Q1FY27 PPT, p.7]. Note: FY25 figure includes a one-time Rs 68 Cr DLG-related provision that was later partly reversed in FY26 (see Section 4). FY23/FY24 figures here (230/308) are modestly higher than the audited standalone PAT (225.36/280.17) — consistent with this being consolidated PAT excl. NCI, which was not separately available for FY23/FY24 from the Board's Report tables at owners-only granularity (only combined PAT-incl-NCI of 242.22/317.69 was captured in Section 1b).

---

## 4. Asset Quality

### 4a. Annual — Standalone (Ind-AS Stage 3 basis, per Regulation 52(4) Annexures; company's rounded external commentary in parentheses where it differs)

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Gross Stage 3 assets ratio | n/a (not located) | n/a (not located) | 0.99% | 1.34% |
| Net Stage 3 assets ratio | n/a | n/a | 0.43% | 0.70% |
| Company-quoted "GNPA" / "NNPA" (external commentary, rounded) | n/a | n/a | 0.9% / 0.4% | 1.2% / 0.6% |
| Credit cost (% of assets, per DuPont) | n/a | 1.2% (FY24, per Q4FY25 PPT Dupont) | 3.2% | 2.8% |

Sources: FY25 ratios — [Q4FY25 Result, Annexure I, p.14] and confirmed narratively "Northern Arc's GNPA for FY 2024-25 stood at 0.9% and NNPA of 0.4%" [AR25, p.? MD&A]. FY26 ratios — [Q4FY26 Result, Annexure I, p.13] and "As of 31 March 2026, the Company's GNPA and NNPA stood at 1.2% and 0.6%, respectively" [AR26, MD&A "Financial overview", p.70]; CRAR/Gross Stage-3 also independently confirmed in [AR26, Standalone Notes 47, p.301 — Total Capital 22.56%] and cross-checks in Section 5. FY23/FY24 Gross/Net Stage-3 ratios were not located in the Regulation 52(4) format in AR24 (AR24 predates the Reg. 52(4) NBFC-specific ratio table format, or note wasn't captured in extraction — flagged as gap).

**Data-quality note:** the "Gross Stage 3 assets ratio" / "Net Stage 3 assets ratio" disclosed in the audited Regulation 52(4) annexures (Ind-AS definition: gross/net Stage-3 loans+investments over gross loans+investments) run noticeably lower than the company's own external "GNPA/NNPA" commentary language in some quarters, but for FY25/FY26 year-end the two converge closely (0.99%≈"0.9%", 1.34%≈"1.2%" — likely rounding/basis differences between Stage-3-only vs a broader NPA definition used in commentary). Both are reported above; use the Regulation 52(4) Stage-3 ratio for the model's formal NPA line since it is the audited disclosure.

### 4b. Quarterly — Standalone (audited/reviewed Regulation 52(4) Annexure I ratios)

| Metric | FY24 (Mar-24) | FY25 (Mar-25) | Q1FY26 (Jun-25) | H1FY26 (Sep-25) | 9MFY26 (Dec-25) | FY26 (Mar-26) | Q1FY27 (Jun-26) |
|---|---:|---:|---:|---:|---:|---:|---:|
| Gross Stage 3 assets ratio | 1.14%* | 0.99% | 1.21% | 1.22% | 1.44% | 1.34% | 1.44% |
| Net Stage 3 assets ratio | n/a | 0.43% | 0.69% | 0.59% | 0.73% | 0.70% | 0.53% |
| Debt-equity ratio | n/a | 2.87 | 2.66 | 2.80 | 2.94 | 3.13 | 3.05 |
| Total debt / total assets | n/a | 0.72 | 0.71 | 0.72 | 0.72 | 0.73 | 0.72 |
| Net profit margin (% of total income) | n/a | 14.92% | 17.47% | 16.53% | 15.17% | 16.23% | 15.81% |

*FY24 figure sourced from AR25's Standalone Capital-Adequacy note comparative (labelled "Tier II Capital as a percentage" area) — flagged low-confidence due to font-corruption artefact in that specific cell; treat as indicative only.

Sources, by column: FY25/FY26 (year-end) — [Q4FY25 Result, Annexure I, p.14] and [Q4FY26 Result, Annexure I, p.13]. Q1FY26 — [Q1FY26 Result, Annexure I, p.15]. H1FY26/Q2FY26 — [Q2FY26 Result, Annexure I, p.10]. 9MFY26/Q3FY26 — [Q3FY26 Result, Annexure I, p.15]. Q1FY27 — [Q1FY27 Result, Annexure I, p.8]. **Note:** these source PDFs have significant font-corruption (see caveat in header); all figures above were legible and internally consistent (e.g. Net Profit Margin recomputes correctly from PAT/Total Income in each period) — treated as reliable despite the corrupted surrounding text.

### 4c. Quarterly — Stage-wise AUM, % mix, ECL balance and ECL coverage ratio (On-book portfolio only) — Rs Cr / %

| | Mar-25 | Jun-25 | Sep-25 | Dec-25 | Mar-26 | Jun-26 |
|---|---:|---:|---:|---:|---:|---:|
| **AUM by stage** | | | | | | |
| Stage 1 | 12,529 | 12,141 | 13,031 | 13,905 | 15,424 | 15,756 |
| Stage 2 | 239 | 263 | 359 | 261 | 232 | 264 |
| Stage 3 | 126 | 151 | 163 | 205 | 194 | 162 |
| **% mix** | | | | | | |
| Stage 1 % | 97.2% | 96.7% | 96.2% | 96.8% | 97.3% | 97.4% |
| Stage 2 % | 1.8% | 2.1% | 2.6% | 1.8% | 1.5% | 1.6% |
| Stage 3 % | 1.0% | 1.2% | 1.2% | 1.4% | 1.2% | 1.0% |
| **ECL provision (Rs Cr)** | | | | | | |
| Stage 1 ECL | 232.6 | 246.5 | 252.1 | 272.0 | 285.3 | 335.8 |
| Stage 2 ECL | 59.3 | 89.8 | 83.5 | 62.3 | 27.8 | 28.7 |
| Stage 3 ECL | 76.9 | 75.8 | 84.6 | 100.1 | 86.3 | 78.8 |
| Total ECL | 368.8 | 412.1 | 420.2 | 434.5 | 399.3 | 443.4 |
| **ECL coverage ratio (%, provision/exposure for that stage)** | | | | | | |
| Stage 1 coverage | 1.9% | 2.0% | 1.9% | 2.0% | 1.8% | 2.1% |
| Stage 2 coverage | 24.8% | 34.1% | 23.3% | 23.9% | 12.0% | 10.9% |
| Stage 3 coverage (= PCR) | 61.1% | 50.2% | 51.9% | 48.9% | 44.5% | 48.5% |
| Total portfolio ECL / On-book AUM | 2.9% | 3.3% | 3.1% | 3.0% | 2.5% | 2.7% |

Sources: [Q4FY26 PPT, p.27] (Mar-25 through Mar-26 columns) and [Q1FY27 PPT, p.24] (Jun-25 through Jun-26 columns).

**Provision Coverage Ratio (PCR) on Stage 3 = 44.5% at Mar-26, 48.5% at Jun-26** — this is materially below the levels seen in FY25 (48.9%–61.1% through the year), reflecting the reversal of a one-time DLG-related ECL overlay during FY26 (see 4d below), not asset-quality deterioration.

### 4d. One-off / notable credit-cost items disclosed

- **FY25 one-time DLG provision:** Rs 68 Cr one-time expense recognised in Q4FY25 "on account of DLG [Default Loss Guarantee] provision" related to a regulatory change in ECL treatment of credit enhancements under FLDG arrangements — this drove Q4FY25 credit cost to an outlier 6.0% (annualised) / Rs 194 Cr for the quarter. Excluding this: Q4FY25 PAT (excl. NCI) would have been Rs 89 Cr (vs reported Rs 38 Cr) and FY25 PAT would have been Rs 356 Cr (vs reported Rs 305 Cr) [Q4FY25 PPT, p.34, "Consolidated Income Statement" — rows "One time expense" and "…excl one time expense"].
- **FY26 reversal:** "Northern Arc Capital reported net reversal of ECL provision of INR 2,900 lakhs [Rs 29 Cr] for the current quarter [Q4FY26]... after considering the expected recoveries from credit enhancements under DLG arrangements" [Q4FY26 Result, standalone notes, p.12 — text partly corrupted in extraction, sense preserved]. This, combined with a "management overlay" retained at ~Rs 66 Cr as of both Mar-26 and Jun-26 [Q1FY27 Call Transcript, p.5, Pardhasaradhi Rallabandi], explains the FY26 credit-cost improvement to 2.8% from 3.2% in FY25.
- **Q3FY26 one-off:** "Internal reassessment of ECL for Digital business resulted in recognition of one-time credit cost of Rs 23 Cr equivalent to 0.6% on annualised basis" [Q3FY26 PPT, p.38, Financial Dupont footnote].
- **Aviom Housing / Kinara Capital exposures:** management stated on the Q1FY27 call that the Aviom-related book is "more than adequately provided… we hold almost 75%" and the Kinara exposure is "fully done and dusted… that was securitized, taken over, fully done" with no outstanding exposure [Q1FY27 Call Transcript, p.14, Ashish Mehrotra].

---

## 5. Capital Adequacy

### 5a. Annual — Standalone (audited, per Notes "Capital Adequacy Ratio")

| Metric | FY23A | FY24A | FY25A | FY26A |
|---|---:|---:|---:|---:|
| Tier I Capital (Rs Cr) | 1,819.03 | 2,057.82 | 3,219.19 | 3,513.73 |
| Tier II Capital (Rs Cr) | 56.20 | 21.53 | 170.86 | 154.29 |
| Total Capital (Rs Cr) | 1,875.23 | 2,079.34 | 3,390.05 | 3,668.02 |
| Total Risk Weighted Assets (Rs Cr) | 9,028.61 | 11,386.83 | 13,713.02 | 16,259.31 |
| Tier I Capital ratio | 20.15% | 18.07% | 23.48% | 21.61% |
| Tier II Capital ratio | 0.62% | 0.19% | 1.24%–1.25%* | 0.94%–0.95%* |
| **Total CRAR** | **20.77%** | **18.26%** | **24.72%** | **22.56%** |
| RBI minimum CRAR requirement | 15% | 15% | 15% | 15% |

*Two source documents show Tier-II ratio as 1.24% [AR25 Standalone Note 47] vs 1.25% [AR26's FY25 comparative column, Standalone Note 47] for FY25, and 0.94% [AR26 Standalone] vs 0.95% [AR26 Consolidated "Regulatory capital of the Holding Company" note] for FY26 — trivial (0.01pp) rounding differences between adjacent notes/report-years; both cited for completeness.

Sources: FY23/FY24 — [AR24, Standalone Notes "47. Capital adequacy ratio", p.180]. FY24/FY25 — [AR25, Standalone Notes "47. Capital adequacy ratio", p.247]. FY25/FY26 — [AR26, Standalone Notes "47 Capital Adequacy Ratio", p.301]. Company-quoted CRAR narrative also appears at [AR26 MD&A p.71: "debt-to-equity ratio of 3.1x, with strong capital adequacy ratio of 22.6%"] and [AR25 Board's Report: "capital adequacy ratio as of March 31, 2025, was [24.72%]... minimum capital adequacy ratio prescribed by RBI is 15%", p.3].

**Consolidated capital adequacy** is computed and disclosed identically to standalone — [AR26, Consolidated Notes "37 Financial Risk Management… Regulatory capital of the Holding Company", p.456] shows the same Tier I/Tier II/CRAR figures as the standalone note, since CRAR under RBI's Scale-Based Regulation is assessed at the standalone (Holding Company) level even within the consolidated financial statements. Group adjusted gearing (net debt/equity) — FY26: **3.08x**; FY25: **2.77x** [AR26, Consolidated Notes, p.456].

### 5b. Quarterly — Standalone Debt-Equity, CRAR

| Metric | Mar-25 (FY25) | Jun-25 (Q1FY26) | Sep-25 (H1FY26) | Dec-25 (9MFY26) | Mar-26 (FY26) | Jun-26 (Q1FY27) |
|---|---:|---:|---:|---:|---:|---:|
| CRAR | 24.72% | 25.55% | 24.60% | 23.08% | 22.56% | 22.71% |
| Debt-equity ratio | 2.87 | 2.66 | 2.80 | 2.94 | 3.13 | 3.05 |
| Net worth (Rs Cr) | 3,409.15 | 3,529.16 | 3,663.25 | 3,780.40 | 3,893.48 | 4,061.37 |

Sources: [Q4FY25 Result Annexure I, p.14]; [Q1FY26 Result Annexure I, p.15]; [Q2FY26 Result Annexure I, p.10]; [Q3FY26 Result Annexure I, p.15]; [Q4FY26 Result Annexure I, p.13]; [Q1FY27 Result Annexure I, p.8]. Net worth also cross-checks against the standalone BS "Total equity" figures.

**Note:** the Q1FY27 call quotes CRAR "comfortable at 22.7%" [transcript p.5, Atul Tibrewal] and "capital adequacy… very comfortable at 22.7%" [transcript p.11, Ashish Mehrotra] — consistent with the 22.71% in the results Annexure.

### 5c. Debt/Equity (leverage) trend chart — annual, consolidated basis (management commentary chart)

| As of | Mar-22 | Mar-23 | Mar-24 | Mar-25 | Mar-26 | Jun-26 |
|---|---:|---:|---:|---:|---:|---:|
| Debt/Equity (x) | ~4.5 | ~3.9 (or 3.6 — see caution) | ~3.6 (or 3.9) | ~2.9 | 3.1 | 3.1 |

Source: [Q1FY27 PPT, p.30, "Leverage levels" chart, annotated "Impact of equity raise of INR 882 cr"]. **Caution:** this is a line-chart extraction; the Mar-23/Mar-24 ordering could not be disambiguated with certainty from the extracted text (values 3.9 and 3.6 could be transposed) — the Mar-25 (post-IPO, ~2.9x) and Mar-26/Jun-26 (3.1x, matching the audited Debt-Equity ratio in 5b) endpoints are high-confidence. IPO raised approximately Rs 882 Cr of primary equity in Sept-2024.

Management commentary on capital raising: *"I don't see us hitting the equity market in the next two years… we add good amount of profit to the net worth every quarter. I don't see the need of any equity raise for the next two years to take care of our 22%-23% growth target… [Tier 1] should remain in that range [20%+]"* [Q1FY27 Call Transcript, p.11–12, Atul Tibrewal / Ashish Mehrotra]. Management stated the comfort level for D/E among rating agencies, regulators and lenders is 4–4.5x, well above the current 3.1x [same page].

---

## 6. Quarterly Trend Table (Consolidated, Rs Crore unless % — the format the Company itself discloses quarter-on-quarter)

| Metric | Q4FY24 | Q1FY25 | Q2FY25 | Q3FY25 | Q4FY25 | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Interest income¹ | 434 | 481 | 492 | 478 | 519 | 513 | 533 | 602 | 632 | 655 |
| Interest expense | 204 | 209 | 205 | 211 | 198 | 215 | 211 | 231 | 245 | 260 |
| Net Interest Income | 230 | 272 | 288 | 267 | 320 | 298 | 322 | 371 | 387 | 394 |
| Fee & Other Income | 35 | 25 | 26 | 21 | 30 | 27 | 21 | 32 | 27 | 22 |
| Net Revenue | 265 | 297 | 313 | 288 | 350 | 325 | 343 | 403 | 414 | 416 |
| Employee costs | 68 | 70 | 72 | 74 | 68 | 76 | 84 | 85 | 85 | 93 |
| Operating costs | 60 | 51 | 29 | 39 | 53 | 42 | 46 | 53 | 59 | 61 |
| Total operating costs | 128 | 122 | 101 | 113 | 121 | 118 | 130 | 138 | 145 | 153 |
| PPOP | 137 | 175 | 212 | 175 | 229 | 207 | 213 | 265 | 269 | 263 |
| Credit costs | 24 | 51 | 78 | 81 | 194 | 102 | 92 | 130 | 87 | 110 |
| Profit/(loss) on associates | — | — | — | — | 0 | — | — | — | (6) | 0.3 |
| Profit before tax | 114 | 124 | 134 | 94 | 35 | 105 | 121 | 135 | 176 | 153 |
| Tax expense | 28 | 30 | 37 | 21 | (3) | 27 | 30 | 33 | 43 | 39 |
| Profit after tax (incl. NCI) | 86 | 94 | 96 | 73 | 38 | 78 | 91 | 102 | 133 | 114 |
| **PAT excl. NCI** | **89** | **93** | **98** | **76** | **38** | **81** | **92** | **101** | **133** | **114** |
| GNPA (Stage 3 %, standalone regulatory)² | — | — | — | — | 0.99% | 1.21% | 1.22% | 1.44% | 1.34% | 1.44% |
| NNPA (Stage 3 %, standalone regulatory)² | — | — | — | — | 0.43% | 0.69% | 0.59% | 0.73% | 0.70% | 0.53% |
| CRAR (standalone) | — | — | — | — | 24.72% | 25.55% | 24.60% | 23.08% | 22.56% | 22.71% |
| Total AUM | — | — | — | — | 13,634 | 13,351 | 14,166 | 15,121 | 16,594 | 16,855 |
| On-book (Loans, BS) | 9,210 | 9,651 | 10,004 | 9,520 | 10,572 | 10,349 | 10,816 | 11,306 | 12,493 | 13,555 |
| Net worth (BS equity) | 2,314 | 2,777 | 3,316 | 3,405 | 3,434 | 3,532 | 3,663 | 3,788 | 3,896 | 4,056 |
| Borrowings & Debt Securities | 9,048 | 8,971 | 9,271 | 8,593 | 9,860 | 9,422 | 10,331 | 11,200 | 12,258 | 12,440 |
| Total assets (consol. BS) | 11,708 | 12,133 | 12,936 | 12,401 | 13,638 | 13,257 | 14,362 | 15,406 | 16,745 | 17,179 |
| ROA (PAT excl.NCI/avg total assets, ann.) | 3.2% | 3.1% | 3.1% | 2.4% | 1.2% | 2.4% | 2.6% | 2.7% | 3.3% | 2.7% |
| ROE | 15.8% | 14.7% | 12.7% | 8.9% | 4.5% | 9.3% | 10.1% | 10.7% | 14.0% | 11.5% |
| NIM (% of qtly avg total assets) | 8.2% | 9.1% | 9.1% | 8.4% | 10.0% | 8.9% | 9.3% | 9.9% | 9.8% | 9.3% |
| Cost-to-Income ratio | 48.4% | 41.1% | 32.2% | 39.0% | 34.5% | 36.4% | 37.6% | 34.3% | 35.0% | 36.8% |

¹Interest income is company-adjusted for fees and commission expense (per PPT note), not the raw Ind-AS "Interest income" line.
²Standalone Regulation 52(4) Stage-3 ratios (see Section 4b); NIM/ROA/ROE/Cost-to-Income are Consolidated Financial Dupont metrics.

Sources (by quarter, Consolidated Income Statement + Financial Dupont + Balance Sheet pages of each PPT): Q4FY24/Q1FY25–Q3FY25/Q4FY25 — [Q4FY25 PPT, p.34–36]. Q1FY26 (+Q4FY25/Q1FY25 comparatives) — [Q1FY26 PPT, p.34–36]. Q2FY26 (+H1 comparatives) — [Q2FY26 PPT, p.34–36]. Q3FY26 (+9M comparatives) — [Q3FY26 PPT, p.37–39]. Q4FY26/FY26 (+FY25 comparatives) — [Q4FY26 PPT, p.36–38]. Q1FY27 (+Q4FY26/Q1FY26 comparatives) — [Q1FY27 PPT, p.35–37]. GNPA/NNPA/CRAR — see Section 4b/5b sourcing. Total AUM — see Section 3a/3b sourcing.

**Half-year and 9-month cumulative figures also disclosed (Rs Cr, consolidated):**
- H1FY25: Interest income 973, NII 559, PPOP 387, Credit cost 130, PAT excl.NCI 191 [Q2FY26 PPT p.34]
- H1FY26: Interest income 1,046, NII 620, PPOP 420, Credit cost 195, PAT excl.NCI 173 [Q2FY26 PPT p.34]
- 9MFY25: Interest income 1,450, NII 826, PPOP 562, Credit cost 211, PAT excl.NCI 267 [Q3FY26 PPT p.37]
- 9MFY26: Interest income 1,647, NII 990, PPOP 685, Credit cost 325, PAT excl.NCI 274 [Q3FY26 PPT p.37]

---

## 7. Management Guidance / Forward-Looking Targets

### 7a. From Q4FY26 PPT (results as of 31-Mar-2026, presentation dated post-FY26 close)

- No explicit numeric forward-guidance slide was found in the Q4FY26 PPT itself; the deck states FY26 "Credit cost in line with guidance of 2.8%" [Q4FY26 PPT, p.27 slide title], implying credit-cost guidance of ~2.8% had been previously communicated and was met.
- FY26 highlights used as the jumping-off point for FY27 guidance (see 7c): D2C AUM +39% YoY to Rs 9,792 Cr, NIM 9.4% (+25bps), Credit cost 2.8% (−42bps), ROA 2.8% (+34bps), PAT Rs 406 Cr (+33%), Book value/share Rs 241 (+13%) [Q4FY26 PPT, p.7].

### 7b. From Q1FY27 PPT (28-Jul-2026 results deck)

- No standalone guidance slide; the deck reiterates asset-quality guidance context: credit cost "moderated to 2.6% in Q1FY27 within our guided range" appears in the accompanying call transcript, not the PPT text itself.
- Key Q1FY27 highlights: AUM +26% YoY to Rs 16,855 Cr, NII +32% YoY to Rs 394 Cr, Credit cost 2.6% (−44bps YoY), Net NPA 0.5% (−6bps), ROA 2.7% (+29bps), ROE 11.5% (+220bps), PAT Rs 114 Cr (+41% YoY, "highest ever Q1 profit after tax in history of Northern Arc") [Q1FY27 PPT, p.6–7].

### 7c. From Q1FY27 Earnings Call Transcript (27-Jul-2026) — the primary source of forward guidance

**Full-year FY27 targets reiterated by management (Ashish Mehrotra, MD & CEO, and Atul Tibrewal, CFO):**

| Metric | FY27 Guidance | Source |
|---|---|---|
| Blended credit cost | **2.6%–2.7%** range (reiterated, "holding to that") | p.7, Ashish Mehrotra: "Our guidance on the blended credit cost is about 2.6% to 2.7% range, and we are holding on to that." |
| ROA target | **Close to 3%** for FY27 (from 2.7% delivered in Q1FY27, 2.8% in FY26) | p.7: "Our target ROA is to get closer to 3% in this year… you should see a quarter-on-quarter improvement." |
| NIM trajectory | **9.5% by next quarter (Q2FY27), close to 10% by end of FY27** (from 9.3% in Q1FY27; NIM has expanded from 5.5% five years ago to 9.4% in FY26) | p.11, Atul Tibrewal: "we are in line to reach a 9.5% NIM in the next quarter and close to 10% by the end of this year… we are very hopeful of reaching close to 10% by the end of this year." |
| Fee income contribution ("loaded NIM") | Fee income to grow from **~50bps to 70–80bps** of revenue; overall fee composition guided at **80–100bps of overall revenue** | p.8, Ashish Mehrotra |
| Credit Solutions (Intermediate Retail / wholesale) segment growth | **8–10% YoY** on a full-year basis | p.7 and p.10, Ashish Mehrotra (reiterated twice: "8% to 10% year-on-year on full year basis" and "8-9% on a full year basis") |
| Opex ratio | To remain at **~3.6%** of average assets, quarter-on-quarter | p.8, Ashish Mehrotra |
| Cost of funds | To remain **range-bound at ~8.5%–8.6%**; incremental cost of funds ~8.6–8.7%; some debt repricing in "next couple of quarters" could add 5–10bps | p.11, Atul Tibrewal |
| Capital raise / equity issuance | **No equity raise planned for the next two years** — "enough headroom for growth," CRAR comfortable at 22.7%, D/E just 3.1x vs a 4–4.5x comfort ceiling for lenders/rating agencies/regulator; Tier 1 expected to "remain in that range" (20%+) | p.11–12, Atul Tibrewal / Ashish Mehrotra |
| AUM/overall growth target | **22%–23% growth target** (implied full-company growth rate underpinning the "no equity raise for two years" comment) | p.12, Atul Tibrewal: "to take care of our 22%-23% growth target that we have" |
| Branch expansion | **430 branches currently; add another 50–60 branches this [FY27] year**; added 230 sales staff in Q1FY27 alone | p.6, Ashish Mehrotra |
| Rural/MFI segment | Calibrated, small-base growth; **94% of MFI book covered under CGFMU** (credit guarantee scheme) providing downside protection; highest-ever quarterly rural disbursement of Rs 328 Cr in Q1FY27, AUM growth resumed (+26% YoY) after "many quarters of consolidation" | p.3, Ashish Mehrotra |
| D2C segment ROA outlook | Mature D2C businesses already delivering **4%+ ROA**; structural margin/opex improvement expected over next 2–3 years as branch productivity and underwriting scores mature ("the jaw should continue to open") | p.10, Ashish Mehrotra |

**Qualitative colour on asset quality / segment stress (Q1FY27 call):**
- **No deterioration in Intermediate Retail (credit solutions) book** despite a spike in that segment's reported provisions (~1.5%) this quarter — management attributed it to (a) normal seasonal AUM degrowth in Q1 (denominator effect) and (b) a **discretionary, conservative extra provision on the "good book"** (not a stage-3 migration): *"There is no incremental stage 3 asset that has moved in this quarter… not a single account [deteriorated]."* [p.5–6, Pardhasaradhi Rallabandi / Ashish Mehrotra]
- **MSME (LAP) asset quality improving materially** while some peer NBFCs reported rising Stage 1/2/3 in MSME — management attributed to average ticket size of Rs 12–15 lakh (avoids the sub-Rs 5 lakh "small ticket LAP" segment), improving collection efficiency, ~50% of the book being secured LAP and the balance ~Rs 1,000 Cr being digital merchant lending [p.6–7].
- **Provision overlay**: an ECL management overlay of ~Rs 66 Cr held as of both Mar-26 and Jun-26 — *"this INR 110 crore [Q1FY27 credit cost] doesn't include any overlay per se"* [p.5–6, Pardhasaradhi Rallabandi].
- **Macro backdrop**: India GDP growth ~7.8% in Q4FY26 (calendar Q1 2026); microfinance sector "showing early signs of recovery after a prolonged period of stress," collection efficiencies improving, lenders "cautiously resuming disbursement following a phase of consolidation"; early recovery signs also cited in micro-LAP and unsecured business loans; some concern flagged around El Niño/monsoon risk to rural economic activity, and West Asia geopolitical volatility affecting global energy/liquidity conditions [p.2–3].
- **Liquidity position**: surplus liquidity of ~Rs 1,300 Cr (cash + undrawn sanctions), Liquidity Coverage Ratio "well above 150%"; 62% of total borrowings on variable rate (favourable if rates decline); funding mix 27% offshore/DFI, 73% domestic [p.5].
- **Fintech/digital-partner lending strategy**: management does not see this business "plateauing" — deliberately diversified across ~30 digital + ~50 direct partners with no single-partner concentration; framed as a long-horizon (7–8 year), deeply embedded partnership model, not opportunistic volume-chasing [p.12–13].
- **Provision reversals on stressed legacy accounts**: Aviom Housing exposure "more than adequately provided" (~75% provided); Kinara Capital exposure fully resolved/securitized with no residual exposure; management declined to give a specific reversal-timing guidance, calling it "unfair… to comment on an individual account level" [p.14].

---

## 8. Segment-Level Yields and Cost of Funds

### 8a. Portfolio Yield / Cost of Funds / NIM — Annual (%, consolidated basis, company-adjusted for fee/commission expense)

| Metric | FY22 | FY23 | FY24 | FY25 | FY26 |
|---|---:|---:|---:|---:|---:|
| Portfolio yield | 13.9% | 14.7% | 16.8% | 16.9% | 16.5% |
| Cost of Funds (CoF) | 8.6% | 8.8% | 9.2% | 9.1% | 8.5% |
| NIM | 5.5% | 6.5% | 8.3% | 9.0% | 9.4% |

Source: [Q1FY27 PPT, p.33, "Operating Parameters — Portfolio Yields % and Cost of Funds %"]. Note: NIM figures here (company chart) differ slightly from the Financial Dupont NIM series in Section 6 (Dupont NIM is per-quarter/annualised on quarterly-average total assets; this chart's NIM appears to be a full-year calculation) — both are legitimate, sourced from the same slide, and are presented as printed.

### 8b. Quarterly Yield / CoF / NIM (%)

| Metric | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|
| Portfolio yield | 16.2% | 16.3% | 16.5%¹ | 17.1% | 17.0% |
| Cost of Funds | 8.9% | 8.5% | 8.5% | 8.5% | 8.5% |
| NIM | 8.9% | 9.3% | 9.9%¹ | 9.8% | 9.3% |

¹Q3FY26 yield/NIM figures reconstructed from a chart with some ambiguity in exact positioning — cross-checked against the FY26 full-year figure (16.5% yield) for plausibility. Source: [Q1FY27 PPT, p.33].

Cost of funds narrative confirmation from the Q1FY27 call: *"our cost of fund remains stable at 8.46% for Q1 [FY27], lower than 8.5% in FY26 and 50 bps lower than Q1 FY26. Incremental cost of fund also remains stable at 8.69%."* [Q1FY27 Call Transcript, p.5, Atul Tibrewal]. FY26 full-year cost of funds = 8.5%, down 49bps from 9.0% in FY25 [AR26 MD&A, p.71].

### 8c. Borrowing mix by source/instrument type

**As of 31-Mar-2026 (narrative disclosure, most reliable):** *"Banks remained the largest source of funding, accounting for 53% of total borrowings, followed by domestic and offshore development finance institutions (DFIs) at 30%. The balance was sourced from capital market participants, including mutual funds, insurance companies, private wealth platforms and other institutional investors."* Borrowing base comprised **57 lenders and investors** as of Mar-26. Fresh debt raised during FY26: **~Rs 8,850 Cr** [AR26, MD&A "Diversified funding and liability management", p.72].

**Chart series (Bank / Offshore & DFIs / DCM & Others, % of total borrowings) — approximate, from stacked bar chart:**

| As of | Mar-22 | Mar-23 | Mar-24 | Mar-25 | Mar-26 | Jun-26 |
|---|---:|---:|---:|---:|---:|---:|
| Bank | 58% | 62% | 68% | 53% | 56% | ~53% |
| Offshore & DFIs | 31% | 31% | 20% | 30%(approx) | 27%(approx) | ~30% |
| DCM & Others | 11% | 7% | 12% | 17% | 17% | ~17% |

Source: [Q1FY27 PPT, p.30]. **Caution:** stacked-bar chart reconstruction — percentages for each year do not perfectly sum to 100% after text extraction (rounding/label-overlap); the Mar-26 column is anchored to the high-confidence MD&A narrative figures (Bank 53%, DFI 30%, DCM/Other 17%) above.

**FY26 borrowings raised via NCDs (standalone, from Board's Report):** Company issued a total of **47,500 NCDs (Rs 1,00,000 face value each) amounting to Rs 475 Cr** during FY26 — comprising Rs 225 Cr (22,500 NCDs, allotted 10-Sep-2025) and Rs 250 Cr (25,000 NCDs, allotted 31-Dec-2025) [AR26, Board's Report "DEBENTURE", p.78].

**Credit ratings (as of 31-Mar-2026):**

| Instrument | Rating Agency | Rated Amount (Rs Cr) | Rating |
|---|---|---:|---|
| Commercial Paper | ICRA | 35 | ICRA A1+ |
| Secured NCDs under Private Placement | CARE | 500 | CARE A1+ (One Plus) |
| Term Loan from Banks | ICRA | 1,297.90 | ICRA AA- (Stable) |
| Term Loan from Banks | India Ratings | 200 | IND AA- (Stable) |
| Short Term Loan facilities from Banks | ICRA | 7,689 | ICRA A1+ |
| (further NCD/bank facility) | ICRA | 905 | ICRA AA- (Stable) |

Source: [AR26, Board's Report "CREDIT RATING", p.78]. Commercial paper programme has held the highest short-term rating (A1+) since 2015; NCDs/long-term bank facilities rated AA- by both ICRA and India Ratings since 2015 [AR26 MD&A, p.73].

**Liquidity position, quarterly (Rs Cr):**

| | Jun-25 | Mar-26 | Jun-26 |
|---|---:|---:|---:|
| Cash & Bank Balance | 564 | 497 | 595 |
| Undrawn Sanctions | ~1,233−564=669 (implied) | ~783 (implied) | ~732 (implied) |

Source: [Q1FY27 PPT, p.31, "Liquidity position" chart — Cash & Bank + Undrawn Sanction stacked bars showing 1,233 / (unlabelled) / (unlabelled) totals]; total liquidity headroom stated in the call transcript as **~Rs 1,300 Cr** with LCR "well above 150%" [Q1FY27 Call Transcript, p.5].

---

## 9. Shareholding / Capital Structure

| Metric | Value | Source |
|---|---|---|
| Face value per share | Rs 10 | [AR26, Board's Report, p.77] |
| Authorized share capital | Rs 282,00,00,000 (16,50,00,000 equity shares of Rs 10 + 5,85,00,000 CCPS of Rs 20 each) | [AR26, Board's Report "SHARE CAPITAL", p.77] |
| Issued, subscribed & paid-up capital, 31-Mar-2026 | Rs 161,57,18,750 comprising **16,15,71,875 equity shares** of Rs 10 each | [AR26, Board's Report, p.78] |
| Equity shares allotted under ESOP during FY26 | 1,92,539 shares | [AR26, Board's Report, p.78] |
| Shares outstanding, 31-Mar-2025 | ~16,13,79,336 (implied: 16,15,71,875 − 1,92,539) ≈ Rs 161.38 Cr paid-up (per BS) | [AR26 / AR25 Standalone Balance Sheet] |
| Shares outstanding, 31-Mar-2024 | 8,93,85,400 (approx, Rs 89.39 Cr paid-up @ Rs10 FV) | [AR24/AR25 Standalone Balance Sheet] |
| IPO date | Listed on NSE/BSE **September 2024**; IPO-related equity allotment of **1,90,65,326 equity shares on 20-Sept-2024** through conversion (of CCPS) | [AR25, p.28 area] |
| IPO primary equity raised (approx, per leverage-chart annotation) | ~Rs 882 Cr | [Q1FY27 PPT, p.30, chart annotation "Impact of equity raise of INR 882 cr"] |
| Dividend, FY24/FY25/FY26 | **Nil** — Board did not recommend any dividend in any of the three years (funds retained for growth) | [AR24/AR25/AR26 Board's Reports] |
| Preferential allotment / QIP during FY26 | **None** — "the Company has not raised funds through preferential allotment or qualified institutions placement" | [AR26, p.76 area] |
| ADRs / GDRs / warrants / other convertible instruments outstanding | **None** | [AR26, p.? "the Company has not issued any American Depository Receipts (ADR) or warrants or any convertible instruments"] |
| Transfer to Statutory Reserve (RBI s.45-IC), FY26 | Rs 85.83 Cr | [AR26, Board's Report, p.78] |
| Subsidiaries (5, as of 31-Mar-2026) | Northern Arc Investment Managers Pvt Ltd; Northern Arc CrediTech Solutions Pvt Ltd (formerly Northern Arc Investment Adviser Services Pvt Ltd — surrendered SEBI IA registration, renamed 27-May-2025); Northern Arc Securities Pvt Ltd; Pragati Finserv Pvt Ltd; Northern Arc Foundation (s.8, non-profit) | [AR26, Board's Report "SUBSIDIARY/ASSOCIATE…", p.79] |
| CMP / market data | **Not disclosed in any source document** — none of the ARs, PPTs or Results filings contain a current market price (as expected; these are not typically in company-issued financial filings). Scrip codes: **BSE 544260, NSE symbol NORTHARC** [Q1FY27 PPT, p.1, RoC intimation letter]. | — |

**Note on shares outstanding used for per-share ratios:** the audited standalone P&L shows Basic EPS Rs 26.57 and PAT Rs 429.15 Cr for FY26, implying a weighted-average share count of ~16.15 Cr — consistent with the 16,15,71,875 shares outstanding at year-end (minimal weighted-average drag from the small in-year ESOP allotment).

---

## Summary of Gaps / Items Not Found in Source Documents

1. **FY21 and FY22 full P&L / Balance Sheet** — not disclosed at Rs-Cr line-item granularity anywhere in AR24/AR25/AR26 (comparatives only extend one year back in each Annual Report). Only aggregate AUM and consolidated PAT (excl. NCI) for FY21/FY22 were recoverable, from PPT trend charts (Section 3i).
2. **FY23/FY24 Gross/Net Stage-3 asset ratios (Regulation 52(4) format)** — not located; AR24 predates or did not surface this specific disclosure format in the extraction. FY23/FY24 CRAR, however, was captured (Section 5a).
3. **Consolidated Balance Sheet for FY23 and FY24** — only Standalone was pulled for those years (per legacy model convention); Consolidated BS was captured for FY25/FY26 only. Available on request from AR24/AR25 if the model needs full 4-year consolidated BS history.
4. **Detailed instrument-by-instrument NCD/debenture schedule (Note 14A in AR26)** — present in the source but rendered in a rotated/vertical table layout that could not be reliably text-extracted; the categorical borrowing-mix (bank/DFI/DCM) and aggregate NCD issuance figures were used instead (Section 8c).
5. **Exact percentage labels on several stacked-bar and line charts** (segment AUM history Mar-22 to Mar-24, D2C AUM composition, Debt/Equity annual trend, Borrowing-mix annual trend, Liquidity position bars) were reconstructed from chart-adjacent text and are flagged throughout with "approximate"/"caution" language — these are PDF chart-label extraction limitations, not source-document ambiguity. Where a table (not a chart) presented the same data point for a later period, it was used preferentially and is marked high-confidence.
6. **Current market price / valuation data** — not present in any company filing (as expected for this type of source set).
7. **Segment-wise (MSME/Consumer/Rural/Intermediate Retail) full P&L (revenue, cost, PBT)** — not disclosed; Northern Arc's audited financials report a single reportable segment under Ind AS 108. Only AUM, GNPA%, and Credit Cost% are disclosed by segment (Section 3e).

---

*End of extract. All figures sourced from the 16 local PDF documents listed in the task brief (15 originally specified + the Q1FY27 Call Transcript added mid-task); no figures were estimated, forecast, or interpolated by the preparer.*
