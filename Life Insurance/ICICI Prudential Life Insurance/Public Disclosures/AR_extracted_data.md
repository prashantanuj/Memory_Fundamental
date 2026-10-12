# ICICI Prudential Life Insurance — Annual Report Data Extraction (FY2022–FY2026)

Source documents (all standalone, statutory Annual Reports, IRDAI Form A-BS / Form L format):
- AR 2022 = FY ended 31-Mar-2022 — `ICICI Prudential Life Insurance AR 2022.pdf`
- AR 2023 = FY ended 31-Mar-2023 — `ICICI Prudential Life Insurance AR 2023.pdf`
- AR 2024 = FY ended 31-Mar-2024 — `ICICI Prudential Life Insurance AR 2024.pdf`
- AR 2025 = FY ended 31-Mar-2025 — `ICICI Prudential Life Insurance AR 2025.pdf`
- AR 2026 = FY ended 31-Mar-2026 — `ICICI Prudential Life Insurance AR 2026.pdf`

**Page citations** are given as `AR20YY p.N`, where N is the sequential physical page number of the PDF file (page 1 = cover). This is a reproducible reference (re-extract with `pdftotext`/`pdfplumber` and count pages) and in most cases sits close to, but not identical with, the report's own printed folio number (front-matter/TOC pages shift the offset). Where the printed folio number was clearly visible in the extracted text it is added in brackets, e.g. `AR2022 p.608 (printed 585)`.

Each year's Balance Sheet and EV Results are taken from **that year's own AR, current-year column** (i.e. FY2023 figures are sourced from AR2023, not backed out of AR2024's comparative column), except where noted. See the **Comparability Notes** section at the end for basis changes that affect prior-year comparatives shown inside later ARs.

---

## 1. Standalone Balance Sheet (Form A-BS)

Units: FY2022–FY2024 ARs report in **₹ '000 (thousand)**; FY2025–FY2026 ARs report in **₹ lakhs**. Figures below are exactly as printed in each year's own AR (own-year column).

| Particulars | FY2022 (₹'000) | FY2023 (₹'000) | FY2024 (₹'000) | FY2025 (₹ lakh) | FY2026 (₹ lakh) |
|---|---|---|---|---|---|
| **Shareholders' funds** | | | | | |
| Share capital | 14,373,061 | 14,385,714 | 14,406,162 | 144,532 | 144,928 |
| Share application money pending allotment | – | 1,944 | 3,515 | – | 170 |
| Reserves & surplus | 75,915,442 | 83,729,460 | 92,223,256 | 1,056,260 | 1,231,120 |
| Credit/(debit) fair value change account (SH) | 1,342,088 | 2,800,670 | 3,452,864 | (6,662) | (13,103) |
| **Shareholders' funds — sub-total** | **91,630,591** | **100,917,788** | **110,085,797** | **1,194,130** | **1,363,115** |
| Borrowings (sub-debt) | 12,000,000 | 12,000,000 | 12,000,000 | 260,000 | 259,500 |
| **Policyholders' funds** | | | | | |
| Credit/(debit) fair value change account (PH) | 28,274,659 | 27,963,045 | 49,866,385 | 440,239 | 190,219 |
| Revaluation reserve — investment property | 679,559 | 363,803 | 406,603 | 4,422 | 5,347 |
| Policy liabilities (A+B+C) — total | 2,245,484,517 | 2,343,654,078 | 2,750,044,544 | 28,857,588 | 29,260,333 |
| — Non-unit liabilities (mathematical reserves) | 736,821,496 | 903,073,513 | 1,101,620,530 | 12,733,598 | 14,155,095 |
| — Provision for linked liabilities (fund reserves), gross | 1,405,414,085 | 1,352,323,452 | 1,579,172,664 | 15,565,766 | 14,527,436 |
| — Funds for discontinued policies, gross | 103,248,936 | 88,257,113 | 69,251,350 | 558,224 | 577,802 |
| Total linked liabilities (linked + discontinued) | 1,508,663,021 | 1,440,580,565 | 1,648,424,014 | 16,123,990 | 15,105,238 |
| **Policyholders' funds — sub-total** | **2,286,438,735** | **2,383,980,926** | **2,812,317,532** | **29,562,249** | **29,715,399** |
| Funds for Future Appropriations (FFA) | 13,833,234 | 16,692,745 | 12,865,780 | 128,318 | 194,008 |
| **TOTAL LIABILITIES** | **2,391,902,560** | **2,501,591,459** | **2,935,269,109** | **30,884,697** | **31,272,522** |
| **Application of funds** | | | | | |
| Investments — Shareholders' | 98,534,727 | 98,514,131 | 105,754,869 | 1,405,496 | 1,572,759 |
| Investments — Policyholders' | 773,880,038 | 943,109,511 | 1,143,182,070 | 12,869,875 | 14,129,952 |
| Assets held to cover linked liabilities | 1,508,663,021 | 1,440,580,565 | 1,648,424,014 | 16,123,990 | 15,105,238 |
| Loans | 9,401,234 | 13,141,233 | 17,606,389 | 241,908 | 300,623 |
| Fixed assets (net block) | 4,872,209 | 5,955,462 | 7,180,182 | 84,506 | 71,100 |
| Current assets — sub-total (A) | 49,050,739 | 57,171,066 | 67,850,122 | 698,247 | 793,821 |
| Current liabilities + provisions — sub-total (B) | 52,499,408 | 56,880,509 | 54,728,537 | 539,325 | 700,971 |
| Net current assets (A–B) | (3,448,669) | 290,557 | 13,121,585 | 158,922 | 92,850 |
| **TOTAL ASSETS** | **2,391,902,560** | **2,501,591,459** | **2,935,269,109** | **30,884,697** | **31,272,522** |
| Contingent liabilities | 9,833,724 | 6,976,934 | 10,958,539 | 112,033 | 82,589 |

Sources: AR2022 p.192 (printed 169); AR2023 p.245 (printed 205); AR2024 p.250; AR2025 p.267 (printed 233); AR2026 p.286 (printed 245).

---

## 2. Embedded Value (EV) Results

Basis: **Indian Embedded Value (IEV)** methodology per Actuarial Practice Standard 10 (APS10, ver 1.02), reviewed by Milliman Advisors LLP, in **all five years** — no change of appointed external reviewer or headline methodology (IEV vs traditional EV) across the window. See Comparability Notes for component-classification and disclosure-format changes within this common IEV basis.

### 2a. Key Results — Value of New Business (VNB)

Units: ₹ billion.

| Particulars | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| Value of New Business (VNB) | 21.63 | 27.65 | 22.27 | 23.70 | 26.29 |
| — Savings | 12.39 | 16.78 | 10.83 | n/d¹ | n/d¹ |
| — Protection | 9.24 | 10.87 | 11.44 | n/d¹ | n/d¹ |
| New Business Margin (VNB/APE) | 28.0% | 32.0% | 24.6% | 22.8% | 24.7% |
| Annual Premium Equivalent (APE) | 77.33 | 86.40 | 90.46 | 104.07 | 106.41 |
| — Single Premium | 90.15 | 99.91 | 106.51 | n/d¹ | n/d¹ |
| — Regular Premium | 68.31 | 76.41 | 79.81 | n/d¹ | n/d¹ |
| — APE Savings | 64.20 | 71.36 | 75.21 | n/d¹ | n/d¹ |
| — APE Protection | 13.13 | 15.04 | 15.25 | n/d¹ | n/d¹ |
| PVFP for new business | 23.40 | 29.58 | 24.29 | 25.92 | 29.33 |
| TVFOG (new business) | (0.00) | (0.00) | (0.00) | (0.00) | (0.00) |
| CRNHR (new business) | (1.10) | (1.06) | (1.16) | (1.36) | (2.14) |
| Frictional cost of required capital (new business) | (0.67) | (0.87) | (0.86) | (0.86) | (0.91) |

¹ From FY2025, the EV Results "Key Results" table was simplified and no longer shows the Savings/Protection or Single/Regular Premium split of VNB and APE at this summary level (see Comparability Notes §5).

Sources: AR2022 p.608 (printed 585); AR2023 p.669 (printed 629); AR2024 p.668; AR2025 p.557 (printed 523); AR2026 p.592 (printed 551).

### 2b. Key Results — Embedded Value (EV)

Units: ₹ billion. Figures as originally reported in each year's own AR (own-year column); FY2025 component split (FS/RC/ANW/PVFP/VIF) as later **restated** in AR2026 differs — see Comparability Notes §3.

| Particulars | FY2022 | FY2023 | FY2024 | FY2025 (as orig. reported) | FY2026 |
|---|---|---|---|---|---|
| Free surplus (FS) | 28.70 | 30.47 | 41.62 | 74.49 | 62.26 |
| Required capital (RC) | 54.90 | 57.35 | 74.19 | 69.35 | 70.99 |
| Adjusted net worth (ANW) = FS + RC | 83.60 | 87.82 | 115.80 | 143.85 | 133.25 |
| Present value of future profits (PVFP) | 241.41 | 277.44 | 316.68 | 345.75 | 408.97 |
| Time value of financial options & guarantees (TVFOG) | (0.55) | (0.44) | (0.04) | (0.04) | (0.07) |
| Cost of residual non-hedgeable risks (CRNHR) | (5.07) | (4.72) | (4.67) | (5.21) | (6.81) |
| Frictional cost of required capital (FC) | (3.13) | (3.75) | (4.40) | (4.83) | (5.45) |
| Value of in-force business (VIF) | 232.66 | 268.52 | 307.56 | 335.66 | 396.64 |
| **Embedded Value (EV)** | **316.25** | **356.34** | **423.37** | **479.51** | **529.89** |
| EV operating earnings (EVOP) | 31.92 | 54.88 | 50.17 | 55.34 | 57.02 |
| Return on Embedded Value (RoEV) | 11.0% | 17.4% | 14.1% | 13.1% | 11.9% |
| Growth in EV (y/y) | 8.7% | 12.7% | 18.8% | 13.3% | 10.5% |

*As restated in AR2026 (see §3): FY2025 FS = 49.97, ANW = 119.32, PVFP = 370.27, VIF = 360.19; EV total (479.51) unaffected.*

Sources: same pages as §2a.

### 2c. Analysis of Movement in EV (AoM)

Units: ₹ billion. Each row is the year's own AR figure for that FY (i.e. the FY2023 column below is from AR2023, not AR2024's comparative).

| Component | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| Opening EV | 230.30 | 316.25 | 356.34 | 423.37 | 479.51 |
| Expected return on existing business (unwind) — total | 16.21 | 27.08 | 30.71 | 33.90 | 35.54 |
| — at reference rates | 10.24 | 12.45 | 24.80 | n/d | n/d |
| — at expected excess "real world" return | 6.37/3.09² | 14.63 | 5.91 | n/d | n/d |
| Operating assumption changes | 3.09 | (1.61) | 0.70 | (2.54) | (2.56) |
| VNB added during the period | 16.21 | 27.65 | 22.27 | 23.70 | 26.29 |
| Operating experience variance — Persistency (and Other, from FY2025) | 1.51 | 1.43 | (0.56) | 0.17 | (2.64) |
| Operating experience variance — Mortality/morbidity | 0.07 | 0.22 | (2.88) | 0.05 | 0.23 |
| Operating experience variance — Expenses | 0.64 | 0.03 | 0.00 | 0.05 | 0.16 |
| Operating experience variance — Others | n/a³ | 0.08 | (0.08) | n/a³ | n/a³ |
| **EV operating earnings (EVOP)** | **31.92** | **54.88** | **50.17** | **55.34** | **57.02** |
| Economic assumption changes & investment variance | (4.37) | (14.49) | 16.91 | (0.24) | (7.78) |
| EV total earnings | 27.55 | 40.39 | 67.08 | 55.01 | 49.25 |
| Capital contributions / (dividends paid out) | (2.36) | (0.30) | (0.06) | 1.04 | 1.13 |
| **Closing EV** | **316.25** | **356.34** | **423.37** | **479.51** | **529.89** |

² AR2022's own printed table shows the unwind sub-split figures in a slightly ambiguous row order (raw OCR/table layout); both candidate figures are given.
³ From FY2025 the "Expenses" and "Others" variance rows were merged into "Persistency and Other variance"; a separate "Others" line no longer appears.

Sources: same pages as §2a (movement is the page immediately following Key Results in each AR).

### 2d. Sensitivity Analysis

**Important basis change:** AR2022–AR2024 report the second column as **"% change in new business value (VNB)"**; from AR2025 onward it was replaced with **"change in VNB margin"** (percentage-point change in the VNB/APE margin ratio, not a rupee-value % change) — the two are **not directly comparable**. See Comparability Notes §4.

| Scenario | FY2022 EV | FY2022 VNB | FY2023 EV | FY2023 VNB | FY2024 EV | FY2024 VNB | FY2025 EV | FY2025 VNB margin | FY2026 EV | FY2026 VNB margin |
|---|---|---|---|---|---|---|---|---|---|---|
| Base results (₹ bn / margin %) | 316.25 | 21.63 | 356.34 | 27.65 | 423.37 | 22.27 | 479.51 | 22.8% | 529.89 | 24.7% |
| Reference rates +100bps | (4.2%) | (3.5%) | (3.5%) | (4.2%) | (3.5%) | (11.7%) | (3.5%) | (3.7%) | (1.8%) | (1.4%) |
| Reference rates −100bps | 4.6% | 3.2% | 3.7% | 4.8% | 3.8% | 10.9% | 3.8% | 3.9% | 1.6% | 0.6% |
| Acquisition expenses +10% | (0.7%) | (2.3%) | Nil | (11.8%) | Nil | (18.0%) | Nil | (3.9%) | Nil | (4.7%) |
| Acquisition expenses −10% | 0.7% | 2.3% | Nil | 11.8% | Nil | 18.1% | Nil | 3.9% | Nil | 4.8% |
| Maintenance expenses +10% | (1.9%) | (8.3%) | (0.8%) | (2.3%) | (0.8%) | (3.4%) | (0.7%) | (0.8%) | (0.6%) | (0.7%) |
| Maintenance expenses −10% | 1.9% | 8.4% | 0.8% | 2.3% | 0.8% | 3.4% | 0.7% | 0.8% | 0.6% | 0.7% |
| Persistency +10% (discontinuance/partial withdrawal) | (1.0%) | (4.9%) | (0.5%) | (3.4%) | (0.4%) | (4.8%) | (0.4%) | (1.6%) | (0.6%) | (1.9%) |
| Persistency −10% | 1.0% | 5.3% | 0.6% | 3.6% | 0.4% | 5.1% | 0.4% | 1.8% | 0.7% | 2.1% |
| Mortality/morbidity +10% | (1.9%) | (8.3%)⁴ | (1.9%) | (10.0%) | (2.0%) | (14.9%) | (2.4%) | (3.6%) | (2.6%) | (4.6%) |
| Mortality/morbidity −10% | 1.9% | 8.4%⁴ | 2.0% | 10.1% | 2.1% | 15.0% | 2.3% | 3.6% | 2.6% | 4.6% |
| Tax rate increased to 25% | (6.3%) | (10.3%) | (6.4%) | (10.4%) | (6.6%) | (11.4%) | (6.5%) | (2.4%) | (6.6%) | (2.5%) |
| Equity values +10% | 1.9% | 0.6% | 1.7% | 0.4% | 1.6% | 1.1% | 1.4% | 0.3% | 1.5% | 0.3% |
| Equity values −10% | (1.9%) | (0.6%) | (1.7%) | (0.4%) | (1.7%) | (1.0%) | (1.5%) | (0.3%) | (1.5%) | (0.3%) |

⁴ AR2022's printed table appears to duplicate the mortality/morbidity sensitivity figures under row 3 (maintenance expenses) in the OCR layout; verify against the source PDF page 610 if using this row for modelling — the VNB values (8.3%/8.4%) look identical to an adjacent row and may be a table-extraction artifact rather than a true duplicate in the original.

Sources: AR2022 p.610–611; AR2023 p.670–671; AR2024 p.669–670; AR2025 p.558–559; AR2026 p.593–594.

---

## 3. Solvency

The AR discloses only the **aggregate Solvency Ratio** (Actual vs the IRDAI regulatory minimum of 150%) in the Management Report and, from FY2023 onward, also in the MD&A "Key financial ratios" table and the statutory Analytical Ratio/Accounting Ratios schedule. **None of the five ARs disclose the absolute rupee Available Solvency Margin (ASM), Required Solvency Margin (RSM), or the split between Policyholders'-funds excess and Shareholders'-funds excess** — that level of detail (Form KT/NL) is only in IRDAI's separate quarterly "Public Disclosures," not in the Annual Report.

| Particulars | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| Actual Solvency Ratio | 204.5% | 208.9% | 191.8% | 212.2% | 227.3% |
| Regulatory minimum (Required Solvency Ratio) | 150.0% | 150.0% | 150.0% | 150.0% | 150.0% |
| Available Solvency Margin (ASM), ₹ | n/d | n/d | n/d | n/d | n/d |
| — of which Policyholders'-funds excess | n/d | n/d | n/d | n/d | n/d |
| — of which Shareholders'-funds excess | n/d | n/d | n/d | n/d | n/d |
| Required Solvency Margin (RSM), ₹ | n/d | n/d | n/d | n/d | n/d |

From FY2026, the statutory schedule adds a footnote: *"Solvency ratio has been stated on the basis of computation certified by Appointed Actuary and it excludes inadmissible assets as required by the IRDAI (Actuarial, Finance and Investment Functions of Insurers) Regulation 2024 and directions received from IRDAI from time to time"* — a new regulation reference not present in FY2022–FY2025 ARs (see Comparability Notes).

Sources: AR2022 p.172 (Mgmt Report) and p.253 (Sch. 3.45 item 17); AR2023 p.210 (MD&A) and p.312; AR2024 p.317 (item 17) and p.317 (MD&A); AR2025 p.339 (item 21); AR2026 p.359 (item T).

---

## 4. Key Ratios

### 4a. Persistency Ratio — Statutory Schedule, Premium Basis, Regular/Limited Premium (Individual category)

This is the audited statutory schedule figure (distinct from the MD&A headline number — see Comparability Notes §1). Each column is **that year's own AR, own-year figure** (i.e. not a later restated comparative).

| Cohort | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| 13th month | 85.7% | 86.6% | 89.0% | 89.1% | 84.5% |
| 25th month | 77.2% | 77.8% | 80.5% | 82.6% | 81.0% |
| 37th month | 67.1% | 71.3% | 72.3% | 75.2% | 76.3% |
| 49th month | 63.7% | 64.2% | 68.5% | 69.5% | 71.8% |
| 61st month | 54.4% | 65.7% | 64.4% | 64.1% | 61.6% |

By count (No. of Policy basis), Regular/Limited Premium, same source:

| Cohort | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| 13th month | 75.8% | 77.2% | 77.7% | 81.1% | 82.8% |
| 25th month | 68.1% | 68.9% | 71.5% | 71.7% | 74.2% |
| 37th month | 57.9% | 63.5% | 64.4% | 67.0% | 66.7% |
| 49th month | 54.5% | 55.3% | 60.7% | 61.7% | 64.0% |
| 61st month | 42.2% | 46.3% | 50.8% | 73.1% | 58.0% |

MD&A "headline" 13th/49th month persistency (narrative number quoted in Chairman's letter / MD&A; differs from the statutory schedule — see Comparability Notes §1):

| Cohort | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| 13th month (MD&A headline) | 84.6% | 85.4% | 89.0% | 89.1% | 84.5% |
| 49th month (MD&A headline) | 63.4% | 63.9% | 68.5% | n/d | n/d |

Sources: AR2022 p.253 (Sch. item 15); AR2023 p.312; AR2024 p.317; AR2025 p.338–339 (item 19); AR2026 p.359 (item S). MD&A headline: AR2022 p.153 (line "Persistency ratio1"); AR2023 p.210; AR2024 p.202/210; AR2025 p.62-ish narrative (13th month only); AR2026 narrative p.63/91 (13th month only).

### 4b. Conservation Ratio

**No single blended/overall Conservation Ratio is disclosed in any of the five ARs** — only a segment-wise breakdown (Participating/Non-Participating/Linked × Life/Pension/Health/Group/Variable) is given each year, and the segment set is not fully consistent year to year. Selected segments below (n/d rows exist in the source because that segment is "NA" for the Company in that year):

| Segment | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| Participating Life | 85.8% | 86.1% | 84.8% | n/d (not itemised same way)⁵ | n/d⁵ |
| Non Participating (Life) | 91.1% | 92.0% | 92.9% | 91.3% (Non-Par Life) | 88.5% |
| Linked Life | 75.4% | 77.9% | 81.0% | 77.3% | 79.5% |
| Linked Pension | 77.3% | 73.4% | 79.9% | 83.1% | 90.1% |
| Linked Health | 91.4% | 92.0% | 92.7% | 92.6% | 93.0% |
| Annuities Non Participating | NA | 100.0% | 91.4% | 73.8% (Non-Par Annuity) | 56.7% (Non-Par Annuity) |
| Health | 80.0% | 84.9% | 89.5% | 87.6% (Non-Par Health) | 86.0% (Non-Par Health) |

⁵ From FY2025 the schedule re-groups segments as (i) Linked Business [Life/Pension/Health/Variable] and (ii) Non-Linked Business → Participating [Life/Annuity/Pension/Health/Variable] and Non Participating [Life/Annuity/Pension/Health/Variable] — a finer, differently-labelled segmentation than the FY2022–FY2024 12-line list, so several rows are not strictly comparable one-to-one; see Comparability Notes §6.

Sources: AR2022 p.253; AR2023 p.311–312; AR2024 p.317; AR2025 p.338; AR2026 p.357.

### 4c. Expense / Cost Ratios

Two distinct expense-ratio metrics are disclosed each year — they are **not the same figure** and should not be conflated:

| Metric | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| (i) Statutory "Expense of Management / Gross Direct Premium" (Sch. item 3 / F) | 14.3% | 16.1% | 18.2% | 18.0% | 18.1% |
| (ii) MD&A "Cost/TWRP" (Total Weighted Received Premium) expense ratio | 14.8%⁶ | 21.5% | 24.0% | n/d (not restated in same MD&A table) | n/d |
| Commission Ratio (gross commission/gross premium) | 4.5% | 4.7% | 8.6%/10.1%⁷ | 9.9% | 9.8% |
| Net Retention Ratio (net premium/gross premium) | 97.0% | 96.6% | 96.6% | 96.5% | 96.6% |

⁶ AR2022's own MD&A "Key financial ratios" table shows Cost/TWRP FY2022 = 14.8% (a different figure from AR2023's restated comparator of 18.6% for FY2022 — see Comparability Notes §7). ⁷ AR2024's statutory schedule (Sch. 3.46 item 4, "in ₹ lakh" note page) shows Commission Ratio FY2024 = 8.6%, but a nearby "Growth rate of shareholders fund" row is 9.1% and could be mis-paired in OCR extraction — cross-check against AR2024 p.316 if using this figure for modelling; the AR2025 comparative for FY2024 (8.6%) confirms 8.6% is correct.

Sources: AR2022 p.252–253 (item 3/4) and p.153 (MD&A); AR2023 p.310–311 and p.210; AR2024 p.316–317 and p.202-ish; AR2025 p.338 (items F/G); AR2026 p.358 (items F/G).

### 4d. Investment Yield

Units: %, gross of realised/unrealised gains as labelled.

| Fund | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| Shareholders' Fund — without unrealised gains | 10.2% | 8.0% | 13.6% | 6.1% | 7.8% |
| Shareholders' Fund — with unrealised gains | 2.2% | 4.6% | 15.7% | 4.5% | 5.5% |
| Policyholders' — Non-Linked Par — without unrealised gains | 8.3% | 6.6% | 9.3% | 8.9% | 8.5% |
| Policyholders' — Non-Linked Non-Par — without unrealised gains | 7.9% | 7.6% | 8.3% | 8.0% | 7.8% |
| Policyholders' — Linked Non-Par — without unrealised gains | 13.3% | 7.5% | 11.7% | 17.6% | 10.5% |
| Total investment yield (blended, "Yield on total investments") | 11.5% | 4.4% | 17.8% | 8.3% | 4.5% |

Sources: same pages as §4c.

### 4e. Per-Share Metrics, VNB Margin, APE and Dividend

5-year trailing history as disclosed in each AR's own "Summary of financial statements" schedule (own-year figures used below).

| Particulars | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 |
|---|---|---|---|---|---|
| Basic EPS (₹) | 5.25 | 5.64 | 5.92 | 8.24 | 11.06 |
| Diluted EPS (₹) | 5.23 | 5.63 | 5.90 | 8.18 | 11.00 |
| Book Value Per Share (₹) | 63.75 | 70.15 | 76.42 | 82.62 | 94.05 |
| Dividend Per Share (₹) | 0.55 | 0.60 | 0.60 | 0.85 | 1.65 |
| Total dividend declared/paid (₹ lakh) | 28,731 | 7,906 | 8,634 | 8,649 | 12,291 |
| Net worth (₹ lakh) | 916,306 | 1,009,178 | 1,100,858 | 1,194,130 | 1,363,115 |
| Value of New Business (VNB), ₹ bn | 21.63 | 27.65 | 22.27 | 23.70 | 26.29 |
| VNB Margin (VNB/APE) | 28.0% | 32.0% | 24.6% | 22.8% | 24.7% |
| APE, ₹ bn | 77.33 | 86.40 | 90.46 | 104.07 | 106.41 |

New in FY2025 AR onward (SEBI LODR Reg. 52(4)-style analytical ratios, not present FY2022–FY2024): Debt-Equity Ratio (FY2025: 0.22, FY2026: 0.19), Debt Service Coverage Ratio (FY2025: 12.74, FY2026: 10.36), Interest Service Coverage Ratio (FY2025: 12.74, FY2026: 10.36), Average ticket size — individual non-single premium (FY2025: ₹137,658; FY2026: ₹127,784).

Sources: AR2022 p.251; AR2023 p.310; AR2024 p.315; AR2025 p.336–337; AR2026 p.356.

### 4f. New Business Premium Growth by Segment

Disclosed each year as a detailed ~13-line segment table (Participating Life/Pension, Non-Par Life/Pension/Variable/Variable-Pension, Annuities Non-Par, Health, Linked Life/Pension/Health/Group Life/Group Pension). Full detail is in the statutory schedule on the same pages as §4c; not reproduced line-by-line here for space — pull directly from AR20YY Sch. 3.45/3.46/3.44 item 1/A if needed for the model. Headline aggregate APE/VNB growth is in §4e above.

---

## 5. Methodology & Comparability Notes (read before using this data in the model)

1. **Persistency ratio — two different numbers per AR, plus a measurement-date effect on comparatives.** Each AR's statutory schedule (§4a) states its footnote as: *"For 11M FYxx, policies issued in the March to February period... measured on March 31, FYxx. For FYxx-1, policies issued in the April to March period... have been measured on April 30, FYxx."* This means a year's own headline figure (11-month measurement, e.g. FY2022 = 85.7% measured at 31-Mar-2022) is **not on the same basis** as the way that same year is shown as the *prior-year comparator* in the next AR (full 12-month, measured at 30-Apr, e.g. FY2022 = 84.6% inside AR2023). The gap is sometimes small (~1pt) and sometimes large — AR2025 reported FY2025 13th-month at 89.1%, but AR2026's comparator column for FY2025 shows 85.1%, a ~4pt difference. **Always use the "as originally reported in that year's own AR" column in §4a for modelling**, and treat any other year's restated comparator as informational only. Separately, the MD&A "headline" persistency number quoted in the Chairman's letter/MD&A narrative (bottom of §4a) is a **different, third figure** in some years (e.g. AR2023 MD&A: FY2023 = 85.4% vs the same AR's own statutory schedule = 86.6% for FY2023 — inconsistent within the same document; both are given in §4a for transparency).
2. **Persistency-ratio governing circular changed.** FY2022–FY2024 ARs cite IRDAI circular **IRDA/ACT/CIR/GEN/21/02/2010** (11-Feb-2010). FY2025–FY2026 ARs cite the newer **IRDAI/NL/MSTCIR/RT/93/6/2024** (14-Jun-2024). The disclosed calculation approach text is similar (original-premium basis, 11-month rolling for the current year) but the two circulars are not identical, and this is a plausible contributor to the discontinuity noted in §1.
3. **EV component reclassification in FY2026 (stated explicitly by the company).** AR2026 states: *"Shareholders' share of the mark-to-market (MTM) on assets and derivatives in the policyholders' funds have been reclassified to VIF from ANW. VIF and [A]NW at March 31, 2025 has changed from ₹335.66 bn & ₹143.85 bn to ₹360.19 bn & ₹119.32 bn respectively. There is no impact on [total] EV."* This means the FS/RC/ANW/PVFP/VIF split of FY2025 EV differs depending on whether you take it from AR2025 (original) or AR2026 (restated) — see §2b. The **total EV figure (₹479.51bn) is unaffected** and comparable either way.
4. **EV Sensitivity metric changed in FY2025.** FY2022–FY2024 sensitivities show "% change in new business value (VNB)" as the stress-impact column. FY2025–FY2026 sensitivities instead show "change in VNB margin" (a percentage-point shift in the VNB/APE ratio). These are different metrics and the pre/post-FY2025 sensitivity columns in §2d are **not directly comparable** without reconstructing one from the other (not possible from disclosed data alone).
5. **EV "Key Results" VNB/APE segment splits dropped from FY2025.** FY2022–FY2024 EV Results disclose VNB and APE split by Savings/Protection and by Single/Regular Premium in the Key Results table. From FY2025 the EV Results section shows only the totals (VNB, NBM, APE) — the segment splits are no longer part of the EV disclosure (they may still appear elsewhere in the MD&A but were not located in the EV Results section itself).
6. **Statutory ratio schedule reformatted from FY2025.** FY2022–FY2024: a single numbered schedule ("Accounting ratios", numbered items 1–17: new-business growth, net retention, expense of management, commission, policyholders'/shareholders' funds ratio, conservation ratio, persistency, NPA, solvency). FY2025–FY2026: split into (a) a numbered "Summary of financial statements" note (EPS/BVPS/net worth/solvency/dividend, ~33 items) and (b) a separately-lettered "Analytical Ratio" note (A–Z: new-business growth, net retention, conservation, expense/commission ratios, persistency, solvency, **plus new SEBI LODR-style items** — Debt-Equity Ratio, Debt Service Coverage Ratio, Interest Service Coverage Ratio, Average ticket size — not present in FY2022–FY2024 ARs). The segment granularity of the Conservation Ratio and New-Business-Growth tables also changed structure between the two formats (see §4b footnote 5).
7. **MD&A "Cost/TWRP" expense ratio restated between AR2022 and AR2023.** AR2022's own MD&A shows FY2022 Cost/TWRP = 14.8%. AR2023's MD&A, showing FY2022 as its prior-year comparator, instead shows 18.6%. The cause (scope/definition change vs a genuine restatement) is not explained in either AR; treat the AR2023-vintage figure as the more likely "final"/comparable basis if bridging into FY2023.
8. **Balance sheet reporting unit changed from FY2025.** FY2022–FY2024 ARs report the standalone Balance Sheet in **₹ '000**; FY2025–FY2026 ARs report in **₹ lakhs**. All figures in §1 are exactly as printed in the source (no unit conversion applied) — convert before combining into the model.
9. **Balance sheet Policyholders'-funds sub-item lettering reordered in FY2026.** FY2022–FY2025: (A) = Non-unit/mathematical reserves, (B) = Provision for linked liabilities, (C) = Funds for discontinued policies. FY2026: (A) = Funds for discontinued policies, (B) = Provision for linked liabilities, (C) = Non-unit/mathematical reserves. This is a presentational relabelling only — the underlying rupee figures reconcile year-over-year; see the "Total linked liabilities" and "Non-unit liabilities" rows in §1, which are aligned by *content* rather than by the printed letter tag.
10. **Solvency ratio computation basis note added in FY2026.** AR2026 adds the footnote that the solvency ratio "excludes inadmissible assets as required by the IRDAI (Actuarial, Finance and Investment Functions of Insurers) Regulation 2024" — this specific regulation reference does not appear in FY2022–FY2025 ARs; it is unclear whether this changes the computed ratio materially or merely documents an existing practice.
11. **No overall blended Conservation Ratio, and no ASM/RSM rupee-value/PH-SH-split disclosure, in any of the five ARs** — see §3 and §4b. If these are required for the model, they will need to come from a different source (e.g. IRDAI quarterly public disclosures, which are a separate filing not part of these five Annual Reports).
