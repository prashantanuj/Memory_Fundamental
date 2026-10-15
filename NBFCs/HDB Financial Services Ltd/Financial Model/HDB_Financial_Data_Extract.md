# HDB Financial Services Ltd — Financial Data Extract (sources for `build_hdb_model.py`)

All figures Rs Crore unless stated (HDB reports natively in Rs Crore). Standalone == whole entity (no subsidiary/associate/JV; AR2025 "consolidated" statements are identical to standalone).
Source PDFs: `Annual Reports\` (AR FY2023 p112-113 / FY2024 / FY2025 / FY2026), `Quarterly PPT\`, `Quarterly Results\`.

## 1. Balance sheet (standalone)
| Item | FY22A | FY23A | FY24A | FY25A* | FY26A |
|---|---|---|---|---|---|
| Equity share capital (FV Rs 10) | 790.44 | 791.40 | 793.08 | 795.78 | 830.33 |
| Other equity | 8,749.29 | 10,645.57 | 12,949.63 | 15,023.97 | 19,833.72 |
| Debt securities | 25,332.31 | 27,096.41 | 34,851.12 | 41,373.09 | 32,358.95 |
| Borrowings (other) | 19,501.72 | 24,227.80 | 33,831.38 | 42,077.33 | 59,895.20 |
| Subordinated liabilities | 4,139.05 | 3,541.10 | 5,648.17 | 6,231.94 | 6,975.90 |
| Loans (net) | 57,162.45 | 66,382.67 | 86,721.26 | 103,343.04 | 114,689.55 |
| Investments | 2,233.51 | 1,243.25 | 3,380.33 | 2,060.13 | 3,747.66 |
| Cash & equivalents | 477.20 | 395.90 | 647.85 | 950.46 | 1,246.12 |
| **Total assets** | 62,025.94 | 70,050.39 | 92,556.51 | 108,663.29 | 123,651.48 |

*FY25A uses AR2026 re-presented comparatives (AR2025 showed debt securities 39,465.17, borrowings 41,928.89, other fin. liab. 3,944.08, other non-fin. liab. 416.78). Sources: AR2023 p112; AR2024 p130; AR2025 p146; AR2026 p227.
Fixed assets = PPE + other intangibles + ROU (FY26: 230.08+65.30+478.11). Other assets/liabilities are residuals that tie to reported total assets.

## 2. P&L (standalone)
| Item | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|
| Interest income | 8,927.78 | 11,156.72 | 13,835.79 | 15,788.29 |
| Sale of services (BPO) | 2,633.93 | 1,949.55 | 1,216.66 | 1,223.91 |
| Other financial charges | 756.41 | 953.11 | 1,192.45 | 1,366.26 |
| Net gain FV changes | 85.07 | 113.69 | 54.92 | 52.36 |
| Net gain/(loss) derecognition | (0.31) | (1.95) | 0.46 | (1.15) |
| Finance costs | 3,511.92 | 4,864.32 | 6,390.15 | 6,820.15 |
| Impairment | 1,330.40 | 1,067.39 | 2,113.05 | 2,814.78 |
| Employee benefits | 4,057.57 | 3,850.75 | 3,619.57 | 3,913.61 |
| Depreciation | 111.84 | 145.14 | 194.42 | 209.27 |
| Other expenses | 763.75 | 938.85 | 1,055.29 | 1,285.58 |
| PBT | 2,627.40 | 3,304.67 | 2,927.80 | 3,386.28 |
| Current tax (FY25/26 incl. earlier-yr credit (60.11)/(26.68)) | 621.30 | 770.67 | 679.08 | 903.42 |
| Deferred tax | 46.75 | 73.16 | 72.80 | (60.97) |
| PAT | 1,959.35 | 2,460.84 | 2,175.92 | 2,543.83 |
| OCI | 10.56 | (36.40) | (47.88) | 3.38 |
| Basic EPS (Rs) | 24.78 | 31.08 | 27.40 | 30.97 |
| DPS for year (Rs) | 2.00 | 3.00 | 3.00 | 4.00 |

Sources: AR2024 p131; AR2025 p147; AR2026 p228. Dividends: AR2025 note 101 (FY23 20% / FY24 30% / FY25 30%); AR2026 Directors' Report (FY26 interim Rs 2 + final Rs 2, payout 13.05%). New Labour Codes Rs 61 Cr (Rs 56 Cr lending) in FY26 employee cost (Q3FY26 PPT p12).
Deck "Lending" P&L (Q4FY26 PPT p25 / 10-yr snapshot p34): lending PPOP 3,817 / 4,214 / 4,970 / 6,120; net BPO income 141 / 158 / 71 / 81; AUM 70,084 / 90,235 / 107,262 / 118,733; NIM FY24-26 7.85 / 7.56 / 7.96%.

## 3. Asset quality (AR2024 p183; AR2026 p285-286)
Gross carrying: S1 66,793.02 / 87,218.17 / 102,734.94 / 113,823.33; S2 1,322.83 / 1,287.94 / 1,728.93 / 1,774.50; S3 1,914.85 / 1,711.82 / 2,413.71 / 2,895.52 (FY23-26). Totals 70,030.70 / 90,217.93 / 106,877.58 / 118,493.35. FY22 opening gross 61,326.32.
ECL: S1 2,028.93 / 1,974.39 / 1,788.05 / 1,836.54; S2 372.50 / 378.45 / 395.91 / 359.27; S3 1,246.60 / 1,143.83 / 1,350.58 / 1,607.99 (total 3,648.03 / 3,496.67 / 3,534.54 / 3,803.80).
Transfers into S3: 3,012.98 / 2,800.69 / 4,450.35 / 5,032.88. Write-offs (net of recovery): 1,841.79 / 1,217.21 / 2,075.69 / 2,531.50. Originations: 44,801.76 / 60,899.25 / 66,107.50 / 68,609.17.
RBI divergence (AR2026 note 74): Mar-25 GNPA reported 2,413.71 vs RBI-assessed 2,547.14 (divergence 133.43); provisioning divergence 35.13; notional PAT 2,140.79 vs 2,175.92.
Vertical split (Q4FY26 PPT p23/32): Mar-25 EL 42,006 / AF 40,649 / CF 24,223; Mar-26 44,841 / 44,729 / 28,923. GS3 Mar-25 751/1,277/386; Mar-26 708/1,695/493.

## 4. Capital adequacy (AR note 67; % disclosed, absolutes DERIVED)
CRAR 20.05 / 19.25 / 19.22 / 21.40%; Tier I 15.91 / 14.12 / 14.67 / 17.06%; Tier II 4.14 / 5.13 / 4.55 / 4.34% (FY23-26). Closing perpetual debt 650 / 1,000 / 1,500 / 1,500; PDI as % of Tier I 6.28 / 8.06 / 10.06 / 7.74% -> Tier I = 10,350 / 12,407 / 14,911 / 19,380; RWA = Tier I / Tier-I% = 65,053 / 87,870 / 101,640 / 113,600.

## 5. Quarterly (Q1FY26-Q2FY27; investor PPTs P&L, stage and ratio pages)
See `Quarterly` tab — every cell is a deck figure (gross loan book, disbursement, interest income, finance cost, non-interest income, opex, credit cost, BPO net, tax, PAT, stage book/ECL, NIM, C/I, RoA, RoE, CRAR, Tier I, cost of borrowings, borrowings, D/E, customers, branches, employees).

## 6. Other
IPO (AR2026 note 75): 16,89,18,917 shares at Rs 740 (fresh 3,37,83,782 + OFS 13,51,35,135); listed 2-Jul-2025; paid-up capital Rs 829.57 Cr / 82.96 Cr shares at allotment. Shareholding Sep-26: promoter group 74.1%, institutions 16.0%, retail 9.9%. Ratings CRISIL AAA / CARE AAA. Upper-layer NBFC (RBI 16-Jan-2025). FY27 interim dividend Rs 2.00/sh declared 14-Oct-2026 (record 23-Oct).
No management guidance / concall transcript in the local folder.
