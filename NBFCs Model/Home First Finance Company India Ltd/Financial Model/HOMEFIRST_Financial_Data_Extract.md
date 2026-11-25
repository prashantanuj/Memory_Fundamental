# Home First Finance Company India Ltd - Financial Data Extract

NSE HOMEFIRST / BSE 543259. Standalone Ind-AS (no subsidiary, one Ind AS 108 segment). Face value Rs 2.
Source documents report in **Rs million**; the model is in Rs crore (÷10) except the Ratios tab (Rs mn).
Built 25-Nov-2026 by `build_homefirst_model.py`. Page numbers below are **PDF page numbers**.

## 1. Source files

| Tag | File |
|---|---|
| AR22-AR26 | `D:\AI Work\Annual Report\FY22..FY26\Home First Finance Company India Ltd AR <year>.pdf` |
| Results | `D:\AI Work\Banks Investor Presentation & Results\<Q>\Home First Finance Company India Ltd\... <Q> Result.pdf` (Q1FY26-Q2FY27) |
| PPT | same folders, `... <Q> PPT.pdf` |
| Calls | `D:\AI Work\Con Call Transcript\Q1FY27 Con Call Transcript\` and `...\Q2FY27 Con Call Transcripts\` |

## 2. Annual statements (PL and BS tabs)

| Item | Source |
|---|---|
| FY26A and FY25A balance sheet, P&L, changes in equity, cash flow | AR26 p358-362 |
| FY24A and restated FY23A balance sheet, P&L | AR24 p268-269 |
| FY22A (col K memo) balance sheet, P&L | AR23 p242-243 |
| Interest income split (term loans / investments / deposits / other) | AR26 p397; AR24 p299; AR23 p272 |
| Insurance commission and fee split (FY25A, FY26A only) | AR26 p397 |
| Finance-cost split, debt-securities interest | AR26 p398; AR24 p299; AR23 p272 |
| Borrowings incl. NHB refinance | AR26 p392; AR24 p294; AR23 p268 |
| Dividend per share (declared for the year): FY23 2.60, FY24 3.40, FY25 3.70, FY26 5.20 | AR23-AR26 notices / notes |
| Dividends paid (cash flow) FY25A Rs 301.23 mn, FY26A Rs 381.67 mn | AR26 p362; FY24A taken as Rs 228.9 mn (FY23 DPS x shares) |

Presentation choices
- FY23A uses the **restated** FY23 balance sheet from AR24 (total assets Rs 67,389.61 mn; AR23 originally showed Rs 67,370.25 mn - current-tax gross-up).
- Balance sheet groups "cash and cash equivalents" with "other bank balances" (the forecast plug).
- "Other assets" = other financial, receivables, derivative, current / deferred tax, other non-financial. "Fixed assets" includes right-of-use, CWIP and intangibles.
- NII on the PL tab is statutory (total interest income - finance costs). The company NII (term-loan interest - interest on borrowings and NCDs) is a memo row.
- PBT and PAT computed in the model tie to reported figures for FY22A-26A.

## 3. Asset quality

| Item | Source |
|---|---|
| FY26A / FY25A stage tables (home, LAP, commercial, construction) and commitment ECL | AR26 p381-383 |
| FY24A / FY23A stage tables | AR24 p286-289 |
| FY22A stage tables | AR22 p248-250 |
| NPA movement, NNPA/net advances | AR26 p439; AR25 p417; AR24 p340; AR23 p313; AR22 p304 |
| 1+ / 30+ dpd history | Q2FY27 PPT p33 (chart) |
| No NHB divergence FY25A / FY26A | AR26 p437 |

Stage totals used (Rs mn, gross S1 / S2 / S3; ECL S1 / S2 / S3)
- FY22: 41,789.89 / 710.04 / 1,015.23; 121.62 / 92.37 / 252.51
- FY23: 58,788.71 / 758.61 / 973.90; 147.02 / 86.50 / 330.70
- FY24: 79,719.68 / 1,013.15 / 1,393.40; 182.47 / 94.95 / 414.43
- FY25: 103,971.81 / 1,528.18 / 1,807.99; 213.91 / 151.69 / 455.38
- FY26: 128,011.57 / 1,960.41 / 2,404.27; 262.94 / 211.91 / 575.27

Gross less ECL ties to balance-sheet loans in every year.

## 4. Capital adequacy (Rs mn: total capital / RWA; Tier I / Tier II)

| Year | Total | RWA | Tier I | Tier II | CRAR | Source |
|---|---|---|---|---|---|---|
| FY22 | 15,825.77 | 27,002.99 | 15,674.11 | 151.66 | 58.61% | AR22 p286 |
| FY23 | 18,245.27 | 36,946.99 | 18,065.00 | 180.27 | 49.38% | AR23 p294 |
| FY24 | 21,288.56 | 53,921.59 | 21,071.68 | 216.88 | 39.48% | AR24 p320 |
| FY25 | 22,280.84 | 67,847.18 | 22,028.96 | 251.88 | 32.84% | AR25 p396 |
| FY26 | 39,506.11 | 89,542.10 | 39,194.97 | 311.14 | 44.12% | AR26 p418, p428 |

AR25 restates the FY24 comparative to 38.63% (Tier I 38.23%); the original rupee build is kept.

## 5. Operating history

- AUM, disbursements, branches, employees, company ratios FY17-FY26: Q4FY26 PPT p47 / Q2FY27 PPT p46.
- Yield / cost of borrowing / spread: Q2FY27 PPT p30 and Q1FY26 PPT p30 (charts, read from the rendered page).
- Direct-assignment and co-lending volumes: Q2FY27 PPT p36, Q1FY26 PPT p36 (charts). FY26 DA Rs 8,384 mn ties to AR26 sale consideration.
- Product and new-to-credit mix FY22-FY26: AR26 p187 chart. Salaried share: AR22-AR26 text. Ticket size: AR highlight pages. LTV at origination: AR24-AR26.
- State mix: Q4FY26 PPT p14, Q2FY27 PPT p13. Funding mix: Q2FY27 PPT p34.
- Shareholding: AR26 p275 (Mar-26 promoters 4.72% + 2.26%); Q2FY27 PPT p8.

## 6. Quarterly tab (Q1FY26-Q2FY27)

- Statutory P&L: Q1FY26 Result p4; Q4FY26 Result p6 (Q3FY26, Q4FY26); Q2FY27 Result p5 (Q2FY26, Q1FY27, Q2FY27). These pages are scans and were read visually.
- Balance sheet, ECL stage table, ratios: each quarter's PPT (pages 40-46).
- Company-basis NII / NTI / opex: PPT P&L page. Q1FY26 interest expense Rs 1,996.7 mn and opex Rs 874.2 mn from Q1FY26 PPT; term-loan interest Rs 3,672.2 mn derived as FY26 less Q2-Q4.
- Employees Dec-25 1,706; touchpoints Jun-25 362, Sep-25 366.
- Co-lending book disclosed only for Jun-26 (Rs 617 Cr) and Sep-26 (Rs 593 Cr) on the calls.
- Q1FY26 and Q3FY26 employee cost etc. are statutory; Q3FY26 includes a Rs 33 mn labour-code gratuity charge.

## 7. Guidance used (Q2FY27 call, 28-Oct-2026; Q1FY27 call, 28-Jul-2026)

- AUM growth ~25%, about Rs 20,000 Cr by Mar-27 (1-2% upside in tailwinds).
- Spread 5.0-5.25%; fully floating book; 25 bp repo = ~10 bp on borrowing cost.
- Opex/assets ~2.6% for FY27, ~10 bps lower each year.
- Credit cost ~40 bps; GNPA ~1.7%.
- Exit RoE 15% (Q4FY27) and 16% (Q4FY28).
- 20-25 branches a year.
- Draft insurance-distribution circular: ~35 bps RoA impact, ~10 bps recoverable, ~20 bps to be made up (LAP, assignment, pricing).
- Balance-transfer out 4-6%.

## 8. Forecast judgements (house assumptions, not guidance)

| Driver | FY27E | FY28E | FY29E | FY30E |
|---|---|---|---|---|
| AUM growth | 26.5% | 25.0% | 23.5% | 22.5% |
| Disbursement growth | 27% | 23% | 22% | 21% |
| Off-book share | 16.5% | 17.0% | 17.4% | 17.5% |
| Term-loan yield | 13.00% | 13.10% | 13.07% | 13.02% |
| Cost: other borrowings | 7.65% | 7.88% | 7.90% | 7.90% |
| Opex / avg net loans | 2.97% | 2.84% | 2.73% | 2.64% |
| Credit cost / avg gross loans | 0.45% | 0.44% | 0.43% | 0.42% |
| Insurance-commission haircut | 0 | 55% | 55% | 55% |
| Assignment gain growth | 33% | 28% | 18% | 17% |
| Borrowings / net loans | 0.82x | 0.84x | 0.855x | 0.865x |
| Risk density | 62% | 63% | 64% | 65% |
| Payout | 10% | 10.5% | 11% | 11.5% |

Opex and credit cost are driven off loans (not total assets) to avoid a circular link through the cash plug.

## 9. Market data

CMP Rs 1,024 in Ratios!B3 = NSE previous close of 24-Nov-2026 (Rs 1,023.80), as shown on Google Finance on
25-Nov-2026. Not a filed source; overwrite with a live quote. (The model was first built with an indicative Rs 1,050.)
The Q2FY27 result-update note is priced at the same Rs 1,024.
