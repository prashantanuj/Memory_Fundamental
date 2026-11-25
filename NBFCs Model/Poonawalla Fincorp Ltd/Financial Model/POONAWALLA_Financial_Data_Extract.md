# Poonawalla Fincorp Ltd - Financial Data Extract

Model: `Poonawalla Fincorp - Financial Model.xlsx` (built by `build_poonawalla_model.py`, 25-Nov-2026).
Basis: **standalone** Ind-AS. Units: **Rs Crore** as reported (Ratios tab Rs Mn). FV Rs 2. NSE POONAWALLA / BSE 524000.
Columns: B-E = FY23A-FY26A, F-I = FY27E-FY30E, K = FY22A opening memo.

Page numbers below are **PDF page numbers** of the files in `D:\AI Work\Annual Report\FYxx\` and
`D:\AI Work\Banks Investor Presentation & Results\<Q>\Poonawalla Fincorp Ltd\` (annual reports are two-page spreads).

## 1. Annual financial statements

| Item | Source |
|---|---|
| Balance sheet and P&L FY26A, FY25A (restated) | AR2026 p131 |
| Balance sheet and P&L FY24A, FY23A (restated) | AR2024 p100 (FY25 first-reported: AR2025 p126) |
| Balance sheet and P&L FY22A (memo) | AR2023 p198-199 |
| Interest income, fee split, finance-cost split, impairment, opex notes FY25A-26A | AR2026 p150-151; AR2025 p144-145 |
| Same notes FY23A-24A | AR2024 p117-119 |
| Exceptional items FY23A-24A | AR2024 p119-120 |
| Loans, investments, borrowings, sub-debt FY25A-26A | AR2026 p142, p147-148 |

Restatements used: AR2026 re-presents FY25A (total assets Rs 34,893.98 Cr against Rs 34,979.26 Cr first reported);
AR2024 re-presents FY23A investments / other financial assets. Historical columns tie to reported total assets, PBT and
PAT (check rows on the BS and PL tabs).

Groupings: BS "fixed assets" = PPE + investment property + intangibles (incl. under development) + right-of-use;
"tax assets" = current + deferred; "other liabilities" = payables + derivatives + other financial + non-financial.
Credit cost (company basis) = impairment + net loss on derecognition (NPA sale). FY26A: 1,104.13 + 105.79 = 1,209.92.

## 2. Asset quality and capital

| Item | Source |
|---|---|
| Stage 1/2/3 gross and ECL, Mar-25 and Mar-26 | AR2026 p163-164 |
| Stage tables Mar-22 to Mar-24, product concentration | AR2024 p129-130 |
| NPA movement, sector-wise GNPA, FY25A-26A | AR2026 p173-174 |
| NPA movement FY23A-24A | AR2024 p138 |
| CRAR / Tier I / Tier II, sub-debt, perpetual debt | AR2026 p167-168; AR2024 p133; AR2023 (FY22-23 RBI capital table) |

**Derived, not disclosed:** Tier I in rupees = net worth - intangibles - deferred tax asset + perpetual debt;
risk-weighted assets = derived Tier I / disclosed Tier I ratio. Cross-check: perpetual debt as % of Tier I implied by this
build is 0.36% for FY25A (disclosed 0.36%) and 0.21% for FY26A (disclosed 0.22%).

## 3. AUM, disbursements, franchise

| Item | Source |
|---|---|
| AUM and disbursements FY22A-24A | AR2023 / AR2024 performance charts (AUM 11,765 / 16,143 / 25,003; disbursements 7,524 / 15,751 / 33,289) |
| Product-group AUM FY23A-24A | AR2024 p18, p47 |
| Product-group AUM FY25A | AR2025 p11 |
| Product AUM FY26A, Q3FY26-Q2FY27 | Q3FY26-Q2FY27 presentations, pp13-14 |
| Employees | AR BRSR tables (2,452 / 2,384 / 3,594 / 5,860) |
| Branches | AR2023 (85), AR2024 (102), AR2026 / Q4FY26 deck (500+, incl. 400 gold) |

Not disclosed (left blank / n.d.): FY25A-26A total disbursements; FY25A branch count; product AUM Q1-Q2FY26.
Quarterly "implied total disbursement" is **derived**: new-product disbursements (from monthly / quarterly run-rates in
the decks) divided by their stated share (24% / 26% / 28% for Q4FY26-Q2FY27).

## 4. Quarterly (Q1FY26-Q2FY27)

* Statutory P&L: Q1FY27 results p5 (Q1FY27, Q4FY26, Q1FY26), Q2FY27 results p13 (Q2FY27, Q2FY26),
  Q3FY26 results p11. These pages are the consolidated or standalone statement; PAT is identical.
* Company-basis P&L and balance sheet: Q1FY26 p31; Q4FY26 pp29-30; Q1FY27 p30; Q2FY27 pp26-27.
* Stage table: Q1FY26 p29, Q4FY26 p26, Q1FY27 p26, Q2FY27 p23.
* Cost of borrowing, borrowing mix, liquidity: Q4FY26 p22; Q2FY27 p21 (chart read from the rendered slide).
* QIP (13-Apr-2026, 6,74,30,883 shares at Rs 370.75, Rs 2,500 Cr): Q2FY27 results p16.
* Q1FY27 portfolio yield 13.63% is derived (Q2FY27 14.08% less the ~45 bp increase quoted on the call).
* Debt / equity and RoA tie to the company figures; two-point computed ratios differ from company daily averages.

## 5. Guidance (earnings calls 17-Jul-2026 and 09-Oct-2026)

* AUM CAGR 35-40% over the next couple of years; aspiration 5-6x AUM in five years from Mar-25.
* Exit RoA 3.0-3.5% by June 2028.
* Opex/AUM: structural decline, 10-25 bp quarterly fluctuation. Credit cost: continued structural improvement.
* About 400 gold-loan branch additions in FY27; consumer-durable franchise to double.
* Apr-26 QIP sufficient for four to five quarters; approval Rs 5,500 Cr.
* 25 bp lending-rate increase passed on; limited cost-of-borrowing impact expected.
* Proposed insurance-commission regulation: expected to be absorbed.

## 6. House assumptions (judgement, not company disclosure)

* Product-group AUM growth, indicative product yields and the realisation factor.
* Equity raises of Rs 3,000 Cr in FY28E (at Rs 500) and FY29E (at Rs 575).
* 40% haircut to insurance commission from FY28E.
* Dividend nil FY27E-28E, 8% / 10% payout FY29E-30E.
* Opex/AUM 3.95% -> 3.12%; credit cost 2.10% -> 1.72% of average AUM; tax 25.2%.
* FY27E-30E disbursements, branches and employees.

## 7. Market price

Rs 517.40, NSE close 24-Nov-2026 (previous close shown on public quote pages on 25-Nov-2026). Typed in `Ratios!B3`;
the builder carries a manually entered value forward on rebuild.

## 8. Headline output at build

| Rs Cr | FY26A | FY27E | FY28E | FY29E | FY30E |
|---|---|---|---|---|---|
| AUM | 60,348 | 86,815 | 118,381 | 155,129 | 196,224 |
| PAT | 542 | 1,595 | 2,671 | 4,010 | 5,139 |
| RoAA | 1.14% | 2.16% | 2.58% | 2.92% | 2.92% |
| RoAE | 5.9% | 12.8% | 15.3% | 16.7% | 17.1% |
| CRAR | 16.8% | 17.1% | 17.7% | 18.6% | 17.6% |

Without the FY28E-29E raises, CRAR on the same balance sheet would be about 15.3% / 14.8% / 14.6% (FY28E-30E).
