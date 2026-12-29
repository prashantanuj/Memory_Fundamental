# OnEMI Technology Solutions (Kissht) IPO: sources and status (16-Dec-2026)

## Note on timing
The issue is already over: bids 30-Apr to 5-May-2026, listed 8-May-2026 (press and search results).
Basis of the note, chosen by the user on 16-Dec: **as of the offer**. Results after listing are not used.

## NBFC status
The listed company is the technology and holding company; lending is done by the NBFC subsidiary
Si Creva Capital Services (NBFC-Middle Layer). Analyse consolidated.

## Offer (Prospectus cover)
Fresh Rs 850.00 cr (4,97,07,602 shares) + offer for sale Rs 75.92 cr (44,39,788 shares) = Rs 925.92 cr.
Offer price Rs 171 (basis of allotment ad), face value Rs 1. Band Rs 162-171, lot 87 are from press reports.
Promoters: Ranvir Singh, Krishnan Vishwanathan.

## Documents (01 Offer Documents, git-ignored)
| File | Source |
|---|---|
| OnEMI - Prospectus (final, 5-May-2026).pdf (464 pages) | nsearchives.nseindia.com; main source |
| OnEMI - RHP (25-Apr-2026).pdf (464 pages) | bseindia.com |
| OnEMI - DRHP (18-Aug-2025).pdf | nsearchives.nseindia.com |
| OnEMI - Industry Report (1Lattice, 9-Apr-2026).pdf | kissht.com/investor-relations, Filings menu |
| OnEMI - Basis of Allotment Ad (7-May-2026).pdf | nsearchives.nseindia.com |

Not obtained: price band advertisement.

Restated consolidated financials in the Prospectus: FY23, FY24, FY25 and 9M to 31-Dec-2025 (no full FY26).
Available since listing (not downloaded): Q1FY27 investor presentation (29-Jul-2026, NSE), company
filings under kissht.com/investor-relations, Financials menu.

## Stages
| Stage | Status |
|---|---|
| Documents | done 16-Dec |
| Data collection (02) | done 16-Dec |
| Model (03) | done 16-Dec |
| IPO note (04) | drafted 16-Dec, UNRATED; awaiting review |

## Data collection (02)
`OnEMI Technology Solutions - IPO Data Collection.xlsx`, built by `build_data_workbook.py`; 13 tabs, FY23-FY25 and 9M FY26.
Recalculated in Excel: no formula errors, all Checks rows zero.
At Rs 171: post-offer value Rs 2,881 cr paid-up (Rs 3,062 cr diluted); P/BV 1.41x (1.49x diluted);
P/ABV 1.50x diluted; P/E 19.1x FY25, 11.5x annualised 9M FY26 (diluted).

To carry into the model and note:
- 9M FY26 write-offs in the stage movement table (Rs 1,460.5 cr) do not match the P&L charge (Rs 295.3 cr).
- The peer table P/B of 0.91x leaves out converted preference shares.
- No 9M FY25 comparative, so no year-on-year growth for 9M flows.
- Do not name the industry research firm in the note.

## Model (03)
`OnEMI Technology Solutions - Financial Model.xlsx`, built by `build_onemi_model.py`; house tabs + Nine Months + IPO Valuation.
FY24A-FY25A actual, FY26E-FY29E our estimates. No formula errors; balance sheet balances every year.
PAT Rs cr FY26E/27E/28E/29E: 282 / 398 / 500 / 593. RoE 24.0% / 20.5% / 17.8% / 17.5%.
At Rs 171: FY27E P/E 7.5x, P/BV 1.20x, P/ABV 1.21x.
Key judgements: FY26E AUM Rs 6,900 cr; loan yield 42% to 36%; credit cost 12.0% to 10.4% of average AUM;
FY26E borrowings taken at the disclosed 31-Mar-2026 figure of Rs 2,394 cr.

## IPO note (04)
`OnEMI Technology (Kissht) IPO Note 16-12-2026.docx` (6 pages), built by `build_ipo_note.py`; UNRATED, no target price,
written as of the offer. Forecast tables are read from the model. Checked on the rendered pages.
