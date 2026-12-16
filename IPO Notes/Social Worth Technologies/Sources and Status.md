# Social Worth Technologies (Fibe) IPO: sources and status (16-Dec-2026)

## NBFC status
Yes, on a consolidated basis. The parent (no standalone debt) is the holding and technology company;
lending is done by the material subsidiary EarlySalary Services Pvt Ltd (ESPL), an RBI-registered NBFC.

## Documents (01 Offer Documents, git-ignored)
| File | Source |
|---|---|
| Social Worth - RHP (BSE, 8-Dec-2026).pdf | bseindia.com; RHP dated 4-Dec-2026; main source |
| Social Worth - DRHP (SEBI, Jun-2026).pdf | sebi.gov.in |

Not obtained: industry report, abridged prospectus, final prospectus (on fibe.in, Investor Relations,
"Offer Related" tab; direct download returns 403, so they need a manual download) and the price band ad.
Band Rs 170-179, lot 83, bids 10-14 Dec, anchor Rs 424 cr, listing 17-Dec-2026 are from press reports.

## Stages
| Stage | Status |
|---|---|
| Documents | done (two files, see above) |
| Data collection (02) | done 16-Dec; 13 tabs, FY24-FY26 + H1FY26/H1FY27, all Checks rows zero |
| Model (03) | done 16-Dec; house NBFC tabs + IPO Valuation, FY27E-29E; balance and PAT checks zero |
| IPO note (04) | drafted 16-Dec, UNRATED, no target price; 6 pages; awaiting review (`04 Write-up\build_ipo_note.py`) |

## Rebuild
`02 Data Collection\build_data_workbook.py`, then open and recalculate in Excel. Hand edits are lost on rebuild.

## Model: main assumptions (our estimates, no company guidance)
AUM 13,038 / 17,521 / 22,519 cr (FY27E-29E); loan yield 24.0/23.5/23.0%; cost of borrowings 10.9/10.7/10.6%;
credit cost about 5.4-5.5% of average AUM; opex 6.85/6.5/6.2%; PAT 477 / 609 / 767 cr; issue costs assumed 4% (Rs 30 cr).
At Rs 179: P/E 14.3x and P/BV 1.95x on FY27E. Price is in Ratios!B2. Rebuild: `03 Model\build_fibe_model.py`.

## Source caveat
ESPL's disclosed CRAR caps Tier II at 1.25% of risk assets; the RHP "total capital" row does not. The disclosed % is used.
