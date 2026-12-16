# Svatantra Microfin IPO: sources and status (16-Dec-2026)

## Documents (01 Offer Documents, git-ignored)
From https://svatantramicrofin.com/investors/initial-public-offerings

| File | Note |
|---|---|
| Svatantra - RHP (10-Dec-2026).pdf | 622 PDF pages; main source |
| Svatantra - Industry Report.pdf | industry report referred to in the RHP |
| Svatantra - Abridged Prospectus.pdf | |

Not obtained: price band advertisement (not on the company page). Price band Rs 104-110, lot 136, anchor 15-Dec,
bidding 16-18 Dec, allotment 21-Dec and listing 23-Dec-2026 are from press reports.

## Stages
| Stage | Status |
|---|---|
| Documents | done |
| Data collection (02) | done; all Checks rows zero for FY24, FY25, FY26, H1FY26, H1FY27 |
| Model (03) | done; balance check zero, reported PBT/PAT/total assets tie, no Excel errors |
| IPO note (04) | drafted 16-Dec, UNRATED, 5 pages; awaiting review |

## Our assumptions (confirmed by the user, 16-Dec-2026)
- AUM growth FY27E-29E about 30% / 25% / 22%; loan interest to average AUM 20.5% / 19.9% / 19.5%
- Cost of borrowings about 8.6%; borrowings 0.80x gross loans
- Opex to average AUM 7.00% / 6.65% / 6.40%; credit cost 2.0% / 2.4% / 2.5%
- Gross Stage 3 1.3% / 1.7% / 1.8%; coverage 62%; tax 25.3%; no dividend
- Issue costs to the company Rs 55 cr (not disclosed)
- Result: PAT Rs 1,328 / 1,594 / 1,912 cr; RoE 21.9% / 19.5% / 19.3%; FY28E P/ABV 1.17x at Rs 110

## Rebuild
Run `03 Model\build_svatantra_model.py`, recalculate and save in Excel, then `04 Write-up\build_ipo_note.py`.
`_engine.py`, `_docx_helpers.py` and `_ratio_tables.py` are shared helpers taken from the InCred scripts.
Rebuilding overwrites hand edits (a changed CMP in Ratios!B2 is carried forward).
