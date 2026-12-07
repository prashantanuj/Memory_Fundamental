# Veritas Finance Limited - IPO working folder

## Folders
- 01 Offer Documents
- 02 Data Collection
- 03 Model
- 04 Write-up

## Issue terms (press reports, 7-Dec-2026 - to be checked against the RHP)
- Price band Rs 333-351; lot 42 shares
- Bidding 9-11 Dec 2026; listing expected 16 Dec 2026
- Size about Rs 1,184 cr, of which fresh issue Rs 900 cr

## Documents
| Document | Source | Status |
|---|---|---|
| DRHP dated 29-Jul-2026 (540 pages) | https://www.sebi.gov.in/filings/public-issues/aug-2026/veritas-finance-limited-drhp_103304.html | Downloaded |
| Draft abridged prospectus | SEBI, same page | Downloaded |
| RHP dated 3-Dec-2026 (572 pages) | https://www.veritasfin.in/rhp.php | Downloaded (user confirmed the India declaration) |
| Price band ad, CRISIL industry report | same page | Downloaded |
| RHP abridged prospectus | same page | Not downloaded (not needed) |
| IPO investor / analyst presentation | - | Not found on the company pages checked or in web search |

Checked in the RHP: fresh issue Rs 900 cr; offer for sale 8,078,966 shares (total about Rs 1,184 cr at Rs 351); face value Rs 10; anchor bidding 8-Dec-2026; no identifiable promoter. Price band is not in the RHP.

## Data collection (7-Dec-2026)
`02 Data Collection/Veritas Finance - IPO Data Collection.xlsx` - 13 tabs, Rs crore, FY24, FY25, FY26, H1FY26, H1FY27. Checks tab ties to RHP totals.
Still to collect: quarterly P&L, ESOP schedule, contingent liabilities, litigation detail, analyst presentation.
Next: financial model in `03 Model`.

## Model (7-Dec-2026)
`03 Model/Veritas Finance - Financial Model.xlsx` (rebuild with build_veritas_model.py; price input Ratios!B2).
10 tabs: house 9-tab pattern plus IPO Valuation. FY24A-FY26A actuals, FY27E-FY29E estimates. Balance sheet check is zero.
FY27E / FY28E / FY29E: AUM Rs 11,908 / 14,760 / 17,950 cr; PAT Rs 455 / 560 / 647 cr; RoE 12.0 / 11.8 / 12.1%.
Own assumptions to confirm: yields, credit cost 1.8-1.9%, opex 7.7 to 7.2% of AUM, issue costs Rs 36 cr, no dividend or further raise.
Next: write-up in `04 Write-up`.

## Write-up (7-Dec-2026)
`04 Write-up/Veritas Finance IPO Note 07-12-2026.docx` (5 pages; rebuild with build_ipo_note.py, which reads the model).
Marked UNRATED, no target price. The valuation view (price reasonable, not demanding) is a draft for review.

7-Dec (later): PL, BS and Ratios rebuilt in the house layout of the Five-Star model (user feedback). NII = total interest income less finance costs; detailed equity, borrowings and asset lines. Estimates unchanged. Note tables updated to match.
