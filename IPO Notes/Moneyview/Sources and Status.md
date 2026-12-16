# Moneyview IPO: sources and status (16-Dec-2026)

## Scope
IPO note as of the offer, although the issue is over (user's choice, 16-Dec). Listing on 1-Oct-2026 at Rs 55 is from
web listings, not yet checked against the exchanges. Earlier 24-Sep note removed (in git history).

## NBFC status
Parent is a lending service provider; on-book lending is in subsidiary Whizdm Finance Pvt Ltd (WFPL). Analyse consolidated.

## Offer (from the final prospectus, 28-Sep-2026)
Price Rs 34; fresh issue 220,588,235 shares (Rs 750 cr); OFS 100,494,200 shares (Rs 341.7 cr); total Rs 1,091.7 cr.

## Documents (01 Offer Documents, git-ignored)
From moneyview.in/investor-relations/offer-related unless noted.

| File | Pages |
|---|---|
| Moneyview - RHP (20-Sep-2026).pdf | 537 |
| Moneyview - Prospectus (final).pdf | 537 |
| Moneyview - DRHP (Mar-2026).pdf | 499 |
| Moneyview - Industry Report.pdf | 38 (dated 1-Mar-2026) |
| Moneyview - Price Band Ad.pdf | 5 |
| Moneyview - Corrigendum to RHP (22-Sep-2026).pdf | 1 |
| Moneyview - Abridged Prospectus (20-Sep-2026).pdf | 14 (copy from Misc Research Work) |

## Stages
| Stage | Status |
|---|---|
| Documents | done 16-Dec |
| Data collection (02) | done 16-Dec; 13 tabs, FY24-FY26 + Q1FY26/Q1FY27, all Checks rows zero (`02 Data Collection\build_data_workbook.py`, then recalculate in Excel). Litigation, related parties and auditor remarks not collected |
| Model (03) | done 16-Dec; FY24A-FY29E, house NBFC layout + IPO Valuation; FY27E-29E PAT 692/855/1,002 cr, RoE 23.5/20.7/19.6% (`03 Model\build_moneyview_model.py`, then recalculate in Excel). |
| IPO note (04) | drafted 16-Dec, UNRATED, 6 pages, awaiting review (`04 Write-up\build_ipo_note.py`). |
