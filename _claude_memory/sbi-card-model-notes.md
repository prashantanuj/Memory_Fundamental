---
name: sbi-card-model-notes
description: "SBI Cards model (built 25-Nov-2026) - location, card-specific tab design, source gotchas, FY27E-30E outputs and judgements"
metadata:
  node_type: memory
  type: project
  originSessionId: 81e341e0-5561-4c59-87b9-dbdcfd9fb9b1
  modified: 2026-11-25T08:22:29.239Z
---

Model at `D:\AI Work\NBFCs Model\SBI Cards & Payment Services Ltd\Financial Model\`:
`build_sbicard_model.py` + `SBICARD_Financial_Data_Extract.md` + `SBI Card - Financial Model.xlsx`.
Built 25-Nov-2026 on the key-based builder of [[home-first-model-notes]] / [[poonawalla-fincorp-model-notes]].
User's 2022 `...Model.xlsm` in the parent folder was a reference only (left untouched).

**Card-specific design** (differs from the lending-NBFC pattern): tab `Cards-Spends-AUM` replaces Disbursement-AUM
(new accounts -> cards-in-force -> spends -> receivables); Segment Profile holds live yield (revolver/EMI mix x
house yields x realisation factor), fee (interchange % spends, per-card instance/membership) and 3-instrument
cost-of-funds builds; C/I includes fee & commission expense (company basis); NIM = (receivable interest - finance
cost) / avg receivables; AQ carries segment stage tables + PD/LGD; Capital Adequacy rebuilds Tier I (NW - DTA -
intangibles - card-acquisition cost) and Tier II = min(Stage-1 ECL, 1.25% RWA) + discounted sub debt (ties exactly).

**Gotchas**
- Sources: ARs in `D:\AI Work\Annual Report\FYxx`; quarterly in `Banks Investor Presentation & Results\<Q>\SBI Cards...`.
- Result PDFs are garbled OCR; PPT P&L/BS text is clean, charts (cards, spends, stage mix) must be read as images.
- FY24A ratios restated in AR2025; FY23A collection/professional fees restated in AR2024.
- SBI-channel card share re-tagged Q2FY27; premium-card %, credit limit, accounts-in-force no longer disclosed.

**Outputs (Rs Cr):** PAT FY27E 3,026 / FY28E 3,513 / FY29E 3,974 / FY30E 4,360; receivables +9% FY27E then 13-13.5%;
C/I 58.5% FY27E (guide 57-59%); gross credit cost 6.1% (guide ~6%); RoAE 17.7% -> 15.9% as CRAR climbs to ~28%
(no raise). FY27E retail spend growth ~14.6% is below the mid-to-high-teens guide (H1 +10%). CMP Rs 575.15 (NSE
23-Nov-2026): ~3.0x / 2.5x FY27E / FY28E BV. Not yet added to [[nbfc-valuation-screener]].

**Write-ups (25-Nov-2026)**, in `D:\AI Work\Result Update NBFC\Q2FY27 Result Update\SBI Cards & Payment Services Ltd\`
(Poonawalla docx as layout templates): `SBI Cards & Payment Services Q2FY27 Concall Key Takeaways.docx` (2 pages) and
`SBI Cards & Payment Services_Q2FY27RU_write up.docx` (1 page; Rs 575, 3.0x / 2.6x FY27E / FY28E ABV Rs 189 / 222;
rating and target price left for the user). Press release: Q2 net worth Rs 17,244 Cr (company basis) vs total equity
Rs 17,172 Cr; spend share 18.2% for the quarter vs 19.0% FY27 YTD in the deck.

NSE was closed 24-Nov-2026 (Guru Nanak Jayanti), so 23-Nov is the last close before 25-Nov; the Home First and
Poonawalla files label their prices "NSE close 24-Nov-2026" (flagged to the user, not changed).

**25-Nov-2026 later:** RU write-up expanded to a full page (six sections, ~1,090 words, 95% fill) per [[feedback-writeup-style-rules]].
