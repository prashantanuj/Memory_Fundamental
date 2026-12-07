---
name: veritas-finance-ipo
description: "Veritas Finance IPO project (started 7-Dec-2026) - folder layout, document status; all IPO work stays in D:\\AI Work\\IPO Notes\\<Company>"
metadata:
  node_type: memory
  type: project
  originSessionId: 2568931b-820d-43da-82e7-b9ddff5df416
  modified: 2026-12-07T09:18:46.229Z
---

User started IPO work on 7-Dec-2026, first name Veritas Finance Ltd. User asked that everything (data collection, model, write-up) live in `D:\AI Work\IPO Notes\Veritas Finance\` (subfolders 01 Offer Documents, 02 Data Collection, 03 Model, 04 Write-up). Status and sources: `Sources and Status.md` there.

7-Dec: DRHP of 29-Jul-2026 downloaded from SEBI. RHP of 3-Dec-2026 (572 pages) downloaded from the company site after user OK'd the "located in India" confirmation; build the model on the RHP. No analyst presentation found publicly. Issue opens 9-Dec-2026.

7-Dec: data workbook built in `02 Data Collection` (13 tabs, Rs cr, FY24-FY26 + H1FY26/H1FY27, Checks tab all zero). Band Rs 333-351; at cap post-money mcap Rs 5,508 cr, P/BV 1.30x, FY26 P/E 16.7x (ad quotes 14.05x pre-money). Ad quotes peer P/E 15.83x vs RHP 15.54x. Model not started.

7-Dec: model built (`03 Model`, build_veritas_model.py regenerates; 10 tabs, FY27E-29E; hand edits in the xlsx are lost on rebuild except Ratios!B3). PAT Rs 455/560/647 cr, RoE ~12%, at Rs 351: FY28E P/E 9.8x, P/ABV 1.14x. Assumptions not yet confirmed by user; no target/recommendation set. Next: write-up.

7-Dec: IPO note drafted (`04 Write-up`, 5 pages, build_ipo_note.py): UNRATED, no target; view "reasonable, not demanding" awaits user review.

7-Dec: user found the compact PL/BS/Ratios not acceptable; rebuilt in house layout (see [[feedback-ipo-model-house-layout]]). Estimates unchanged.
