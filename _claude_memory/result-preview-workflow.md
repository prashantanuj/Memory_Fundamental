---
name: result-preview-workflow
description: "Quarterly result preview workflow - user's order is collect business updates, fill the business update sheet, THEN the preview; resumes first week of Jan-2027 for Q3FY27E"
metadata:
  node_type: memory
  type: project
  originSessionId: c69ae5d9-3a8c-45b4-b261-e9d449e8b1b6
  modified: 2026-12-04T06:34:42.753Z
---

## Order of work (stated by user 4-Dec-2026; project resumes first week of January 2027)
1. **Collect the business updates** - the user mostly starts here: banks' quarter-end releases (PDFs) for Q3FY27, in `D:\AI Work\Result Preview\Q3FY27E\Banks\Business Updates\` (earlier quarters: `<Bank> <Q> Business Update.pdf`).
2. **Complete the business update sheet** - `Banks Q3FY27 Business Updates.xlsx` in that folder.
3. **Then work on the preview.** Do not jump ahead to the preview before the sheet is done.

**Why:** the reported advances and deposits come out before results and should feed the preview.

**How to apply:**
- Step 2: fill the yellow Q3FY27 cells (Sheet1, Rs mn; Sheet2 Rs bn is linked). Totals stay blank until every listed bank is filled. Column X gives each row's pre-fill source: some banks lack Q2FY27, and some use NET figures from models - replace those with the release's figures so growth is like-for-like. Never re-run `build_bu.py` once cells are filled (it overwrites). Earlier quarters also had a business-update deck and a docx commentary - ask whether wanted.
- Step 3: replace the rule-based loan growth in Drivers with reported business-update growth; refresh valuation prices/targets, any model changes and the rate view. Re-read the live files first - the user may have edited them, and the build scripts overwrite.
- Folder name ALWAYS `<QxFYyy>E` (user renamed my `Q3FY27` to `Q3FY27E`).

## What exists (built 4-Dec-2026)
In `...\Q3FY27E`: `Q3FY27E Result Preview.xlsx` (previews, Drivers, Rate Assumptions, Inputs, Valuation, Model Check, Notes), `Q3FY27 Result Preview_Sunidhi04122026.pptx` (36 slides; deck is git-ignored, local only), the business-update template. User has not yet given review comments.

Scripts: `D:\AI Work\_preview_build\` (see its README for run order). All 28 banks + 32 NBFCs with models (my choice of scope; older previews covered ~11-20). NIM change for the Oct + 4-Dec-2026 repo hikes (repo 6.00%) added at user's request, bps of annualised NII/loans: PSU +5, private +8, SFB -3, diversified/gold/microfinance -5, HFC/MSME -3, vehicle/cards -8, Sammaan 0 (my house assumptions, not from disclosures).

Open items: Tata Capital and Canara model FY27E do not reconcile with quarterly run-rate; LIC HF copy in NBFCs Model lacks Q2FY27; prices predate the 4-Dec policy. See [[nbfc-valuation-screener]].

## Folder layout (user asked 18-Dec-2026: segregate like Result Update)
Each preview quarter has `Banks\`, `NBFCs\`, `Financial Services\`; company material goes in `<sector>\<Company>\` (e.g. `NBFCs\LIC HSG\`), business updates in `Banks\Business Updates\`. The combined preview workbook and deck (banks + NBFCs) stay at the quarter's top level. Applied to Q3FY27E only; earlier quarters are still flat.
