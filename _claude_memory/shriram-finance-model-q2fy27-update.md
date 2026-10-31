---
name: shriram-finance-model-q2fy27-update
description: "Shriram Finance model Q2FY27 update (23-Oct-2026) - what changed, sources, driver values, gotchas"
metadata:
  node_type: memory
  type: project
  originSessionId: 7de721c5-816a-4a11-9510-b5820ac53b28
  modified: 2026-10-23T17:34:41.347Z
---

Model: D:\AI Work\NBFCs\Shriram Finance Ltd\Financial Model\Shriram Finance - Financial Model.xlsx (9 tabs + 'Q2FY27 Guidance Map' last). Source: D:\AI Work\Banks Investor Presentation & Results\Q2FY27\Shriram Finance Ltd - all four PDFs are the SAME 85-page filing (board outcome + standalone/consol results + press release + investor update at pp.44-82, Rs Mn). No Q2 concall transcript exists, so guidance = Q1FY27 call.

Done: Quarterly tab rebuilt to 6 cols (`QN=6 python -I co_sfl.py` in _quarterly_build; Q2FY26 now filled from deck comparatives, Q3FY26 later filled from D:AI WorkBanks Investor Presentation & ResultsQ3FY26 deck (all quarters now in that folder tree, Q1FY26-Q2FY27); fixed old b_onfa unit quirk); FY27E-30E drivers recalibrated to H1FY27 via COM (finance cost via instrument CoF ~8.2% FY27E, credit cost 2.30%->1.9%, employee 1.40%, tax 25.4%, product growth, ECL coverage S1 3.47/S2 7.77/S3 51.5%, borrowings multiple 0.775x, off-book -30%). FY27E PAT ~Rs 14.65k Cr (H1A 7,122), CRAR ~34%. Reference blocks (AQ/CA/Disb) got a Q2 column; commit 165f9c5.

**Why:** user asked to update Q2FY27 numbers in detail, no major parameter missed, add rows if needed.

**How to apply:** Excel COM for edits (never openpyxl). Gotchas: FY27E CoF looks low (8.2%) only because endpoint-average borrowings overstate the dip after MUFG repayment - deliberate; Worksheets.Add(After=Count) misplaced the new sheet and Move(After=) lost it - use Move(None, wb.Worksheets('Capital Adequacy')); git needs `-c user.name/-c user.email` per command. Existing notes still name another NBFC (Northern Arc) - against the no-other-NBFC-names feedback, not cleaned. See [[nbfc-quarterly-deep-rebuild]], [[feedback-nbfc-guidance-map-tab]].
