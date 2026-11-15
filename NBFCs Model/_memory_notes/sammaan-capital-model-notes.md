---
name: sammaan-capital-model-notes
description: "Sammaan Capital (ex-Indiabulls HF) model - Q2FY27 session: deep Quarterly tab, derecognition gain moved into interest income, FY27E-FY31E re-based to H1 actuals + guidance, CMP 135, FY27E Rebase tab, Excel-lock gotcha, concall takeaways"
metadata:
  node_type: memory
  type: project
  originSessionId: 67001980-c2cb-49ad-83b2-69ea1fcbf580
  modified: 2026-11-15T08:20:47.443Z
---

Model: `D:\AI Work\NBFCs Model\Sammaan Capital Ltd\Sammaan Capital - New Financial Model v2.xlsx` (tabs: FY27E Rebase, Executive Summary, Ratios, Loan profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy). v2 is the ONLY live file (old model + pre-v2 duplicate deleted 15-Nov-2026 at user's request; recoverable from git history - the old model held quarterly history Q4FY19-Q2FY27, patchy BS only Mar/Sep). Consolidated basis, Rs Cr. Last done 14-Nov-2026.

**Quarterly tab (rebuilt, ~160 rows, Q4FY22-Q2FY27):** P&L detail with formulas, BS (half-yearly only; Q1FY27 headline from prior pull), ratios, stage table (Q1/Q2FY27 only), AUM by product, disbursals, CRAR, CoF, branches. Sources: old model + investor decks under `D:\AI Work\Banks Investor Presentation & Results\<Q>\Sammaan Capital Ltd`. Gotchas: old model Q4FY26 total assets/other liabilities used financial-assets subtotal (68,644) - corrected to 74,243; deck GNPA% is on AUM (91/59,188=0.15%); FY26 AUM 53,160 is post-de-risking opening AUM (not like-for-like with Q3FY26 64,200).

**Derecognition gain (DA/securitisation):** now PRESENTED IN INTEREST INCOME on the yearly PL (row 9; total row 10; NII row 19 incl gain; row 20 memo = NII before gain). Quarterly tab shows both NII before and incl. the gain. Ratios NIM: row 75 core (ex gain, avg advances+investments), row 77 incl gain, row 78 core on IEA incl cash. Derecog forecast = ~3.1% of sold-down volume x securitisation rate (was 5%+ of all disbursals). H1FY27 gain only Rs 31 Cr (Q1 24, Q2 7) - spread squeezed when banks hiked first; mgmt says catch-up, "expanding line" over 2-3 quarters.

**FY27E-FY31E re-base (see `FY27E Rebase` tab - live H1A/H2E bridge, guidance check, driver old->new log):** H1FY27A: II 2,239, IE 2,635, FV gains 1,139, opex 606, provisions -457 (net write-back), PAT 556. FY27E calibrated to PAT 1,400 guide (disb 30,100; AUM guide 70,700; loan book 53,000; CoF 9.3%; 8,000 staff; 270 branches) with net write-backs as the balancing lever (H2 ~Rs 258 Cr/qtr vs 240/217 actual); implied C/I ~61% vs ~50% guided. FY28E+ re-based from FY27E: PAT 1,143 / 1,792 / 2,381 / 3,553; D/E rises to ~5x and CRAR slides to ~12% by FY31E - volume plan NOT self-funding (extra capital to hold 18% CRAR ~Rs 20,800 Cr by FY31E); no raise modelled. Guided C/I 42%->30% and ROE 18.7% not reached. Cash-deposit yield cut 5.5%->2% (cash fell from 10,960 to 5,871 in H1).

**CMP:** Ratios!B3 = Rs 135 (manual, set 14-Nov-2026). FY27E PE 12.0x, P/BV 0.79x.

**Q2FY27 concall (14-Nov-2026):** all FY27 targets intact; Tranche I warrants Rs 906 Cr converted 30-Oct (promoter 28.34%->33.32%), Tranche II Rs 2,291 Cr by Sep-27 (->43.28%); gross margin Rs 517 Cr = 2.9% of assets vs ~3.5% guide; 25bp book repricing from 1-Nov; gold loans soft-launch Q3 (16 branches)/30 branches Q4; funding mix target ~60% rupee bonds+loans, 20% assigned, 20% dollar; interim chairman exits 22-Nov. Note saved at `D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Sammaan Capital Ltd\Sammaan Capital Q2FY27 Concall Key Takeaways.docx` (transcript in `D:\AI Work\Con Call Transcript\Q2FY27 Con Call Transcripts\`).

**Why/how-to-apply:** (1) when editing with Excel COM always wrap in try/finally and `xl.Quit()` - a crashed run left a hidden Excel holding the file lock, later saves silently failed read-only; check `~$` lock file and Process list before assuming a save worked, and re-verify by reopening. (2) COM Cut/Insert row moves adjust cross-sheet refs but can widen SUM ranges (a SUM(E22:E25) became SUM(E9:E24)) - re-set totals explicitly. (3) Bash heredocs with apostrophes break - use the Write tool for scripts. (4) FY28E+ economics now rest on assumptions (FV gains 9%->6% of investments, DA 3.1% of sold volume, credit cost -0.4% FY28E) - revisit after Q3FY27.

See [[nbfc-financial-model-workflow]], [[nbfc-quarterly-deep-rebuild]], [[feedback-concall-writeup-save-location]], [[feedback-git-memory-fundamental-sync]].


**Projection scenarios (15-Nov-2026):** BS!B113 switch (1 Base / 2 Funded; currently 2 = Funded). Funded = equity raise sized to hold CRAR 18% (BS!B119), issued at CMP Rs 135, proceeds replace borrowings (assets unchanged): raises Rs 1,600 / 6,080 / 6,720 / 5,620 Cr FY28E-31E; PAT 1,167 / 1,933 / 2,714 / 4,124; EPS 7.4 / 9.5 / 10.7 / 14.0; shares 147 -> 295 Cr; D/E ~2.7x; ROAE only ~8.5% FY31E. Base (no raise) breaches guardrails (CRAR 11.6%, D/E ~5x). Comparison table on `FY27E Rebase` tab (pasted values). Wiring: BS rows 7, 11, 17, 90, 113-119. If the user has the workbook open in Excel, COM saves go read-only - check `wb.ReadOnly` and wait/ask.

**Slower disbursal ramp (15-Nov-2026, supersedes the 45k/58k/76k/92k plan):** disbursals Rs 40k / 48k / 57k / 66k Cr FY28E-31E (FY28E = low end of guided 40-50k), branches 600/850/1,100/1,300, manpower 10,000/13,500/16,000/17,500, other expenses re-solved to Rs 470/580/730/880 Cr (C/I 57%->40%). Funded (switch 2, current): raises Rs 500 / 4,190 / 3,740 / 2,770 Cr (~11,200 total vs ~20,000), PAT 1,115 / 1,911 / 2,463 / 3,240, EPS 7.4 / 10.5 / 11.8 / 14.1, shares 230 Cr FY31E, D/E ~2.7-2.9x, ROAE ~8%. Base: CRAR 17.7% -> 13.7%, D/E ~4.1x FY31E, PAT 1,108 / 1,823 / 2,244 / 2,908. Old-ramp results kept as pasted values on the FY27E Rebase tab.

**Guidance Map tab (added 15-Nov-2026 after the user pointed out it was missed):** `Q2FY27 Guidance Map` at the end of v2 (Capri layout: title, header row 3, 33 rows, FY27E/FY28E live formulas, frozen A4). Per the standing rule [[feedback-nbfc-guidance-map-tab]] add this tab in the SAME pass as any guidance-driven update - do not wait to be asked. Gotchas found while building: Ratios!E74 for forecast years links to the memo stock CoF (not interest/avg borrowings) so compute effective cost directly from PL finance costs; BS!F90 includes any Funded-case raise, so subtract BS row 116 to show warrants only; model GNPA is Stage 3 on net advances (1.2% FY27E) vs company 0.15% on AUM.
