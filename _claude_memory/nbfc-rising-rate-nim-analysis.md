---
name: nbfc-rising-rate-nim-analysis
description: "12-Dec-2026 NBFC rising-rate NIM/PBT sensitivity workbook (31 NBFCs) in Misc Research Work; method, results, assumed inputs"
metadata:
  node_type: memory
  type: project
  originSessionId: 1731a9c4-b532-441c-a087-e7263260df1f
  modified: 2026-12-11T18:59:43.320Z
---

Built 12-Dec-2026, same scenario method as [[psb-nim-treasury-analysis]] and [[private-bank-nim-treasury-analysis]]: `D:\AI Work\Misc Research Work\Sector Studies\NBFC Rising Rate NIM Analysis\NBFC Rising Rate NIM Analysis Q2FY27.xlsx`. Tabs: Summary, Inputs, Model_Data, Sensitivity, Rate_Ladder, Scorecard, Notes. Live formulas; model figures pulled from each model's Ratios tab (Rs Mn/10; Sammaan already Cr). Models not changed. Client note: `NBFCs Rising Rate NIM Note 12-12-2026.docx` (same folder, one page, built on the private-bank note as template, awaiting review).

- Scenarios: Dec-26 +50bp, Feb-27 +25 (base/stress) or +50 (upside); stress adds 25bp credit spread + lower pass-through. Base FY28E NII +Rs 1,411 cr (+0.8% PBT); upside +3,016; stress -8,235 (-4.6%).
- Housing finance cos gain (LIC HF +12% PBT, Bajaj Housing +9%, Repco, PNB HF); SBI Cards, M&M Financial, Sundaram, Manappuram, Chola, L&T lose. Matches the direction of the user-pasted exhibit (NBFC Floating and Fixed.jpeg).
- Fixed/floating mix: 16 NBFCs from that exhibit (Q1FY27), 15 ASSUMED (orange on Inputs). Turnover/roll-over rates and per-product repricing ability of fixed loans (gold/MFI 60%, cards 20%) are assumptions.
- **Why:** first version let gold/MFI reprice fully and made them gainers; product-level repricing ability (Inputs col K) fixed it. **How to apply:** replace assumed mixes if disclosed; never name the exhibit's broker (see [[feedback-no-named-source-attribution]]).

**Thematic report (12-Dec-2026):** `Misc Research Work\Sector Studies\NBFC Rising Rate NIM Analysis\Thematic Report\` — "NBFCs Rising Rate NIM_Thematic Report_Sunidhi12122026" docx+PDF (40 pp), "NBFC Thematic Report_Data and Charts.xlsx", Charts\. Build: `Working\nbfc_report.py` (reads recalculated analysis workbook) then `render.py` (Word COM → PDF, pages.json for TOC; run report→render→report→render). Workbook gained History/Valuation/Grid/Segments tabs. Only LIC HF rated (BUY 735); 15 mixes assumed.
Review 12-Dec: units are Rs cr in workbook, report shows Rs bn = cr/100 (base FY28E NII = Rs 14bn, stress -82bn, upside +30bn — NOT 141bn). Fixed PSU comparison (NIM +6.9bp, stress PAT -7.0%), credit-spread claim (25bp spread = 4x the 75bp gain), company comments. Latest PDF saved as "... (updated).pdf" because the original PDF was locked by another process.

**Final state (12-Dec-2026):** thematic report is 38 pages (page-11 gap fixed by moving "Reading the margin picture" earlier and using FULLH=2.0 for exhibits 17-19 in nbfc_report.py); final PDF replaced under original name, committed b44bcb0. Universe is 31 NBFCs — Jio Financial Services (32nd in valuation file) deliberately excluded (consolidated SOTP model, young book, no disclosed mix); user chose to leave it out. Report doesn't footnote the exclusion. Build order: nbfc_report.py -> render.py -> repeat both once (TOC page numbers via pages.json). If original PDF is locked by a viewer, rm fails — close viewer first.
