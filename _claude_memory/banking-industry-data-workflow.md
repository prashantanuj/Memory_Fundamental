---
name: banking-industry-data-workflow
description: "D:\\AI Work\\Banking Industry Data - RBI download to monthly banking trend report workflow, plus errors found in the 27-Nov-2026 read-only review (not yet fixed)"
metadata:
  node_type: memory
  type: project
  originSessionId: 440ec8a2-eec6-4a9a-a609-5fbc2acfaaeb
  modified: 2026-11-27T09:59:57.838Z
---

Flow: RBI downloads -> source folders (SCB Fortnightly PDFs, Sectoral xlsx, Lending & Deposit rates xlsx) -> three master workbooks (SCB Fortnightly data / Gross Bank Credit by Major Sectors / Banks MCLR), hand-entered, Rs bn (RBI Rs crore / 100) -> charts pasted as pictures into "Monthly Banking Trend <Month>.pptx" -> "Reports released" (last released Jul 2025; Dec 2025 / Jan 2026 decks carry June 2025 commentary).

Review on 2026-11-27, files untouched. Open issues:
- Sep-2026 YoY uses 19-Sep-25 base; RBI headline uses 03-Oct-25 (credit 21.65% vs 19.38%, deposits 20.59% vs 17.83%). Same for Mar and Apr 2026. RBI footnote: old-fortnight year-ago basis until the 30-Nov-2026 release.
- Sectoral Statement I col EA not restated (Industry 21.97% vs 19.46%, Services 24.34% vs 28.32%).
- Statement I col DP (18-Oct-24) NBFC rows shifted -> Oct-25 NBFC growth shows 241% (RBI 10.9%). CC17 blank.
- "Demand & Time deposits from banks" label is really aggregate "Deposits (other than from banks)".
- Charts tab labels AU4 / BB4 say 15th, data is 31st. Report Data row 47 "Manufacturing" is Medium Enterprises. YoY rows 20-25 before May-2020 pull one row off. Fortnight YoY offsets wrong in AW, BN, BO, BP.

See [[openpyxl-live-file-coedit-gotchas]] before editing any of these (openpyxl save would strip cached values and risk charts).
