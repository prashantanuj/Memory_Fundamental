---
name: banking-industry-data-workflow
description: "D:\\AI Work\\Banking Industry Data - RBI download to monthly banking trend report workflow; errors fixed 27-Nov-2026, \"RBI Base\" tabs, open items"
metadata:
  node_type: memory
  type: project
  originSessionId: 440ec8a2-eec6-4a9a-a609-5fbc2acfaaeb
  modified: 2026-11-27T10:53:49.318Z
---

Folder arranged 27-Nov-2026 (user asked; user said more suggestions will follow): `1 Master Workbooks`; `2 RBI Source Data` (Fortnightly Statements `YYYY-MM-DD SCB Statement.pdf`, Sectoral Credit `YYYY-MM-DD Sectoral Credit.xlsx`, Lending and Deposit Rates `YYYY-MM ...xlsx` = latest MCLR month); `3 Monthly Reports` (Released / Drafts and Unreleased); README.txt at top. User then had `9 Archive` sent to the Recycle Bin (27-Nov-2026, all 65 files: duplicates, pre-fix backups, 2 old pptx, move log); don't recreate it unasked. Tracked copies remain in git history at commit ed8ee1d. Name new source files this way; older folder names below no longer exist.

Flow: RBI downloads -> source folders (SCB Fortnightly PDFs, Sectoral xlsx, Lending & Deposit rates xlsx) -> three master workbooks (SCB Fortnightly data / Gross Bank Credit by Major Sectors / Banks MCLR), hand-entered, Rs bn (RBI Rs crore / 100) -> charts pasted as pictures into "Monthly Banking Trend <Month>.pptx" -> "Reports released" (last released Jul 2025).

Fixed 27-Nov-2026 at user's request (Excel COM; pre-fix originals are in git history at 0f2896f):
- New tabs "RBI Base I" / "RBI Base II" hold year-ago figures as RBI published them; YoY formulas for Aug/Sep/Nov/Dec-25, Feb/Mar/Apr/Sep-26 point there. For a new month, if the original year-ago column was restated or headline base date differs, add a column there. Rule: numerator and base from the same RBI release (Sep-25 Stmt II and Mar-26 use the Sep-26 restated base).
- Fortnightly YoY base columns corrected to RBI's comparison dates; deposit label is "Deposits (other than from banks)"; chart dates and deposit chart range fixed.
- NBFC shift (DP30:DP33), CC17, CRE chart was plotting Retail Trade (Report Data row 38), Statement I YoY pre-May-2020 rows 20-25.

Later 27-Nov-2026: May/Jul/Aug-2026 fixed the same way (RBI Base columns added; Aug-31 deposits/credit compare with 5-Sep-25). How to get RBI data: rbidocs Excel downloads are blocked to scripts by RBI's bot check (don't work around it; ask the user to download). The same figures are readable in the built-in browser: Bulletin Current Statistics tables 15/16 (BS_ViewBulletin.aspx, Money and Banking) and fortnightly "Scheduled Banks' Statement of Position" press releases. Saved copies are named "... (RBI Bulletin tables).xlsx" / "(RBI website figures)".

Deck: "Monthly Banking Trend November 2026.pptx" built 27-Nov-2026 from the Jan-2026 layout (Excel chart CopyPicture metafile into PowerPoint via COM, chart sized to the slide frame; commentary black as in the released Jul-2025 deck). User approved the drafted Outlook 27-Nov-2026; PDF exported next to the pptx, not copied to Reports released. Red body text in drafts = not final. Rates/policy facts come from RBI "Lending and Deposit Rates" and MPC press releases.

Open: 18-Oct-2024 credit 1,74,195 bn (AD8/AT24) differs from statement 1,72,377; Dec-25 and Jan-26 decks carry June-2025 commentary; decks need charts re-pasted. Statement II jute CW17 is NOT an error (ties to textile total).

See [[openpyxl-live-file-coedit-gotchas]]: edit these via Excel COM, not openpyxl save.
