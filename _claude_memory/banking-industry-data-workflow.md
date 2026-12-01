---
name: banking-industry-data-workflow
description: "D:\\AI Work\\Banking Industry Data - RBI download to monthly banking trend report workflow; errors fixed 27-Nov-2026, \"RBI Base\" tabs, open items"
metadata:
  node_type: memory
  type: project
  originSessionId: 440ec8a2-eec6-4a9a-a609-5fbc2acfaaeb
  modified: 2026-12-01T06:14:40.027Z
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

1-Dec-2026 (releases of 30-Nov): added 15-Nov-26 fortnightly column CT (credit 2,31,115 bn +19.3%, deposits 2,80,469 bn +16.4%, CD 82.4%) from the web page (prid=64070), saved as "2026-11-15 SCB Statement (RBI website copy).xlsx". Convention: when a new statement revises the previous fortnight or the year-ago base, overwrite them (31-Oct credit CS24 + monthly BB8 -> 231826.8; base BV26 -> 240929.9). Month-end block/Charts get a new column only with the month-end statement. Later 1-Dec the user downloaded the two RBI Excel files to Downloads (best route: built-in browser clicks save nothing, Claude in Chrome was not connected); copied into 2 RBI Source Data, both workbooks updated, and "Monthly Banking Trend December 2026.pptx" drafted (Outlook red until the user approves; no PDF yet). Find releases at rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx (choose English on the popup first, then reload).

Monthly recipe: Sectoral: add column to Statement I/II, RBI Base I/II (year-ago values from the new release, which are often restated), both YoY tabs, Report Data, Charts, move 15 chart ranges one column; 74 YoY rates tied to RBI. Rates: new row in "Lending & Deposits Rates" (WALR/TD month is one behind the MCLR month), RBI restated fresh-loan WALR from Apr-22 (credit cards excluded) in the Nov-26 file; MCLR tab insert column before YoY, repoint YoY/QoQ/MoM, hide the oldest month so 13 show. Chart ranges: SET absolute rows per chart; incrementing series formulas one by one shifts shared category ranges twice. Deck: copy last deck, set text by paragraph index, paste Excel charts as metafiles; slide 3 chart ends on the latest fortnight, extended on a throw-away workbook copy via .Values/.XValues (setting .Formula on a read-only book crashed Excel). PowerShell COM: write dates/numbers via .Formula strings.

Redesign (user approved "rates first", 1-Dec-2026): built `Banks MCLR (new).xlsx` BESIDE the old workbook, refreshed by `4 Tools\refresh_rates.py` from the RBI file dropped in `2 RBI Source Data\Inbox` (tabs: Control, Checks, Charts, Rates History, MCLR, Sector Rates, Benchmark Share, Change Log, D_* data). It reproduced the old figures except RBI's values for private MCLR median in 4 months (Feb-22, Aug/Sep/Oct-23) and Apr-20 outstanding deposit rate (6.05); all 480 bank MCLR cells matched. Pending: user's trial/approval to switch; deck script (still in session scratchpad) must then read the new file (charts are named cht_*) and move into `4 Tools`; keep updating the OLD workbook too until switched. Next after rates: SCB Fortnightly (5 dates differ between its two typed blocks), then Sectoral. User prefers: build new beside old, compare, then switch.

See [[openpyxl-live-file-coedit-gotchas]]: edit these via Excel COM, not openpyxl save.
