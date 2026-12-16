---
name: ipo-note-workflow
description: "Standard NBFC IPO workflow (documents, data collection, model, write-up) with the user's preferences; follow for every new NBFC or HFC lender IPO in D:\\AI Work\\IPO Notes"
metadata:
  node_type: memory
  type: project
  originSessionId: 2568931b-820d-43da-82e7-b9ddff5df416
  modified: 2026-12-07T11:02:37.246Z
---

Set up on the Veritas Finance IPO (7-Dec-2026, see [[veritas-finance-ipo]]). The user asked on that date to keep this as the IPO workflow for NBFCs. For a non-lending company (broker, insurer, platform) the folder stages and style rules still help, but the model layout and ratios do not carry over; confirm the format with the user first. Go step by step: finish a stage, report, and wait for the user's go-ahead before the next.

**Folder:** `D:\AI Work\IPO Notes\<Company>\` with `01 Offer Documents`, `02 Data Collection`, `03 Model`, `04 Write-up`, plus `Sources and Status.md`. Everything for the IPO stays inside it. Offer-document PDFs stay git-ignored.

**1. Documents:** DRHP (SEBI site), then RHP, price band advertisement and industry report (company site), and the analyst presentation if public. If a site asks the visitor to confirm location or accept a declaration, ask the user first. Build on the RHP once it is out.

**2. Data collection:** one workbook built by a Python script: issue and valuation, PL, BS, cash flow, ratios, loan book, asset quality, funding and capital, operations, shareholding, peers, industry and flags, and a Checks tab that ties to RHP totals. Check extracted tables against the PDF; text extraction garbles multi-column tables.

**3. Model:** script-built, house NBFC tabs plus IPO Valuation. PL, BS and Ratios must use the full house layout ([[feedback-ipo-model-house-layout]], [[nbfc-financial-model-workflow]]). Freeze at B4 on every tab; Ratios has the price input in B2 and year headings in row 3. History ties to the RHP, balance check zero, no Excel errors (recalculate in Excel). State own assumptions to the user for confirmation.

**4. Write-up:** Word note following the InCred Holdings note and its `build_ipo_note.py` (the original Moneyview template note was removed 16-Dec-2026) (header strip, issue details and business overview, shareholding, board and KMP, industry, strengths, business mix, financial performance, asset quality, risks, issue structure, valuation, peers, rating, monitorables, financials, disclaimer). Marked UNRATED with no target price unless the user asks for a call. Tables read from the model. Render to PDF and look at the pages before sending.

**Style:** head the tables "FINANCIALS", no internal format labels ([[feedback-no-internal-format-labels]]); never name a broker or research firm, say "industry report in the RHP" ([[feedback-no-named-source-attribution]]); no P/E in the running text, value on P/BV and P/ABV (P/E column in tables is fine); write a disclaimer for the company in hand, never copy the earlier note's dates and peers.

**Careful:** check whether the user has the xlsx or docx open before rebuilding, and never close it; a rebuild loses hand edits.

**After each stage:** update `Sources and Status.md` and memory, commit and push ([[feedback-git-memory-fundamental-sync]], no co-author lines), and send the file to the user.
