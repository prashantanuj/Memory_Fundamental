---
name: lic-housing-finance-model-notes
description: "LIC Housing Finance Q2FY27 model/RU gotchas - disbursement-led AUM build, BS borrowings plug, RU .doc structure and how it was rewritten via Word COM"
metadata:
  node_type: memory
  type: project
  originSessionId: 7bc9ec7c-fafb-4652-af24-d09e637a72a9
  modified: 2026-11-02T10:52:53.483Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\LIC HSG\LIC HSG- 2016 New .xlsx` (edit live via Excel COM; user co-edits Quarterly tab - never change Quarterly inputs without discussion).

- AUM is now an OUTPUT: `Disbursement!U41:V46` drivers (IHL growth, LAP/developer Rs cr, repayment % of opening book 17.4%/17.0%) -> `Disbursement!U48/V48` -> `Loan profile!X25/Y25`. Row 49 check must be 0. Segment mix X32:Y33 set to Q2FY27 actuals (LAP 14/14.5%, corporate 4/4.1%).
- `BS!U25/V25` (borrowings / avg advances) must track ~91.5%: the old 93.5% over-borrowed and pushed BS row 76 "Current liabilities & provisions" (the plug) NEGATIVE (-Rs 5,400 cr). Always check that plug after changing loan growth. Individual yield (`Loan profile!X42/Y42`) was trimmed to 8.50%/8.58% so NIM stays ~2.63%/2.69% (guided 2.5-2.6%).
- Q2FY27 reclassification moved ~Rs 9,250 cr IHL -> LRD/LAP, so FY27E segment repayment plugs look odd; total repayment is the clean read.
- RU note `LICHF_Q2FY27RU_Sunidhi30102026.doc` (gitignored *.doc): page 1 = summary + 4 sections (same text repeated on pages 2-4), page 4 = BUY + change-in-estimates table, page 5 = conf-call bullets, p7-8 = financial tables from Ratios tab rows 9-120 (cols Z/AA = FY27E/28E). Edited with Word COM (iterating Paragraphs is slow - run in background; never taskkill WINWORD). Charts/quarterly tables were already Q2FY27.

**Why:** the user asked to refine projections + disbursement/AUM, then rewrite the RU page by page.
**How to apply:** for any LIC HSG follow-up, reuse these driver cells and re-run the Ratios->doc table fill if the model changes.
