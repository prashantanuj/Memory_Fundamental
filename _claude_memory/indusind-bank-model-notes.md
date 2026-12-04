---
name: indusind-bank-model-notes
description: IndusInd Bank - Model.xlsm Q2FY27 update (2-Dec-2026): stale-model state found, what was filled, driver cells, PAT 5,004/6,416 cr, open items
metadata:
  type: project
---

Model: `D:\AI Work\Banks Model\Private Banks Model\IndusInd  Bank - Model.xlsm` (identical copy in `Result Update\Q2FY27 Result Update\Banks\IndusInd Bank\`, pre-update backup in its `_backup\`). Old-style annual layout: consolidated, Rs Mn, March year, cols L=FY25, M=FY26 (now actual), N=FY27E, O=FY28E (new, copied from N; Ratios had a column inserted at O). Qtrly AG/AH/AI = Q4FY26/Q1FY27/Q2FY27. Edited via Excel COM (pywin32). Guidance Map = last sheet.

State found: model was saved 5-Oct with Q4FY26, Q1FY27, Q2FY27 empty and FY26 still an estimate. User chose the full update (queue No. 1, 2-Dec-2026).

Sources: results PDFs are scanned images (OCR text is garbage) - render the consolidated P&L / BS page to PNG and read it; Q2FY27 result gives Q2, Q1, Q2FY26, H1FY26 and FY26 audited, so Q4 = FY - H1 - Q3. PPT text is clean. Q1-Q3FY26 opex/provision/tax in the old Qtrly were off vs consolidated and were overwritten.

Drivers: BS N97/O97 loan growth 17/14%, N98/O98 CD ratio 84/86%, N34 CASA 28.5/29.5%, N38 borrowings, N70/O70 bank balances solved so other-liabilities plug = 320k/340k Mn; Yields N7/O7 10.9/11.0%; Resource Costs N17 TD rate 7.45%; PL N33 CEB 2.1%, N47/N50 opex growth; Asset Quality N8-N16/N34 (slippage 2.0/1.9%); Capital Analysis N15 RWA growth. Forex and misc income set to 0 (FY25 forex reversal not repeated); dividend tax rows zeroed.

Results: PAT FY26A 8,892 Mn; FY27E 50,037 / FY28E 64,158 Mn (EPS ~64 / 82); NII 187-190k / 217k; GNPA 2.42 / 2.21%; CRAR 16.1 / 15.3% (no raise); RoA 0.88 / 1.02%.

Estimates / open: FY26 deposit vs borrowing interest split, cash-in-hand, employee count, RWA (72% of assets) and Tier-1/2 absolutes are estimates; Q1FY26 AQ split lumped into write-offs; Ratios CMP/TP (H5/H6) and Valuation tab are stale legacy (not refreshed, no CMP used); FY25 staff-cost line (43,010) looks standalone vs FY26 consolidated 70,912; Qtrly segment-mix rows (217+) still #DIV/0; ECL transition (1.1% of loans one-time) not modelled; no RU note / concall takeaways written yet. See [[banks-model-q2fy27-queue]].

**Write-ups (2-Dec-2026):** `IndusInd Bank_Q2FY27RU_write up.docx` (1 page, 1,037 words, 91% fill, built from the Kotak RU docx as template; TP Rs 1,035 = 1.1x FY28E ABV 941, CMP 935 from the valuation file, +11%, consolidated table, FY25 PAT shown as reported 25,750 not the model's 26,429) and `IndusInd Bank Q2FY27 Concall Key Takeaways.docx` (2 pages, 10 themed paragraphs, from the Kotak takeaways template) - both in the Result Update IndusInd folder. The 1.1x multiple is my judgement, not user-approved. Valuation file's IndusInd row still reads the old model (TP blank) - refresh pending.
