---
name: icici-bank-model-notes
description: ICICI Bank - Model.xls (Rs Cr) Q2FY27 projection update - driver cells, conventions, results
metadata:
  type: project
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\ICICI Bank\ICICI Bank - Model.xls` (.xls, Rs Cr; edit via Excel COM with a dummy Workbooks.Add first so Calculation can be set manual). Backup in `_backup/`. Qtrly Q2FY27 col HX and First Cut were already filled by user. Column offsets differ by sheet: PL/BS FY27E=AC,FY28E=AD; Yields/Adv Analysis/Asset Quality/Avg BS/Resource Costs/Operational FY27E=AD,FY28E=AE.

2026-10-18 update (Q2FY27 call): BS!AC108/AD108 adv growth 25%/16%, CD ratio AC109 88.5%/89%, CASA AC35 35.5%/36%, borrowings AC44/AD44 hardcoded 2.10/2.35 lakh cr (was plug), BS!AC82 balances with banks =5% deposits (old formula oscillated), Adv Analysis AD75/76 AE75/76 yields, Resource Costs AD15/AE15 TD rate 5.65%/5.50%, PL!AC37 CEB 1.53% of avg adv, slippage AQ AD8 1.3%/1.25%, NPA prov %avg GNPA 29%/37% (calibrated to PCR ~75%), PL!AC91 Others -2,500 (recoveries). Added sheet "Q2FY27 Guidance Map". Result: PAT FY27E 60.1k cr (+19.8%), FY28E 70.6k (+17.5%); RoE 17.0%/17.2%, RoA 2.31%/2.30%; model NIM (AVEA simple-avg basis, ~10bp above reported) 4.31%/4.30%; credit cost 0.38%/0.44%; CRAR 17.1%/17.4%. Pre-existing #errors (Qtrly 1,362 etc.) unchanged. FY28 values are house assumptions, not guided; no numeric FY27 guidance given on call.

**Final state 2026-10-19 (resume point):** model `ICICI Bank - Model.xls` last saved by user 12:20 — outputs unchanged vs my update (PAT FY27E 60,101 / FY28E 70,638 cr; model ABV 497.9/580.1; guidance-map sheet present). Result update is now the user's full 10-page report `ICICI Bank_Q2FY27RU_Sunidhi19102026.doc` (my page-1 text is in it; my original docx kept as `... 19102026 AI.docx`). User's page 1 uses TP Rs 1,795 (SOTP: 2.75x ABV 571 = 1,570 + subs 226), ABV 489/571, P/ABV 2.5x/2.1x; a leftover copy of my older paragraph (TP Rs 1,821, CMP 1,397, ABV 498/580) still sits further down the doc, and doc ABV (489/571) != model ABV (498/580) — flagged to user, not edited (files open in Word/Excel). Concall note: `ICICI Bank Q2FY27 Concall Key Takeaways.docx`. CMP used 1,397 (user-supplied).
