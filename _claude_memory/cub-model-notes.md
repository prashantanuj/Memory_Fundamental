---
name: cub-model-notes
description: City Union Bank model (2016-new.xlsm, Rs mn) Q2FY27 projection update - driver cells, results, gotchas
metadata:
  type: project
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\City Union Bank\City Union  Bank - Model - 2016-new.xlsm` (annual col N=FY27E, O=FY28E on PL/BS/Adv Analysis/Yields/Resource Costs/Asset Quality/Operational/Capital Analysis; Subordinated Debt tab is one col later P/Q). Qtrly AM = Q2FY27 already filled. Backup in `_backup/`. Edited via Excel COM (DispatchEx, Workbooks.Add first so Calculation can be set, SaveAs fmt 52); scripts solve2/final.py in session scratchpad.

2026-10-29 drivers: BS N99/O99 adv growth 20%/17%, N100/O100 CD 85.5%, N33 CASA 27%, N39/O39 borrowings HARDCODED 56,000/62,000 (was deficit plug), N69/O69 RBI bal % solved so Other Liab ~31-33k (plug), N75/O75 GSec 25%/24.5%; Yields N7/O7 yield and Resource Costs N17/O17 TD rate SOLVED to NII 35.8bn/42.2bn and cost of deposits 5.45/5.50%; Sub Debt P18 borrowing rate solved to Rs 2.67bn interest; PL N40/O40 misc % solved to non-int 11.6/13.3bn; PL N50/N53 staff/other multipliers solved (staff 10.65bn, other 11.3bn); PL N83 others 1,150/800; tax 22.5%; Asset Quality slippage 1.14/1.05%, recoveries 33/30%, WO 33/30%, NPA prov 21.5/30% avg GNPA; Capital RWA +19/17%; Ops +80/+50 branches.
Result: PAT 16.59bn (+25%) / 20.01bn (+21%); NII 35.8/42.2bn; C/I 46.3/45.9%; GNPA 1.16/1.04%, NNPA 0.36/0.35%; RoA 1.58/1.63% (model basis, avg of open/close assets), RoE 14.6/15.4%; CRAR 21.2/21.0%. Added PL cols P/Q/R/S = Q1, Q2, implied H2, H2 avg/qtr (R was '=M-P', legacy bug) and fixed PL O4 header (2027E->2028E). Tab "Q2FY27 Guidance Map" added. Not modelled: ARC sales, ~Rs 270 cr ECL reserve hit (~40-45bp capital), capital raise. Model NIM basis runs ~15bp below reported. Prior model non-int income (13.7bn) was far above H1 run-rate; cut. Not committed to git.

RU page-1 (2026-10-29): file 'City Union Bank_Q2FY27RU_write up.docx' built by cloning Axis write-up docx (python-docx, set first run text); section word counts matched to Q1 (251/208/203/226/125); CMP Rs 216 taken from model Ratios (stale, not live), TP Rs 260 = 1.9x FY28E ABV 137.6 unchanged; table ABV=(NW-NNPA)/shares. Word COM on the .doc hung twice - read Q1 text via user's open Word instance and don't loop Shapes.
