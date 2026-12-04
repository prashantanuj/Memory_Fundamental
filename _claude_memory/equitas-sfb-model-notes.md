---
name: equitas-sfb-model-notes
description: Equitas Small Finance Bank model (Rs mn) Q2FY27 projection update - driver cells, results, gotchas
metadata:
  type: project
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Equitas Small Finance Bank\Equitas Small Finance Bank - Model.xlsm` (annual col K=FY26, L=FY27E, M=FY28E on PL/BS/Asset Quality/Yields/Resource Costs/Capital Analysis/Operational; Qtrly col W=Q1FY27, X=Q2FY27 already filled). Backup `_backup/Equitas Small Finance Bank Model pre-Q2FY27-guidance.xlsm`. Edited via Excel COM (DispatchEx, Workbooks.Add first, SaveAs fmt 52); scripts eq_lib.py/eq_run.py in session scratchpad.

2026-10-30 drivers: BS L102/M102 net adv growth 25%/21%, CD ratio L103/M103 93.5/93%, CASA L35/M35 26/26.5%; borrowings are the deficit plug (Borrowings sheet) and Other Liabilities the BS plug; Yields L7/M7 adv yield SOLVED (16.0%/15.7%, on avg NET advances) to NII 43.5bn/52.0bn; Yields L8 inv yield 6.6%; PL L13 RBI-bal yield 3%; PL L40/M40 misc income % assets solved to non-int 11.75/13.8bn, L33 CEB 1.1%, L37 treasury 1.1%; PL L50/L53 staff-per-employee and other-per-branch multipliers solved (1.076/1.062) to opex 37.45/43.1bn; Resource Costs L17 TD rate 7.85/7.75%; tax 24.5/25%; Asset Quality L8 slippage 4.3/4.0%, L10 reductions 1.60/1.78x, L14 recoveries 40%, L16 write-offs 50%, L34 provisions % avg GNPA SOLVED to credit cost 1.20%; Asset Quality L32 re-based to =K19-K27 (opening provisions = actual GNPA - NNPA; rolled balance was Rs 1.8bn light); Capital Analysis L12 Tier II +5,000 (Rs 500 Cr raised Q2), L15/M15 RWA +21/20%.
Result: NII 43.5/52.0bn, C/I 67.8/65.5%, PAT 9.07bn (RoA 1.34%, matches raised ~1.35% guide) / 11.70bn; RoE 13.8/15.5%; GNPA 2.13/1.88%, NNPA 0.70/0.58%; CRAR 20.3/19.9%; implied H2FY27 PAT 5.06bn (~1.45% annualised vs exit-RoA ~1.5% guide). PL cols O:S repointed to Q1FY27, Q2FY27, implied H2, H2 avg/qtr. Tab "Q2FY27 Guidance Map" added (last sheet area). 
Guidance (Q2FY27 deck, 29-Oct-2026): advances 25%+, FY27 RoA ~1.35% (from 1.20%), exit RoA ~1.5% Q4, NIM to improve next 2 qtrs (Q2 6.69% hit by FCNR/refinance/Tier II liquidity + DA interest reversal), C/I moderates in H2, credit cost normalises marginally higher, MFI ~10% of book. No concall transcript was in the folder.
Gotchas: Ratios CMP 76 / TP 94 are STALE (not refreshed, no TP set); model NIM (Yields r14) excludes RBI cash so ~7.3% != reported 6.69%; Q2 credit cost 0.94% includes Rs 110 Cr ARC sale benefit; model yield is on net advances so ~16% vs deck 15.8% gross. Not modelled: IRDAI (-~Rs 45 Cr), UPI MDR (+~Rs 18 Cr), MH/KA drought MFI (~2.9% of adv), equity raise. Not committed to git.

2-Dec-2026: RU write-up written (it was missing; the concall takeaways already existed): `Equitas Small Finance Bank_Q2FY27RU_write up.docx` in the Equitas RU folder, page fill 0.79. CMP 51.11 (valuation file live price), TP Rs 68.5 = 1.0x FY28E ABV (model Ratios TP, unconfirmed), upside 34%; PAT 9,073 / 12,361 Mn. NOT committed.
