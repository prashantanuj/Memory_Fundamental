---
name: sib-model-notes
description: "South Indian Bank bank-model (2016-new.xlsx, Rs mn) Q2FY27 guidance update - driver cells, fixes, results"
metadata:
  node_type: memory
  type: project
  originSessionId: 281f1e8b-492d-452d-8c4e-2ba2eda6866d
  modified: 2026-10-19T09:17:50.773Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\South Indian Bank\south indian Bank - Model - 2016-new.xlsx` (Rs mn; annual FY26=O, FY27E=P, FY28E=Q on PL/BS/Asset Quality/Operational/Avg BS; Adv Analysis Q/R, Yields R/S, Resource Costs T/U, Capital Analysis X/Y). Qtrly tab (Q2FY27 = col AV) was already filled. Backup in `_backup/`. Edited via Excel COM (scratchpad sibmodel.py), sheet "Q2FY27 Guidance Map" added.

2026-10-19 update drivers: BS!P111/Q111 adv growth 16%/15%, CD P112/Q112 81%/81%, CASA P33/Q33 31.5%/32%, GS % avg dep P87/Q87 19.8%; Yields R7/S7 8.55%/8.65%, R8/S8 6.6%/6.55%; Resource Costs T17/U17 term rate 6.25%/6.30%; PL!P13/Q13 RBI-bal rate 2.6%/2.4%, P37/Q37 treasury 0.55%/0.60%, P40/Q40 misc 1.02%/1.00%, P50/P54 cost factors 1.095/1.085 (FY28 1.09/1.08), Operational +20 branches/yr; Asset Quality slippage P8/Q8 0.45%, reductions 40%/38%, recov 20%/18%, w/o 12%/20%, NPA prov 31%/33% of avg GNPA, P36/Q36 = writeoff + 0.5/0.7 x (upgrades+recoveries); Capital X15/Y15 RWA +16%/+15%.

Fixes: PL!O19 (FY26 interest on deposits) typo 616,048 -> 61,648.041 (ties to total int exp 64,091); Asset Quality!P33 opening prov stock now =O19-O28 (was O38 10,141 vs true 11,426, which made NNPA/PCR inconsistent).

Result: PAT FY27E 17.65bn (+21%), FY28E 21.96bn (+24%); ROA 1.16%/1.26%, ROE 14.4%/15.6%; NII 45.0/52.3bn; model NIM on avg assets 2.96%/3.01% (reported basis ~35bp higher); C/I 55.0%/52.9%; GNPA 1.12%/0.99%, NNPA ~0.10%, PCR ~91%; CRAR 19.5%/19.7%. Model TP (=FY28E ABV 57.1 x 1.0) Rs 57.1 vs CMP 46.2 (was 54.3). FY28 values are house assumptions. Pre-existing: model share count/Other liabilities plug ok (Other liab ~30.7bn FY27E, 35.6bn FY28E).

2026-10-19 later (user asked RoA 1.14% FY27 / 1.25% FY28): Asset Quality!P35/Q35 NPA prov -> 33.9%/35.2% of avg GNPA, P36/Q36 release mult 0.6/0.85. Result: PAT 17.35bn/21.75bn, RoE 14.2%/15.5%, ABV 49.3/56.9, EPS 6.63/8.31, NNPA ~0.10%, PCR ~91.5%/90.2%, CRAR 19.5/19.7%. User had meanwhile set Ratios!O5 CMP 51.4 and O6 TP = FY28E ABV x1.1 (= Rs 62.6) — preserved. RU note page-1: SIB_Q2FY27RU_Sunidhi19102026.docx (user had it open) -> updated copy `..._v2.docx` (CMP 51, Mcap 135bn, TP 63, 1.1x FY28E ABV). Mcap uses 2,619.5mn shares (NOT 2,093).
