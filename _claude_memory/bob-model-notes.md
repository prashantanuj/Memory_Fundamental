---
name: bob-model-notes
description: Bank of Baroda model (BOB - 2016.xlsx, Rs mn standalone) Q2FY27 update - Quarterly col DC filled, FY27E/28E drivers on Model cols AF/AG, results, caveats
metadata:
  type: project
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Banks\Bank of Baroda\BOB - 2016.xlsx` (Rs mn; backup `_backup\BOB - 2016_preQ2_20261117.xlsx`). Layout differs from UBI: annual FY26=AE, FY27E=AF, FY28E=AG on **Model**; Quarterly Q2FY27 = col DC (Q1 = DB). Sources: PPT (crore x10) + scanned Board Outcome PDF (read as images; standalone BS on p4, Rs lakh /10).

Quarterly DC filled and ties to PPT (NII 130,263; op profit 114,301; PAT 65,315). Fixed YoY adv growth row 133 refs (DB->CX, DC->CY). Row 13 treasury = trading+reval (ex exchange profit, which is row 12). Row 98 Tier I set to true Tier I (Q1 had CET1 in it). Rows 139 CASA% and 92 ROA are pre-existing odd formulas, left.

Projection drivers (Model): segments 161-165 (MSME AF163 was blank=0% growth, now 20%); deposits 168-170; yields AF192/AF198 (deposit cost drives P&L via row 198, NOT 197); fee AF206 -20%, trading AF210 0.78%, reval AF25 22,710 (NSE), AF46 other provisions 60,730 = H1 actual (Q1 settlement); NPA prov AF260 0.36%; AF253 reduction 0.95%; tax 27%; RWA/assets AF305 50%. Model "NIM Reported" row 203 is a rolling-scaled artefact (shows ~2.9%) - judge NIM by NII (532.6bn FY27E, +11.7%).

Result (FY28E re-tuned to RoE 14.5% on user request, AG192 7.34% yield, AG198 4.48%, AG260 0.38%, FY27E unchanged): PAT FY27E 183.5bn / FY28E ~257bn; RoA 0.86/~1.05%; RoE 11.5/14.5%; adv growth 14.5/13.0%; deposits +12.5/11.0%; GNPA 1.54/1.22%; CAR 15.8/15.7%; cash plug 126bn/136bn (>0). Mgmt says RoA near 1% FY and RoE 15-16% - model is more conservative. ECL not modelled. Model!M2/N2 (CMP/TP) are stale/#REF - untouched. Guidance tab: Q2FY27 block appended rows 9-16 (col A). Concall takeaways docx done.
