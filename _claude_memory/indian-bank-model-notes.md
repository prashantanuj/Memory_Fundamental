---
name: indian-bank-model-notes
description: "Indian Bank model (xlsm, Rs mn) Q2FY27 update - Qtrly col T filled, FY27E/28E driver cells, results, caveats, Guidance Map tab, takeaways docx"
metadata:
  node_type: memory
  type: project
  originSessionId: e3d3976c-35cc-4555-a05b-6fb651428f68
  modified: 2026-11-17T10:11:30.373Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Banks\Indian Bank\Indian Bank Model.xlsm` (Rs mn; backup `_backup\Indian Bank Model_preproj_20261117.xlsm`). Sources: `Banks Investor Presentation & Results\Q2FY27\Indian Bank` (PPT p16-21 are images-in-text; render page to PNG to read expense/provision tables; Result.pdf OCR is clean, Rs cr x10). Edited via Excel COM (write script to a file, bash heredocs with apostrophes break).

Layout: Qtrly tab Q1FY27 = col S, Q2FY27 = col T (rows per Qtrly!A; row 23 "Other Fee income" = TOTAL fee income, row 17 CEB formula had to be added in T; T92 header typo fixed). Annual sheets FY26=G, FY27E=H, FY28E=I (Resource Costs/Operational: L/M/N). Chart text in the deck PDF is NOT in chronological order (CRAR chart misled me: Q1 CRAR is 17.58%, Sep-25 17.31%, Mar-26 17.93%).

Drivers set 2026-11-17: BS!H106/I106 adv growth 14%/13%; BS!H107/I107 CD ratio 80.9%/81.5% (deposits +11.5%/+12.2%); BS!H41/I41 borrowings hard-coded 700k/750k (other liabilities is the plug); Yields!H7/I7 8.05%/8.00% and PL!H7/I7 re-linked to Yields x Avg BS advances (old = closing adv x 8.2%); inv yield 6.85%; Resource Costs M16:N17 savings 3.0%, TD 6.05%/6.10%; PL!H22/I22 = 2.3% x avg borrowings (was Subordinated Debt sheet); PL H25 other interest 0.27%; CEB 0.22%, forex 0.53%, treasury 0.74% (FY27 incl NSE) / 0.30%, misc 0.68%/0.66%; Operational M5/N5 +30/+40 branches; staff per-emp x1.14 / x1.12 (wage revision), other opex per branch x1.012 / x1.09; AQ slippage 0.72%/0.65%, reductions 54%/46%, NPA prov 15%/18% of avg GNPA; PL!H78 = 26,146.8+10,000+1,000 (H1 std prov + remaining ECL), I78 = 0.4% incr adv + 12.5bp ECL run-rate; PL!H85 620; tax 27%; DPS 19/22; Capital RWA +16%/+14%, Tier II 55k/60k.

Result: PAT FY27E 139.9bn (+15%) / FY28E 167.7bn (+20%); NII 316.7/354.0bn; RoA 1.33/1.41%, RoE 16.7/17.4%; NIM (model basis) 3.19/3.16%; C/I 43.0/44.2%; GNPA 1.43/1.25%, NNPA 0.13/0.19%; credit cost 0.80/0.42%; CRAR 17.5/17.8% (mgmt 17-17.5% by Mar). Mgmt guidance: adv 13-14% (CEO comfortable 14-15%), deposits 11-12%, NIM +5-6bp Q3, ECL one-time ~Rs 3,500cr (2,500 provided), steady ECL 10-15bp, no equity raise. HTM one-time MTM from 1-Apr NOT modelled.

Caveats: Ratios!F5 CMP 785 is stale/unverified; pre-existing #DIV/0 left (PL!I23/I26, Avg BS!I14/I15) and #REF in historical cols B-D; Qtrly S102 CD ratio 80.77% vs deck 81.06% left. Cost of funds / yield on funds Qtrly rows 83/85 T blank (not in sources). Sheet "Q2FY27 Guidance Map" added after Ratios. Concall takeaways docx (UBI format) in same folder; fixed to CRAR 16.21% / CET1=Tier I 15.18%, C/I 39.25%, RoE +8bp.
