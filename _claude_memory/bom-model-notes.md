---
name: bom-model-notes
description: "Bank of Maharashtra model (xlsm, Rs mn) Q2FY27 projection update - driver cells, results, caveats, Guidance Map tab, takeaways docx"
metadata:
  node_type: memory
  type: project
  originSessionId: 2d5d5b1b-9214-480a-a3a5-b0ed3f1d203d
  modified: 2026-11-18T08:17:39.214Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Banks\Bank of Maharashtra\Bank of Maharashtra Model.xlsm` (backup `_backup\..._preproj_20261118.xlsm`). Edited via Excel COM (DispatchEx, script files in scratchpad; bash heredocs with apostrophes break - use Write tool). Annual cols: FY26=J, FY27E=K, FY28E=L on PL/BS/Yields/Resource Costs/Operational/Asset Quality/Capital Analysis/Avg BS/Ratios. Qtrly: Q1FY27=G, Q2FY27=H (already filled before projection work).

Drivers set 2026-11-18: BS K104/L104 adv growth 24%/18%; K105/L105 CD ratio 87%/87.5%; K35/L35 CASA 46%/45%; BS!K39/L39 borrowings hard-coded (solved so other liabilities +8%/yr = plug): ~557bn/661bn; Yields K7/L7 8.60%/8.50% with PL!K7/L7 re-linked to Yields x Avg BS advances (old = closing adv x yield); inv yield 6.85%/6.80%; Resource Costs K16:L17 savings 2.75%, term 6.85%; PL K25/L25 other interest 0.48%/0.50%; treasury 0.15%, misc 0.40%/0.38% of avg assets; Operational K5/L5 +190/+200 branches, K13/L13 6.0/6.2 emp per branch; staff per employee x1.02/x1.06, other opex per branch x0.985/x1.07; AQ slippage 0.70%, NPA provisions 36%/34% of avg GNPA; PL!K86/L86 ECL 5,000/3,000; tax 15%/19%; DPS 2.8/3.2; Capital RWA +17.5%/+16%, Tier II 48.5/50bn. Also fixed BS!K96/L96 (garbage reval-reserve formula) and BS!K143/L143 (guarantees 22% of adv -> carry FY26 5.1%).

Result: PAT FY27E 93.4bn (+33%) / FY28E 105.5bn (+13%); NII 161.8/183.5bn; C/I 34.4/34.8%; RoA 1.98/1.88% (model avg basis; reported Q2 2.02%), RoE 25.4/23.8%; GNPA 1.20/1.15%, NNPA 0.09/0.14%; CRAR 18.0/18.4%; credit cost 0.80/0.60%. Error counts per sheet identical to pre-edit (pre-existing). Ratios!G5 CMP = 80 (stale/unverified), target multiple untouched.

Gotchas: deck chart text is out of order - CoD Q2 is 4.63% (Q1 4.38%); CEO quoted 4.38% on the call (takeaways docx corrected). Tax 15%/19% and ~8% other-liab growth are house assumptions. Maharashtra debt-waiver upside, drought restructuring, HTM MTM not modelled. Sheet "Q2FY27 Guidance Map" after Ratios. Concall takeaways docx in same folder (Indian Bank format). Not committed to git.
