---
name: central-bank-model-notes
description: "Central Bank of India bank-model (xlsm, Rs mn) Q2FY27 update - Quarterly col T filled, FY27E/FY28E driver cells, fixes, results"
metadata:
  node_type: memory
  type: project
  originSessionId: f62a56cb-d935-40c8-a958-5bc22b55c1f3
  modified: 2026-10-20T12:15:22.878Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Central Bank of India\Central Bank of India Model.xlsm` (Rs mn; annual FY26=J, FY27E=K, FY28E=L on PL/BS/Asset Quality/Yields/Resource Costs/Adv Analysis/Capital Analysis/Operational/Avg BS/Subordinated Debt). Edited via Excel COM (scratchpad p.ps1/m.ps1). Backup: `_backup/..._preproj_20261020.xlsm`. Sheet "Q2FY27 Guidance Map" added.

Quarterly tab: Q2FY27 = col T (Q1 = S); source Rs lakh /10 for Rs mn. Total RWA is not disclosed - deck's "Total Credit RWA" (202,227 Cr) is what the model's RWA row has always held. Pre-existing errors left: U34/V34/B84/B85, Avg BS!L14 #DIV/0.

2026-10-20 projection drivers: BS adv growth K104/L104 17%/15%, CD ratio K105/L105 75.2%/77.2%, CASA K35/L35 45.5% (below 48% guidance, deliberate), borrowings hard-coded K39/L39 430k/500k; Yields K7/L7 7.95%/8.0% and PL!K7/L7 changed to =Yields!K7 x Avg BS advances (old formula used closing advances x hardcoded yield, overstating FY27 by ~27%); inv yield 6.7%; RBI-bal rate 3.0%; Resource Costs TD rate K17 5.9% / L17 6.0%; borrowing rate 2% + other interest 0.19% avg assets; PL treasury 0.28%/0.35%, misc income 0.33% (recoveries), CEB 0.66%; staff per-emp x1.005/x1.08, other opex per branch x1.008/x1.10, Operational branches +60/+50, emp/branch 7.62; Asset Quality slippage 1.0%/0.95%, upgrades 10%, recoveries 17%/15%, NPA prov 17.2%/21% of avg GNPA, PL!K78 std-asset prov hardcode 6,000, K84 inv dep -2,800; tax 22.5%/25%; Capital RWA +14%, Tier 2 41k/42k.

Fixes: Asset Quality!K32 opening prov = J19-J27 (J37 was inconsistent with J27 by ~10k, same issue as SIB); Capital Analysis!J11 339,510.5 (was 33,951 - missing digit, made FY27 CRAR 5.6%), J10 = J11+J12.

Result: PAT FY27E 57.4bn (+31%), FY28E 69.2bn (+20%); ROA 0.98%/1.04%, ROE 13.9%/14.6%; NII 166/192bn; NIM (model) 3.03%/3.07%; C/I 57.3%/54.4% (misses <56% for FY27); GNPA 2.21%/1.96%, NNPA 0.25%/0.14%; credit cost 0.59%/0.54%; CRAR 17.6%/17.8%. ECL transition hit (Rs 50-55 bn, 1-Apr-27) NOT modelled. FY28 values are house assumptions.
