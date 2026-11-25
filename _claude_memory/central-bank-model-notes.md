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

**2026-11-17 re-projection (supersedes 10-20 drivers where they differ):** model now at `Result Update\Q2FY27 Result Update\Banks\Central Bank of India\`. H1 advances were already +10.7% (net) so FY27E re-based: BS K104/L104 21%/15%, CD ratio K105/L105 77.1%/78.5% (deposits ~+13%); borrowings K39/L39 hard-coded ~528k/663k so BS Other Liabilities (the plug, row 49) grows ~9% (re-solve if growth changes); Yields K7/L7 7.90%/8.00% (8.0%+ gave model NIM 3.1% — too high vs Q2 model-basis 2.87%); PL K49 x1.02, K52 x1.04 (opex +~6%, H1 retirement-benefit spike); Capital RWA +17%/+15%. ECL: new PL row 110 (K110=0, L110=18,600 mn = half of ~Rs 37bn incremental, staggered), fed into PL!K78/L78. Result: PAT 57.2/59.0bn, RoA 0.96/0.86%, NIM 3.02/3.09%, C/I 57.9/53.8%, CRAR 17.1/16.8%, credit cost 0.58/0.95%. Guidance Map notes updated. Backup `_backup/..._preproj2_20261117.xlsm`. Not committed.

**2026-11-17 concall takeaways updated** (Banks\Central Bank of India\ ... Concall Key Takeaways.docx) after reading the full Bloomberg transcript: fixed green home loan ₹225 mn -> ₹220 mn (Rs 22 cr), added total income, slippage-ratio trend 1.47->1.16->0.24%, CPAC/monitoring framework, 485 auctions, closing remarks. Backup `_backup/..._preupdate_20261117.docx`. Guidance Map tab now UBI-layout and placed after Ratios.

**2026-11-17 RU written:** `Banks\Central Bank of India\Central Bank of India_Q2FY27RU_write up.docx` (built from the UBI RU docx as template, 1 page, no rating/TP wording, headline section "Compelling Valuations Despite an ECL-Led Pause in FY28E Earnings"). CMP Rs 32 taken from model Ratios!G5 (not live-verified); P/ABV 0.7x/0.6x. Table from Ratios sheet (cols H-L = FY24-FY28E). Committed model/takeaways in e6303c3; RU not yet committed.
