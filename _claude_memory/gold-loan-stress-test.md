---
name: gold-loan-stress-test
description: "Gold price fall stress test (Muthoot, Manappuram, IIFL), built 3-Dec-2026 - scenarios, assumptions, files, how the switch works"
metadata:
  node_type: memory
  type: project
  originSessionId: 009697f0-ee65-4295-b258-5e3c8f93fd01
  modified: 2026-12-03T05:26:32.371Z
---

Folder: D:\AI Work\Misc Research Work\Gold Finanace Stress Scenario - copies of the three models (originals untouched) each with a "Stress Test" tab (selector B4 = 1/2/3, saved at 1), plus "Gold Loan Stress Test - Summary.xlsx" (static values).

User-specified scenarios (3-Dec-2026): 1 = Q2FY27 concall guidance (base model); 2 = 10% of gold-loan customers default, loss 10% of defaulted; 3 = 15% default, loss 15%. User asked me to assume growth impact from auctions and a margin trim, output = FY27/FY28 return-ratio variance.
My assumptions (not yet confirmed by user): re-lent 30%/20%; FY28 growth cut 5/10pp; gold yield cut 50/100bps FY27, 100/200 FY28; CoF +15/30 FY27, +40/75 FY28; no further FY28 default; opex held at base; IIFL keeps the Rs 3,500 Cr raise.

Result FY27E RoE S1/S2/S3: Muthoot 27.4/21.5/14.8; Manappuram 15.8/10.5/4.5; IIFL 22.3/16.2/9.2.

Driver cells carry "-StrXxx" suffixes (named ranges). Build scripts were in a session scratchpad (temporary); rebuilding means re-copying the source models and rewiring. Related: [[muthoot-finance-model-notes]], [[iifl-finance-model-notes]], [[manappuram-ecl-build-notes]].
