---
name: gold-loan-stress-test
description: "Gold price fall stress test (Muthoot, Manappuram, IIFL), built 3-Dec-2026 - scenarios, assumptions, files, how the switch works"
metadata:
  node_type: memory
  type: project
  originSessionId: 009697f0-ee65-4295-b258-5e3c8f93fd01
  modified: 2026-12-03T05:26:32.371Z
---

Folder: D:\AI Work\Misc Research Work\Sector Studies\Gold Finanace Stress Scenario - copies of the three models (originals untouched) each with a "Stress Test" tab (selector B4 = 1/2/3, saved at 1), plus "Gold Loan Stress Test - Summary.xlsx" (static values).

User-specified scenarios (3-Dec-2026): 1 = Q2FY27 concall guidance (base model); 2 = 10% of gold-loan customers default, loss 10% of defaulted; 3 = 15% default, loss 15%. User asked me to assume growth impact from auctions and a margin trim, output = FY27/FY28 return-ratio variance.
My assumptions, S2/S3 (user asked 3-Dec-2026 to soften margin cuts; first draft was double): re-lent 30%/20%; FY28 growth cut 5/10pp; gold yield cut 25/50bps FY27, 50/100 FY28; CoF +10/15 FY27, +20/40 FY28; no further FY28 default; opex held at base; IIFL keeps the Rs 3,500 Cr raise.

Result FY27E RoE S1/S2/S3: Muthoot 27.4/22.3/16.6; Manappuram 15.8/11.2/6.1; IIFL 22.3/17.0/11.1. FY28E: 25.4/22.1/19.3; 16.7/13.4/10.6; 19.4/16.2/13.6.

Driver cells carry "-StrXxx" suffixes (named ranges). Build scripts were in a session scratchpad (temporary); rebuilding means re-copying the source models and rewiring. Related: [[muthoot-finance-model-notes]], [[iifl-finance-model-notes]], [[manappuram-ecl-build-notes]].
