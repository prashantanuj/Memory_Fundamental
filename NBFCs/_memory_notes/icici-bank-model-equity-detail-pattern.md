---
name: icici-bank-model-equity-detail-pattern
description: "D:\AI Work\Banks Model\Private Banks Model\ICICI Bank - Model.xls TAB BS rows 5-28 is the reference line-item template for a detailed equity/reserves breakdown — replicate this exact row order whenever asked for 'more detail like a bank model'"
metadata:
  node_type: memory
  type: reference
  originSessionId: fb0bd404-dc19-4d7e-b64b-567f06110236
---

When building or enhancing a BS tab's equity section on any NBFC/bank model and the user asks for a bank-style detailed breakdown ("like ICICI Bank model", "like I've done in many Bank's models"), the reference is `D:\AI Work\Banks Model\Private Banks Model\ICICI Bank - Model.xls` (old BIFF `.xls` — read with `xlrd`, not openpyxl), sheet **BS**, rows 5-28:

```
5  Paid Up Equity Capital
6  Number of Equity Shares Paid Up
7  Face Value/share
9  Preference Shares (non convertible)
10 Share warrants and outstandings
11 Esops outstanding (no cr)
12 Reserves Total
13 Statutory reserve
14 Special reserve
15 Securities premium
16 Investment Fluctuation Reserve
17 Capital reserve
18 Foreign currency Translation Reserve
19 Reserve Fund
20 Capital Redemption reserve
21 Revaluation reserve
22 Other reserves
23 Revenue and other reserves
24 Balance in profit and loss account
25 Employees' Stock Options Outstanding (Net)
26 Networth
27 Networth - excluding revaluation res and pref shares
28 Networth - excluding investment in subsidiaries
```

Row 8 and 12's row-above are spacer/blank rows. Rows 19-22 are frequently blank even in ICICI's own file for early years (old-GAAP bank-specific concepts like Reserve Fund / Revaluation Reserve don't always apply) — leaving them hardcoded 0 (displaying as "-" via the standard numfmt) is faithful to the template's own convention; no need to omit the row entirely.

**How to apply to a non-bank / Ind-AS NBFC entity:** most old-GAAP-bank-specific lines (Special Reserve, Investment Fluctuation Reserve, Foreign Currency Translation Reserve, Reserve Fund, Revaluation Reserve) won't exist under Ind-AS for a modern NBFC — hardcode 0 for those. Map the entity's ACTUAL disclosed Ind-AS reserve components onto the closest conceptual slot (e.g. "Investment Fluctuation Reserve" ← an Available-for-Sale/FVOCI-type reserve; "Revenue and Other Reserves" ← General Reserve). Where an entity has large Ind-AS-specific OCI reserve categories that don't fit ANY slot in the old template (e.g. "Equity Investments through OCI", "Share of OCI in Associates & JVs" — can be a dominant, multi-lakh-crore line for an investment-heavy holdco), ADD them as extra rows immediately after the closest existing template slot rather than burying them inside "Other reserves" — see [[jio-financial-services-jcl-model-notes]] for the worked example (JFSL BS tab). "Reserves Total" should EXCLUDE Share Warrants — Ind-AS Schedule III often reports these combined in one "Other Equity" total, but this template keeps them as separate line items, so back that split out with an explicit formula (Reserves Total = Other-Equity-total − Warrants) rather than hardcoding both independently — keeps the two numbers reconciling by construction, immune to source-disclosure rounding noise.

See [[excel-live-model-row-insertion-technique]] for how to physically restructure a live model's BS tab to this layout without breaking the dozens of other tabs that reference it.
