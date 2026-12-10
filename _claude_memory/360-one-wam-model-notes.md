---
name: 360-one-wam-model-notes
description: 360 ONE WAM model built 9-Dec-2026 (non-lending 7-tab + Notes); structure, data gotchas, FY27E-30E results, open items
metadata:
  type: project
---

Built 9-Dec-2026: `D:\AI Work\Financial Services Model\360 One WAM Ltd\Financial Model\360 One WAM Ltd Financial Model.xlsx`; rebuild with `build_360one_model.py` + `build_360one_part2.py` beside it (`python -I`). Source dumps in `source_extracts\` (`_parse.py` helper).
Tabs: Assumptions, Revenue Model (AUM x retention, Wealth ARR/TBR + AM), P&L (mgmt format + statutory history + bridge), Balance Sheet (borrowings plug), Cash Flow, Ratios, Quarterly (Q1FY26-Q2FY27), Notes. Consolidated; FY22A-FY26A, FY27E-FY30E.
Results: PAT 1,312/1,560/1,779/2,027 Cr FY27E-30E, EPS 31.3/35.9/40.7/46.1; RoE dips ~11.7% FY28E on UBS warrant money (~Rs 1,878 Cr balance, matures 20-Jan-27).
**Gotchas:** FY22 AR PDF corrupt (used AR2023 comparatives; no FY21 BS); FY25 restated in AR2026; company headline PAT incl. OCI (FY26 1,225 vs 1,216 profit); Q2FY27 PPT image-only, Q2 avg AUM/flows/carry n.d.; AUM redefined from Q2FY26 (ARR unaffected); Excel lock blocks openpyxl rebuild (close file first).
**Open:** CMP not entered (Assumptions!B7); drivers are analyst judgement (payout 48/42/42/42%, TBR retention 0.36%); model and Q2FY27 RU note (`Result Update\Q2FY27 Result Update\Financial Services\360 One WAM Ltd\`) both committed and pushed by 10-Dec-2026.
