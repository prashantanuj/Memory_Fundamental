---
name: life-insurer-comparison-icici-hdfc-sbi
description: "Three-way life insurer comparison workbook (ICICI Pru / HDFC Life / SBI Life, FY25-FY26 + Q1FY26-Q1FY27) built from investor PPTs; where it lives and which metrics are not like-for-like"
metadata:
  node_type: memory
  type: project
  originSessionId: 75b59c36-e05f-45aa-bd21-056f370cb528
  modified: 2026-11-11T05:06:19.074Z
---

Built 2026-11-11: `D:\AI Work\Insurance Companies\Life Insurers Comparison - ICICI Pru vs HDFC Life vs SBI Life.xlsx` (one "Comparison" sheet, FY block + Q1 block, YoY by formula, blue inputs). Source = Q4FY26 and Q1FY27 PPTs in each company folder under `Insurance Companies\<Company>\Quarterly PPT` (pdftotext -layout; tables often come out garbled - cross-check against headline pages and the company's own growth %).

**Why it matters:** the user said "as per our earlier working" - the only prior life work was the ICICI Pru 7-tab model ([[icici-pru-life-model-notes]]); no earlier 3-way comparison existed, so this is the first. Not yet extended to a P/EV valuation (no CMP pulled).

**Gotchas:** cost ratios differ by basis (SBI ~10.6% vs ICICI 18.2% / HDFC 21.2% - SBI divides by GWP incl. big renewal/group base); HDFC APE = overall incl. group, RoEV = operating; ICICI has no quarterly EV; ICICI/SBI FY26 RoE not disclosed in decks; SBI persistency is premium-basis, others policy-count rolling-12M.
**How to apply:** if asked to extend (valuation, more quarters, more insurers e.g. Max/Niva), reuse the `block()` layout in the build script pattern and keep the notes block.
