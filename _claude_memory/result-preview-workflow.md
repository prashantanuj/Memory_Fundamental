---
name: result-preview-workflow
description: "Quarterly result preview (banks + NBFCs): folder, outputs, method used for Q3FY27E built 4-Dec-2026, open caveats"
metadata:
  node_type: memory
  type: project
  originSessionId: c69ae5d9-3a8c-45b4-b261-e9d449e8b1b6
  modified: 2026-12-04T05:39:26.703Z
---

Previews live in `D:\AI Work\Result Preview\<QxFYyy>[E]`. Q3FY27 (built 4-Dec-2026) is in `...\Q3FY27`: `Q3FY27E Result Preview.xlsx` (Banks/NBFC Preview, Drivers, Inputs, Valuation, Model Check, Notes), `Q3FY27 Result Preview_Sunidhi04122026.pptx` (36 slides, Q4FY26 business-update deck as branding template), `Business Updates\Banks Q3FY27 Business Updates.xlsx` (template, Q3FY27 blank until early Jan-2027). Build scripts: `D:\AI Work\_preview_build\`.

Method: all 28 banks + 32 NBFCs with models (my choice of scope; older previews covered ~11-20). Rule-based drivers from the last 3 quarters and model FY27E, with stated overrides; no NIM change built in despite the Oct and 4-Dec-2026 repo hikes (repo 6.00%). User has not yet reviewed it.

**Why:** the user prepares a preview every quarter and asked for it to follow the earlier folders.

**How to apply:** next quarter, reuse the scripts (update column positions per model in data.py). Open items: Tata Capital and Canara model FY27E do not reconcile with quarterly run-rate; LIC HF copy in NBFCs Model lacks Q2FY27; deck does not yet include post-4-Dec prices. See [[nbfc-valuation-screener]].
