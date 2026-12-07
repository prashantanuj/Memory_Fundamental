---
name: idfc-first-bank-model-notes
description: "IDFC First Bank model built 7-Dec-2026 (AU/Equitas layout) - builder files, headline estimates, Rs 7,500 cr raise, open items"
metadata:
  node_type: memory
  type: project
  originSessionId: 324d0eb7-89c5-4427-9b96-4542a04ce7f0
  modified: 2026-12-07T05:40:29.799Z
---

Model: `D:\AI Work\Banks Model\Private Banks Model\IDFC First Bank - Model.xlsx` (built 7-Dec-2026 from user request "like AU"). Standalone, Rs Mn, FY20A-FY28E, quarters Q1FY25-Q2FY27.

Builder: `_Tools\idfc_data.py` (all source data) + `_Tools\idfc_fragments.py.txt` (line-range replacements on the AU builder) -> `compose_idfc_builder.py` -> `build_idfc_first_model.py <out path>`. Rebuilding OVERWRITES the live file, so after the user edits it, edit via Excel COM instead.

Estimates: PAT Rs 4,679 cr FY27E / 6,259 cr FY28E; RoA 1.03/1.12%; FY28E ABV Rs 67.4; CMP 86.5 (4-Dec close, from quote pages); TP 101 at 1.5x ABV = placeholder, NOT confirmed by user. RoE-CoE cross-check gives about Rs 47-49.

Rs 7,500 cr preferential issue (board 4-Dec-2026, Rs 84.09, equity Rs 3,600 cr + warrants Rs 3,900 cr, vote 26-Dec) is IN the forecast; source is press reports, warrant exercise assumed FY28E.

Gaps: employees only Mar-24; annual loan mix only FY25-26; Q2FY27 net NPA derived. Not yet done: result update note, concall takeaways, valuation-file row.

See [[au-sfb-model-notes]], [[document-locations-updated]].
