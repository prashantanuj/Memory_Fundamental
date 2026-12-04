---
name: au-sfb-model-notes
description: "AU Small Finance Bank model, rebuilt 4-Dec-2026 in the full Equitas SFB layout - builder, FY27E/28E results, assumptions, caveats and open items"
metadata:
  type: project
---

Model: `D:\AI Work\Banks Model\Private Banks Model\AU Small Finance Bank - Model.xlsx` (Rs Mn, standalone; annual cols E..M = FY20A-FY28E, B..D hidden; Qtrly O..X = Q1FY25-Q2FY27). Rebuilt on 4-Dec-2026 by copying every tab of the Equitas SFB .xlsm (macros dropped) plus a Notes tab. Builder `D:\AI Work\_Tools\build_au_sfb_model_equitas_layout.py <output path>` reads history from the first openpyxl build kept in `_backup\`; never rerun over a hand-edited model.

**Classification (user, 4-Dec-2026):** AU has converted to a universal bank - treat it as a PRIVATE bank everywhere (folders, peer groups, previews, reviews, valuation). My web search the same day found only the in-principle approval (Aug-2025) and final application (Mar-2026), nothing dated after late Sep-2026; confirm the licence date from an RBI or exchange release before stating it in a note. Layout stays the Equitas one; model moved to Private Banks Model (backup too).

**Why:** the user rejected the first compact 10-tab build as "not well explanatory" and asked to go through all Equitas tabs and replicate them.

**How to apply:** for a new bank model, replicate the full layout of an existing house model of the same type (tabs, rows, charts); do not build a compact one. See [[ujjivan-sfb-model-notes]].

Results: PAT 35,669 / 42,937 Mn (FY27E/28E); NII 117.7 / 142.9bn; RoAA 1.66% / 1.61%; RoAE 16.3% / 16.5%; GNPA 1.96% / 1.92%; CRAR 17.7% / 16.9%; BVPS 316 / 375; ABV 299 / 355. CMP 962.50; TP 1,065 = 3.0x FY28E ABV - the multiple is MY placeholder, unconfirmed; the template RoE-CoE methods give only 1.66x / 1.55x (Rs 591 / 549).

Gotchas: reported NNPA nets Rs 41 cr floating provision from FY22; Fincare merger 1-Apr-2024; 1:1 bonus FY23; no average-total-asset drivers in forecast (circular); balances with RBI is the BS plug; FY20 loan segment total (Rs 29,950 cr) adds only identified segments. Assumed: savings rate 5.0%, beta 1.0, template CRR/SLR. Not modelled: Rs 7,500 cr equity enabling resolution, insurance-commission draft, Universal Bank transition. Mgmt: loan growth ~25%, credit cost ~90bps FY27. ~1.8% RoA came from a questioner, not guidance.

RU note done (Result Update\Q2FY27 Result Update\Small Finance Banks\AU Small Finance Bank); figures unchanged by the rebuild. Not done: Q2FY27 concall takeaways, valuation-file row.
