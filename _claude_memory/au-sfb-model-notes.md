---
name: au-sfb-model-notes
description: "AU Small Finance Bank model built 4-Dec-2026 - structure, builder script, FY27E/28E results, assumptions and open items"
metadata:
  node_type: memory
  type: project
  originSessionId: b78659fa-05aa-4d8e-bba3-312caa69e936
  modified: 2026-12-04T10:20:07.085Z
---

Model: `D:\AI Work\Banks Model\Small Finance Bank Model\AU Small Finance Bank - Model.xlsx` (new, Rs Mn, standalone, FY20A-FY26A + FY27E/28E in cols B-J; Qtrly Q1FY26-Q2FY27). Built fresh with openpyxl (not the .xlsm template of [[ujjivan-sfb-model-notes]]); builder copy `D:\AI Work\_Tools\build_au_sfb_model.py` - never rerun over a hand-edited model. Tabs: Ratios, PL, BS, Qtrly, Asset Quality, Yields & Costs, Capital & Ops, Valuation, Q2FY27 Guidance Map, Notes. No charts.

Documents (BSE 540611) are on disk: AR FY21-FY26, Q2FY27 result/PPT/transcript.

Results 4-Dec-2026: PAT 35,669 / 42,937 Mn (+35% / +20%); NII 117.7 / 142.9bn; RoAA 1.66% / 1.61%; RoAE 16.3% / 16.5%; GNPA 1.96% / 1.92%; CRAR 17.7% / 16.9%; BVPS 316 / 375; ABV 299 / 355. CMP 962.50 (BSE intraday); TP 1,065 = 3.0x FY28E ABV - the multiple is MY placeholder, unconfirmed.

Gotchas: reported NNPA nets Rs 41 cr floating provision from FY22; Fincare merger from 1-Apr-2024; 1:1 bonus FY23; forecast drivers must not use average total assets (circular); cash & RBI is the BS plug. Not modelled: Rs 7,500 cr equity enabling resolution, insurance-commission draft, Universal Bank transition. Mgmt: loan growth ~25%, credit cost ~90bps FY27, cost/assets to improve. No fresh RoA figure on the Q2 call - ~1.8% came from a questioner; do not present it as guidance (Guidance Map corrected 4-Dec).

RU note done 4-Dec-2026 (Result UpdateQ2FY27 Result UpdateSmall Finance BanksAU Small Finance Bank). Not yet done: Q2FY27 concall takeaways, valuation-file row.
