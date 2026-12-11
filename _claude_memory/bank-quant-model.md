---
name: bank-quant-model
description: "30-bank quant scorecard + back-test built 11-Dec-2026; location, rebuild scripts, headline results and limits"
metadata:
  node_type: memory
  type: project
  originSessionId: d2a46084-512e-475d-9b63-e4b74c096f53
  modified: 2026-12-11T16:12:03.421Z
---

Folder `D:\AI Work\Quant Analysis\Banks\` (moved 11-Dec-2026): `Bank Quant Model.xlsx`, `Bank Quant Backtest.xlsx`, `prices.csv`; scripts in `Working\` (build.py reads the valuation file, see [[nbfc-valuation-screener]]; prices.py then backtest.py). NBFC counterpart: [[nbfc-quant-model]]. Rebuilding the scorecard resets edited weights.

Back-test Jul-2024 to 11-Dec-2026 (3 score dates only): default score top-6 15.7% p.a. vs bottom-6 -4.1%, mean monthly IC 0.075 (t 1.6); first year spread was negative (-7%). Asset quality and balance sheet pillars did best, Growth pillar negative. Suggestive, not proven.

KVB FY24A/FY25A EPS and Adj BVPS restated for the 1:5 bonus in the valuation file (11-Dec-2026; backtest workaround removed). The KVB model itself was not changed, so re-reading from it could bring back old figures. With COM via DispatchEx, call wb.Save() with parentheses.

CMP is live (11-Dec-2026): `D:\AI Work\Quant Analysis\live_prices.py` copies stock cells from the valuation file (=X.Price). Layout set by user: name | CMP | stock (hidden col C), freeze at D5; Dashboard Rank | name | CMP. Report readers drop Dashboard col C and take Data CMP from col B. build.py and house_report.py call it after saving.
