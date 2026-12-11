---
name: nbfc-quant-model
description: "31-NBFC quant scorecard, back-test and two reports built 11-Dec-2026; location, scripts, finding of no predictive power, open data points"
metadata:
  node_type: memory
  type: project
  originSessionId: d2a46084-512e-475d-9b63-e4b74c096f53
  modified: 2026-12-11T16:54:57.161Z
---

`D:\AI Work\Quant Analysis\NBFC\` (same layout as banks, see [[bank-quant-model]]): scorecard, back-test, prices.csv, working report, research-format report (docx/PDF/data). Scripts in `Working\`: make_build.py -> build.py -> verify.py; prices.py; make_backtest.py -> backtest.py -> verify_bt.py; report.py, house_report.py (run twice), render.py. build.py/backtest.py are generated from the bank scripts.

16 measures, peer groups Diversified / Housing / Specialised, Jio excluded. Back-test Jul-2024 to 11-Dec-2026: no predictive power (IC 0.003, t 0.1; no version ahead in all 3 periods). Weights deliberately not tuned.

Shriram FY24 EPS/BVPS restated for 5:1 split in valuation file 11-Dec (model not changed); NBFC valuation PDF rebuilt 11-Dec.
**Open:** Sammaan FY27E NII negative in the file, unconfirmed. Related: [[nbfc-valuation-screener]].

CMP is live (11-Dec-2026): `D:\AI Work\Quant Analysis\live_prices.py` copies stock cells from the valuation file (=X.Price). Layout set by user: name | CMP | stock (hidden col C), freeze at D5; Dashboard Rank | name | CMP. Report readers drop Dashboard col C and take Data CMP from col B. build.py and house_report.py call it after saving.
