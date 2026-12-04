---
name: review-sheet-all-banks-roll
description: "Review sheet - All Banks.xlsx rolled to Q2FY27 (2-Dec-2026) - column AA on every tab, how source rows were found, exceptions, Summary rebuilt, 4 banks still blank"
metadata:
  node_type: memory
  type: project
  originSessionId: 703cac3b-0044-40fe-b166-cf9af1f7f904
  modified: 2026-12-04T07:43:07.932Z
---

`D:\AI Work\Result Review\Review sheet - All Banks.xlsx` rolled to Q2FY27 on 2-Dec-2026 (backup `_backup\Review sheet - All Banks (pre-Q2FY27 roll).xlsx`). NOT committed.

**4-Dec-2026:** IOB, UCO, Punjab & Sind and IDBI removed from all tabs (backup `_backup\Review sheet - All Banks (pre-PSB-IDBI-removal).xlsx`); freeze panes at B4 on all metric tabs. Summary totals unchanged. Only AU SFB now has no history. NOT committed.

**Layout (after 4-Dec):** every metric tab has header row 3, Public rows 5-13 (total 14), Private rows 17-28 (total 29), all banks 30; Q1FY21=B ... Q1FY27=Z, Q2FY27=AA (Q2FY26=W). Units Rs Mn; ratios stored as whole % (NIM 2 dp). Derived tabs (PCR 2, CD Ratio, RWA, RWA to Total Asset, Total Capital, Impaired) and all totals are formulas, extended by FormulaR1C1 copy Z->AA.

**Method (reusable):** dump each bank model's Qtrly sheet via Excel COM, then find the source row per bank/tab by reproducing the existing Q1FY27 + Q4FY26 sheet values (scale 1/10/100/1000, ratio rounding) -> read the next quarter's column (step 1; Axis/Federal/ICICI step 4). Writes done via Excel COM, not openpyxl.

**Exceptions:** Canara RWA = (T1+T2)/CAR, Tier I% = T1/RWA; DCB/Federal weighted NIM = avg of opening/closing IEA; BoI NNPA from 'Net NPAs' row (sheet Q1 differs ~5%); HDFC provisions = Total Provisions row; BoM & Canara NPA reductions = total reductions; Impaired keeps Q1FY27 restructured constants (SBI +104,064, Central +38,180); SDR/5-25/S4A carried at 0; COVID Rest blank.

**Summary tab rebuilt** (old links pointed at a Q2FY21-era layout): live links to AA (Q2FY27), W (Q2FY26), Z (Q1FY27), masked to banks with Q2FY27 data so yoy/qoq are like-for-like. PPP approximated as (NII+OI)x(1-C/I) because no PPP tab exists; GNPA/NNPA % = sum amounts / sum gross advances.

**Open:** IndusInd, Kotak, RBL history ends Q3FY26 and Yes Q4FY26 (no Q4/Q1/Q2 in sheet) - left blank; backfill was started (rv_four.py) but IndusInd other-income/PAT/provisions rows would not reproduce history and RBL Q4/Q1 look like model estimates, so deferred. Bank of Baroda model Q1FY27 PAT 12,784 / other income 34,704 look anomalous vs Q2 (65,315 / 68,807) - distorts BoB QoQ. Several Provisions QoQ swings (PNB 5,412->973, Indian Bank 11,957->22,224) worth an eyeball.

**Banking Review report (2-Dec-2026):** user put the Q2FY21 report + workings in `Result Review\old working` and said "go through and proceed" -> built `Result Review\Q2FY27 Banking Review_Sunidhi02122026.docx` (7 pages, 31 exhibits, front-page 7 summary tables + 6 bullets). Scripts in scratchpad (rc_data/rc_metrics/rc_charts/rc_doc; not durable): matplotlib charts from the Review sheet, trend charts use banks with continuous history Q1FY25-Q2FY27 (7 PSB + 11 private), bank-wise charts all reporting banks, valuation scatter/table from the Valuation file (Banks tab: P/ABV col 131-132, RoE 126-127, RoA 121-122, ABV 116-117, TP col 12). Dropped vs old report: net slippage / recoveries-upgrades split (not in data), Z-score stressed-debt tables, rating column. Logo = crop of old PDF render. Sector outlook "Positive" is my assumption, ratings not given. Do NOT write python files with open(...,"w") without encoding="utf-8" when the text has the rupee sign (truncated rc_doc.py to 0 bytes once).
