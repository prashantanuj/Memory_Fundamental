---
name: feedback-nbfc-guidance-map-tab
description: "Standing rule — when updating an NBFC (or bank) model for a quarter's guidance, add a \"<Qx>FYyy Guidance Map\" tab like the KVB one; Bajaj Finance Q2FY27 update recipe"
metadata:
  node_type: memory
  type: feedback
  originSessionId: f988635a-5d23-4799-9e9e-ad22f2355eb4
  modified: 2026-10-22T11:39:43.824Z
---

When updating any model's projections for a quarter's management guidance (NBFCs too, not just banks), always add a sheet named `<QxFYyy> Guidance Map` at the end of the workbook, in the same layout as the Karur Vysya Bank one: title row, header row (Parameter | Management guidance (call, date) | Model driver (cell) | FY27E | FY28E | How applied / comment) with bold + light-blue fill, one row per guidance item, FY27E/FY28E as LIVE formulas to the model outputs, footer note (units; FY28+ are house assumptions not guided; where actuals sit), wrapped text, frozen at A4.

**Why:** user asked on 2026-10-22 (Bajaj Finance Q2FY27) to include the tab "in a same way like in banks you adding", then said "save the instruction".

**How to apply:** build via Excel COM (keeps cached values), not openpyxl; check number formats per row (a row-format dict misaligned once and showed 1315000%). Include rows for growth, yield/CoF/spread-NIM, fees, opex/NTI, credit cost, GNPA/NNPA/PCR, profit growth, ROA/ROE, capital raise/CRAR/leverage, tax/dividend, volumes, and a text-only row for regulatory overhangs. Reference: Bajaj Finance - Financial Model.xlsx tab "Q2FY27 Guidance Map"; bank reference `Karur Vysya  Bank - Model - 2016-new.xlsx` (see [[kvb-model-notes]]).

Bajaj Q2FY27 recipe: Quarterly tab got col G (Q2FY27, copy F then overwrite inputs); drivers BS49 advances 26/24/22/20%, PL76 fees 19/16/15/14%, PL82 opex/NTI 34.0%, PL83 credit cost 2.05/1.95/1.90/1.90%, Segment Profile 30/44-46 yield & CoF, Rs 17,500 Cr raise in Capital Adequacy row 10 feeding Tier I and BS row 8, borrowings multiple BS50 cut to ~0.857 so cash plug stays ~3.5%. Git commit blocked: no git user identity configured on this machine. See [[bajaj-finance-model-notes]].
