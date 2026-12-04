---
name: rbl-bank-model-notes
description: "RBL Bank Q2FY27 model update 2-Dec-2026 - structure, driver cells, FY26 estimates, PAT 18.0/26.3bn, RU TP 415 @1.4x (unconfirmed)"
metadata:
  node_type: memory
  type: project
  originSessionId: 703cac3b-0044-40fe-b166-cf9af1f7f904
  modified: 2026-12-02T16:03:48.238Z
---

Model: `Private Banks Model\RBL - Model New.xlsx` (identical copy in `Result Update\Q2FY27 Result Update\Banks\RBL Bank\`, backup in its `_backup`). Old-style bank template ([[karnataka-bank-model-notes]], [[indusind-bank-model-notes]] pattern). Docs in the RBL Bank result folder: `RBL Bank_Q2FY27RU_write up.docx`, `RBL Bank Q2FY27 Concall Key Takeaways.docx`.

**What was done (2-Dec-2026):** Qtrly AK/AL/AM = Q4FY26/Q1FY27/Q2FY27 filled; FY26 (col M) hard-coded to actuals; FY28E column added (Ratios col O inserted, N copied to O, Sub Debt Q); FY27E/28E drivers re-set (annual cols N/O); "Q2FY27 Guidance Map" last sheet; Ratios!E5 CMP = 395.1.

**Results:** PAT Rs 18,005 / 26,274 Mn FY27E/28E; NII 80.2 / 94.6bn; RoA 0.86% / 1.04%; RoE ~5.9% (equity base tripled by the ~Rs 26,000 cr raise); GNPA 0.9% / 0.8%; NNPA 0.29% / 0.28%; CRAR 28.8% / 25.9%. RU: ABV 296 FY28E x 1.4x = Rs 415 vs CMP 395 (+5%) - the 1.4x multiple is MY pick, not user-confirmed.

**Gotchas / estimates:**
- Equity raise: capital 6,181 -> 15,516 Mn, reserves +250,635 Mn premium (BS!N12 formula, Capital Analysis N11 +259,970). FY27E EPS uses weighted shares 1,350 mn (PL!N111 hard-code); period-end 1,551.6 mn.
- FY26 interest-expense split (deposits 67,760 / borrowings 9,500 / other 2,500) and Mar-26 investment split are ESTIMATES (only the total 79,760 is reported). Q1/Q2 current/savings deposit split estimated from average CASA ratios.
- PL M100 "Others" is a plug so FY26 provisions tie to reported 22,596.1; AQ M33 / M15 are plugs so GNPA 16,749.5 and NNPA 4,427.3 tie.
- CEB sub-line build (PL rows 35-52) removed; CEB now total-growth driver (N32/O32 = 10% / 8%). Old model had cards = 45% of retail (real 24%); fixed to 22%.
- Provision utilisation on write-offs = factor 0.84 / 0.83 (AQ N37/O37) so NNPA closes near reported run-rate.
- Branch NIM-C Qtrly AJ148 #DIV/0 fixed via AJ153. Ratios!B40+ #REF! is pre-existing (not touched).
- Guidance (12-Oct call): NIM slightly lower Q3 / up Q4, opex growth 7-8%, card slippages ~Rs 400 cr/qtr, card credit cost 11% -> 5.5-6%, bancassurance Rs 300 cr/yr at risk (50-60%), no FY28/RoA targets.
