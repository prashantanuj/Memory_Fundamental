---
name: jana-sfb-model-notes
description: "Jana Small Finance Bank Q2FY27 model update 2-Dec-2026 - stale model rebuilt (FY26A, Q3FY26-Q2FY27), column map, estimates, PAT 7.15/9.82bn, RU TP 540 @1.0x ABV (unconfirmed)"
metadata:
  node_type: memory
  type: project
  originSessionId: 703cac3b-0044-40fe-b166-cf9af1f7f904
---

Model: `Banks Model\Small Finance Bank Model\Jana Small Finance Bank - Model.xlsm` (identical copy + `_backup` in `Result Update\Q2FY27 Result Update\Small Finance Banks\Jana Small Finance Bank\`, with `Jana Small Finance Bank_Q2FY27RU_write up.docx` and `... Q2FY27 Concall Key Takeaways.docx`). Rs Mn, old-style bank template, FV Rs 10, no split. Same pattern as [[equitas-sfb-model-notes]] / [[yes-bank-model-notes]].

**Column map:** annual sheets K = FY26 (now actual), L = FY27E, M = FY28E (PL, BS, Asset Quality, Capital Analysis, Yields, Resource Costs, Operational; Borrowings / Sub Debt use O/P/Q). Ratios J5 = CMP 406.65, J6 = TP = M125 x 1.0 (house formula was 1.25x). Qtrly: U Q3FY26, V Q4FY26, W Q1FY27, X Q2FY27. PL cols O/P/Q = H1FY27 / H1FY26 / H2FY27E implied.

**Results:** PAT 7,150 / 9,818 Mn FY27E/28E (+119% / +37%; FY26 3,264); NII 32.8 / 38.1bn; RoA 1.38% / 1.60%; RoE 14.6% / 16.1%; GNPA 2.07% / 1.88%; NNPA 0.91% / 0.68%; CRAR 19.2% / 21.2%. ABV 463.7 / 540.2; RU TP 540 (1.0x FY28E ABV) vs CMP 406.65 = +33% - the 1.0x multiple is MY pick, unconfirmed. Guide: PAT ~+100%, GLP +19-21%, deposits +23-25%, NIM ~7.5%, credit cost <2%, C/I to 60% (57% first goal).

**Gotchas / estimates:**
- Model was stale (saved 5-Oct): Qtrly Q3FY26-Q2FY27 empty, FY26 'E'. Statutory results Q2FY27 PDF is SCANNED (read as images via pymupdf -> PNG); Q1FY27/Q3FY26 results have NO standalone BS, so those BS columns come from deck Rs cr x 10 (equity row incl. ESOP, warrants in reserves). Q4FY26 stat P&L OCR needs visual check (I mis-typed interest expended 7,090.083 once).
- FY26 estimates (reported totals tie): interest-expense split deposits 23,750 / borrowings 250 / other 3,597; cash-in-hand 1,400 vs RBI; Gsec 87,000 vs other investments; NPA upgrades/recoveries/write-offs (4,000 recoveries); provision split (std prov 333.6); Tier I 41,900 / Tier II 4,266 / RWA 238,215 (only CRAR 19.38% is reported).
- Tax: nil FY26 and H1FY27 so FY27E tax 0%, FY28E 15% (assumption). Warrants: Rs 728 cr at Rs 464 (Rs 103 cr received Jun-26; rest ~15 months; TVS Venu 9.99% awaits RBI approval) -> 1,028 Mn FY27E, 6,252 Mn FY28E (15.7mn shares).
- Pre-existing quirks fixed/flagged: Qtrly row 86 'Global Advances' summed SECURED only (yield showed 21%) - now =row 61 for S..X; FY25 PL column is on a different basis (interest 385 Mn above statutory; tax sign) - not touched; Ratios L49/M49 IFERROR for zero-tax division. Model NIM (NII/avg earning assets) ~6.85% != reported 7.5%.
- Ratios tab other price cells stale pre-update (CMP was 60). IRDAI insurance cap (~Rs 45 cr H1) and CGFMU scheme reopening not modelled.
