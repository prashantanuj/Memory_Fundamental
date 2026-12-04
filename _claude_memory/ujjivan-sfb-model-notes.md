---
name: ujjivan-sfb-model-notes
description: "Ujjivan Small Finance Bank Q2FY27 model update 2-Dec-2026 - column map, drivers, forecast bugs fixed, Rs 409 cr raise, PAT 13.54/16.87bn, RU TP 73 @1.5x ABV (house formula, unconfirmed)"
metadata:
  node_type: memory
  type: project
  originSessionId: 703cac3b-0044-40fe-b166-cf9af1f7f904
---

Model: `Banks Model\Small Finance Bank Model\Ujjivan Small Finance Bank - Model New.xlsm` (identical copy + `_backup` in `Result Update\Q2FY27 Result Update\Small Finance Banks\Ujjivan SFB\`, plus `Ujjivan Small Finance Bank_Q2FY27RU_write up.docx` and `... Q2FY27 Concall Key Takeaways.docx`). Rs Mn, standalone, FV Rs 10, FY ends Mar. Same pattern as [[jana-sfb-model-notes]] / [[equitas-sfb-model-notes]].

**Column map:** annual sheets J=FY25, K=FY26 (ACTUAL already), L=FY27E, M=FY28E, N/O=FY29E/FY30E (Borrowings / Sub Debt use O/P/Q/R/S for FY26..FY30). Qtrly: N=Q1FY26, O=Q2FY26, P=Q3FY26, Q=Q4FY26, R=Q1FY27, S=Q2FY27 (filled this session), T/U = YoY/QoQ. Qtrly was already filled to Q1FY27 (deck-rounded, 10 Mn); Q2 = statutory Rs lakh / 10 (PDFs are text-extractable, unlike Jana). Ratios J5 CMP 57.19 (valuation file), J6 TP = M125 x 1.5 (house formula kept, unconfirmed).

**Results:** PAT 13,539 / 16,870 Mn FY27E / FY28E (+95% / +25%; FY26 6,926); NII 50.7 / 59.4bn; other income 12.0 / 14.7bn; opex 39.4 / 45.6bn (C/I 62.8% / 61.5%); provisions 5.2 / 6.0bn; RoAA 2.11% / 2.15%; RoAE 17.6% / 17.9%; GNPA 2.13% / 2.08%; NNPA 0.40% / 0.38%; CRAR 22.0% / 21.8%; ABV 41.2 / 49.0; TP 73.4 (+28%). Guide: GLB ~25%, RoA 1.8-2.0% likely beaten, credit cost 0.9-1.0% but H2 = H1 run-rate, H2 NIM ~8.35%, opex/ATA 6.2%, secured 56% by Mar-27, CASA ~28%.

**Gotchas / what I changed:**
- Pre-update forecast had bugs: PL L23/M23 (interest on RBI/IB borrowings as % of avg earning assets) = 0.5% (5x FY26) AND double-counted with Sub Debt!P17 (borrowing cost 12% of borrowings) -> now 0.10% + Sub Debt rate 5.2%; BS L11/M11 ESOP dropped from forecast net worth -> held 950; investment depreciation 0.25% -> 0.05%; dividend tax nil; FY28E DPS 0.4 is an assumption (FY26 nil).
- FY26 AQ roll-forward omitted Rs 130 cr floating provision (closing prov 6,163 vs GNPA-NNPA 7,463): AQ!L32 opening FY27E = K19-K27. BS other liabilities is the balancing item in the template; I used borrowings growth (L41/M41) as the lever (Goal Seek) to hold other liabilities at 15.5 / 17.5bn.
- Rs 409 cr preferential issue (IFC, Bajaj Life, HDFC Life, ABSL Life; needs shareholder approval) in FY27E: capital +645 Mn, premium +3,445 Mn; issue price NOT disclosed - implied ~Rs 63.4 / 64.5mn shares back-solved from the "+Rs 0.8 BVPS accretion". The rest of the Rs 2,000 cr enabling resolution (valid to Jul-2027) NOT modelled.
- Q2 NPA movement derived from the deck's YTD bar chart (slippages 352 cr, recoveries/upgrades 131, write-offs 183) less Q1 -> Q2 write-off 1,110 Mn vs the Rs 59 cr quoted on the call (does not tie). Qtrly Q2 other-income lines = deck figures rounded to 10 Mn, Miscellaneous is the balancing line. Qtrly row 87 'Global Advances' = gross loan book incl. securitisation (456,980) not BS advances (447,533) - existing convention kept.
- Model NIM (NII / simple-avg earning assets) reads 8.6% FY27E because growth is back-ended - not comparable to the reported 8.4%. H2FY27E implied PAT 6.72bn < Q2 x 2 (7.3bn) on purpose (rate hike, brand/tech opex spill, credit-cost normalisation).
- FY29E/FY30E drivers reset to FY28E logic (provisions 0.78% of avg assets, other liabilities 2.1%) via Goal Seek; outside guided horizon. PL cols N/O are FY29/30 so the H1/H2 bridge lives on the Guidance Map tab (not PL O:Q as in Jana).
- Open: CEO search (MD retired 1-Sep, interim CEO Carol Furtado, 3-4 months), IRDAI commission draft (~50% of insurance income is credit-life) not modelled, valuation file Ujjivan row is stale (shows old FY27E PAT 9.2bn). Not committed as of 2-Dec.
