---
name: kotak-bank-model-notes
description: "Kotak Bank - Model.xls Q2FY27 update (27-Nov-2026): driver block location, results, estimates, open items"
metadata:
  node_type: memory
  type: project
  originSessionId: 08b59d35-dc52-4d57-94d6-97b08edca3e2
  modified: 2026-11-27T07:44:13.113Z
---

Model: `D:\AI Work\Banks Model\Private Banks Model\Kotak Bank - Model.xls`, identical copy in `D:\AI Work\Result Update\Q2FY27 Result Update\Banks\Kotak Mahindra Bank\` (keep both identical). .xls, standalone, Rs crore; edit via Excel COM. Backups (pre-update) in the Result Update folder `_backup\` (no backup folders in Banks Model).

Columns: annual sheets Q=FY26A, R=FY27E, S=FY28E (Avg BS R/S/T; CAR Calculation Y/Z/AA; Print right AK/AL/AM; Print (mn) right AL/AM/AN). Qtrly BQ=Q4FY26, BU=Q1FY27, BY=Q2FY27. All forecast drivers: Assumptions rows 31-74, cols R/S (S33 = Deutsche Bank India acquisition toggle: Rs 29,000 cr loans / 16,000 cr deposits, close by Sep-27). SOTP: Subsidiary Valuation A115:F129 -> New ratios N6; CMP in New ratios N5. Guidance Map tab is last.

Results: PAT FY27E 17,586 / FY28E 21,414 cr; EPS 17.7 / 21.5; ABV 151 / 169; RoA 2.01 / 2.04%; RoE 12.0 / 12.9%; NIM (model basis, ~10 bp under reported in FY26A) 4.36 / 4.37%; credit cost 0.51 / 0.63%; CET1 20.6 / 19.5%. SOTP FY28E 514 (bank 2.0x ABV 338 + subs 176) vs CMP 509.95 (valuation file, 26-Nov); FY27E basis 457.

One-page RU (27-Nov-2026): `Kotak Mahindra Bank_Q2FY27RU_write up.docx` in the Result Update Kotak folder (Bank of Maharashtra layout, 1,034 words, 93% fill, no rating strip; SOTP 514 vs CMP 510). If Word COM export of a note hangs, render a scratch copy via python DispatchEx with DisplayAlerts=0 and SaveAs2.

**HOLD pattern (user, 27-Nov-2026):** the user edits the Kotak model by hand; work on it only when they ask. **Why:** avoid clashing with or overwriting manual edits. **How to apply:** check which copy they edited (timestamps, md5, open Excel), treat their file as the base, edit via Excel COM, never rebuild from old scripts or backups.

**Subsidiary Valuation update (27-Nov-2026, ~12:50, user asked), Banks Model copy only.** User's own edits kept: bank multiple D116 2.0x -> 2.5x, Resource Costs O7:Q15, Yields O19:P19, ALM R18:S18. Tab layout: blocks rows 4-110 (K=FY20, L..Q=FY21A-26A, R,S=FY27E-28E), SOTP 115-129 (G:I implied value, P/E, P/BV), annual subsidiary PAT 133-150 (single source for blocks), driver inputs 154-179 (shaded R,S), quarterly PAT 182-198, operating metrics 200-213, notes 215-219 (old ICICI table removed). Subsidiary PAT 5,579 (FY26A) -> 6,562 / 7,368 cr; SOTP 533.5 / 600.1 (subs 177.0) vs CMP 509.95. KMIL stopped operating (loans to bank Jul-26, merger with alternates approved 25-Sep-26). Source: local Q4 + quarterly investor PPTs. Pre-edit backup: Result Update Kotak `_backup\..._userEdit_preSubsidiary_20261127.xls`. Synced the same day on user's "update all": Result Update model copy identical, valuation Banks!J9 600.1 and footnote B37 (2.5x), RU note rebuilt (SOTP 600, ~18% upside, 1,070 words, 94% fill); earlier versions in the Kotak `_backup\`.

Gotchas / estimates: balances with banks is the BS plug, so interest on bank balances uses the OPENING balance (closing makes a circular reference). Historical share counts restated to Re 1; FY19-FY23 equity included Rs 500 cr preference capital (fixed in BS row 7). FY26A fee line includes forex; deposit/borrowing interest split, cash/RBI split, investment mix, RWA and NPA/standard provision split are estimates. FY28E and subsidiary multiples are house assumptions (Prime P/BV raised 0.5x -> 1.5x, KMIL/Intl/BSS 1.0x, Alternates added at 15x PAT, general insurance nil). BSE earnings-call filing is only a cover letter, see [[feedback-transcript-fallback-bse]]. Pre-existing #errors on Chart, Key Events, Qtrly etc. left as they were.
