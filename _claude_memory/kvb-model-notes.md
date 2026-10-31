---
name: kvb-model-notes
description: "Karur Vysya Bank bank-model (2016-new.xlsx) Q2FY27 guidance update - driver cells, conventions and gotchas for FY27E/FY28E projections"
metadata:
  node_type: memory
  type: project
  originSessionId: d39a405f-9a5a-4c99-8aaa-25968a34a4b2
  modified: 2026-10-15T17:21:33.544Z
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Karur Vysya Bank\Karur Vysya  Bank - Model - 2016-new.xlsx` (Rs mn; PL col R=FY27E, S=FY28E; BS/Adv Analysis one col earlier; Yields/Resource Costs/Asset Quality T,U). Backup of pre-update file in `_backup/`. Edited via Excel COM (kvb.py/apply.py/final.py in session scratchpad), not openpyxl.

Gotchas:
- Interest on advances = CLOSING net advances x Yields!R7 (Adv Analysis!Q78), so the yield input (9.39%) is ~65bp below the reported ~10.05% avg yield. NIM row (Yields!14) uses simple opening/closing averages, prints 4.35% FY27E / 4.17% FY28E; that basis runs ~10bp above reported NIM (Q1/Q2 both ~4.35% vs 4.26%), so ~4.25%/~4.07% reported-basis. Always quote model NIM with that caveat; note/model must tie (credit cost row: 0.34%/0.43%).
- Borrowings used to be a deficit plug (exploded to Rs 43k mn) -> now hardcoded BS!P38/Q38; borrowing interest rate + "other interest" were over-forecast vs FY26 actual (Rs 2.1k mn total) -> cut.
- Q2FY27 actuals NOT yet in Qtrly tab at time of update (only Q1FY27); FY27E calibrated to H1 actuals + H2 forecast. Added sheet "Q2FY27 Guidance Map" mapping every guidance item to its driver.
- Guidance Q2FY27 (15-Oct-26): credit growth 18-20% (YTD 13%), NIM 4%+ (Q2 4.26%), ROA >2%, slippage <1%, GNPA <1.5%, NNPA <1%, C/I <45% next 2 qtrs, 50 branches, jewel loans cap 35% adv, LCR 115-120%. Bancassurance commission risk 60-70%; write-off recoveries only 0.21%; ECL buffer 1.65% of advances.
- Result: FY27E PAT ~Rs 31.1k mn (ROA ~2.1%), FY28E ~33.4k mn (~2.0%). FY28 values (16% growth, NIM ~4.05%, 30 branches, credit cost ~0.43%) are house assumptions, not guided.
- Pre-existing #REF!/#DIV/0! in Ratios B79 and rows 184-186 (not caused by update).

- Result PDF initially mis-filed (was South Indian Bank's); correct KVB file `Karur Vysya  Bank Q2FY27 Result.pdf` (scanned, Rs lakhs, P&L on PDF p4) now in folder. Qtrly col AV (Q2FY27) verified line-by-line against it: interest breakdown, expenses, provisions, tax, PAT all tie exactly; H1 ties to PPT. First Cut still points at Q1FY27 (AQ/AT/AU) - not rolled.- Result update note (Can Fin RU format reused for banks): saved as 'Karur Vysya Bank Q2FY27 RU 16-10-2026.docx' in the KVB folder, built by cloning Can Fin RU docx styles (asterisk-wrapped title/CMP/intro/valuation, bold section headings, bold key figures, Regards/Prashant Kumar/Sunidhi Research). Bank sections: growth -> NIM -> other income & costs (incl bancassurance) -> asset quality -> capital -> valuation w/ guidance vs model. Target price left '[to be confirmed]' because model share count (BS!O7:Q7 x1.2) is overstated; EPS/ABV/P/E in the note use 966.7 mn shares; CMP 345 from model Ratios tab.
- 2026-10-16 user-directed reset: model NIM row 4.20%/4.05% (Yields R7/S7 = 9.22%/9.26%), opex stepped up (PL R50/S50 x1.0855/x1.085, R53/S53 x0.966/x1.065) -> opex 31.9k/35.3k mn, PAT 29.3k/31.5k mn, ROA 2.00%/1.86%, ROE 19.0%/17.3%. RU note (v2.docx) and morning speech still carry the OLD numbers (PAT 31.1/33.4, ROA 2.1/2.0) - user said to revisit write-ups later.
- 2026-10-16 user edits kept (live, unsaved when read): BS!P76/Q76 debentures&bonds % avg deposits 0.02->0.01 (user said 'P72' but P72/Q72 still 0.21), BS!R70 -> =Qtrly!AV67. Resulting PAT 29.0/30.7bn, NIM 4.19/4.03, ROA 1.99/1.84, ROE 18.8/17.0. Never overwrite; re-read live file before any edit. Model rebuilt from backup 2026-10-16 (dead external link + 1,027 dead [1]!gohome buttons stripped).
- 2026-10-16 user asked RoE FY27 19.5%/FY28 18.0% by raising non-interest income: PL!R40/S40 (misc income % avg assets) = 0.468%/0.520% -> non-int income 19.35bn/22.54bn, PAT 30.2/33.0bn, ROA 2.07/1.97, C/I 41.7/41.3, NIM unchanged 4.19/4.03. Saved via live Excel session (user edits P76/Q76/R70 preserved).
