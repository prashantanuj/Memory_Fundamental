---
name: excel-live-model-row-insertion-technique
description: "Technique for inserting/restructuring rows in the middle of a live, heavily-cross-referenced Excel model tab — openpyxl's insert_rows() does not adjust formulas, so use uniform-shift regex remapping instead"
metadata:
  node_type: memory
  type: feedback
  originSessionId: fb0bd404-dc19-4d7e-b64b-567f06110236
  modified: 2026-09-26T05:15:03.270Z
---

openpyxl's `ws.insert_rows()` does NOT rewrite any formula text — it only moves cell objects. On a financial model where dozens of OTHER tabs hold formulas referencing the tab being restructured (e.g. `='BS'!B21`, `=+'JCL-BS'!B20*10`), a naive insert_rows call breaks every one of those references silently (they keep pointing at the old row numbers, which now hold different data) — this is a documented openpyxl limitation, not a bug to work around with a different call.

**Why:** Needed on the [[jio-financial-services-jcl-model-notes]] JFSL model when the user asked to restructure the BS and JCL-BS tabs to match an ICICI Bank model's detailed equity layout (see [[icici-bank-model-equity-detail-pattern]]) — inserting ~26 new rows at the top of each tab, with 432 pre-existing cross-sheet formulas across 19 tabs pointing into them.

**The working technique:**
1. First inventory EVERY cross-sheet formula in the workbook that references the tab(s) being restructured (scan every cell's formula string for the sheet name/prefix), to see exactly which rows are depended upon externally before touching anything.
2. If the insertion happens at/near the TOP of the tab (before essentially all of its content), the shift is uniform: every row R >= the insertion point maps to R + N (N = rows inserted), for BOTH same-sheet bare references (formula lives in the tab itself) AND cross-sheet references from every other tab. This uniformity is what makes the problem tractable — one remap function handles everything, no per-formula reasoning needed.
3. Write a single regex (`(?:'[^']+'!|[A-Za-z_]\w*!)?\$?[A-Za-z]{1,3}\$?\d+`) that finds every cell reference in a formula string, resolves its target sheet (explicit prefix, else "current sheet"), and rewrites the row number via the remap function — leaving references to any OTHER, unaffected sheet completely untouched.
4. Handle rows that get "replaced" rather than "shifted" (e.g. an old 3-row equity summary redesigned into a 28-row detailed block) as explicit special cases in the remap function (old row X → new row Y, not X+N) — enumerate every external formula touching those specific old rows FIRST, since one or two may need a genuinely different formula SHAPE, not just a renumbered target (e.g. an old single cell that combined two concepts may need to become a two-cell sum expression on the new layout — hand-patch those specific cells separately, before running the generic pass, and exclude them from it).
5. Apply the remap pass to formula TEXT first (in place, cells still at old positions), THEN physically relocate cell data (value, font, number format, alignment, fill, border, row height) from old row to new row via snapshot → clear → write-back. Critically, CLEAR the entire old row range up to the sheet's TRUE original max_row, not just the range you intend to relocate — otherwise stale content past your assumed cutoff (e.g. a superseded memo block appended in an earlier session) silently survives underneath the newly-placed content and can corrupt cells that coincidentally land in the same range.
6. Any free-text NOTE cells that cite specific row numbers in prose ("see row 21 above") need a manual find-replace pass afterward — the formula-remap regex only touches cells whose value starts with `=`.
7. Verify with the `formulas` Python package, not openpyxl `data_only=True` (see [[openpyxl-live-file-coedit-gotchas]]) — check zero error cells workbook-wide, every CHECK/tie-out row ≈ 0, and that key totals (e.g. Total Equity) match their PRE-restructure values exactly.
8. Do the whole thing on a scratch copy first, verify exhaustively, and only copy the fully-verified result over the live file at the very end — re-running the pipeline fresh from the live file's current state right before that final copy also protects against losing any manual edit the user made in Excel between turns.

**Sharp edge hit while doing this:** a hand-rolled verification helper that matches sheet names via `if sheet.upper() in key.upper()` is a substring-match bug waiting to happen — e.g. sheet name "BS" is a substring of "SUBSIDIARY PROFILE" (contains "...U**BS**IDIARY...") and of "JCL-BS", so it can silently pull the wrong sheet's value and produce a false "this is broken" alarm that costs real debugging time. Always parse the `formulas` package's solution keys (format `'[filename]SHEETNAME'!CELL`) with a regex anchored to the full sheet-name token via a capture group, never a bare substring check.
