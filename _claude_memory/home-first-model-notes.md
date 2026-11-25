---
name: home-first-model-notes
description: "Home First Finance model (built 25-Nov-2026) - location, key-based builder, source gotchas, FY27E-30E outputs and judgements"
metadata:
  node_type: memory
  type: project
  originSessionId: 3bd6c1ea-e5f2-4709-b8c7-20c310f423a4
  modified: 2026-11-25T05:17:26.685Z
---

Model at `D:\AI Work\NBFCs Model\Home First Finance Company India Ltd\Financial Model\`:
`build_homefirst_model.py` + `HOMEFIRST_Financial_Data_Extract.md` + `Home First Finance - Financial Model.xlsx`.
Built 25-Nov-2026 (references Aadhar / Aavas / Northern Arc); 9 house tabs + 'Q2FY27 Guidance Map';
already rebased to H1FY27 + Q2FY27 call. Standalone only (no subsidiary), FV Rs 2, source units Rs mn.

**How the builder differs (reuse for the next new NBFC):** rows addressed by KEY with `[key]`, `[key@p]`,
`[SHEETCODE!key]` formula templates resolved after layout (no hard-coded row numbers); FY22A memo sits in col K;
Quarterly is formula-driven (6 quarters + QoQ/YoY/H1) per [[nbfc-quarterly-deep-rebuild]]. After openpyxl build,
recalc + save via Excel COM (DispatchEx) so cached values exist.

**Gotchas**
- Quarterly result PDFs are scans (read P&L pages as images); PPT text extracts well and gives quarter-end BS + stage table every quarter.
- FY23A uses AR2024 restated BS. FY24 CRAR 39.48% as reported (AR2025 restates 38.63%).
- Insurance commission split only FY25A/26A; draft insurance-distribution circular is the main FY28E swing (mgmt: ~35 bp RoA hit; model 55% commission haircut).
- Opex / credit-cost drivers are on loans (not assets) to avoid circularity with the cash plug; guided metrics shown as outputs.

**Outputs (Rs Cr):** PAT FY27E 694 / FY28E 817 / FY29E 982 / FY30E 1,178; AUM FY27E 20,085; RoE 14.8% -> 16.0%;
CRAR 38.7% -> 31.5%, no raise. FY28E RoE ~15.0% sits below the 16% exit target (flagged). CMP Rs 1,024 (NSE close
24-Nov-2026). Spread FY27E 5.33% model basis vs 5.0-5.25% guide. Not yet added to [[nbfc-valuation-screener]].
Latest paths per [[document-locations-updated]].

Q2FY27 concall takeaways written 25-Nov-2026 (2 pages, Aavas Q2FY27 docx used as the layout template):
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Home First Finance Company India Ltd\Home First Finance Q2FY27 Concall Key Takeaways.docx`.
Bloomberg transcript misprints co-lending as "1.28 crore"; the deck figure is Rs 18 mn.

Q2FY27 RU write-up written 25-Nov-2026 (1 page, Aavas RU docx as template):
`...\Home First Finance Company India Ltd\Home First Finance_Q2FY27RU_write up.docx`. Priced at Rs 1,024 (NSE close
24-Nov-2026): 2.2x / 1.9x FY27E / FY28E ABV; no rating or target price (left for the user, as on peer notes).
Model Ratios!B3 set to 1,024 on 25-Nov-2026 via the user's open Excel instance (COM, only because wb.Saved was True).

**25-Nov-2026 later:** RU write-up topped up to a full page (six sections, ~1,080 words, 94% fill) per [[feedback-writeup-style-rules]].
