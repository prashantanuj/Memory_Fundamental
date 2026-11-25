---
name: poonawalla-fincorp-model-notes
description: "Poonawalla Fincorp model (built 25-Nov-2026) - location, source gotchas, FY27E-30E judgements and outputs"
metadata:
  node_type: memory
  type: project
  originSessionId: d5be506e-cc13-4a08-adf7-86904608b3df
  modified: 2026-11-25T06:20:50.354Z
---

Model at `D:\AI Work\NBFCs Model\Poonawalla Fincorp Ltd\Financial Model\`:
`build_poonawalla_model.py` + `POONAWALLA_Financial_Data_Extract.md` + `Poonawalla Fincorp - Financial Model.xlsx`.
Built 25-Nov-2026 reusing the key-based builder of [[home-first-model-notes]]; builder now recalculates via Excel COM
itself. 9 house tabs + 'Q2FY27 Guidance Map'. Standalone, Rs Cr source units, FV Rs 2.

**Gotchas**
- AR2026 restates FY25A (total assets 34,893.98 vs 34,979.26 first reported); FY24A has Rs 1,221 Cr net exceptional
  (subsidiary-sale gain less legacy provision); FY25A loss; FY23A impairment is a net write-back.
- Rupee Tier I / RWA not disclosed: derived (PDI % cross-check works). FY25A-26A disbursements not disclosed.
- Q4FY26 results PDF is a scan; take Q4 from the Q1FY27 results comparative column.
- Product-group definitions were redrawn over FY23-26.

**Judgements:** AUM +44/36/31/26% FY27E-30E; raises Rs 3,000 Cr FY28E and FY29E (house, CRAR else <15% by FY29E);
40% insurance-commission haircut FY28E; RoAA ~2.9% FY29E-30E, deliberately just below the 3.0-3.5% June-2028 exit guide.

**Outputs (Rs Cr):** PAT FY27E 1,595 / FY28E 2,671 / FY29E 4,010 / FY30E 5,139; AUM FY27E 86,815; RoE 12.8% -> 17.1%.
CMP Rs 517.40 (NSE close 24-Nov-2026). Not yet added to [[nbfc-valuation-screener]]; RU note written (below). See [[document-locations-updated]].

**Concall takeaways** written 25-Nov-2026 (2 pages, Home First docx as layout template):
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Poonawalla Fincorp Ltd\Poonawalla Fincorp Q2FY27 Concall Key Takeaways.docx`.
Q2 transcript misprints: gold branches added "19" (network 460->550 = 90); credit-cost fall "25 bp" (2.40->2.19 = 21);
"ROE crossed 2%" means RoA; insurance answer says yield "14.8%" (reported 14.08%). RoA 3.0-3.5% figures are from the Q1 call.

**RU write-up** written 25-Nov-2026 (1 page, Home First RU docx as template):
`...\Poonawalla Fincorp Ltd\Poonawalla Fincorp_Q2FY27RU_write up.docx`. At Rs 517 (NSE close 24-Nov-2026): 3.2x / 2.5x
FY27E / FY28E ABV (Rs 161 / 211); no rating or target price (left for the user). Table reads Ratios tab live at build.

**25-Nov-2026 later:** RU write-up expanded to a full page (six sections, ~1,080 words, 94% fill) per [[feedback-writeup-style-rules]].
