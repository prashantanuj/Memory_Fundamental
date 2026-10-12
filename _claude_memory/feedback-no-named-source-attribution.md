---
name: feedback-no-named-source-attribution
description: "Never name/attribute a specific broker or research-report firm in any deliverable (models, data extracts, notes) — use generic sourcing language instead"
metadata:
  node_type: memory
  type: feedback
  originSessionId: fb0bd404-dc19-4d7e-b64b-567f06110236
  modified: 2026-09-25T20:15:31.994Z
---

Never name or cite a specific external research report or broker/analyst firm in any deliverable — financial models, `*_Financial_Data_Extract.md` sourcing docs, notes, or any other output. Such reports may be consulted as background reference for my own research and cross-checking assumptions, but must never appear as a named/cited source in what gets delivered.

Use generic, non-attributed language instead: "external analyst estimate", "a Q1FYxx broker/analyst update", "published external estimates", "as compiled from company disclosures", "HOUSE-SELECTED" (for judgment-call multiples/assumptions not sourced from any third party).

**Why:** User explicitly instructed, after manually deleting a Motilal-Oswal-sourced SOTP comparison section from the [[jio-financial-services-jcl-model-notes]] JFSL model: "I removed of some row of Moti comparison, dont bring in this model. Even whenever I do some other research report to refer dont put their name. It is just to refer." This is a general, durable rule — not specific to that one report or model.

**How to apply:** When building any new NBFC/financial model or its data-extract doc, if a broker/analyst report is used to sanity-check an assumption, a multiple, or a valuation framework (e.g. SOTP methodology), do NOT name the firm or cite it (no "[FirmName p.X]" style citations, no "per XYZ Securities" phrasing). Describe the resulting number/assumption as a house judgment call or generic "external estimate" instead. Also applies retroactively — if an existing model/doc is later touched for other reasons, scrub any firm-named citations found in the process.

**Confirmed this also applies to a LIVE .xlsx workbook, not just build scripts/docs.** On the JFSL model, the user later pasted a screenshot of the same kind of external report as a triangulation reference ("check there should not be a wide difference") and separately asked to scrub any remaining named references from the live file itself — a full-workbook string scan (`'MOSL' in cell.value` etc. across every sheet) found 22 cells across 8 tabs still carrying the old attribution (the live file had been built before the rule was established and never rebuilt, per [[openpyxl-live-file-coedit-gotchas]]). Rewrote each cell in place with generic language, then re-scanned to confirm zero remaining occurrences. When asked to clean an existing deliverable, always do the full-workbook/full-document scan rather than assuming earlier scrubs (of a companion script or doc) already covered it — each file has to be checked independently.
