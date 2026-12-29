---
name: hudco-model-notes
description: "HUDCO model built 29-Dec-2026 - folder, builder, EBR/DTL/fair-value gotchas, PAT 3,599/4,147 Cr FY27E/28E, Q2FY27 concall docx, open items"
metadata:
  node_type: memory
  type: project
---

Built 29-Dec-2026 following [[nbfc-financial-model-workflow]] / [[home-first-model-notes]] (key-based builder).
Only `D:\AI Work\NBFCs Model\HUDCO\Financial Model\` (`build_hudco_model.py`, extract md, xlsx) lives in the model folder. All five ARs FY22-FY26 are now filed (FY25 and FY22 added 29-Dec-2026). Source files were moved to the shared folders 29-Dec-2026: ARs in `Annual Report Banks & NBFCs\FY2x`, results/PPTs in `Banks Investor Presentation & Results\<Q>\HUDCO`, transcripts in `Con Call Transcript\<Q> Con Call Transcript(s)`.
Q2FY27 concall takeaways: `D:\AI Work\Result Update\Q2FY27 Result Update\NBFCs\HUDCO\HUDCO Q2FY27 Concall Key Takeaways.docx` (Home First docx layout, Rs Cr).

**Gotchas**
- Hindi editions share URLs with an "h" prefix (har26.pdf etc.) - use the English file (drop the "h").
- Loan book split: ex-EBR is the growth driver; Rs 20,000 Cr EBR (GoI-bond funded, ~40 bp spread) runs off FY28E-29E. Disbursements are an OUTPUT.
- FY26 net FV result -936.63 (FX-swap derivative loss) kept in non-interest income; FY26 deferred tax -1,459 (special-reserve DTL not withdrawn) distorts PAT/RoE - normalised-tax memo rows exist.
- Perpetual Rs 1,442 Cr is equity: valuation BV excludes it (102.6 vs company 109.78).
- Quarterly BS only half-yearly; Jun-26 borrowings total is an image (n.d.); Q4FY26 transcript not on the company site.
- OCR repairs: "U621.00"/"U278.95" ECL = 1,621.00/1,278.95.

**Outputs (Rs Cr):** PAT 3,599 / 4,147 / 4,595 / 5,258 FY27E-30E; loan book 200.0k FY27E; disbursements 63.9k FY27E (target 65k);
RoAA ~1.9% (guide 2.0-2.2% - conservative); CRAR 31% -> 28%, no raise; CMP 166.58 = NSE close 30-Sep-2026 (stale, refresh).
Not yet added to [[nbfc-valuation-screener]]; no RU / one-pager written.
