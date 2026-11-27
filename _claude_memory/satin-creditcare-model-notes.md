---
name: satin-creditcare-model-notes
description: "Satin Creditcare Network (NBFC-MFI) work started 27-Nov-2026: source files saved, official URLs, scan/OCR caveat; model and write-up not yet built"
metadata:
  node_type: memory
  type: project
  originSessionId: 55782676-bf99-47a2-84e6-c4424492a47d
  modified: 2026-11-27T16:18:26.113Z
---

User asked 27-Nov-2026 to cover Satin Creditcare Network Ltd "from financial modeling to write up". Step 1 (downloads) is done; model and write-up not started.

Saved (company folder name `Satin Creditcare Network Ltd`):
- `Annual Report\FY22..FY26\... AR 2022..2026.pdf`
- `Banks Investor Presentation & Results\Q1FY26..Q2FY27\Satin Creditcare Network Ltd\... <Q> Result.pdf` and `... <Q> PPT.pdf`
- `Con Call Transcript\Q2FY27 Con Call Transcripts\... Q2FY27 Con Call Transcript.pdf` (exchange filing, call dated 29-Oct-2026)

Source: satincreditcare.com pages `/annual-report/`, `/investor-presentation/`, `/investor-relations-satin-creditcare/` (plain curl works). Earlier-quarter transcripts and an Analyst Meet 2026 deck (`wp-content/uploads/2026/11/SCNL_Analyst-Meet_2026.pdf`) are also there, not downloaded.

**How to apply:** Result PDFs are scans with a poor OCR text layer (e.g. "Consolirlatetl", digits/letters swapped), so check extracted numbers against rendered pages. Both standalone and consolidated statements are included. Build under `NBFCs Model\Satin Creditcare Network Ltd\Financial Model\` following [[nbfc-financial-model-workflow]]; [[creditaccess-grameen-model-notes]] is the closest NBFC-MFI peer. Add the Guidance Map tab per [[feedback-nbfc-guidance-map-tab]].
