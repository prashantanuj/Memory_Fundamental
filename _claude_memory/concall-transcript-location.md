---
name: concall-transcript-location
description: Where concall transcripts for banks/NBFCs live, organised by quarter (D:\AI Work\Con Call Transcript)
metadata:
  type: reference
---

Concall transcripts for all banks/NBFCs are filed quarter-wise under `D:\AI Work\Con Call Transcript\<QxFYyy> Con Call Transcript(s)\` (e.g. `Q2FY27 Con Call Transcripts`, also Q1FY27, Q4FY26, Q3FY26). Files are Bloomberg PDFs named `<Company> Ltd Earnings Call <yyyymmdd> ....pdf.pdf` plus an `... Earnings Call Summary.pdf`; some are .docx. Look here FIRST before asking the user for a transcript (the per-company result folder under `Q2FY27 Result Update\<Bank>` usually has only model, PPT, result PDF). Confirmed by user 2026-11-15; the older `Result Update\Con Call Transcript` and `Result Update NBFC\Concall Transcript` paths are obsolete.

**How to apply:** for any concall takeaway/one-pager request, glob this folder for the company name, then cross-check numbers against the investor PPT. See [[one-pager-note-format]], [[nbfc-concall-transcript-location]].

**Update 27-Nov-2026 (folder arrangement):** `D:\AI Work\Result Update NBFC` was merged into `D:\AI Work\Result Update\<Q> Result Update\NBFCs\<Company>\` (company folder names now match `Banks Investor Presentation & Results\<Q>`), and the NBFC model status docx sits in `Result Update\<Q> Result Update\`. Save all NBFC write-ups and concall notes there. See [[ai-work-folder-arrangement]].
