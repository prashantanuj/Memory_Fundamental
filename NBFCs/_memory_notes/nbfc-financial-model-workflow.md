---
name: nbfc-financial-model-workflow
description: "How the user builds NBFC financial models under D:\\AI Work\\NBFCs — 9-tab openpyxl workbook + data-extract markdown, one folder per company"
metadata: 
  node_type: memory
  type: project
  originSessionId: 97c78290-d68c-4d8d-8a91-a227453d6a82
  modified: 2026-09-26T05:15:45.390Z
---

The user maintains a portfolio of Indian NBFC financial models under `D:\AI Work\NBFCs\<Company Name>\`. Each company folder holds Annual Reports, Quarterly PPTs, Quarterly Results (PDFs), and a `Financial Model\` subfolder.

**The house pattern** (established by the Northern Arc Capital and Manappuram Finance models — use these as the reference build):
- A Python build script `build_<ticker>_model.py` that regenerates the whole `.xlsx` from scratch on every run (openpyxl), plus a `<TICKER>_Financial_Data_Extract.md` documenting every hardcoded number with page-level source citations.
- 9 tabs in this order: **Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy**.
- Columns B–E = FY23A–FY26A audited actuals (hardcoded), F–I = FY27E–FY30E forecast (driven). All tabs in Rs Crore **except Ratios** which is Rs Million (×10).
- **Standalone** is the primary modelling basis; consolidated is memo-only.
- BS **Cash & Bank is the balancing plug** — a `CHECK` row must tie to exactly 0.00 for every forecast year.
- Segment Profile carries the **blended-yield build** (drives PL Interest Income) and **instrument-level cost-of-funds build** (drives PL Finance Costs), each calibrated so model ≈ audited to ~100% for the historical years (shown as a "Model / Audited ratio" memo row).
- Styling: Arial, navy `1F4E78` headers/titles, blue `0000FF` inputs, red `C00000` checks; every assumption block has an italic grey source/rationale note.
- Ratios!B3 holds a manually-entered CMP; the build script reads it back from the existing file and carries it forward so a rebuild doesn't wipe it.
- **Verify after every build** with the `formulas` Python package (`ExcelModel().loads(...).finish().calculate()`): confirm BS CHECK = 0, zero Excel error values, and historical EPS / Total Income / CRAR / Cost-to-Income tie to the filings.

**PDF extraction:** `pdftotext -layout` mangles two-column Indian financial statements — use `pdfplumber` page-by-page with `extract_text(x_tolerance=1.5, layout=True)` and a UTF-8 stdout wrapper. Annual-report financial statements + RBI-disclosure notes are the gold source; quarterly result PDFs extract badly (OCR-like) so lean on the quarterly PPTs for headline metrics.

Companies with a completed model as of Sep 2026: Manappuram, Northern Arc Capital, Capri Global, Sundaram Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance, L&T Finance, Aditya Birla Capital, Mahindra & Mahindra Financial Services, IIFL Finance, India Shelter Finance, Aadhar Housing Finance, Aptus Value Housing Finance, Aavas Financiers, Piramal Finance, Bajaj Housing Finance, Five-Star Business Finance, Tata Capital (see [[tata-capital-model-notes]]), CreditAccess Grameen (see [[creditaccess-grameen-model-notes]]). Folders also exist (data only) for Sammaan, Shriram, Home First, Poonawalla.

Note: the standalone-primary rule has TWO deliberate exceptions so far — **Aptus** (see [[aptus-value-housing-model-notes]]) because its 100% NBFC subsidiary is ~29% of group PAT and all guidance is consolidated; and **Piramal Finance** (see [[piramal-finance-model-notes]]) because a 2024-25 reverse-acquisition merger (PEL into PFL) means the surviving entity's "standalone" is itself a continuation of PEL-consolidated, and every KPI / guidance figure is consolidated.

See [[sundaram-finance-model-notes]], [[muthoot-finance-model-notes]], [[bajaj-finance-model-notes]], [[bajaj-housing-finance-model-notes]], [[cholamandalam-finance-model-notes]], [[pnb-housing-finance-model-notes]], [[ltf-finance-model-notes]], [[aditya-birla-capital-model-notes]], [[mmfsl-model-notes]], [[iifl-finance-model-notes]], [[india-shelter-model-notes]], [[aadhar-housing-finance-model-notes]] and [[aavas-financiers-model-notes]] for company-specific gotchas.

If the user asks for a **detailed equity/reserves breakdown "like a bank model"** on any BS tab, use the [[icici-bank-model-equity-detail-pattern]] template (exact row order + Ind-AS mapping guidance). If that detail needs to sit at the TOP of an existing tab (pushing everything else down) on a LIVE file with cross-sheet references, see [[excel-live-model-row-insertion-technique]] rather than a naive openpyxl `insert_rows()`.
