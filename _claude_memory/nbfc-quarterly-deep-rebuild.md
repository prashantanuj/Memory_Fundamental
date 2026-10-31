---
name: nbfc-quarterly-deep-rebuild
description: "How the 'Quarterly' tab of every NBFC model in D:\\AI Work\\NBFCs was rebuilt Canfin-style (Q1FY26-Q1FY27, formulas, check rows) via a spec-driven Excel-COM builder; scripts, gotchas, gaps"
metadata:
  node_type: memory
  type: project
  originSessionId: 7affdf73-8685-417f-b81f-ba6be71830dc
  modified: 2026-10-12T07:13:58.422Z
---

Done Oct-2026: 22 of 23 NBFC models got a deep, formula-driven Quarterly tab (cols B-F = Q1FY26..Q1FY27); Northern Arc left as-is (already ~100 rows/10 qtrs) except freeze pane added. Excluded (no standard model): Canfin, PNB .xlsm, LIC HSG, Atul, Home First, Poonawalla, SBI Cards, Sammaan.

**Why:** user complained Claude-built Quarterly tabs were thin vs their own Canfin/LIC HSG tabs; wanted formulas (not just numbers), bold key lines, as many rows as possible. Also earlier asked for floating-vs-fixed rate mix rows (kept as a block at bottom via add_mix).

**How to apply (re-run / extend):**
- Builder lives in `D:\AI Work\NBFCs\_quarterly_build\` (git repo at D:\AI Work\NBFCs tracks xlsx/xlsm/py/md only): `qbuild.py` (Sheet class: sec/sub/note/inp/calc/qoq/yoy/bps, writes via Excel COM only to 'Quarterly'), `blocks.py` (stage/bs/car/mix blocks), `co_<company>.py` specs. Run `python -I co_X.py`; verify with `chk.py`. Scripts read old values from a scratchpad `backup\` dir (not in repo) and write `PATH` hardcoded.
- Formula tokens `[key]`, `[key@p]` prev col, `[key@y]` col B (YoY in F). Duplicate keys raise. Formats: n0 n1 n2 p1 p2 x2 bp g1 (no p0/x1). Inputs blue, Rs Mn shown `=x/10`; key lines shaded D9E1F2.
- Wrap qoq/yoy in IFERROR and restrict `cols=` where "n.d." text sits, else #VALUE!.
- Always freeze at B4: after opening in Excel set FreezePanes=False, ScrollRow/Column=1, select B4, FreezePanes=True. Skipping the scroll reset left 9 models frozen at ~row 20-45 (user noticed).
- Extraction: PyMuPDF `page_rows()` for tables; chart pages (funding/AUM mix) render to PNG and read visually; pdftotext unreliable; scanned result PDFs (Tata Q2FY26, Aptus-style) yield nothing.
- Commits: a294278 (last rebuild batch), a4c34b6 / b381935 (freeze fixes).

**Known gaps/caveats:** 8 models have mix block all "n.d." (nothing disclosed); Shriram Q2/Q3FY26 decks absent (n.d.); Tata Capital Jun-25/Sep-25 BS n.d.; PNB results-only; Manappuram no Q1FY26 deck; Aptus Jun-25 loan assets don't foot (used balancing 10,873 vs printed 10,824, noted on tab); Sundaram "NII" in deck is company-defined and exceeds int+lease-fin (shown as gap row); Tata borrowing-mix chart %s are whole-percent rounded; Tata implied Motor Finance P&L = consolidated minus ex-MF.

See [[nbfc-financial-model-workflow]], [[nbfc-screener-preserve-user-columns]].

Update: HDB Financial Services done with QN=6 (six quarters incl. Q2FY27) — see [[hdb-financial-services-model-notes]]. qbuild.py supports N=5 (default) or 6 via env var QN; yoy compares col F->B and G->C.
