---
name: hdb-financial-services-model-notes
description: "HDB Financial Services (HDFC Bank NBFC sub, IPO Jul-2025) 9-tab model — company-specific gotchas, built Oct 2026 under D:\\AI Work\\NBFCs\\HDB Financial Services Ltd\\Financial Model"
metadata:
  node_type: memory
  type: project
  originSessionId: fbb8684e-5d30-41db-ac63-6f50511522d3
  modified: 2026-10-15T06:18:37.422Z
---

Built 15-Oct-2026: `build_hdb_model.py` + `HDB_Financial_Data_Extract.md` + `HDB Financial Services - Financial Model.xlsx` (house 9-tab pattern, see [[nbfc-financial-model-workflow]]). Verified via Excel COM: BS CHECK = 0 all years, zero error cells, yield/CoF calibration 100%, deck lending PPOP ties, CRAR ties.

Gotchas:
- Reports in Rs Crore (no /100). Standalone == whole entity (no subsidiary; AR2025 "consolidated" identical). FV Rs 10, no split. 74% owned by HDFC Bank; RBI NBFC-UL; non-deposit-taking; AAA.
- "Sale of services" (Rs 1,224 Cr FY26) is the captive BPO arm for HDFC Bank — pass-through revenue inside statutory NTI/opex, net margin only ~Rs 81 Cr. Investor deck's "Lending" P&L strips it; PL rows 32-35 reconcile (model lending PPOP ties to deck).
- New Labour Codes Rs 61 Cr inside FY26 employee cost (no exceptional line).
- AR2026 re-presents FY25 BS comparatives (debt securities 41,373 vs 39,465 in AR2025) — use AR2026 for FY25.
- Capital adequacy: only % disclosed → Tier I derived = closing perpetual debt ÷ "PDI as % of Tier I"; RWA = Tier I ÷ Tier-I%. CRAR 21.4% Mar-26 post Rs 2,500 Cr primary IPO.
- ECL ~3.3% of book, so Asset Quality uses TRUE gross advances (BS loans + ECL), a deviation from the net-proxy of low-ECL models. Write-offs huge every year (Rs 1.8-2.5k Cr).
- 3-instrument CoF build (debt securities, borrowings-other back-solved, sub liabs).
- NO management guidance / transcript in the folder → forecast is analyst-calibrated to H1FY27 run-rate; flagged on Ratios + Exec Summary. FY27E PAT ~Rs 3,195 Cr, ROAE 14.5%→16.5% FY30E.
- Ratios!B3 CMP default = IPO price Rs 740 (placeholder).
- Python file-dump tip: AR PDFs (300+ pages) take ~10 min to pdfplumber-dump in the background; read statements via targeted page numbers.

- Quarterly tab (Oct 2026): deep 6-quarter (Q1FY26-Q2FY27) formula tab, ~410 rows, built by `_quarterly_build/co_hdb.py` with `QN=6` (qbuild.py/blocks.py generalised to N quarters via env var QN; default 5 unchanged). build_hdb_model.py now leaves a Quarterly placeholder — ALWAYS re-run `QN=6 python -I co_hdb.py` after it. Result PDFs (Rs Mn, OCR-noisy: trust computed subtotals/check rows) give statutory P&L, Ind AS 108 segment table (quarterly total assets/equity!), Reg-52 net worth/D-E/LCR, half-yearly BS+CF; decks give lending P&L, stages, vertical/product book, funding pies, ALM. Dec-25 product table and Jun/Dec BS are not published (n.d.). Jun-25 segment 'Unallocated' has OCR stray digit (fixed). Deck borrowings series was restated upward vs filed BS.

- Feedback (Oct 2026): in a company's model, never name OTHER NBFCs (no "Northern Arc flow", "companion models" etc.) — only the company itself; and don't show the same P&L twice (statutory + deck): keep one statutory income statement in NII-first flow, derive the "lending ex-BPO" view as a short block, drop reported-vs-computed duplicates. Quarterly tab now ~372 rows, 9 sections.
