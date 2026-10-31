---
name: sundaram-finance-model-notes
description: Company-specific gotchas for the Sundaram Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 97c78290-d68c-4d8d-8a91-a227453d6a82
  modified: 2026-09-04T06:24:29.840Z
---

Sundaram Finance Ltd (NSE SUNDARMFIN) model lives at `D:\AI Work\NBFCs\Sundaram Finance Ltd\Financial Model\` — `build_sfl_model.py` + `SFL_Financial_Data_Extract.md` + `Sundaram Finance - Financial Model.xlsx`. Built Sep 2026 following [[nbfc-financial-model-workflow]].

Gotchas:
- **`Sundaram Finance Ltd AR 2025.pdf` in the source folder is mis-filed** — it is actually the *Sundaram Home Finance* annual report (NHB-regulated HFC). FY25 standalone figures come from the FY25 comparative columns of AR26 instead.
- SFL is a **retail vehicle/asset-finance NBFC-D** (CV 45%, Cars 27%, Construction Equip 11%, Tractors 7%). Reports a **single segment** ("Asset Financing") standalone — no segment P&L to build.
- **No earnings-call transcript, no numeric forward guidance** — deliberately low-key. Forecast drivers are all calibrated to SFL's own FY24A–26A ratio history, flagged as modelled.
- Three overlapping receivables metrics: **Receivables Under Management** (RUM, gross managed, Rs 70,137 Cr FY26A — the AR headline), **AUM** (narrower PPT metric, Rs 59,908 Cr FY26A), **BS Loans net** (Rs 56,530 Cr). Model drives off BS Loans; Disbursement-AUM tab carries RUM/AUM as memo.
- FY24A P&L has a **+Rs 133.85 Cr exceptional gain** (sale of Sundaram Finance Holdings / TSF Investments shares; ~Rs 120 Cr post-tax); FY26A a **−Rs 74.75 Cr** new-Labour-Codes charge.
- FY26A Impairment (Rs 458 Cr, credit cost 0.85%) is elevated vs FY24/FY25 (0.71%/0.52%) — an ECL-model refinement + a State-Government-finances collections-stress year that eased in Q4FY26. Forecast normalises to ~0.65–0.75%.
- **Model ROE (~15–17%) runs below company "Return on Net Worth" (~16–18%) and "Core RoE" (~18–19%)** — SFL's net worth carries large FVOCI equity-revaluation reserves (its strategic-equity book: Sundaram Clayton / ZF etc.) that don't earn a P&L return. Company's "Core RoE" strips those out. Flagged, not forced to tie.
- Ind-AS Stage 3 GNPA ~1.5% vs RBI-IRACP GNPA ~2.1% (IRACP = whole-borrower 90-dpd; both shown).
- **CRAR is the model's key watch item**: 22.8% → 18.95% over FY23A–26A and drifting to ~19% in the forecast — thinnest cushion of the TVS/Chennai NBFC cluster. Tier II is shrinking (old sub-debt amortising out of eligibility). A payout cut or capital raise becomes live if growth sustains >15%.
- Consolidated is memo-only: consolidation basis changed FY24→FY26 (Royal Sundaram General Insurance moved from consolidated-subsidiary-with-NCI to equity-method JV).
- Historical ties verified via `formulas` engine: Total Income, Total Revenue from Operations, EPS, CRAR all match filings exactly; Cost-to-Income 28.7% ≈ company 28.71%; BS CHECK = 0.00 every year; zero Excel errors.
