---
name: sundaram-finance-model-notes
description: Company-specific gotchas for the Sundaram Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 97c78290-d68c-4d8d-8a91-a227453d6a82
  modified: 2026-11-26T10:08:25.648Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G); model now at
`D:\AI Work\NBFCs Model\Sundaram Finance Ltd\Financial Model\` (old path below is stale). Source:
4-Nov results + press release ONLY - **no Q2FY27 investor presentation** in the filings folder,
on BSE (1-26 Nov) or the company investor page, and no transcript. Deck-only lines (asset /
region / funding mix, used assets, branches, collections, reported BVPS, Home Finance AUM) are
n.d.; G113 borrowings is a balance-sheet total. Fixed: consolidated PAT Q2/Q3FY26 were derived
wrongly-rounded (now 488.12 / 541.36 as filed); FY26 column RoA/RoE 3.6%/21% -> company FY
3.03%/17.5% (those rows are year-to-date); filled branches 728/748/763, collections, group AUM.
Q2FY27: PAT 475.07 (+21% YoY), AUM 65,992 (+19%), disbursements 10,355 (+28%, incl. ~Rs 469 Cr
loans bought from Sundaram Home Finance), GS3 1.84% / NS3 0.91%, CRAR 18.52%, D/E 4.36x. Do NOT
rerun `build_sfl_model.py`. **Pending:** FY27E-30E re-projection + Guidance Map (no call),
write-ups, status-file refresh.
**Same day: FY27E-30E re-projected** from H1FY27 + the 4-Nov release (no call) + `Q2FY27 Guidance
Map` tab. PAT 2,115 / 2,330 / 2,651 / 3,017 Cr (earlier 2,113 / 2,492 / 2,875 / 3,345); EPS 190.3 /
209.7; RoA 2.87 -> 2.74%; RoE 15.7 -> 15.4%; CRAR ~18.7%; loans +17/15/14/13%. Drivers cols F..I:
BS r45, r46, r49, r50; Segment Profile r15, r29-32; PL r79-89; Asset Quality r6;
Disbursement-AUM C..F r10.
**Same day: RU one-pager written** (~1,044 words, no call/deck) as
`Sundaram Finance_Q2FY27RU_write up.docx` in
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Sundaram Finance Ltd\`; Ratios!B3 = 4317.50
(25-Nov close); FY27E/28E ABV 1,246 / 1,396, P/ABV 3.5x / 3.1x (standalone, group not valued
separately); screener company id 3253. H1FY26 also had Sundaram Home Finance loan purchases
(Rs 452 Cr), so H1FY27 disbursement growth ex-purchases is ~24%. **Pending:** status file.
**Later 26-Nov: Q2FY27 deck found and saved** to the Q2FY27 filings folder. Sundaram files its
investor presentation on **NSE, not BSE** (nsearchives.nseindia.com/corporate/
SUNDARMFIN_04112026170042_Investor_Presentation_H1FY_2027.pdf); no concall transcript on either
exchange (filings show investor meetings only). **Deck then put into the model and RU note** (note
1,066 words, one page): Quarterly col G filled (only floating/fixed mix stays n.d.; funding total
59,786 from the deck; Q1FY27 Home Finance PAT restated 85.0 -> 85.2). Sep-26: AUM mix cars 24.0 /
MHCV 23.6 / retail CV 18.7 / commercial lending 16.4 (+47% YoY) / CE 10.6 / tractors 6.7; 811
branches; collections 92%. No forecast driver changed. This supersedes the "n.d." remarks above.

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
