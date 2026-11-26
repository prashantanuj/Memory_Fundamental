---
name: ltf-finance-model-notes
description: Company-specific gotchas for the L&T Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 1410eed5-03ef-4c3f-bccf-3d9764ffcb2d
  modified: 2026-11-26T05:37:54.513Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G); model now at
`D:\AI Work\NBFCs Model\L&T Finance Ltd\Financial Model\` (old path below is stale). Source: Q2FY27
deck. Fixed from each quarter's own deck: Q3FY26 consolidated GS3 was 3.02% (that is ECL / gross
loans) -> 3.19%; filled consol GS3/NS3/PCR, WACB, published borrowings and distribution points for
Q1FY26-Q1FY27. Q2FY27: consol PAT 975 Cr, book 1,36,635, NIM 8.88%, credit cost 2.46%, RoA 2.60%,
RoE 13.56%, retail GS3 2.43%, CRAR 18.67% (Tier II raise + CGTMSE lower SME risk weights), WACB
6.95%. Deck page 25 mislabels the Q1FY27 distribution column as "Q1 FY26". Transcript is in the
Q2FY27 transcript folder. Do NOT rerun `_quarterly_build/co_*` for LTF.
**Same day: FY27E-30E re-projected** (standalone) from H1FY27 results + 16-Oct call + `Q2FY27
Guidance Map` tab. PAT 4,157 / 5,142 / 6,234 / 7,554 Cr (earlier 4,014 / 4,964 / 5,900 / 7,064);
EPS 16.6 / 20.5; RoA 2.62 -> 2.76%; RoE 14.1 -> 17.6%; CRAR 18.1 -> 16.7%; D/E 4.5 -> 5.3x.
Drivers cols F..I: BS r50-56 (+F7 shares 250.64); Segment Profile r22 yield, r39-44 CoF; PL
r81-89; Asset Quality r6/7/15-17; Capital Adequacy r22/23 (RWA 0.85x); Disbursement-AUM C..F
r10/15. Consolidated PAT memo now = standalone x1.0. H1 FV losses sit in non-interest income.
**Same day: concall takeaways (2 pages) + RU one-pager (1,049 words) written** in
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\L&T Finance Ltd\`; Ratios!B3 = 283.95
(25-Nov close). FY27E/28E ABV 119.7 / 135.0, P/ABV 2.4x / 2.1x. Screener company id 1850.

L&T Finance Ltd (NSE LTF / BSE 533519) model lives at `D:\AI Work\NBFCs\L&T Finance Ltd\Financial Model\` — `build_ltf_model.py` + `LTF_Financial_Data_Extract.md` + `L&T Finance - Financial Model.xlsx`. Built 05-Sep-2026 following [[nbfc-financial-model-workflow]]. FY23A-FY26A audited standalone (merged Ind-AS) + FY27E-FY30E forecast.

Gotchas:
- **THE 2024 MERGER is the whole story.** L&T Finance Holdings Ltd amalgamated its operating subs — L&T Finance Ltd + L&T Infra Credit Ltd + L&T MF Trustee Ltd — into itself, **appointed date 01-Apr-2023**, effective FY25, renamed itself **"L&T Finance Limited"**, fresh RBI CoR 29-Apr-2024. **AR24's primary statements present FY23 as a *restated merged* comparative** ("Refer note 55"), so FY23A-FY26A P&L/BS are all on one consistent audited **merged standalone** classification (FY24 cross-ties to the rupee between AR24 and AR25). BUT the **RBI regulatory disclosures were NOT restated for FY23** — AR24 shows FY23 standalone CRAR as **98.89%** (the old holding-co) — so **FY23A merged-basis CRAR does not exist; the model uses a flagged ~24% estimate** (Tier I ~22%). CRAR FY24A 22.84% / FY25A 22.27% / FY26A 18.34% are real [AR26 Note 52.1 p.296].
- **Model is built STANDALONE (merged), unlike the deck.** All LTF investor communication ("Lakshya" scorecard, RoA/RoE/GS3/NS3/PCR/CRAR) is **CONSOLIDATED** and runs FY22→FY26 unbroken. Post-merger consol ≈ standalone; standalone PAT is ~4% ABOVE consol (FY26 3,100 vs 2,981 attributable) — the gap is intra-group **dividend income from subsidiaries** (Rs 150 Cr FY26, Rs 191 Cr FY23) eliminated on consolidation. Consol is memo-only (PL rows 65-66, Quarterly tab, Exec Summary).
- **Single Ind-AS 108 segment** ("financing") on standalone — no segment P&L. Segment Profile tab is a Muthoot-style product-mix + blended-yield + instrument-CoF build, NOT a segment P&L. Product/AUM detail (RBF/Farm/2W/PL/HL+LAP/SME/Gold/Wholesale) is consolidated company MIS only; FY23A/FY24A product cut not comparable (pre-merger) so those cols left blank.
- **"Net loss on derecognition of financial instruments under amortised cost"** (Rs 360/458/275/562 Cr FY23-26) is a real P&L expense line = the cost of assignment/co-lending/securitisation sell-downs + ARC transfers of the wholesale book. Model GROUPS it with Impairment into "Total Credit Cost" (PL row 42) since it's economically de-risking cost. On the amortised-cost base the model credit cost runs ~3-4% vs the company's ~2.5% consolidated figure (different denominator + numerator scope).
- **"Net gain/(loss) on FV changes" flips sign**: LOSS Rs 495/365 Cr FY23/FY24 (wholesale book was FVTPL, marked down), GAIN Rs 172/51 Cr FY25/FY26. Model line 15 is a single net line that can be negative.
- **BS Loans splits amortised-cost vs FVTPL.** FVTPL loan block = legacy wholesale/infra/RE book running off: Rs 17,057 Cr FY23 → Rs 1,772 Cr FY26 (consol wholesale book only Rs 2,220 Cr Mar-26). Asset Quality drives ratios off the **amortised-cost gross** book (Rs 61,384 / 80,036 / 95,179 / 1,19,507 Cr); BS memo rows 27-31 carry the split.
- **RWA is NOT disclosed.** Capital Adequacy tab DERIVES it: RWA = (fitted ~0.86-0.88x multiplier) × Total Assets; Tier I/II absolute = reported % × derived RWA; forecast rolls Tier I = prior + PAT − Div. **Forecast CRAR drifts 18.3% → ~16.3% by FY30E** (Tier I ~15.9%) — retention (~11-12%) lags ~18-20% RWA growth even with growth moderating; an equity raise / payout cut inside the window is a real unmodelled risk (management has offshore ratings + possible FCNR(B) tap).
- **Q4FY26 ECL model refresh** [Q4FY26 PPT p.13]: moved Rs 301 Cr of Stage-3 (290) + Stage-2 (11) management overlays INTO Stage 1, subsumed Rs 125 Cr macro-prudential — **nil net P&L impact**. This is why FY26 Stage-1 coverage looks light (0.77%). FY24/FY25 ECL still carried a Rs 975 Cr / Rs 575 Cr macro-prudential overlay (Nil FY26). Audited amortised-cost-book PCR 79/79/73/68%; deck consolidated EAD-basis PCR 76/71/67%.
- **Gold Finance acquired FY26**: gold-loan business of **Paul Merchants Finance Pvt Ltd**, slump sale 09-Jun-2025, Rs 1,335 Cr book / 130 branches / Rs 712 Cr cash, **Goodwill Rs 182.39 Cr** (the FY26 BS goodwill line). Regrown to ~Rs 2,845 Cr Mar-26 / ~Rs 3,800 Cr Jun-26; +500 branches planned FY27.
- **Guidance is explicit & quantitative** ("Lakshya 2031", Q1FY27 call 13-Jul-2026): book growth 20%+ CAGR, credit cost ≤2.0%, RoA 3.0-3.2% & RoE 16-18% by FY31, interim **2.8% RoA "threshold" by Q4FY27**, cost of funds FY27 7.35-7.40%. Model FY27E RoA 2.6% / RoE 13.7% — deliberately a touch below management ambition on the ramp.
- **Dividend**: FY23 Rs 2.00 / FY24 Rs 2.50 / FY25 Rs 2.75 / FY26 Rs 2.75 (final recommended, Rs 688.71 Cr); ~22-27% payout of standalone PAT. Share count ~250 Cr (FV Rs 10), grows only on ESOPs. Promoter L&T ~66%. Rated **AAA** by CRISIL/ICRA/CARE/India Ratings. NO public deposits.
- Historical ties verified via `formulas` engine: BS Total Assets tie to the rupee all 4 years; BS CHECK = 0; PAT ties exactly (1919.87 / 2286.23 / 2617.81 / 3100.31); EPS within 0.1% (period-end vs weighted-avg shares); CRAR 24.0(est)/22.84/22.27/18.34; yield-build 100.0%, CoF-build 99.3-99.8%, ECL bottom-up 99.9-100.1%; zero Excel errors.
