---
name: tata-capital-model-notes
description: "Company-specific gotchas for the Tata Capital Ltd 9-tab NBFC model (two mergers, CIC->NBFC-UL, IPO, standalone-primary despite big TCHFL sub)"
metadata: 
  node_type: memory
  type: project
  originSessionId: de984201-47cd-4f8d-8ce0-c57d442813e8
  modified: 2026-11-26T10:28:46.654Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G, now 6 quarters); model now at
`D:\AI Work\NBFCs Model\Tata Capital Ltd\Financial Model\` (old path below is stale). Latest
re-statements applied (Q2FY26 PBT 1,504 and TCHFL lines; Q3FY26 TCHFL; Mar-26 other fin assets
12,872 / liabilities 7,499 / total assets 290,583). Fixed: AUM-per-customer row unit error (showed
316,748 for Rs '000 317); row 83 relabelled - it is NOT unsecured retail (company: 10.4% of net AUM
Sep-26). Excl-Motor-Finance P&L is not published for FY27 quarters (rows 95-100 n.d.). Q2FY27:
consol PAT 1,660 (+51% YoY), net AUM 3,08,030 (+26%), GNPA 1.9% / NNPA 0.8%, Motor Finance GNPA
8.7%, credit cost 0.9%, CRAR 17.3%, D/E 5.5x. Q2FY27 transcript is in the Q2 transcript folder.
Do NOT rerun `build_tatacap_model.py` or the old `_quarterly_build` script.
**Same day: FY27E-30E re-projected** (standalone) from H1FY27 + Q2FY27 (27-Oct) call +
`Q2FY27 Guidance Map` tab. PAT 4,633 / 6,085 / 7,639 / 9,169 Cr (earlier 4,205 / 5,397 / 6,873 /
8,580); EPS 10.91 / 13.69; RoA 2.01 -> 2.26%; RoE 11.2 -> 13.7%; CRAR 17.2 / 18.2 / 17.2 / 16.6%;
loans +25/23/20/18%. Rs 7,000 Cr raise MOVED FY29E -> FY28E (call: raise in 2H FY28; amount/price
Rs 350 are placeholders). Dividend cells were EMPTY though notes said 10% FY28E-30E - entered.
Drivers cols F..I: BS r35-42; Segment Profile r8, r16-19; PL r14/16/18/20, r69, r80-83; Asset
Quality r7, r19, r29; Capital Adequacy r14. Cash is the plug - multiples solved to keep ~Rs
2,000-3,000 Cr. Ratios!B3 CMP 360 stale.
**Same day: concall takeaways + RU note written** to
`Result Update NBFC\Q2FY27 Result Update\Tata Capital Ltd\` (CMP Rs 351.60, 25-Nov close, set in
Ratios!B3; table standalone, narrative leads with consolidated). Deck gives Tier I 14.7% while the
call calls the same figure CET1 - notes use the deck. Stage-3 cover answer on the call (ageing/mix,
PL/BL) is separate from the SME screen-tightening answer.
Status file refreshed the same day (31 of 31 NBFCs worked); nothing pending for Q2FY27.

Built the Tata Capital Ltd model 09-Sep-2026 under `D:\AI Work\NBFCs\Tata Capital Ltd\Financial Model\`
(`build_tatacap_model.py` + `TATACAP_Financial_Data_Extract.md` + `Tata Capital Ltd - Financial Model.xlsx`),
house 9-tab pattern (see [[nbfc-financial-model-workflow]]). NSE TATACAP / BSE 544574, listed 13-Oct-2025.

**TWO mergers reshape the columns (Piramal-class, see [[piramal-finance-model-notes]]):**
- **TCFSL + TCCL -> TCL** (common control, pooling): TCL was a Core Investment Company (CIC) holding
  company until this; the operating NBFC was Tata Capital Financial Services Ltd. Appointed 1-Apr-2023,
  effective 1-Jan-2024. TCL became NBFC-ICC / **Upper Layer**. **FY23 P&L/BS restated; RBI disclosures
  (CRAR, stage-wise AQ) NOT restated** - FY23 CRAR shows 64.34% (CIC parent), FY23 stage-1 gross only
  Rs 453.72 Cr. So **column B (FY23A) = P&L/BS real, asset-quality & capital-adequacy rows deliberately
  n/a/blank** (flagged, not fabricated).
- **TMFL -> TCL** (Tata Motors Finance, NOT common control, Ind AS 103 acquisition): Board 4-Jun-2024,
  appointed 1-Apr-2024, effective 8-May-2025. Swap 37:100 -> 18.39 Cr TCL shares to TMF Holdings.
  Prior periods NOT restated -> **FY24A -> FY25A is a BASIS CHANGE** (~Rs 30-35k Cr stressed CV/PV book +
  front-loaded ECL enter FY25A: standalone credit cost spikes to ~2.3%, GNPA 1.71% -> 2.33%). Acquired
  loans at fair value (Ind AS 103) but LMS at original carrying value, so extra write-offs (Rs 470.64 Cr
  FY26, Rs 619.42 Cr FY25) run against the FV adjustment, "outside" the P&L impairment line.
- **IPO Oct-2025**: fresh 21.0 Cr sh @ Rs 326 (Rs 6,846 Cr primary), total issue Rs 15,512 Cr,
  RBI-mandated NBFC-UL listing. Plus Jul-2025 rights 5.11 Cr sh @ Rs 343. FY26 share count +44.49 Cr
  (period-end 424.49 Cr vs FY26 wtd-avg 411.99). First-ever dividend FY26A Re 0.57/sh (~7.6% payout);
  NIL FY23-25.

**Modelling basis = STANDALONE** (house default - NOT an Aptus/Piramal consolidated exception).
Rationale: TCL standalone is the RBI-regulated NBFC-UL, a complete large NBFC with 4 yrs of audited
standalone detail (~63% of consol AUM, ~66% of consol PAT FY26). The ~100% sub **Tata Capital Housing
Finance (TCHFL)** is a memo. **Every investor-PPT headline KPI is CONSOLIDATED** - flagged throughout
where it diverges (standalone GNPA ~2.6% vs consol 2.03%; "1.5%/0.5% ex-Motor Finance"). TCL has 3
Ind-AS 108 segments (Financing ~96%, Investment, Others) - modeled as effectively single-segment.

**Other gotchas / build choices:**
- FY25A appears on two bases: AR2025 (as reported) and AR2026 (restated post-TMFL PPA). Model uses
  **AR2026** figures for FY25A (Total Assets 1,80,091.94 not 1,80,237.27; CRAR 16.80% not 16.91%).
- BS "Other Equity" row bundles reported Other Equity + "Shares pending for issuance" (FY25A Rs 4,162.76
  Cr TMFL consideration) + "Instruments entirely equity in nature" (PDI: FY25A 1,808 / FY26A 1,203) so
  Net Worth ties to reported Total Equity. Other Liabilities and Other Assets bundles tie to the rupee.
- Cash & Bank is the BS plug; borrowings multiple had to be lifted to ~0.90-0.91x net advances (initial
  0.83-0.87x drove cash negative) - Tata Capital retains ~all earnings so NW balloons and RoAE only
  reaches ~13% by FY30E (vs consol 17-18% guidance - the flagged standalone gap).
- Segment Profile: blended-yield build (drives PL Interest Income) calibrated to audited II
  (FY26A ~11.9% on avg gross); 4-bucket instrument CoF build (Debt-sec / Bank+WCDL / ECB-foreign /
  Sub+Perp) reproduces audited finance costs to 99.9-100.1%. Foreign borrowings ~16% standalone
  (12.6% consol per Q1FY27 call).
- Capital Adequacy: RWA back-solved from disclosed ratios (Tier I capital / Tier I%): FY24 1,20,237 /
  FY25 1,70,037 / FY26 2,02,629 Cr (~95-98% of Total Assets). Modeled **one Rs 7,000 Cr equity raise in
  FY29E** (guidance: "well capitalised till June-September 2028"); CRAR eases to ~17% pre-raise then
  ~18.7%. Management targets 200-250 bps above the mandated CET-1 minimum.
- Quarterly tab = consolidated, only **5 quarters** (Q1FY26-Q1FY27) - TMFL merger effective 8-May-2025
  makes earlier quarters non-comparable.
- **Explicit FY28 guidance slide** [Q1FY27 PPT p.41, consolidated incl. MF]: AUM CAGR 23-25%, PAT CAGR
  >30%, RoA 2.5-2.7%, RoE 17-18%, Cost-to-Income 33-34%, Credit cost <1.0%, Net NPA <1.0%. FY27 call:
  CoF +8-10 bps, NIM +~10 bps, 2/3 of RoA delta from margin / 1/3 from opex leverage, consol D/E ->
  6.2-6.3x (housing 7.2-7.3x, NBFC 5.5-5.6x).
- Not modelled (TCHFL / small): Yogloans gold-loan acquisition (~88.6%, up to Rs 318 Cr + Rs 93 Cr
  infusion; ->Rs 4,000 Cr book / +500 branches in 2.5-3 yrs) and the FY27 micro-housing +100% push.
- PDFs: AR2025 (21 MB, image-heavy) cached slowly with pdfplumber; PPT text interleaves a "COLOR
  PALETTE" sidebar - verify numbers against the tabular pages.
