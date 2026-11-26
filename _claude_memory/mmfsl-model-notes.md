---
name: mmfsl-model-notes
description: Company-specific gotchas for the Mahindra & Mahindra Financial Services Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 7ba6ca45-304f-47ae-a9fb-bb7afbbfc457
  modified: 2026-11-26T05:52:08.285Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G); model now at
`D:\AI Work\NBFCs Model\Mahindra & Mahindra Financial Services Ltd\Financial Model\` (old path
below is stale). Fixed: shares-outstanding row divided total equity by 2 (BVPS showed Rs 2) ->
share capital 278/2 = 139 Cr; filled Q2/Q3FY26 asset mix, stage tables, net stage 3, reported
RoA, funding base, employees. Q2FY27: PAT 882, disbursements 16,499, business assets 1,46,512,
GS3 3.42%, PCR 56.6%, credit cost 1.6% of avg assets, RoA 2.2%, CRAR 18.0% / Tier I 16.2%,
D/E 5.49x. Filings in `...\Q2FY27\Mahindra & Mahindra Financial Services Ltd\`, transcript in the
Q2FY27 transcript folder. Do NOT rerun old `_quarterly_build` script.
**Same day: FY27E-30E re-projected** from H1FY27 actuals + 21-Oct call + `Q2FY27 Guidance Map`
tab. PAT 3,770 / 4,161 / 4,809 / 5,505 Cr (earlier 3,759 / 4,320 / 4,800 / 5,337); EPS 27.1 /
29.9; RoA 2.37 -> 2.27% (two-point average flatters FY27E ~0.1pt); RoE 14.5 -> 15.7%; CRAR 17.9 ->
15.6%; D/E 5.2 -> 5.9x. MRHFL merger (appointed 1-Apr-2027) NOT modelled. Drivers cols F..I: BS
r48-55; Segment Profile r18, r34-39; PL r83-92; Asset Quality r6/7/15-17 (coverage now inputs);
Capital Adequacy r10/16; Disbursement-AUM C..F r15.
**Same day: concall takeaways (2 pages) + RU one-pager (1,050 words) written** in
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Mahindra & Mahindra Financial Services Ltd\`;
Ratios!B3 = 292.45 (25-Nov close). FY27E/28E ABV 179.6 / 196.3, P/ABV 1.6x / 1.5x. Table NII is
interest-only (company NII incl. fees is higher). Screener company id 98567.

Mahindra & Mahindra Financial Services Ltd (NSE M&MFIN / BSE 532720) model lives at `D:\AI Work\NBFCs\Mahindra & Mahindra Financial Services Ltd\Financial Model\` — `build_mmfsl_model.py` + `MMFSL_Financial_Data_Extract.md` + `Mahindra & Mahindra Financial Services - Financial Model.xlsx`. Built 06-Sep-2026 following [[nbfc-financial-model-workflow]]. FY23A-FY26A audited standalone Ind-AS + FY27E-FY30E forecast.

Gotchas:
- **Reports natively in Rs Crore** (no restatement, unlike [[muthoot-finance-model-notes]]). Ratios tab is Rs Mn (×10). Source of record: FY23/FY24 from `AR24` p.252-253 (standalone BS/P&L); FY25/FY26 from `AR26` p.284-285 + `Q4FY26 Result`. AR2025 not needed. AR page numbers: printed page = PDF page − ~101 in AR24, − ~99 in AR26; the standalone primary statements sit BEFORE the long notes section (AR24 PDF p.156, AR26 PDF p.177).
- **Deposit-taking NBFC** — BS has a separate `Deposits` (public FD) line distinct from wholesale `Borrowings` (Sundaram-style, not Muthoot-style). FY26A deposits Rs 14,196 Cr, ~12% of total debt.
- **Single Ind AS 108 segment** ("financing") — no segment P&L. Segment Profile tab = product-mix memo (PV 41% / CV&CE 20% / pre-owned 13% / tractor 12% / SME 6% of Business Assets) + blended-yield build + SIX-instrument cost-of-funds build (NCDs / Bank-FI / Fixed Deposits / Securitisation-Assignment / CP-ICD-TREPS / Offshore). Yield calibrates to 100.0%, CoF to 99.8-100.0%.
- **Two historical exceptional items** (own P&L line, own Du Pont line): FY23A Rs (54.51) Cr impairment on MIFL Sri Lanka equity stake (SL crisis; since recovered); FY26A Rs (117.33) Cr one-time new-Labour-Codes statutory impact (net of tax 87.80) + a further Rs 22.72 Cr in employee-benefits expense. [AR26 Note 33 p.335; AR24 Note 32 p.297].
- **FY26 rights issue**: 15.44 Cr shares (FV Rs 2) at Rs 194, 1:8, allotted 09-Jun-2025, Rs 2,996 Cr. Equity capital 246.98 -> 277.91 Cr; period-end shares 123.49 -> 138.955 Cr. EPS FY25/FY26 restated for the rights bonus element (weighted-avg 127.21 / 136.73 Cr). Model shows BOTH PAT/wtd-avg EPS (ties to filed 16.09/14.26/18.43/20.35) and PAT/period-end EPS.
- **"Other Expenses" in the model** = audited Other expenses + Fees and commission expense (grouped, matches the investor-deck P&L). PPOP then ties exactly to the deck: 3,752 / 4,178 / 4,765 / 6,231.
- **Asset quality**: model stage% anchored to combined Retail (incl finance lease) + SME (incl bills) audited Note-49 staging [AR24 p.324-327; AR26 p.373-375]. Combined gross S3 Rs 3,705/3,484/4,406/4,572 Cr FY23A-26A. Company reports GS3 on "Business Assets" (= Stage1+2+3 gross incl provisions ≈ AUM): ~4.5%/3.40%/3.69%/3.41%; PCR (Stage 3) 59.5/63.2/51.2/58.6. PCR DROPPED FY25 then rebuilt FY26 with ~Rs 852 Cr management overlays (635 Q3 + 217 Q4). Credit charge is ~80% write-offs (End Losses ~1,400-1,960 Cr/yr), P&L provision movement small. Ind-AS provisioning ~Rs 1,570 Cr above RBI IRACP at Mar-26.
- **Capital**: real audited Tier I / Tier II / RWA all 4 years. CRAR 22.52/18.86/18.33/18.84; Tier I% 19.87/16.39/15.25/16.66 (troughed FY25, rights issue rebuilt FY26). Tier II FELL 29% in FY26 (regulatory amortisation of ageing sub-debt). RWA/Total-Assets stepped up 80% (FY23, cash-heavy COVID BS) -> ~86.5%. From FY26 RBI deducts last-3-yr avg dividend from Tier I. Forecast Tier I = prior + 90% of (PAT−Div) haircut (subsidiary-investment & intangible deductions).
- **AUM in the model** = BS Loans + total ECL provision (Business Assets basis). FY26A 130,160 + 3,900 ≈ 134,060 vs reported 134,096 (diff = trade-advance ECL, immaterial). FY23A AUM ~82,770 is estimated (no FY23 Business-Asset figure on the FY26 basis).
- **Guidance (Q1FY27 call, 21-Jul-2026)**: franchise AUM CAGR 16-18% FY26-FY31 (mobility ~12%, non-wheels 30%+); medium-term NIM >7.0-7.1%; RoA path 2.0->2.2->cross-cycle 2.5% (Q1FY27A 2.4%); through-cycle credit cost 1.3-1.7% of avg TOTAL assets; opex 2.5-2.7% of avg assets; GS2+GS3 <10%; Tier I 16.5%, D/E 5:1 comfortable to "6+", NO raise needed 6-8 quarters. MRHFL housing subsidiary MERGER into standalone proposed to both boards by Q2FY27 - NOT modelled.
- **Forecast stance**: AUM growth 14%->15% (slightly below the 16-18% guide - conservative); CRAR drifts 18.8% -> ~15.5% by FY30E with no equity raise modelled (flagged as the growth constraint / likely FY28-29 raise). RoA ~2.4% easing to ~2.2%; ROE ~14-15%.
- Historical ties verified via `formulas` engine: BS Total Assets tie to the rupee all 4 yrs; BS CHECK = 0; PAT 1984.32/1759.62/2345.04/2782.23 exact; CRAR & Tier I% tie; Cost-to-Income 42.1/41.4/41.7/38.4; BVPS 138.5/147.1/160.4/178.2 (vs deck 147/160.4/178.1); RoNW 11.6/10.0/12.4/12.5; zero Excel errors. `formulas` key format: `'[Mahindra & Mahindra Financial Services - Financial Model.xlsx]SHEETNAME'!A1` (filename original case, sheet UPPERCASED). GOTCHA fixed in build: earlier drafts referenced BS row 23 (Interest Earning Assets) where "Total Assets" (row 22) was meant in the opex/other-income drivers - check row refs if editing.
