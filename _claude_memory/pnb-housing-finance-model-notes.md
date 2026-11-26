---
name: pnb-housing-finance-model-notes
description: "Company-specific gotchas for the PNB Housing Finance (PNBHF) financial model — no Ind AS 108 segments, changed retail-segment naming, no investor deck, derived FY23/24 P&L lines, PCR-metric confusion, derived FY25/26 capital-adequacy absolutes"
metadata: 
  node_type: memory
  type: project
  originSessionId: b5cb6c8b-868d-4fa0-bc4d-beae9e0e1239
  modified: 2026-11-26T09:45:44.410Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G); model now at
`D:\AI Work\NBFCs Model\PNB Housing Finance Ltd\Financial Model\` (old path below is stale).
SUPERSEDES the "no deck / no transcript" notes below: investor decks Q1FY26-Q2FY27 are in the
filings folders and the Q1FY27 and Q2FY27 transcripts are in Con Call Transcript. Added Sections
6-10 (AUM, disbursements, company margins, stage-wise ECL, funding mix, consolidated memo; rows
100-198) from the decks; latest restatements used (Q4FY26 NIM 3.62%, Q4FY26 30+ DPD, Q1FY27
affordable yield, branch split). Fixed: BVPS used a fixed 26.05 Cr shares; filled Q3FY26 LCR
191.67% and floating share Q1-Q3FY26; CRAR note said ~120 bps fall (was 220). Q2FY27: standalone
PAT 661.44 (incl. Rs 50 Cr sub dividend), loan asset 95,079 (+19%), disbursement 9,609 (+60%),
GNPA 0.91%, PCR 39.93%, CRAR 27.03%; one-off corporate prepayment charges lift yield (9.74% vs
9.56% ex). Old `PNB Housing Finance- Model.xlsm` deleted at the user's request (Recycle Bin; also
in git history before this date). Do NOT rerun `build_pnbhf_model.py`.
**Same day: FY27E-30E re-projected** from H1FY27 standalone actuals + Q2FY27 (28-Oct) and Q1FY27
calls + `Q2FY27 Guidance Map` tab. PAT 2,418 / 2,658 / 3,004 / 3,440 Cr (earlier 2,119 / 2,381 /
2,707 / 3,082); EPS 92.8 / 102.0; RoA 2.36 -> 2.10% (FY28E 2.19 vs 2.3-2.35 aim); RoE ~12%; CRAR
25.8 -> 22.3%; D/E 4.1 -> 4.8x. Drivers cols F..I: BS r49-53; Segment Profile r16, r30-33; PL
r66-70; Asset Quality r6, r9; Capital Adequacy r9, r15; Disbursement-AUM C..F r10, r14-20.
Fixed formula bugs: PL r16/r27 pointed at the cash row, Ratios r70 at a memo row; old drivers took
cash negative FY29E-30E.
**Same day, with user's OK: P&L FY23A-26A restated to filed standalone** (earlier profit lines were
consolidated, FY23A-24A interest lines derived). PAT 1,056.27 / 1,527.42 / 1,948.95 / 2,327.88;
sources AR2024 p.197 and Q4FY26 result p.12; BS was already standalone. Segment Profile C16 and
C30-33 recalibrated. Forecast now PAT 2,416 / 2,656 / 3,002 / 3,438. This supersedes the "FY23/24
P&L derived" gotcha below. PNBHF_Financial_Data_Extract.md and the build script still carry the
old figures. FY25A/26A Tier I is still derived from consolidated net worth (immaterial).
**Same day: concall takeaways (2 pages) + RU one-pager (~1,030 words) written** in
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\PNB Housing Finance Ltd\`; Ratios!B3 =
1183.30 (25-Nov close); FY27E/28E ABV 800 / 887, P/ABV 1.5x / 1.3x; screener company id 1273561.
**Pending:** status-file refresh.

Built [[nbfc-financial-model-workflow]]-pattern 9-tab model for PNB Housing Finance Ltd (NSE: PNBHOUSING) at `D:\AI Work\NBFCs\PNB Housing Finance Ltd\Financial Model\` (build_pnbhf_model.py + PNBHF_Financial_Data_Extract.md), completed 2026-09-05.

**Why these notes**: this model deviates from the Cholamandalam/Bajaj/Sundaram reference pattern more than usual, in ways worth remembering before extending or rebuilding it.

- **No Ind AS 108 segments at all**: every PNBHF quarterly filing explicitly states "there are no separate reportable segments" (housing finance is the sole business). Unlike Cholamandalam (4 real segments) or even Sundaram (1 segment but still Ind AS 108-designated), PNBHF's Segment Profile tab is built purely on a blended-yield + 4-instrument (Debt Securities/Borrowings-other/Deposits/Subordinated) cost-of-funds calibration, with Retail/Corporate mix as MD&A-only memo, not segment reporting.

- **Retail sub-segment naming changed mid-history**: FY23A/FY24A MD&A only discusses Prime vs Roshni(Affordable) within Retail. The Company carved a separate "Emerging Markets" vertical out of Prime starting Q4FY24/FY25. The FY25A/FY26A 3-way Prime/Emerging-Markets/Affordable AUM split (Rs 51,953/26,820/8,153 Cr FY26A) is **not comparable** to FY23A-24A figures — don't chart them as one continuous series.

- **No investor-presentation deck exists for this company** — the `Quarterly PPT` folder was completely empty (unlike every other company in this portfolio). All quarterly colour came from the SEBI board-outcome result PDFs themselves (P&L + Reg. 52(4) ratio disclosure + the Q1FY27 Security Cover Annexure I, which incidentally gives a full standalone asset/liability breakup). No earnings-call transcript with numeric FY27 guidance was found either — the FY27E-30E forecast leans on AR2026 MD&A Outlook narrative + historical trend extrapolation, a thinner guidance base than Cholamandalam/Bajaj had.

- **FY23A/FY24A Interest Income & Finance Costs are DERIVED, not sourced**: the exact gross P&L lines for those two years weren't isolated in the AR MD&A tables (only NII, net fee income, and the Key-Ratios "Average Yield/Average CoB" were available). Derived Finance Costs = Avg CoB × average total borrowings (using FY22's Rs 53,005 Cr aggregate borrowings from the AR2023 comparative), then Interest Income = NII + derived Finance Costs. FY25A/FY26A use the Company's own reported standalone P&L lines directly (from the Q4FY26 result). Flagged throughout the workbook and data-extract doc.

- **Two different "coverage" metrics — same trap as [[bajaj-finance-model-notes]]**: the Reg. 52(4) quarterly "Provision Coverage Ratio" (35-39% range) is the true PCR = Stage-3 ECL/GNPA. The AR2023/24 Directors' Report "overall ECL provision coverage" (2.42% FY23A) is Total-ECL/Total-Loans — a totally different, much smaller number. Only one year (FY24A, AR2024 Note 36.38) had an audited Ind-AS Stage 1/2/3 table in the extracted source set; FY23A and FY25A true PCR are *derived* from the GNPA-NNPA gap and flagged as such.

- **FY25A/FY26A Capital Adequacy Tier I/Tier II/RWA absolute Rs Cr are DERIVED**: AR2026 MD&A only disclosed CRAR/Tier I/Tier II as *percentages* for these two years (unlike FY23A/24A, which had explicit audited RWA Rs Cr). Derived via Tier I Capital ≈ regulatory Net Worth, then RWA = Tier I / Tier I%. Self-consistently reproduces the disclosed Tier II%/CRAR% (checked to within rounding), but it's an approximation, not an audited figure — flagged in both the data extract and the workbook notes.

- **CRAR is on a multi-year downtrend** from the post-rights-issue peak: 24.43% (FY23A) → 29.26% (FY24A, Apr-2023 Rs 2,494 Cr rights issue) → 29.38% (FY25A peak) → 27.26% (FY26A, RWA growth outpacing retained-earnings capital build on a ~9% dividend payout). Modelled to keep drifting to ~24-25% by FY30E — still well above the RBI 15% HFC minimum, but the direction is the opposite of what a reader might assume from the "27%, comfortable" headline.

- **Credit cost is currently NEGATIVE** (net write-back from legacy corporate-NPA recoveries: -21bps FY25A, -45bps FY26A) — not sustainable indefinitely; modelled to normalise to a modest +15→25bps FY27E-30E as the written-off pool available for recovery shrinks. This is the single biggest swing factor in the FY27E PAT (which actually *dips* slightly vs FY26A in the model despite balance-sheet growth, purely from this credit-cost normalisation).

- **RBI/NHB divergence disclosure**: AR2026 Note 36.39 (consolidated notes) discloses RBI's FY23A GNPA assessment (Rs 3,211.53 Cr) ran Rs 940.17 Cr above what PNBHF reported (Rs 2,271.36 Cr) — a disclosure item, not incorporated into the model, kept as an Asset Quality tab memo.

- **Leadership change mid-source-set**: Girish Kousgi (MD & CEO through the AR2022-26 narrative) → Ajai Kumar Shukla (signed the Aug-2026 Q1FY27 board-outcome filing). Not explained anywhere in the source PDFs; just note it if the user asks who runs the company.

- **CMP used**: Rs 1,176 (NSE, 4-Sep-2026, via WebSearch — not a filed source, refresh for live use).

See [[nbfc-financial-model-workflow]] for the general 9-tab build pattern this follows.
