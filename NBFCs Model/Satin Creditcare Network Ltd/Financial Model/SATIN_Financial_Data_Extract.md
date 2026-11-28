# Satin Creditcare Network Ltd - Financial Data Extract

Companion to `Satin Creditcare - Financial Model.xlsx` and `build_satin_model.py`. Built 27-Nov-2026.
Filings report in Rs lakh; the model is in Rs crore (Ratios tab Rs million).
Page numbers are **PDF page numbers**; annual-report pages are two-up, so L = left half, R = right half.

## Sources

| Short name | File (under `D:\AI Work\`) |
|---|---|
| AR2022-AR2026 | `Annual Report\FY22..FY26\Satin Creditcare Network Ltd AR <year>.pdf` |
| Results Q1FY26-Q2FY27 | `Banks Investor Presentation & Results\<Q>\Satin Creditcare Network Ltd\... <Q> Result.pdf` (scans) |
| Decks Q1FY26-Q2FY27 | same folders, `... <Q> PPT.pdf` |
| Call Q2FY27 | `Con Call Transcript\Q2FY27 Con Call Transcripts\... Q2FY27 Con Call Transcript.pdf` (call of 29-Oct-2026) |
| Price | NSE price of 27-Nov-2026, Rs 255.7 (public quote feed); manual input in `Ratios!B3` |

## Annual statements

| Item | FY26A and FY25A | FY24A | FY23A | FY22A memo |
|---|---|---|---|---|
| Standalone balance sheet / P&L | AR2026 p118L / p118R | AR2025 p112L / p112R | AR2024 p109L / p109R (comparative) | AR2023 p150 / p151 |
| Income, finance-cost, impairment notes | AR2026 p137R-139L | AR2025 p130R-132L | AR2024 p129L-130L | AR2023 p185-188 |
| Consolidated balance sheet / P&L | AR2026 p170L / p170R | AR2025 p161 | AR2024 p158 | - |
| Stage tables (gross, ECL) | AR2026 p144L-144R | AR2025 p136R | AR2024 p135L | AR2023 p195-196 |
| RBI NPA movement | AR2026 p159L | AR2025 p151L | AR2024 p147L | AR2023 p221 |
| Tier I / Tier II / RWA | AR2026 p164R | AR2025 p156L | AR2024 p152L | AR2023 p231 (FY22 % only) |
| Loans, borrowings, equity notes | AR2026 p127L, p130L-137L | - | - | - |
| Operating data (AUM, disbursements, branches, clients) | AR2026 board report; Q4FY26 deck p23, p38 | AR2025 / AR2024 board report | AR2023 p35 and board report | AR2023 board report |

## Quarterly

| Quarter | Standalone P&L taken from | Consolidated P&L taken from |
|---|---|---|
| Q2FY27, Q1FY27, Q2FY26 | Q2FY27 result p3 | Q2FY27 result p11 |
| Q4FY26, Q1FY26 | Q1FY27 result p3 | Q1FY27 result p11 |
| Q3FY26 | Q4FY26 result p5 (comparative) | Q4FY26 result p17 (comparative) |

All P&L figures were read from rendered page images (the PDF text layer is unreliable). Checks on the Quarterly tab tie
computed PAT, company NII and consolidated PBT to reported figures; FY26 quarterly PAT adds to the audited year.

- Half-year balance sheets: Q2FY26 result p4 (Sep-25), Q2FY27 result p4 (Sep-26).
- Warrants, subsidiary infusion, assignment detail: Q2FY27 result p6.
- Company ratios and volumes: Q2FY27 deck p13, p17-21; Q1FY27 deck p17-23 (Q1FY26 regrouped); Q4FY26 deck p15.
- Asset quality (PAR, GNPA, NNPA, coverage, overlay): Q2FY27 deck p21; Q1FY27 deck p23.
- Funding and lender mix: Q2FY27 deck p22; Q4FY26 deck p22. State mix: Q2FY27 deck p25; Q4FY26 deck p24.
- Guidance: Q2FY27 deck p8 and call; July guide Q1FY27 deck p5; opening FY27 guide Q4FY26 deck p33.

## Basis choices and caveats

1. **Standalone primary.** Consolidated AUM, PAT, equity, EPS and book value are a memo block (Segment Profile section 7).
2. **FY23A one-off.** Standalone PAT Rs 264 Cr includes a Rs 352 Cr fair-value gain on subsidiaries; consolidated PAT was Rs 5 Cr.
3. **Presentation changes.** FY25A is the AR2026 re-presentation (interest income and staff / other costs netted by about
   Rs 18 Cr); FY23A-24A were not re-presented. FY22A-24A "effect of exchange-rate changes" is the "other interest expenses" line.
4. **Company NII** = total income - finance cost including forex. The model's "net total income" reproduces it, as well as
   FY26A NIM 13.62%, opex ratio 6.54%, loan-loss ratio 3.82% and RoA 2.51% on average AUM / assets.
   **Two NIMs (Ratios tab).** "NIM (%) = NII / Average Interest Earning Assets" follows the CreditAccess Grameen model
   (interest income less interest cost over average net loans plus all investments) and feeds the valuation file: 12.4%
   FY26A, 13.4% FY27E-28E. Investments are mostly equity in subsidiaries and cash is excluded. The company-basis NIM
   (includes assignment gains; guided about 14.5%) is the one used in the write-ups.
5. **Off-book AUM** in the annual tabs is derived (AUM - Ind-AS gross loans); company-reported principal is shown as a memo.
6. **Derived figures:** SFL AUM FY23A (consolidated less SCNL and SHFL); standalone MSME inside AUM FY25A (Rs 321 Cr).
7. **Not extracted:** loan-officer count before Q4FY26 by quarter; quarterly balance sheets for June and December;
   Q3FY26 management overlay; FY22A employees and risk-weighted assets.
   **Capital (changed 28-Nov-2026).** Promoter warrants: 38.5 lakh at Rs 260; Rs 25.03 Cr in FY27E, Rs 75.07 Cr and the
   shares in FY28E. Book value and adjusted book value per share are fully diluted while the warrants are unconverted.
   Subsidiary infusion: Rs 182 Cr in H1FY27 (cash-flow statement, Q2FY27 result p5; Q1FY27 result notes 5-6 and Q2FY27
   result notes 5-6); FY27E-29E Rs 250 Cr and FY30E Rs 200 Cr are house assumptions. Tier I = net worth excluding
   unconverted warrant money, less subsidiary investment above 10% of it, less other deductions held at the FY26A
   residual (Rs 164.6 Cr). This is a house approximation of the NBFC Tier I definition; not verified against RBI text.
8. **Forecast** (FY27E-30E) is a house view: see driver blocks on PL, BS, Disbursement-AUM, Segment Profile, Asset Quality,
   Capital Adequacy, and the `Q2FY27 Guidance Map` tab. FY27E credit cost (2.8%) sits below and RoA (4.1%) above the
   guided ranges, following H1 delivery.
