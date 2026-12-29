# HUDCO - source data extract (standalone, Rs Crore)

Housing & Urban Development Corporation Ltd (NSE HUDCO / BSE 540530). Standalone is the primary basis; the
subsidiary Shristi Urban Infrastructure is immaterial. Built 29-Dec-2026 by `build_hudco_model.py`.

## Source documents (hudco.org.in, English editions) - filed in the shared folders
| Item | Location |
|---|---|
| Annual reports | `Annual Report Banks & NBFCs\FY26 / FY24 / FY23\HUDCO AR <year>.pdf` (FY25 and FY22 ARs added later; model figures were taken from AR2026, AR2024, AR2023) |
| Results and presentations | `Banks Investor Presentation & Results\<Q>\HUDCO\HUDCO <Q> Result.pdf / PPT.pdf` (Q1FY26-Q2FY27) |
| Concall transcripts | `Con Call Transcript\<Q> Con Call Transcript(s)\HUDCO <Q> Con Call Transcript.pdf` (Q4FY25-Q2FY27; **Q4FY26 not on the company site**) |

## Where each tab's hard-codes come from
- **PL / BS FY25A-FY26A**: AR2026 standalone statements; **FY23A-FY24A**: AR2024 (FY23 as restated); **FY22A memo**: AR2023.
- **Stage table / ECL (AQ)**: AR loan notes, gross carrying amount = principal. AR2026 page 234 loan table is printed reversed
  (digits decoded by hand: FY26 gross 162,168.44, allowance 1,621.29). Stage-sum ECL (1,621.21) differs from the note by 0.08 - immaterial.
- **Capital adequacy**: AR capital-adequacy note; FY23 restated per AR2024 (73.31%); FY22 74.29%.
- **Urban Infrastructure / Affordable Housing and Government / private splits**: AR portfolio notes and presentations.
- **Sanctions / disbursements**: AR (annual) and presentations (quarterly).
- **Borrowing profile**: presentation "Borrowing Profile" slides (Mar-24, Mar-25, Mar-26, Sep-26); Jun-25 / Sep-25 / Dec-25 totals from the quarterly decks.
  Jun-26 total is an image in the deck (shown n.d.).
- **Company incl. / excl. EBR ratios** (yield, CoF, spread, NIM, RoA, RoE): presentations Q4FY26 and Q2FY27. FY23/FY24 company-basis
  yield/CoF/NIM are not given in the ARs (only RoNW) - left blank.
- **Quarterly P&L**: result PDFs; each quarter ties to PBT and PAT (CHECK row). FY26 quarters sum to annual PAT 4,034.37.
  Current tax in the quarterly split includes tax of earlier years (FY26 annual: current 603.00 + earlier-year 43.14).
- **Quarterly balance sheet**: disclosed half-yearly only (Sep-25, Mar-26, Sep-26) - other quarters n.d.
- **Result-text OCR repairs**: Jun-26 / Sep-26 total ECL printed as "U621.00" / "U278.95" = 1,621.00 / 1,278.95 (leading "1," dropped).

## Judgements to know
1. Net fair-value result (FY26: derivative loss -955.25 + investment gain 18.62 = -936.63) is shown inside non-interest income; the statutory
   statement shows the loss in expenses. PBT is unaffected.
2. FY26 tax: the Board decided on 12-Dec-2025 not to withdraw from the Special Reserve u/s 36(1)(viii), so no DTL is created - deferred tax
   was -1,459.07 (Q4FY26 -1,530.32). Forecast ETR 21%.
3. EBR = Rs 20,000 Cr loan to BMTPC funded by GoI fully-serviced bonds (~40 bp spread), held at 20,000 in all history (assumed), guided out by FY2028-29;
   modelled 20,000 / 10,000 / 0 / 0 at FY27E-FY30E.
4. Perpetual bonds Rs 1,442 Cr (Q4FY26) are Ind-AS equity inside net worth; book value per share in the valuation block excludes them (Rs 102.6
   vs company Rs 109.78 incl.). Coupon modelled at Rs 85-90 Cr post-tax a year.
5. Dividend paid in cash FY23A-25A is derived (TCI minus change in other equity); FY26A from the reserves table (910.86).
6. Employees are permanent staff per BRSR (FY25 619 verified to AR2025; FY24 621, FY26 585). FY24 sanctions use the Directors' Report headline Rs 82,387 Cr (AR2024 operational-highlights table shows 77,382 Cr).
7. FY25 and FY22 columns re-checked against AR2025 and AR2022 on 29-Dec-2026: P&L, balance sheet, CRAR, stage principal and ECL totals tie. FY22 stage ECL taken from AR2022 (30.84 / 51.36 / 2,421.41); Stage 1+2 ECL split for FY25 differs by <Rs 3 Cr across AR tables (total 1,811.20 ties).
8. CMP (Ratios!B3) = NSE close 30-Sep-2026, Rs 166.58 - manual; refresh with a live quote.

## Forecast drivers (FY27E / FY28E / FY29E / FY30E)
- Ex-EBR loan growth 27.9 / 20 / 18 / 15%; run-off 17.5 / 18 / 18 / 18% -> disbursements 63.9k / 68.4k / 77.7k / 84.1k Cr (FY27 internal target 65k).
- Loan yield on average principal 8.95 / 9.05 / 9.10 / 9.10%; debt-security cost 8.0%; other borrowings 6.60 / 6.80 / 6.90 / 6.90%.
- Credit cost -0.055 / -0.02 / +0.03 / +0.04% of average principal; GNPA 0.55 / 0.45 / 0.40 / 0.40%; PCR 94%.
- ETR 21%; payout 31%; borrowings / net loans 0.895 / 0.90 / 0.90 / 0.90x (cash plug stays positive).
- Output PAT 3,599 / 4,147 / 4,595 / 5,258 Cr; EPS 17.6 / 20.3 / 22.5 / 25.8; CRAR 31.0 / 29.8 / 29.1 / 28.0%.
