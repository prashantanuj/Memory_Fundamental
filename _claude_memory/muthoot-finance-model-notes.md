---
name: muthoot-finance-model-notes
description: Company-specific gotchas for the Muthoot Finance Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 86e532f4-e7fc-43b7-ad4b-cd6c79dedd23
  modified: 2026-11-26T06:16:07.907Z
---

**26-Nov-2026 - Q2FY27 added** to the Quarterly tab (col G); model now at
`D:\AI Work\NBFCs Model\Muthoot Finance Ltd\Financial Model\` (old path below is stale). Fixed:
reported RoA/RoE Q1FY26 and Q4FY26 were SWAPPED; write-offs Q2/Q3FY26 now restated (Q4FY26 deck);
filled Q2FY26 CRAR 20.89%. Q2FY27: standalone PAT 2,976.6 Cr, loan AUM 1,87,810, gold 204 t,
yield 19.41%, RoA 6.62%, RoE 29.4%, CRAR 19.81%, BIG asset-quality jump (GS3 3.87%, stage 2
12.5%, impairment 515 Cr) with no explanation in deck/results. Board approved merging Muthoot
Money into the company (31-Aug-26, pending). Deck p26 has a typo in Sep-25 loans. No Q2FY27
transcript in the transcript folder as of 26-Nov (BSE fallback needs the user's OK).
**Same day: FY27E-30E re-projected** + `Q2FY27 Guidance Map` tab. PAT 11,660 / 13,375 / 14,939 /
16,630 Cr (earlier 10,191 / 11,376 / 12,916 / 14,433); EPS 290.4 / 333.1; RoA (total assets) 5.71
-> 5.07%; RoE 27.4 -> 21.9%; CRAR 20.7 -> 24.2%. Sources: 31-Oct press release (FY27 gold growth
guide raised by "an additional 10%" on ~15%, READ as ~25% - interpretation), 2-Nov GST search
disclosure (in the filings folder), Q1FY27 call. Not modelled: Muthoot Money merger (appointed
1-Apr-2027), GST search. Stage 2/3 assumed to unwind FY27-29 (judgement). Drivers cols F..I: BS
r46-48, r51; Segment Profile r16, r31-35; PL r74, r76, r77, r79, r80, r82; Asset Quality r6/7/16/17
(r16/17 now inputs); Disbursement-AUM C..F r10 (gap now negative) and r14 formula. Yield/CoF are on
a two-point average basis, which reads above the company's quarterly basis in FY27E.
**Same day: RU one-pager written** (1,097 words, no Q2 transcript used) as
`Muthoot Finance_Q2FY27RU_write up.docx` in
`D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Muthoot Finance\` (folder has no "Ltd");
Ratios!B3 = 2549.60 (25-Nov close); FY27E/28E ABV 1,030 / 1,301, P/ABV 2.5x / 2.0x; screener
company id 2168. **Pending:** concall takeaways (needs a Q2 transcript), status-file refresh.

Muthoot Finance Ltd (NSE MUTHOOTFIN / BSE 533398) model lives at `D:\AI Work\NBFCs\Muthoot Finance Ltd\Financial Model\` — `build_muthoot_model.py` + `MUTHOOT_Financial_Data_Extract.md` + `Muthoot Finance - Financial Model.xlsx`. Built 04-Sep-2026 following [[nbfc-financial-model-workflow]]. FY23A-FY26A audited standalone + FY27E-FY30E forecast.

Gotchas:
- **Muthoot reports in Rs MILLION.** Every hardcode in the build script is restated to Rs Crore (÷10). Ratios tab is Rs Mn (×10 back). Source of record for FY26/FY25 standalone P&L+BS: `Q4FY26 Result` p.26-27; for FY23/FY24: `AR24` p.182-183 (standalone statements sit ~p.188-189 of the PDF, well before the p.316 consolidated ones — the first AR2024 range-dump missed them). AR2026 PDF is only 276pp (integrated report, but does carry full statutory standalone financials + RBI notes).
- **Single-segment gold-loan NBFC-Upper Layer.** ~95% of the standalone book is gold loans; tiny digital PL/BL pilot is the rest. No segment P&L. No public deposits — borrowings are 100% wholesale (NCDs 26% / bank 49% / USD Senior Secured Notes 19% / CP 5% / sub-debt+director loans ~1% at Mar-26). The USD notes line was NIL at Mar-24 (2019 bond redeemed) and rebuilt by FY26.
- **FY26A was a "windfall" year** — management's own words ("a windfall, one-time"). Reported gold-loan yield ~20.1% (vs ~18.5% FY25) on: gold price Rs 8,167→13,441/gm, large NPA recoveries/roll-overs ahead of the 1-Apr-2026 RBI regime, ARC security-receipt receipts to P&L, top-up/bounce charges. PAT +95%, ROE 30.6%, ROA (on loan assets) 7.24%. Q1FY27 yield already dropped ~300bp to 17.93%; **steady-state guidance 18.0-18.5%.** Model forecasts blended yield 18.25%→17.9%, so FY27E PAT is ~flat on FY26A despite ~18% book growth.
- **RBI FY25 divergence (quantifies the windfall):** RBI ISE found 0.62mn NPA gold-loan accounts (Rs 4,934 Cr) renewed without cash inflow and upgraded to "Standard"; suggested Rs 485.45 Cr extra ECL; assessed FY25 PAT Rs 4,715 Cr vs reported Rs 5,201 Cr. Muthoot took Rs 323.33 Cr incremental ECL in the FY26 P&L for the Rs 3,673 Cr still outstanding [AR26 Note 52.11-52.12]. Shown on Asset Quality Section 6, not forced into the stage build.
- **PCR is structurally LOW (~13% FY26, 10-18% range)** — every Stage 3 loan is fully gold-secured, ECL only covers the post-auction shortfall. Net Stage 3 (2.0-2.8%) ≈ Gross Stage 3. Real loss = write-offs ~0.14% of loans; auctions negligible (23,830 accounts FY26 vs 82,068 FY25). Don't "fix" the thin coverage.
- **Stage-3 note has a Rs ~5,000 Mn inter-segment gross-up** between the standalone-statement Note 8 and the within-consolidated "Muthoot Finance Limited" Note 8.1.1. AR26 Note 8.2 opening balances confirm the consistent series (Stage 1 FY24 = 739,669.37 Mn). Model uses BS Net Advances as the base and drives ratios, not absolute Rs.
- **CRAR is the key capital watch:** 31.8% (FY23) → 20.75% (FY26), RWA ~+36%/yr while Tier I grows only on retained profit (no equity raise since 2011 IPO; payout fell to ~12% FY26). Model has it troughing FY26A then drifting back to ~22-24% as growth moderates. RWA/Total-Assets stable ~95%. Rating AA+ (CRISIL & ICRA) — management engaging agencies on a AAA upgrade (not modelled; ~30-50bp CoF upside).
- **Consolidated is memo-only.** Group bundles Muthoot Money (gold, 100%), Belstar Microfinance (MFI, 66% — deep FY25 downcycle, PAT Rs 340 Cr FY24 → Rs 46 Cr FY25), Muthoot Homefin (housing, 100%), Asia Asset Finance (Sri Lanka, 73%). Standalone = ~87% of group AUM, ~94-96% of group PAT.
- Historical ties verified via `formulas` engine: BS Total Assets tie to the rupee all 4 years; BS CHECK = 0; PL PAT ties exactly (3473.531 / 4049.665 / 5200.752 / 10134.079); EPS 86.5/100.9/129.5/252.4; CRAR 31.77/30.37/23.71/20.75 exact; GNPA% 3.79/3.28/3.41/2.35; Segment yield/CoF calibration 99.9-100.0%; zero Excel errors. Gotcha in the `formulas` key format: `'[Muthoot Finance - Financial Model.xlsx]SHEETNAME'!A1` — filename keeps original case, sheet name is UPPERCASED.
