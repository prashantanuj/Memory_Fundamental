---
name: capri-global-capital-model-notes
description: "Capri Global Capital (CGCL) consolidated model - build conventions, Q2FY27 recalibration to the Rs 1,600 Cr PAT guide, and gotchas (D/E \"comfort band\" was a mis-attribution, bundled Bloomberg-summary traps, live-file rules)"
metadata:
  node_type: memory
  type: project
  originSessionId: b8e5b6bd-8284-4d0c-9596-529325154182
  modified: 2026-11-13T05:33:16.913Z
---

Model: `D:\AI Work\NBFCs Model\Capri Global Capital Ltd\Financial Model\Capri Global Capital - Financial Model.xlsx` (9 tabs + `Q2FY27 Guidance Map`; Rs Cr, Ratios tab Rs Mn). Built Sep-2026 on the Manappuram/Northern Arc 9-tab pattern from AR22-AR26 + Q4FY26/Q1FY27 decks; companion `CGCL_Financial_Data_Extract.md` (sourced workpaper, section 11 = Q2FY27) and `build_cgcl_model.py` (BASELINE ONLY - the workbook has since been edited in Excel; never re-run it over the live file).

**Conventions / gotchas**
- CONSOLIDATED basis (all 5 subs 100% owned, no NCI). 5 segments (MSME incl micro-LAP, Gold, Housing/CGHFL, Construction Finance, Others); segment AUM INCLUDES co-lending/DA (~20% of AUM), net advances ~77% of AUM. Segment effective yields and 2-instrument CoF are MODELLED and calibrated to audited interest income / finance costs (99-100%); they read below company "yield on net advances" (off-book drag + FY26 gold surge landing late). Model NIM/spread are on endpoint averages, so spread runs ~0.5-0.7pt above the company basis.
- CRAR on Capital Adequacy tab = consolidated Tier-I proxy calibrated to the reported CGCL STANDALONE headline (25.85% FY26, 22.7% Q2FY27); CGHFL separately capitalised (27.8%).
- Model EPS uses period-end shares (QIP Jun-2025 added 13.65 Cr shares at Rs 146.50) so FY26A Rs 9.86 vs audited Rs 10.15.
- **Correction (2026-11-13):** my first build said management has a "4.0-4.5x D/E comfort band" and "no near-term equity raise" - both were copied from the Northern Arc extract and appear in NEITHER Capri call (Q1/Q2 only say leverage is "comfortable"/"low... ample headroom"). Removed from workbook, script and extract (raw sharedStrings edit). Lesson: never carry guidance wording across companies' extracts.
- Bloomberg auto-summaries mislead: Q2FY27 summary says mgmt expects "+25-30bps cost of funds"; in the transcript that was a questioner's assumption (mgmt: MCLR resets lag, offset by negotiated spreads + more CP/NCD). Also press-release tables have scrambled columns and Construction Finance typo (7,534 vs 7,503 in deck/call) - use the revised deck.
- Cost-to-income: model-basis C/I = (emp+dep+other) / net revenue BEFORE fee & commission expense, ~2.5pt below the company's basis (company nets that expense in net income): FY26A 46.8% model vs 49.4% company. Compare like with like - Guidance Map has a company-basis row.

**Q2FY27 update (13-Nov-2026, via Excel COM, backup in session scratchpad):** guidance = FY27 AUM ~Rs 50,000 Cr kept, FY27 PAT ~Rs 1,600 Cr (new), FY28 AUM Rs 65,000 Cr / RoAE 19-21% / RoAA 4.2-4.7%, credit cost 0.6-0.9%, ~1,500 gold branches by Mar-27. Recalibrated drivers: segment growth re-based to Q2 actuals (gold +53%, CF +44%, housing +24%, MSME +16% FY27E), effective yields up (gold 13.8%), CoF +5-10bps, co-lending/DA gain 0.68% of avg AUM (was 1.10% - new RBI norms make it over-the-life; H1 Rs 137 Cr), fee rate 17%, FV gains ~Rs 73 Cr, tax 24.9%, cost envelope PL!F85 = 5.91% (the balancing driver; FY27E C/I 42.4% model basis = ~44.4% company basis vs H1A 42.6% => guide implies H2 ~46%, i.e. looks conservative), credit cost 0.85%, borrowings multiple 0.90x. Result: FY27E PAT 1,599 / FY28E 2,254 / FY29E 2,951 / FY30E 3,697; FY27E AUM 50,964; RoAA 4.08%/4.27%; RoAE 20.0%/22.9% (above band from FY28E because D/E drifts to ~4.3x, no raise modelled); CRAR ~22.4%->19.8%. Reference blocks (Disb/AQ/CA) + Exec Summary + Ratios guidance block moved to Q2. **Quarterly tab NOT yet rolled to Q2FY27** (still Q1FY26-Q1FY27).

**Q2FY27 concall takeaways** saved to `D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Capri Global Capital Ltd\Capri Global Capital Q2FY27 Concall Key Takeaways.docx` (house Sub-format A, rs bn). Key story: record PAT Rs 4.18bn, RoAE 21.6%, spread 8.3%; negative = gold Stage 2 doubled to Rs 24.7bn (7.1% of loans) with Stage-3 PCR 43.2%->33.3% (incremental Stage 2 provisioned ~1.7%); gold AUM/tonne +58% YoY so growth is price/ticket-led; co-lending income -11% YoY despite AUM +60%.

See [[nbfc-financial-model-workflow]], [[feedback-nbfc-guidance-map-tab]], [[openpyxl-live-file-coedit-gotchas]], [[nbfc-concall-transcript-location]].
