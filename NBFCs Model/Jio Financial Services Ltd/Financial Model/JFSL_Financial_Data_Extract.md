# Jio Financial Services Limited (JFSL) — Consolidated SOTP Model — Financial Data Extract

Source documents (all local PDFs):
- **AR26** = Jio Financial Services Annual Report FY 2025-26 (143 pages)
- **AR25** = Jio Financial Services Annual Report FY 2024-25, filed under the entity's prior name **Reliance Strategic Investments Limited** (139 pages)
- Background research into a Q1FY27 broker/analyst update was used only for its SOTP framework/multiples and quarterly compilation as general reference — never named or cited as a source in this document or the model; every figure below is either sourced to the ARs directly or flagged as a house estimate
- Jio Credit Limited's own standalone model: `..\Jio Credit\Financial Model\JCL_Financial_Data_Extract.md` and `Jio Credit - Financial Model.xlsx` (built earlier in this engagement)

All amounts ₹ Crore unless stated. This is a **CONSOLIDATED-primary** build (explicit user instruction) valued on a **Sum-of-the-Parts (SOTP)** basis, mirroring the structure of the user's existing ICICI Bank model (`Banks Model\Private Banks Model\ICICI Bank - Model.xls`, sheet "Subsidiary Valuation").

---

## 1. Corporate history and structure

- JFSL was incorporated 22-Jul-1999; fresh certificate of incorporation dated 25-Jul-2023 issued on its demerger from Reliance Industries Limited (RIL). Formerly named **Reliance Strategic Investments Limited**. CIN L65990MH1999PLC120918. [AR26 p.62/113, AR25 p.106]
- Listed on BSE and NSE. Equity shares: 635.314 Cr (FV ₹10) as at Mar-2026/Mar-2025; 635.328 Cr as at Mar-2024.
- **JFSL is itself an RBI-registered Core Investment Company (CIC-ND-SI)** — reclassified from NBFC-ML to CIC-ND-SI effective 9-Jul-2024. [AR26 p.113] "The Group has more than one CIC — two registered (including the Company) and one unregistered (RIIHL)." [AR26 p.79]
- Promoter/controlling group: Mukesh D. Ambani and family (also controls RIL). Promoter holding 47.1% (Mar-2026, per market disclosures).

### Group structure (as at 31-Mar-2026)

**Wholly-owned subsidiaries (100%, consolidated line-by-line):**
| Entity | Notes |
|---|---|
| Jio Credit Limited (JCL) | Formerly Jio Finance Limited. The NBFC lending arm — see the separate JCL model. |
| Jio Payments Bank Limited (JPBL) | Was a JV (JFSL 85.04%) until 17-Jun-2025; became a wholly-owned subsidiary 18-Jun-2025 after JFSL bought SBI's remaining 14,96% (7,90,80,000 shares) for ₹104.54 Cr. |
| Jio Insurance Broking Limited (JIBL) | IRDAI Direct Broker; life/non-life/health, via direct-to-customer, institutional and D-POSP channels; 42 insurer partners. |
| Jio Payment Solutions Limited (JPSL) | Payment aggregator / omnichannel merchant payments. |
| Jio Leasing Services Limited (JLSL) | Device/vehicle operating-lease and rental solutions. |
| Jio Finance Platform and Service Limited (JFPSL) | Operates the JioFinance app (the group's retail digital storefront). |
| Jio Alternative Investment Manager Limited | New in FY26, to manage a to-be-launched AIF. |
| **Reliance Industrial Investments and Holdings Limited (RIIHL)** | 100% subsidiary; an **unregistered CIC**; holds the group's large investment/treasury book. Flagged a **material subsidiary** together with JCL under Listing Regulations. [AR26 p.71] |

**Associate (equity method, NOT fully consolidated, as at 31-Mar-2026):**
| Entity | Ownership | Notes |
|---|---|---|
| **Reliance Services and Holdings Limited (RSHL)** | 100% (by RIIHL) but equity-accounted as **Associate** as at Mar-2026 | "Engaged in the business of holding strategic interests in businesses/ventures" [AR26 p.21]. Per AR26 MD&A: "dividend received by RSHL...on its investment in Reliance Industries Limited shares" [AR26 p.58] — **this is where the group's stake in RIL sits**. Became a **wholly-owned step-down subsidiary of RIIHL effective 30-Apr-2026** (FY27 event) and is now consolidated line-by-line from Q1FY27 — full consolidation is NOT yet reflected in the FY26A audited numbers used here. |
| Petroleum Trust | Group is 100% beneficiary (a trust, no share capital) | Net assets ₹9,307.47 Cr (Mar-2026), near-nil P&L. Likely another treasury/holding vehicle. |

**Joint Ventures (equity method, ~50% each unless noted):**
| Entity | Stake | Notes |
|---|---|---|
| Jio BlackRock Asset Management Pvt Ltd (JBAMPL) | 50% (w/ BlackRock Financial Management Inc.) | Manages Jio BlackRock Mutual Fund (JB MF); commenced ops Jul-2025. AUM ₹15,218.06 Cr (31-Mar-2026) → ₹18,412 Cr (30-Jun-2026, +21% QoQ, per subsequent quarterly disclosure). [AR26 p.17] |
| Jio BlackRock Investment Advisers Pvt Ltd (JBIAPL) | 50% (w/ BlackRock Advisors Singapore) | Wealth management / investment advisory; commenced ops Feb-2026. |
| Jio BlackRock Broking Pvt Ltd | Wholly-owned sub of JBIAPL (so ~50% JFSL look-through) | Stock broking; beta launch expected 2QFY27. |
| Jio BlackRock Trustee Pvt Ltd | 50% | Trustee to JB MF. |
| Allianz Jio Reinsurance Limited (AJRL) | 50% (w/ Allianz Europe B.V.) | Reinsurance; IRDAI COR 12-Mar-2026; commenced operations in FY26. GWP ₹2.66-2.7 Cr in its first quarter (Q1FY27). |
| Reliance International Leasing IFSC Pvt Ltd | 50% (w/ Reliance Strategic Business Ventures Ltd, a 100% RIL subsidiary) | Ship/aircraft leasing, GIFT City. |
| Jio Allianz General Insurance Ltd | Incorporated May-2026 (FY27 event, post AR26 year-end) | Binding agreement signed 22-Apr-2026; JV with Allianz for general/health insurance — **not in FY26A financials**. |

Single Ind AS 108 reporting segment: "investing & financing in India" — no separate segment disclosure. [AR26 p.57]

## 2. Why FY24A is a normal base year here (unlike the standalone Jio Credit model)

In the standalone JCL model, FY24A was a "skeleton" pre-operational year. **That is NOT the case at the JFSL consolidated level** — at demerger (Jul-2023) JFSL immediately received the bulk of RIL's erstwhile financial-services investment portfolio, so FY24A's consolidated Total Assets were already ₹1,44,863 Cr (~93% of it Investments). **FY24A, FY25A and FY26A are all treated as normal, fully meaningful actual years** in this model — the standard house 4-year window (FY23A-FY26A) is still shortened to 3 years only because JFSL did not exist as today's entity, and filed no comparable financial statements, before FY24 (the pre-demerger predecessor "Reliance Strategic Investments Limited" is not disaggregated in any AR).

## 3. Consolidated Balance Sheet (₹ Crore)

| Particulars | FY24A (AR25 p.110) | FY25A (AR26 p.109, restated split*) | FY26A (AR26 p.109) |
|---|---:|---:|---:|
| Cash and cash equivalents | 67.18 | 352.32 | 715.04 |
| Bank balances other than cash | 10,892.59 | 3,719.46 | 2,883.25 |
| Trade receivables | 13.97 | 14.95 | 60.70 |
| Loans | 173.31 | 10,053.12 | 25,710.80 |
| Investments | 1,33,292.17 | 1,18,910.32 | 1,33,088.67 |
| Other financial assets | 117.79 | 87.36 | 321.76 |
| **Total financial assets** | **1,44,557.01** | **1,33,137.53** | **1,62,780.22** |
| Current tax assets (net) | 85.16 | 95.28 | 59.31 |
| Deferred tax assets (net) | 0.23 | 9.96 | 30.10 |
| Property, plant & equipment | 31.27 | 32.63 | 53.90 |
| Capital work-in-progress | — | 6.63 | 12.55 |
| Intangible assets under development | 3.43 | 7.84 | 92.32 |
| Goodwill | 100.48 | 100.48 | 100.48 |
| Other intangible assets | 39.92 | 46.81 | 171.68 |
| Other non-financial assets | 45.49 | 72.78 | 196.52 |
| **Total non-financial assets** | **305.98** | **372.41** | **716.86** |
| **Total Assets** | **1,44,862.99** | **1,33,509.94** | **1,63,497.08** |
| Derivative financial instruments | — | — | 30.58 |
| Trade payables | 16.27 | 33.30 | 97.11 |
| Debt securities | — | 983.23 | 5,959.20 |
| Borrowings (other than debt securities) | — | 2,986.77 | 15,809.16 |
| Other financial liabilities | 96.44 | 373.73 | 1,439.78 |
| **Total financial liabilities** | **112.71** | **4,377.03** | **23,335.83** |
| Provisions | 29.63 | 36.13 | 68.08 |
| Deferred tax liabilities (net) | 5,557.61 | 5,565.01 | 6,153.92 |
| Other non-financial liabilities | 15.38 | 35.25 | 85.66 |
| **Total non-financial liabilities** | **5,602.62** | **5,636.39** | **6,307.66** |
| **Total Liabilities** | **5,715.33** | **10,013.42** | **29,643.49** |
| Equity share capital | 6,353.28 | 6,353.14 | 6,353.14 |
| Other equity | 1,32,794.38 | 1,17,143.38 | 1,27,500.45 |
| **Total Equity** | **1,39,147.66** | **1,23,496.52** | **1,33,853.59** |
| **Total Liabilities and Equity** | **1,44,862.99** | **1,33,509.94** | **1,63,497.08** |

*The FY25A column is taken from AR26's own comparative (which is identical to AR25's own FY25 figures — no restatement found between the two ARs for FY25, unlike the Jio Credit case).

**Reading the balance sheet:** ~80-93% of consolidated assets are the "Investments" line, i.e. JFSL is overwhelmingly an investment/treasury company wrapped around a fast-growing but still-small (in balance-sheet terms) NBFC. Loans (`= Jio Credit's own balance sheet loans exactly`, cross-checked against the standalone JCL model: ₹173.31 / 10,053.12 / 25,710.80 Cr — ties to the rupee) is the only large operating-asset line; everything else (Payments Bank, Insurance Broking, Payment Solutions, Leasing, the app platform) is small enough to not move the consolidated balance sheet materially yet.

**Borrowings ties to JCL:** Consolidated Debt Securities + Borrowings-other (₹21,768.36 Cr FY26A / ₹3,970.00 Cr FY25A) match Jio Credit's own standalone borrowings exactly (per Note 45(ii) AR26: "The Group has outstanding borrowings of ₹21,768.36 crore... (₹3,970 crore at 31 March 2025)") — **the entire consolidated debt load is Jio Credit's**; JFSL standalone and RIIHL/other subsidiaries carry no external borrowings.

## 4. Consolidated Statement of Profit & Loss (₹ Crore)

| Particulars | FY24A (AR25 p.111) | FY25A (AR26 p.110) | FY26A (AR26 p.110) |
|---|---:|---:|---:|
| Interest income | 937.74 | 852.53 | 1,901.87 |
| Dividend income | 216.85 | 240.94 | 268.97 |
| Fees, commission and other services | 151.66 | 155.17 | 597.01 |
| Net gain on fair value changes | 547.63 | 794.27 | 745.41 |
| **Total revenue from operations** | **1,853.88** | **2,042.91** | **3,513.26** |
| Other income | 0.80 | 36.01 | 29.35 |
| **Total Income** | **1,854.68** | **2,078.92** | **3,542.61** |
| Finance costs | 10.27 | 7.65 | 745.09 |
| Impairment on financial instruments | 2.05 | 40.35 | 66.17 |
| Employee benefit expense | 116.04 | 214.92 | 387.27 |
| Depreciation and amortisation | 21.52 | 22.52 | 29.44 |
| Other expenses | 177.43 | 239.39 | 754.96 |
| **Total Expenses** | **327.31** | **524.83** | **1,982.93** |
| **Profit before share of Assoc./JV, exceptional items & tax** | **1,527.37** | **1,554.09** | **1,559.68** |
| Add: Share of profit in Associates & JV (net) | 428.52 | 392.82 | 323.41 |
| **Profit before exceptional items and tax** | **1,955.89** | **1,946.91** | **1,883.09** |
| Exceptional items | — | — | 28.57 |
| **Profit Before Tax** | **1,955.89** | **1,946.91** | **1,911.66** |
| Current tax | 333.20 | 269.92 | 299.29 |
| Income tax for earlier years | — | — | 6.70 |
| Deferred tax | 18.14 | 64.40 | 44.77 |
| **Total tax expense** | **351.34** | **334.32** | **350.76** |
| **Profit for the year (PAT)** | **1,604.55** | **1,612.59** | **1,560.90** |
| Total Other Comprehensive Income (net of tax) | n/a (not extracted) | (17,263.75) | 5,159.38 |
| **Total Comprehensive Income** | n/a | (15,651.16) | 6,720.28 |
| EPS Basic & Diluted (₹) — before exceptional | n/a | 2.54 | 2.41 |
| EPS Basic & Diluted (₹) — after exceptional | n/a | 2.54 | 2.46 |

**Consolidated PAT is essentially FLAT-TO-DOWN across all 3 years** (₹1,604.55 → 1,612.59 → 1,560.90 Cr) despite the NBFC scaling 148x (loans ₹173 Cr → ₹25,711 Cr) — because (a) rising finance costs and opex from consolidating the NBFC + Payments Bank, and (b) a **declining contribution from Associates/JV** (₹428.52 → 392.82 → 323.41 Cr) as JFSL keeps sinking money into incubating AMC, wealth, broking and reinsurance JVs (all loss-making at the JV level; see §6). **This flat consolidated PAT trend, despite the dramatic core NBFC growth story, is the central narrative of this business** — masked at the reported-PAT line by (i) volatile FVTPL/dividend income at the parent/RIIHL level and (ii) the JV incubation drag.

**The OCI swings are enormous and dwarf reported PAT** — FY25A Total Comprehensive Income was **negative ₹15,651 Cr** (a ₹17,264 Cr OCI loss against ₹1,613 Cr of PAT) entirely from "Equity instruments through OCI" fair-value movements (-₹10,138.45 Cr direct + -₹7,191.75 Cr via share of Associates/JV OCI) — i.e. a large FVOCI-classified equity portfolio (very likely including RIL-linked holdings, given the disclosed RSHL association) took a mark-to-market hit that year, which **never runs through P&L** (FVOCI equity gains/losses are never recycled to the income statement under Ind AS 109). FY26A saw a partial recovery (+₹5,159.38 Cr OCI, of which +₹3,661.02 Cr direct and +₹2,019.55 Cr via Associates/JV). **This OCI volatility is the single most important fact about JFSL's economics that the P&L does not show** — see §7.

## 5. Standalone (parent-entity-only) summary (₹ Crore) — memo, not the modelling basis

| Particulars | FY25A (AR26 p.58) | FY26A (AR26 p.58) |
|---|---:|---:|
| Interest income | 117.13 | 117.33 |
| Dividend (from RIIHL) | 235.03 | 405.22 |
| Fees, commission and other services | 6.40 | 5.10 |
| Net gain on fair value changes | 447.00 | 421.09 |
| Other Income | 33.72 | 19.86 |
| **Total Income** | **839.28** | **968.60** |
| Total Expenses | 185.89 | 194.14 |
| **PBT** | **653.39** | **774.46** |
| Tax | 104.48 | 93.43 |
| **PAT** | **548.91** | **681.03** |

Standalone RoE 2.51% / RoA 2.50% (FY26A), 2.22%/2.21% (FY25A) — near-identical RoE≈RoA confirms **zero standalone leverage** (JFSL parent carries no borrowings; "there is no outstanding borrowings from banks or financial institutions" — Note 37(ii), AR26 p.99). Standalone investments in SUBSIDIARIES at cost (Note 4.1, AR26 p.89) total ₹20,680.44 Cr (FY26A) / ₹17,855.50 Cr (FY25A) — this is the cost of ALL subsidiaries (equity ₹15,005.84 Cr + preference ₹5,604.60 Cr + debentures ₹70.00 Cr in FY26A), NOT of RIIHL alone. JFSL's cost of its 100% stake in RIIHL is ₹12,702.90 Cr (equity ₹7,178.30 Cr + 0.60% OCPS ₹5,524.60 Cr; matches the CIC capital-contribution disclosure, AR26 p.99). A further ₹671.65 Cr (FY26A) is invested in the four joint ventures at cost, and ₹6,742.68 Cr is parent-level treasury (mutual funds ₹4,394.12 Cr, commercial paper ₹1,398.70 Cr, certificates of deposit ₹949.86 Cr) at FVTPL. (An earlier version of this line mislabelled the ₹20,680.44 Cr as RIIHL-only.) **Standalone is not used as the modelling basis** (per the user's explicit "consolidated" instruction) but is retained as a memo since it is the SOTP's own "Jio Standalone" building block (§8).

## 6. Ind AS 112 "Additional Information" — audited Net-Assets & PAT contribution by entity, FY26A (AR26 pp.139-140)

This mandatory Schedule III disclosure shows each group entity's contribution to **consolidated** net assets and profit — the best available audited anchor for the SOTP build (all figures already reflect JFSL's ownership %, i.e. no further stake adjustment needed for JVs held at 50%).

| Entity | Relationship | Net Assets (₹ Cr) | % of consol. Net Assets | PAT (₹ Cr) | % of consol. PAT | OCI (₹ Cr) | Total Comp. Income (₹ Cr) |
|---|---|---:|---:|---:|---:|---:|---:|
| **Jio Financial Services (Parent)** | Parent | 29,305.48 | 21.89% | 681.03 | 43.63% | 0.40 | 681.43 |
| **Reliance Industrial Investments & Holdings Ltd (RIIHL)** | Subsidiary 100% | 87,300.75 | 65.22% | 964.98 | 61.82% | 3,137.49 | 4,102.47 |
| Jio Payment Solutions Ltd | Subsidiary 100% | 178.77 | 0.13% | (30.29) | -1.94% | 0.21 | (30.08) |
| **Jio Credit Ltd** | Subsidiary 100% | 7,163.22 | 5.35% | 223.95 | 14.35% | 0.91 | 224.86 |
| Jio Insurance Broking Ltd | Subsidiary 100% | 141.96 | 0.11% | 45.73 | 2.93% | 0.07 | 45.80 |
| Jio Finance Platform & Service Ltd | Subsidiary 100% | 3.98 | 0.00% | (30.95) | -1.98% | 0.37 | (30.58) |
| Jio Leasing Services Ltd | Subsidiary 100% | 109.27 | 0.08% | (1.21) | -0.08% | 0.03 | (1.18) |
| Jio Payments Bank Ltd | Subsidiary 100%* | 284.85 | 0.21% | (59.35) | -3.80% | 0.37 | (58.98) |
| Jio Alternative Investment Manager Ltd | Subsidiary 100% | 0.86 | 0.00% | (0.14) | -0.01% | — | (0.14) |
| Consolidation adjustments (elimination) | — | (21,583.41) | -16.12% | (408.52) | -26.17% | — | (408.52) |
| Petroleum Trust | Assoc./JV (equity method), 100% beneficiary | 9,307.47 | 6.95% | 0.01 | 0.00% | — | 0.01 |
| **Reliance Services and Holdings Ltd (RSHL)** | Assoc./JV (equity method), 100%** | 21,107.51 | 15.77% | 307.70 | 19.71% | 2,022.76 | 2,330.46 |
| Reliance International Leasing IFSC Pvt Ltd | JV 50% | 45.35 | 0.03% | 35.95 | 2.30% | (3.13) | 32.82 |
| Jio BlackRock Investment Advisers Pvt Ltd | JV 50% | 107.02 | 0.08% | (66.48) | -4.26% | 0.00 | (66.48) |
| Jio BlackRock Asset Management Pvt Ltd | JV 50% | 229.91 | 0.17% | (98.83) | -6.33% | (0.09) | (98.93) |
| Jio BlackRock Trustee Pvt Ltd | JV 50% | 2.49 | 0.00% | (0.81) | -0.05% | (0.00) | (0.81) |
| Allianz Jio Reinsurance Ltd | JV 50% | 148.14 | 0.11% | (1.86) | -0.12% | — | (1.86) |
| **Total (consolidated)** | | **1,33,853.59*** | 100% | **1,560.90** | 100% | **5,159.38** | **6,720.28** |

*Ties to consolidated Total Equity. **RSHL is 100%-owned by RIIHL but was equity-accounted (not fully consolidated) as at 31-Mar-2026 — see §7.

**Reading this table:**
- **RIIHL alone is 65% of consolidated net assets and 62% of consolidated PAT** — by far the single largest value driver, and it is a pure investment/treasury vehicle, not an operating financial-services business.
- **RSHL (via the RIL-share-linked associate) is another 15.8% of net assets** with a disproportionately large 39% share of consolidated OCI (₹2,022.76 Cr) — confirming this vehicle carries the group's FVOCI-classified equity exposure (almost certainly RIL shares).
- **Jio Credit is the largest genuine *operating* business** at 5.35% of net assets / 14.35% of PAT — everything else customer-facing (Payments Bank, Insurance Broking, Payment Solutions, Leasing, the JioFinance app, and every BlackRock/Allianz JV) is currently **loss-making or immaterial**, still in build-out/incubation phase. Only Jio Insurance Broking (+₹45.73 Cr) and Jio Credit are net PAT-positive among the customer-facing entities.
- The large negative "Consolidation adjustments" line (-₹21,583.41 Cr net assets / -₹408.52 Cr PAT) is the standard elimination of JFSL's investment-in-subsidiaries against subsidiaries' own equity (per the accounting policy: "the carrying amount of the parent's investment in each subsidiary is offset/eliminated with the parent's portion of equity of each subsidiary" — AR26 p.113) plus intercompany profit eliminations; it is not a distinct business and is not separately valued in the SOTP.

## 7. The RIL-linked stake — the biggest, least-precisely-disclosed number in this model

- Published external estimates (Jul-2026 vintage) suggest the group's eventual stake in RIL, once fully built up, could be worth on the order of ₹1,26,000 Cr by around Mar-2028 — roughly 60%+ of a typical sum-of-the-parts value for JFSL on that basis. These are third-party constructs, not company-disclosed figures, and are used here only as background context, never as a named source or a model input.
- Independently, **RSHL/RIIHL became a full step-down subsidiary only effective 30-Apr-2026** — i.e. AFTER the FY26A (Mar-2026) year-end used throughout this model's audited historicals. The FY26A Ind AS 112 table above (§6) shows RSHL contributing only ₹21,107.51 Cr of (equity-method) net assets as at Mar-2026 — **an order of magnitude below** the six-figure (₹ Cr) external estimates for the eventual fully-built-up RIL-linked position. The gap implies a **large, still-in-progress build-up** of the RIL-linked position, funded in part by the ongoing promoter preferential-warrant issue (₹14,846 Cr total, ₹3,956.25 Cr received by Mar-2026, a further ₹5,930 Cr received in Q1FY27, balance ~₹6,000 Cr expected in subsequent quarters — AR26 Note 35(iv)).
- **Correction (found 2026-09-28):** JFSL's consolidated investments note (AR26 Note 5.1, p.121) DOES disclose a RIL share count — **48,18,84,012 Reliance Industries shares at ₹64,760.39 Cr (Mar-26; ₹61,445.03 Cr Mar-25; FVOCI)**, i.e. roughly 3.6% of RIL's ~1,353 Cr shares (RIL's share count is from the public record, not JFSL's AR). It was 24,09,42,006 shares / ₹71,600.74 Cr at Mar-24 (AR24 p.215; doubled by RIL's 1:1 bonus in FY25) and NIL at Mar-23, when the RIL-linked exposure sat in Petroleum Trust. The implied dividend per share (₹9.00 / ₹10.00 / ₹5.50 in FY24A/FY25A/FY26A from ₹216.85 / 240.94 / 265.04 Cr) matches RIL's public payouts. These shares are held by CONSOLIDATED entities — RSHL was equity-accounted at Mar-26 — so by elimination they sit in RIIHL (the holder is not named). What is NOT disclosed: RSHL's own asset schedule (₹46,198.66 Cr of non-current assets) and therefore the group's TOTAL RIL stake; any total-stake percentage in circulation remains an external estimate.
- **This model's approach:** use the audited Mar-2026 figures (RIIHL's full consolidated investment book ₹1,33,088.67 Cr; RSHL's equity-method net assets ₹21,107.51 Cr; Petroleum Trust ₹9,307.47 Cr) as the hard historical anchor for the SOTP's "Investment Company" bucket, and treat any further build-up toward a larger RIL stake as a **transparent, separately flagged forecast assumption** (not fabricated with false precision), without relying on or citing any third-party target price. **This is, by a wide margin, the single biggest source of valuation uncertainty in the SOTP** — a reader should treat the "Investment Company / RIL-linked stake" line as the item most likely to move the total.

## 8. SOTP structure adopted (mirrors the ICICI Bank "Subsidiary Valuation" sheet structure)

| SOTP Component | Basis (this model) | Stake | Audited FY26A anchor |
|---|---|---:|---:|
| Jio Standalone (parent, ex-subsidiaries) | P/BV on standalone net worth | 100% | Standalone PAT ₹681.03 Cr; net worth per BS memo |
| Jio Credit Limited (NBFC) | P/BV, cross-referenced to the standalone JCL model | 100% | Net worth ₹7,163.22 Cr; PAT ₹223.95 Cr (ties to JCL model exactly) |
| Jio Insurance Broking | P/E | 100% | PAT ₹45.73 Cr (only profitable customer-facing entity besides JCL) |
| Jio Payment Solutions | P/Sales (loss-making — TPV ₹52,226 Cr FY26A is the volume proxy) | 100% | PAT (30.29) Cr |
| Jio Payments Bank | P/BV (loss-making, structurally so — payments banks can't lend) | 100% | Net assets ₹284.85 Cr; PAT (59.35) Cr |
| Jio Leasing + Jio Finance Platform (app) + Jio Alternative Investment Manager | Book value (immaterial, early-stage) | 100% | Combined net assets ~₹114 Cr |
| Jio BlackRock AMC (JBAMPL) | % of AUM | 50% | AUM ₹15,218.06 Cr (Mar-26) / ₹18,412 Cr (Jun-26) |
| Jio BlackRock Investment Advisers + Trustee + Broking (wealth/broking JVs) | Book value (pre-revenue) | 50% | Combined net assets ~₹110 Cr |
| Allianz Jio Reinsurance | Book value (first full quarter of ops) | 50% | Net assets ₹148.14 Cr |
| Reliance International Leasing IFSC | Book value | 50% | Net assets ₹45.35 Cr |
| **RIIHL + RSHL + Petroleum Trust (Investment Company / RIL-linked stake)** | **Book value (≈ fair value via FVOCI/equity-method), the dominant bucket** | 100% | Combined ~₹1,17,715.73 Cr (RIIHL 87,300.75 + RSHL 21,107.51 + Petroleum Trust 9,307.47) |

Every multiple/basis above is a HOUSE-SELECTED judgement call calibrated to that business's stage of maturity (P/BV for a scaling lender, P/E for a profitable fee business, %AUM for an asset manager, book value for pre-revenue or structurally loss-making entities) — not a third-party target price. No external SOTP comparison is carried in the model itself.

## 9. Quarterly trend, FY26A + Q1FY27A (₹ Mn, as compiled from company disclosures)

| | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 |
|---|---:|---:|---:|---:|---:|
| Interest Income | 3,629 | 3,924 | 5,041 | 6,425 | 9,616 |
| Interest Expense | 988 | 1,358 | 2,124 | 2,981 | 4,183 |
| Net Interest Income | 2,641 | 2,566 | 2,918 | 3,444 | 5,433 |
| Other Income | 2,566 | 6,100 | 3,969 | 3,772 | 10,430 |
| Total Income | 5,207 | 8,666 | 6,887 | 7,216 | 15,862 |
| Operating Expenses | 1,547 | 2,874 | 3,350 | 3,945 | 5,729 |
| Operating Profit | 3,659 | 5,791 | 3,537 | 3,271 | 10,134 |
| Provisions & Loan Losses | 70 | 132 | 186 | 274 | 246 |
| Share of profit of JV & Associates | 315 | 2,172 | 360 | 388 | (191) |
| Profit Before Tax | 3,904 | 7,831 | 3,711 | 3,385 | 9,697 |
| Tax | 943 | 880 | 1,021 | 663 | 1,394 |
| Net Profit | 2,961 | 6,950 | 2,690 | 2,722 | 8,303 |
| NBFC AUM (₹ Cr, i.e. /10) | 11,700 | 14,710 | 19,050 | 25,710 | 30,700 |
| Jio Payments Bank CASA customers (m) | 2.6 | 3.0 | 3.2 | 3.7 | 3.9 |
| Jio Payments Bank Deposits (₹ Cr) | 358 | 421 | 507 | 544 | 617 |
| Jio Payment Solutions TPV (₹ Cr) | 7,700 | 13,600 | 16,300 | 14,600 | 19,200 |
| AMC AUM (₹ Cr) | 17,900 | 16,000 | 15,000 | 15,200 | 18,400 |

Q1FY27 highlights: NBFC AUM crossed ₹307B (+19% QoQ); consolidated PAT ₹8,303 Mn (+180% YoY) boosted by ₹5,100 Mn dividend income (incl. RIL dividends via RIIHL) and a ₹2,100 Mn one-off gain in the year-ago quarter from Payments Bank consolidation; core PBT (ex-dividend) grew 18% YoY; second tranche of ₹5,930 Cr received from the promoter warrant issue (cumulative ₹9,890 Cr of ₹14,846 Cr); Jio Credit CRAR 22.35%, D/E 3.9x (Mar-26: 3x) — **note this is JCL's OWN CRAR, already lower than the 25.91% FY26A year-end figure in the standalone JCL model, continuing the fast de-capitalisation trend flagged there.**

## 10. What this model deliberately does NOT do

- **Does not fabricate a total RIL stake %** — JFSL discloses the consolidated entities' 48.19 Cr RIL shares (see §7 correction) but not RSHL's holdings, so the group's total stake is not disclosed; only an external ~6.1%-type estimate exists in circulation, and this model does not cite or rely on it as a formula input (the Subsidiary Profile tab carries a clearly-labelled illustrative calculation that feeds nothing).
- **Does not build a full separate P&L for each small subsidiary** (Insurance Broking, Payment Solutions, Payments Bank, the BlackRock JVs) beyond what the audited Ind AS 112 table discloses (Net Assets + PAT + OCI) — JFSL does not publish subsidiary-level revenue/opex breakdowns, and inventing one would be false precision.
- **Does not treat the FY26A "flat consolidated PAT despite NBFC hypergrowth" as a bug** — it is the correct reading of a holding company simultaneously scaling one profitable business (Jio Credit) while funding the incubation losses of six others (Payments Bank, Payment Solutions, the app platform, AMC, wealth, broking, reinsurance).
- **Does not name any third-party research report or firm** anywhere in this document or the model — any external commentary consulted during research is used purely as background context to sanity-check assumptions, never as a cited or attributed source.
