# Cholamandalam Investment & Finance Company Ltd (CIFC / CHOLAFIN) — Financial Data Extract

Source of record for the model `build_cifc_model.py`. All figures **standalone, Ind-AS, Rs Crore** unless noted.
FY23A–FY26A are hardcoded audited actuals; FY27E–FY30E are driven.

**Local source PDFs** (folder `D:\AI Work\NBFCs\Cholamandalam Investment & Finance Company Ltd\`):
- `Annual Reports\Cholamandalam Investments AR 2024.pdf` (334 pp) — FY23 & FY24 standalone statements + notes.
- `Annual Reports\Cholamandalam Investments AR 2026.pdf` (354 pp) — FY25 & FY26 standalone statements + notes.
- `Quarterly PPT\Cholamandalam Investment Q1FY26..Q1FY27 PPT.pdf` — quarterly standalone summaries.
- `"Cholamandalam Investment and Finance Company Limited Q1FY27 Earning Call Transcript.pdf` (20 pp; filename starts with a curly quote `"`) — **the CIFC NBFC concall, 28-Jul-2026** — used for FY27 guidance (see §9).
- `Cholamandalam Financial Holdings Ltd Earnings Call*.pdf` — **NOT CIFC**: this is the *Cholamandalam MS General Insurance* (Chola MS) call, a general-insurance JV of the *holding* company (CFHL). Ignore for the NBFC model.

Extraction: `pdfplumber` page-by-page, `extract_text(x_tolerance=1.5, layout=True)`, UTF-8 stdout wrapper (`scratchpad\ext.py`). `pdftotext -layout` mangles Chola's two-column statements.

---

## 1. Standalone P&L  [AR24 p149 (FY23, FY24) ; AR26 p167 (FY25, FY26)]

| Rs Cr | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Interest Income | 12,082.18 | 17,613.68 | 23,719.96 | 28,372.63 |
| Net gain on derecognition of fin. instruments (assignment) | — | — | 159.04 | 439.11 |
| Fee & commission income | 524.37 | 1,046.58 | 1,666.45 | 2,053.48 |
| Net gain on fair value change | 69.40 | 160.55 | 196.57 | 111.38 |
| Sale of Services | 81.09 | 24.41 | 3.55 | 5.14 |
| **Total Revenue from Operations** | 12,757.04 | 18,845.22 | 25,745.57 | 30,981.74 |
| Other Income | 220.94 | 371.06 | 309.19 | 463.10 |
| **Total Income** | 12,977.98 | 19,216.28 | 26,054.76 | 31,444.84 |
| Finance costs | 5,748.75 | 9,230.61 | 12,484.85 | 14,374.20 |
| Impairment of financial instruments (net) | 849.68 | 1,321.80 | 2,494.26 | 3,535.83 |
| Employee benefits expense | 1,265.68 | 2,330.55 | 3,280.51 | 4,152.80 |
| Depreciation & amortisation | 118.88 | 195.77 | 242.12 | 281.32 |
| Other expenses | 1,395.30 | 1,555.45 | 1,816.15 | 2,140.03 |
| **Total Expenses** | 9,378.29 | 14,634.18 | 20,317.89 | 24,484.18 |
| **Profit Before Tax** | 3,599.69 | 4,582.10 | 5,736.87 | 6,960.66 |
| Current tax | 881.72 | 1,198.28 | 1,713.10 | 2,049.43 |
| Tax — earlier years | 0.21 | (13.51) | 10.22 | (38.75) |
| Deferred tax | 51.56 | (25.43) | (244.98) | (269.61) |
| **Total tax** | 933.49 | 1,159.34 | 1,478.34 | 1,741.07 |
| **Profit After Tax** | 2,666.20 | 3,422.76 | 4,258.53 | 5,219.59 |
| Other Comprehensive Income (net) | 33.81 | (60.11) | (141.46) | 172.47 |
| EPS basic (Rs, FV Rs 2) | 32.45 | 41.20 | 50.67 | 61.83 |
| EPS diluted (Rs) | 32.40 | 41.09 | 50.55 | 61.68 |

Model definitions: **Net Total Income (NTI / "Net Income") = Total Income − Finance costs** (company basis;
= 7,229.23 / 9,985.67 / 13,569.91 / 17,070.64 — ties to AR26 p30 "Net Income Margin" line and PPT "Net Income").
**Operating expenses = Employee + Depreciation + Other** (= 2,779.86 / 4,081.77 / 5,338.78 / 6,574.15 — ties to
AR26 p94 "Operating Expenses" 5,339 / 6,574). **Operating Profit (PPOP) = NTI − Opex** (= 4,449 / 5,904 / 8,231 / 10,496,
AR26 p30). FY23A/FY24A have **no separate "Net gain on derecognition" (assignment) line** — the disclosure begins FY25
(15-yr snapshot Q1FY27 PPT p11: "Gain on Assignment" nil FY22–FY24, 159 FY25, 439 FY26).

**Dividend** [AR26 p62–65, p3–4]: Rs 2.00 per share (100% of Rs 2 FV) every year FY22A–FY26A — FY26 = 65% interim
(Rs 1.30, paid Feb-26) + 35% final (Rs 0.70). Cash "Dividend – Equity": Rs 168.14 Cr FY25A, Rs 169.60 Cr FY26A;
"Dividends Paid" Rs 168.11 / 169.52 Cr. Payout ~3% of PAT (deliberate — high-growth compounder retaining capital).

---

## 2. Standalone Balance Sheet  [AR24 p148 (FY23, FY24) ; AR26 p166 (FY25, FY26)]

Model summary lines (each column ties to reported Total Assets to the rupee; also ties to AR26 p62 10-yr highlights):

| Rs Cr | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Equity Share Capital (FV Rs 2) | 164.48 | 168.06 | 168.25 | 170.48 |
| Other Equity | 14,131.57 | 19,388.45 | 23,459.15 | 30,233.54 |
| **Net Worth** | 14,296.05 | 19,556.51 | 23,627.40 | 30,404.02 |
| Debt Securities | 19,682.41 | 24,812.76 | 30,133.99 | 40,636.05 |
| Borrowings (other than debt securities) | 73,186.19 | 1,04,511.13 | 1,33,791.98 | 1,56,528.78 |
| Subordinated Liabilities | 4,487.46 | 5,149.69 | 11,020.14 | 13,701.73 |
| **Total Borrowings** | 97,356.06 | 1,34,473.58 | 1,74,946.11 | 2,10,866.56 |
| Other Liabilities & Provisions¹ | 1,863.40 | 2,420.68 | 3,074.08 | 3,799.27 |
| **Total Liabilities & Equity** | 1,13,515.51 | 1,56,450.77 | 2,01,647.59 | 2,45,069.85 |
| Loans (net of ECL) | 1,04,748.32 | 1,44,424.29 | 1,81,929.90 | 2,17,571.16 |
| Investments | 3,620.02 | 4,100.23 | 6,390.39 | 6,638.05 |
| Fixed Assets² | 459.07 | 1,569.59 | 1,782.85 | 1,895.45 |
| Other Assets³ | 1,726.68 | 2,036.51 | 2,143.77 | 4,353.80 |
| Cash & Bank Balances⁴ | 2,961.42 | 4,320.15 | 9,400.68 | 14,611.39 |
| **Total Assets** | 1,13,515.51 | 1,56,450.77 | 2,01,647.59 | 2,45,069.85 |

1. Derivative liab + all payables + other financial liab + provisions + other non-financial liab.
2. PP&E + CWIP + intangibles + intangibles-under-development + investment property.
3. Derivative asset + trade/other receivables + other financial assets + current-tax asset + deferred-tax asset +
   other non-financial assets + asset-held-for-sale. **FY26A is inflated by the Rs 1,701.06 Cr derivative-asset MTM**
   (hedge gain on the USD/FCNR-B borrowing book; FY25A was only Rs 203.32 Cr) — the forecast normalises this ratio.
4. Cash & cash equivalents + bank balances other than cash & cash equivalents (ties to AR26 p62: 2,961 / 4,320 / 9,401 / 14,611).

**FY24 equity raise** [AR24 p23, p52, p87–88, p188]: Chola raised **Rs 4,000 Cr** in Aug-2023 — a composite QIP:
Rs 2,000 Cr equity (1,69,49,152 shares at Rs 1,180, i.e. Rs 1,178 premium → Rs 1,996.61 Cr to Securities Premium) +
Rs 2,000 Cr Compulsorily Convertible Debentures (CCDs, VWAP-linked conversion ref Rs 1,650, sit in Debt Securities /
borrowings until converted). This is the driver of the FY24A Net-Worth step-up (14,296 → 19,557) and the CRAR bump
(17.13% → 18.57%). No equity raised since.

---

## 3. Segment Information  [AR24 p197–198 (FY23, FY24) ; AR26 p218–219 (FY25, FY26)]

Chola reports a **full segment P&L** under Ind AS 108 across four segments: **Vehicle Finance (VF), Loan Against
Property (LAP), Home Loans (HL), Other Loans (Others = CSEL + SBPL + SME + Gold)**, plus **Unallocable**.

**Interest Income by segment (Rs Cr):**

| | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Vehicle Finance | 8,073.59 | 10,376.09 | 12,879.22 | 15,180.05 |
| Loan Against Property | 2,073.95 | 2,901.14 | 4,136.19 | 5,143.92 |
| Home Loans | 885.58 | 1,586.69 | 2,317.01 | 2,967.33 |
| Other Loans | 773.25 | 2,292.70 | 3,746.74 | 4,280.44 |
| Unallocable | 275.81 | 457.06 | 640.80 | 800.89 |
| **Total** | 12,082.18 | 17,613.68 | 23,719.96 | 28,372.63 |

**Segment Assets (≈ segment gross loans; Rs Cr):**

| | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Vehicle Finance | 66,722.81 | 84,455.70 | 1,01,247.83 | 1,19,557.39 |
| Loan Against Property | 20,473.73 | 29,036.23 | 38,927.46 | 45,808.08 |
| Home Loans | 8,018.01 | 13,047.52 | 18,131.26 | 22,448.37 |
| Other Loans | 9,521.30 | 17,810.46 | 23,623.35 | 29,792.68 |
| **Total segment assets** | 1,04,735.85 | 1,44,349.91 | 1,81,929.90 | 2,17,606.52 |

**Segment PBT (Rs Cr):** VF 2,243.01 / 2,523.04 / 2,824.21 / 3,144.67 · LAP 728.79 / 923.41 / 1,396.43 / 2,158.97 ·
HL 296.02 / 469.90 / 693.12 / 857.36 · Others 48.62 / 362.01 / 577.77 / 518.55 · Unalloc 283.25 / 303.74 / 245.34 / 281.11
· **Total 3,599.69 / 4,582.10 / 5,736.87 / 6,960.66**.

**Segment Finance costs (Rs Cr):** VF 3,870.46 / 5,426.01 / 6,723.05 / 7,613.76 · LAP 1,134.21 / 1,722.08 / 2,470.33 /
2,867.62 · HL 395.06 / 770.18 / 1,152.26 / 1,455.73 · Others 349.02 / 1,056.25 / 1,614.30 / 1,857.91 · Unalloc
0 / 256.09 / 524.91 / 579.18.

**AUM by product, FY26A (Rs Cr)** [AR26 p28, p27, p64, p89–90 ; Q1FY27 PPT p13]: Vehicle Finance 1,19,558 (disb 62,123) ·
Loan Against Property 52,295 (disb 20,459) · Home Loans 22,688 (disb 7,363) · Consumer & Small Enterprise Loans (CSEL)
15,113 (disb 10,249) · SME 9,338 · Gold 1,804 · SBPL ≈ 3,400 (balance). Total AUM Rs 2,42,630 Cr; **Business AUM (net of
provisions) Rs 2,24,334 Cr**.

---

## 4. Asset Quality — Ind-AS Stage 1/2/3  [AR24 p166–167 (Note 9, 9.1) ; AR26 p166, p184–186 (Note 9, 9.1) ; AR26 p94, p30]

Consolidated across Term loans + Bills discounted + Finance lease (lease line begins FY25; immaterial).

**Gross carrying amount (Rs Cr):**

| | Stage 1 | Stage 2 | Stage 3 | Total |
|---|--:|--:|--:|--:|
| FY23A | 99,912.56 | 3,943.08 | 3,221.60 | 1,07,077.24 |
| FY24A | 1,40,078.41 | 3,221.78 | 3,644.81 | 1,46,945.00 |
| FY25A | 1,75,430.35 | 4,696.98 | 5,213.01 | 1,85,340.34 |
| FY26A | 2,09,689.19 | 5,485.81 | 6,766.56 | 2,21,941.56 |

**ECL / impairment allowance (Rs Cr):**

| | Stage 1 | Stage 2 | Stage 3 | Total |
|---|--:|--:|--:|--:|
| FY23A | 444.68 | 402.23 | 1,482.01 | 2,328.92 |
| FY24A | 541.35 | 286.29 | 1,693.07 | 2,520.71 |
| FY25A | 633.41 | 416.99 | 2,360.05 | 3,410.44 |
| FY26A | 727.00 | 443.75 | 3,199.65 | 4,370.40 |

Derived: **Gross Stage 3 %** 3.01 / 2.48 / 2.81 / 3.05 · **PCR (Stage-3 ECL / Stage-3 gross)** 46.0 / 46.5 / 45.3 / 47.3
(ties AR26 p94: 45.3% → 47.3%) · Stage-1 coverage 0.45 / 0.39 / 0.36 / 0.35% · Stage-2 coverage 10.20 / 8.89 / 8.88 / 8.09%.

**RBI / IRACP GNPA %** (whole-borrower, RBI norms — Chola reports both) [Q1FY27 PPT p11 15-yr snapshot ; AR26 p30]:
FY23A 4.6 / FY24A 3.5 / FY25A 4.0 / FY26A 4.4. **RBI NNPA %**: 3.1 / 2.3 / 2.6 / 2.9. (i.e. GNPA-RBI runs ~140 bps above
Ind-AS Gross Stage 3 — RBI classification captures the whole borrower at 90+ dpd; both shown on the Asset Quality tab.)

**Write-offs (incl. loss on disposal of repossessed collateral; Rs Cr)** [AR24 p167–168 ; AR26 p185]:
FY23A 837.54 (of which repo-loss Rs 566.57) · FY24A 1,119.77 (repo-loss Rs 516.90) · FY25A 1,601.63 · FY26A 2,566.70.
**Opening ECL 1-Apr-2022** (= FY22 close, for the movement cross-check): Rs 2,328.68 Cr (Term 2,291.15 + Bills 37.53) [AR24 p167].
**Management overlay**: Rs 200 Cr created Q4FY26, retained (0.09% of FY26 average assets) [AR26 p94 ; Q4FY26 PPT p19 note].

---

## 5. Capital Adequacy — RBI Scale-Based Regulation (NBFC – Upper Layer)  [AR24 p240 (xv) ; AR26 p257 (XVI)]

| Rs Cr | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|
| Tier I Capital | 14,337.71 | 19,071.71 | 23,439.10 | 28,988.17 |
| Tier II Capital | 2,281.16 | 4,383.60 | 8,677.91 | 8,809.69 |
| **Total Capital** | 16,618.87 | 23,455.31 | 32,117.01 | 37,797.86 |
| Total Risk Weighted Assets | 96,992.70 | 1,26,298.79 | 1,62,651.93 | 1,96,827.32 |
| Tier I % | 14.78% | 15.10% | 14.41% | 14.73% |
| Tier II % | 2.35% | 3.47% | 5.34% | 4.48% |
| **CRAR %** | 17.13% | 18.57% | 19.75% | 19.21% |
| RWA / Total Assets | 0.854x | 0.807x | 0.807x | 0.803x |

FY26A: sub-debt raised as Tier-II Rs 2,502 Cr; PDI (perpetual debt, in Tier I) issued Rs 100 Cr, closing PDI balance
Rs 2,576 Cr (8.89% of Tier I). RBI minimum CRAR 15%, Tier I 10%. Q1FY27A CRAR 19.81% / Tier I 14.81% [Q1FY27 PPT p8].

---

## 6. Disbursement & AUM history  [AR26 p30, p62 ; Q1FY27 PPT p11]

| Rs Cr | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|--:|--:|--:|--:|--:|
| Disbursements | 35,490 | 66,532 | 88,725 | 1,00,869 | 1,11,642 |
| AUM (total, incl. off-book) | 82,904 | 1,12,782 | 1,53,718 | 1,99,876 | 2,42,630 |
| Business AUM (net of provisions) | 76,907 | 1,06,498 | 1,45,572 | 1,84,746 | 2,24,334 |
| Branches | 1,145 | 1,191 | 1,387 | 1,613 | 1,761 |
| Book Value per share (Rs) | 142.59 | 174.02 | 232.64 | 280.96 | 356.84 |

AUM growth 36.0 / 36.3 / 30.0 / 21.4 % FY23A–FY26A (decelerating). **Q1FY27A** [Q1FY27 PPT p8, p19]: Disbursements
Rs 29,612 Cr (+22%), AUM Rs 2,54,392 Cr, Business AUM Rs 2,33,586 Cr, PAT Rs 1,654 Cr (+46%), PBT Rs 2,220 Cr (+45%),
ROE 21.2%, NIM 8.2%, Stage-3 3.29%, GNPA-RBI 4.50%, CAR 19.81%.

---

## 7. Quarterly standalone trend  [Q4FY26 PPT p19 (FY26 quarters) ; Q1FY27 PPT p19–21 (Q1FY27)]

| Rs Cr | Q1FY26 | Q2FY26 | Q3FY26 | Q4FY26 | Q1FY27 | FY26A |
|---|--:|--:|--:|--:|--:|--:|
| Disbursements | 24,325 | 24,442 | 29,962 | 32,913 | 29,612 | 1,11,642 |
| AUM (period-end) | 2,07,663 | 2,14,906 | 2,27,770 | 2,42,630 | 2,54,392 | 2,42,630 |
| Total Income | 7,331 | 7,590 | 7,985 | 8,539 | 8,933 | 31,445 |
| Finance charges | 3,466 | 3,516 | 3,643 | 3,749 | 4,003 | 14,374 |
| Net Income (NTI) | 3,865 | 4,075 | 4,342 | 4,789 | 4,930 | 17,071 |
| Operating expenses | 1,453 | 1,617 | 1,699 | 1,805 | 1,787 | 6,574 |
| Net credit losses | 882 | 897 | 910 | 846 | 922 | 3,536 |
| PBT | 1,530 | 1,561 | 1,733 | 2,137 | 2,220 | 6,961 |
| Tax | 394 | 405 | 445 | 497 | 567 | 1,741 |
| PAT | 1,136 | 1,155 | 1,288 | 1,641 | 1,654 | 5,220 |
| NIM % | 7.8 | 7.9 | 8.0 | 8.4 | 8.2 | 8.0 |
| Cost of Funds % | 7.0 | 6.8 | 6.7 | 6.6 | 6.7 | 6.8 |
| ROA-PBT % | 3.1 | 3.0 | 3.2 | 3.8 | 3.7 | 3.3 |
| ROA-PAT % | 2.3 | 2.2 | 2.4 | 2.9 | 2.8 | 2.5 |
| Gross Stage 3 | 6,040 | 6,627 | 7,013 | 6,767 | 7,565 | 6,767 |
| ECL — Stage 3 | 2,640 | 2,865 | 3,018 | 3,200 | 3,459 | 3,200 |
| PCR — Stage 3 % | 43.7 | 43.2 | 43.0 | 47.3 | 45.7 | 47.3 |
| Cost to Net Income % | 37.6 | 39.7 | 39.1 | 37.7 | 36.3 | 38.5 |

Q3FY26 NCL includes a Rs 64 Cr ARC-sale impact in HL (recovery proceeds sit in Other Income). Q4FY26 NCL includes the
Rs 200 Cr management overlay (0.35% of Q4 average assets).

---

## 8. Consolidated (memo only)

Consolidated PAT FY26A Rs 5,232.61 Cr vs FY25A Rs 4,262.70 Cr [AR26 p94] — barely above standalone (Rs 5,219.59 /
4,258.53). Subsidiaries: **Cholamandalam Securities Ltd** (broking, 100%), **Cholamandalam Leasing Ltd** (formerly Chola
Home Finance, 100%). The lending business is ~100% inside the standalone entity; consolidation adds < 0.3% to PAT. The
group's *general insurance* arm (Chola MS) and *risk services* sit under the **holding company (Cholamandalam Financial
Holdings Ltd)**, not under CIFC. Standalone is the sole modelling basis; consolidated shown as an Executive-Summary memo.

---

## 9. Q1FY27 earnings-call guidance (28-Jul-2026)  [`"…Q1FY27 Earning Call Transcript.pdf`]

Management (Vellayan Subbiah – Exec Chairman; Ravindra Kundu – MD & CEO; Arul Selvan – CFO):

- **Growth:** AUM growth **22–23% held for FY27** ("23% we have already achieved… doable"; "we can still deliver 22%
  disbursement growth in Q3 and Q4"). Like-for-like disbursement growth ~20% (HL/LAP), ~21% VF, 30%+ SBPL/CSEL.
  From Q1FY27, **mortgage (HL/LAP/SBPL) + used-vehicle disbursements are recognised on cheque-honoured / bank-debit date**
  (not handover) — one-time optical drag in H1FY27, aligns from Q2; marginally lifts reported yields (not-yet-earning
  assets drop out of the AUM denominator).
- **Credit cost:** **~1.5% net credit cost for FY27 — already achieved in Q1FY27** (down from 1.8% FY26); "by end of this
  financial year, it will only improve". CSEL NCL 6.7% → 4.7%; VF reducing; LAP loan losses ~0.3%; SBPL NCL ~2.3%
  (steady ~2.5%). **Rs 200 Cr management overlay fully intact / not consumed** — view at FY27 year-end. PD/LGD refresh
  now in the December quarter (was March).
- **Cost of funds:** **flat for FY27** as % of average assets (baking a 25–50 bps repo hike; incremental CoF +~10 bps;
  H1 low / H2 higher). Bank loans ~50% of borrowings, ~25–30% MCLR-linked (1–3M MCLR, no premium).
- **NIM:** 8.2% in Q1FY27, management "hoping to hold it" ("NIM will improve" on CV & gold mix — hedged).
- **Profitability:** **PBT-ROTA "3.5% is a minimum number we have said"** — delivered 3.7% in Q1FY27; "try to hold it or
  improve it". ROE 21.2% Q1FY27.
- **Capital:** CRAR 19.81% / Tier I 14.81% (Jun-26), "ample headroom", no raise plans. Of the Rs 2,000 Cr FY24 CCDs:
  **Rs 1,370 Cr converted to equity in FY26** (already in FY26A share count), Rs 200 Cr in Jul-2026, **remaining Rs 430 Cr
  expected Oct-2026** → ~Rs 630 Cr shifts Debt Securities → equity in FY27. "Very small… not a game changer."
- **Segments:** Gold AUM Rs 2,000 Cr+ → **target Rs 5,000 Cr by FY27-end**, +360 branches, yields ~16–17%. CSEL PBT-ROTA
  3.3% (ahead of plan) → 3.6–3.7%+. SBPL pretax ROA 7.9%. LAP/HL/CSEL/SBPL all targeted above group ROA. VF +125
  resident-locations → branches.
- **Risks management flags:** H2FY27 El Nino / weak monsoon (92% vs 96% normal), West Asia conflict, US tariffs —
  "1 or 2 quarters we can predict", no visibility beyond.

## 10. Forecast drivers (FY27E–FY30E)

Calibrated to the §9 Q1FY27 call guidance + CIFC's FY24A–26A ratio history.

| Driver | FY27E | FY28E | FY29E | FY30E | Basis |
|---|--:|--:|--:|--:|---|
| Net advances growth | 22% | 20% | 19% | 18% | **guidance: AUM growth 22–23% FY27**; base compounds |
| Blended yield on avg net advances | 14.25% | 14.20% | 14.15% | 14.10% | implied FY26A 14.2%; NIM held 8.2%, recognition change lifts yield |
| Cost of funds — Debt Securities | 7.90% | 7.80% | 7.72% | 7.68% | **guidance: CoF flat FY27** (repo hike baked in), then ease |
| Cost of funds — Borrowings-other | 7.32% | 7.22% | 7.15% | 7.10% | bank TL (50%, part MCLR-linked) + securitisation + hedged ECB |
| Cost of funds — Subordinated | 8.72% | 8.70% | 8.65% | 8.60% | legacy sub-debt + PDI coupons |
| Fee & commission income growth | 18% | 16% | 15% | 14% | FY26A +23%; cross-sell + insurance distribution |
| Assignment gain (% of prior net advances) | 0.20% | 0.20% | 0.20% | 0.20% | FY26A Rs 439 Cr ≈ 0.24% of loans; volatile |
| Employee cost (% of prior total assets) | 2.00% | 1.95% | 1.90% | 1.88% | FY26A 2.06%; operating leverage |
| Depreciation (% of prior fixed assets) | 15.0% | 15.0% | 14.5% | 14.0% | FY26A 15.8% |
| Target Cost / NTI (solves Other Expenses) | 38.0% | 37.5% | 37.0% | 36.5% | FY26A 38.5%, was 40.9% FY24A |
| Credit cost (% of avg gross advances) | 1.50% | 1.45% | 1.35% | 1.30% | **guidance: ~1.5% FY27, "will only improve"**; overlay intact |
| Effective tax rate | 25.0% | 25.0% | 25.0% | 25.0% | FY26A 25.0% |
| Borrowings / Net advances (x) | 0.97 | 0.97 | 0.97 | 0.97 | FY26A 0.969x |
| Other Liab & Provisions (% of net advances) | 1.70% | 1.70% | 1.70% | 1.70% | FY26A 1.75% |
| Investments (% of borrowings) | 3.10% | 3.10% | 3.10% | 3.10% | FY26A 3.15% (SLR/liquidity book) |
| Other Assets (% of net advances) | 1.50% | 1.50% | 1.50% | 1.50% | FY26A 2.00% inflated by Rs 1,701 Cr derivative MTM |
| Fixed-asset capex growth (pre-dep.) | 8% | 8% | 7% | 7% | — |
| Dividend per share (Rs, FV Rs 2) | 2.00 | 2.00 | 2.00 | 2.00 | flat "100%" since FY13; ~3% payout |
| Tier II annual increment | +300 | +300 | +300 | +300 | sub-debt issuance keeps pace with RWA |
| RWA / Total Assets (x) | 0.81 | 0.81 | 0.81 | 0.81 | FY23A–26A 0.80–0.85x |

**Not modelled (memos):** (a) ~Rs 630 Cr CCD → equity conversion in FY27 (+~Rs 630 Cr Net Worth / Tier I, +~20 bps CRAR,
+~0.4 Cr shares); (b) a possible FY27 year-end release of the Rs 200 Cr overlay (upside to PAT).

**Model FY27E output:** PAT Rs ~6,490 Cr (+24%), net advances +22%, credit cost 1.50%, Cost/NTI ~38%, ROE ~19.3%,
model RoTA-PBT ~3.2% (≈ 3.4–3.5% on the company averaging basis — at/above the guided floor), CRAR ~18.4%.

CMP in `Ratios!B3` is a manual reference price (default 1500) — not in any filing; preserved across rebuilds.
