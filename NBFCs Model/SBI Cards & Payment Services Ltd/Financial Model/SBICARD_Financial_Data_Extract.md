# SBI Cards and Payment Services Ltd - Financial Data Extract

Model: `SBI Card - Financial Model.xlsx`; builder: `build_sbicard_model.py` (run it to rebuild; it keeps `Ratios!B3`).
Built 25-Nov-2026. Units Rs Crore (Ratios tab Rs Mn). No subsidiary, so there is a single set of accounts.
Page numbers are PDF page indices.

## 1. Sources

| Code | Document | Pages used |
|---|---|---|
| AR2026 | Annual report FY2025-26 | BS 339, P&L 340, cash flow 341-342; notes 366-386; capital 388-389; stage / PD / LGD 398-404; RBI disclosures 428-436; MD&A 206-210; five-year panel 52 |
| AR2025 | Annual report FY2024-25 | BS 319, P&L 320; other non-financial assets 352; borrowings 355; other liabilities 358; income and expense notes 363-365; PD / LGD / ECL 385-386; MD&A 190-191 |
| AR2024 | Annual report FY2023-24 | BS 238, P&L 239; notes 270-283; capital 288; ECL 302-305; RBI disclosures 331-337; MD&A 116, 123-124 |
| AR2023 | Annual report FY2022-23 | BS 197, P&L 198; notes 225-238; capital 242-243; ECL 256-259; RBI disclosures 283-292; MD&A 89-98 |
| AR2022 | Annual report FY2021-22 | BS 176, P&L 177; capital 224, 264; business metrics 42-43, 89, 96 |
| PPT | Investor presentations Q1FY26 to Q2FY27 | business 7-8; revenue mix 12; asset quality 14; portfolio 15; borrowings and CAR 17; BS 23; P&L 24; returns 25; market share 27 |
| Result | Q2FY27 results (23-Oct-2026) | BS 3; notes 5 (NBFC layer, Rs 100 Cr overlay, no subsidiary) |
| Call | Q2FY27 earnings call, 23-Oct-2026 | guidance (section 5) |

## 2. Annual income statement (Rs Cr)

| Line | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|---|
| Interest on loans | 4,821.20 | 6,050.17 | 7,744.72 | 9,070.42 | 9,486.10 |
| Investment + deposit interest | 44.83 | 102.80 | 182.40 | 276.89 | 415.03 |
| Interchange | 2,557.89 | 3,557.79 | 4,294.16 | 3,915.65 | 5,110.88 |
| Fee-based (instance) | 1,870.51 | 2,075.84 | 2,740.26 | 2,874.26 | 2,817.46 |
| Membership | 798.16 | 970.52 | 1,130.27 | 1,212.98 | 1,237.89 |
| Sale of services | 132.19 | 165.77 | 163.61 | 126.46 | 73.00 |
| Business development incentive | 447.61 | 740.30 | 709.85 | 592.34 | 756.67 |
| Insurance commission | 4.88 | 3.45 | 3.15 | 3.22 | 2.60 |
| Other income | 624.25 | 619.03 | 515.08 | 564.93 | 807.99 |
| of which bad debts recovered | 503.05 | 584.96 | 491.18 | 555.25 | 686.40 |
| **Total income** | 11,301.52 | 14,285.67 | 17,483.50 | 18,637.15 | 20,707.62 |
| Finance costs | 1,027.32 | 1,647.63 | 2,595.22 | 3,178.40 | 3,071.58 |
| Fees & commission expense | 1,022.63 | 1,371.50 | 1,642.14 | 633.24 | 1,212.86 |
| Impairment | 2,255.84 | 2,159.05 | 3,287.42 | 4,871.51 | 4,962.39 |
| Employee | 472.71 | 561.89 | 569.69 | 589.56 | 661.01 |
| D&A | 148.56 | 163.81 | 196.75 | 146.82 | 136.25 |
| Operating & other (FY22 incl. Rs 1.81 Cr FV / derecognition losses) | 4,202.30 | 5,351.22 | 5,960.48 | 6,636.94 | 7,750.34 |
| PBT | 2,172.16 | 3,030.57 | 3,231.80 | 2,580.68 | 2,913.19 |
| PAT | 1,616.14 | 2,258.47 | 2,407.88 | 1,916.41 | 2,166.71 |
| EPS basic (Rs) | 17.16 | 23.92 | 25.39 | 20.15 | 22.77 |

Operating-expense detail (sales promotion, rewards, card transaction, collection, data processing, variable lease,
professional, plastic cards, advertisement, surcharge waiver) is hard-coded in the PL tab from note 31/32/33; "all
other" is the balancing figure to the note total.

## 3. Balance sheet notes

- Balance sheet lines are in the BS tab; every year ties to reported total assets (34,648.43 / 45,545.56 / 58,171.23 /
  65,545.80 / 66,327.79).
- Combined lines: trade receivables + other financial assets; current + deferred tax; PPE + CWIP + intangibles (incl.
  under development) + right-of-use; cash + other bank balances; FY23 other financial liabilities include a Rs 1.10 Cr
  derivative.
- Unamortised card-acquisition cost (current + non-current): 754.72 / 1,051.31 / 1,090.96 / 1,148.60 / 1,037.65.
- Borrowing composition (WC loans / term loans / CP / NCD / sub debt) from the borrowing notes.

## 4. Asset quality and capital

| | FY22A | FY23A | FY24A | FY25A | FY26A |
|---|---|---|---|---|---|
| Stage 1 gross | 27,931.49 | 37,546.64 | 46,539.14 | 51,321.09 | 53,466.28 |
| Stage 2 gross | 2,656.46 | 2,217.45 | 2,902.22 | 2,801.21 | 2,089.85 |
| Stage 3 gross | 693.42 | 957.53 | 1,404.23 | 1,718.00 | 1,370.10 |
| ECL stage 1 | 455.91 | 647.39 | 727.96 | 448.91 | 687.99 |
| ECL stage 2 | 185.69 | 104.41 | 127.43 | 538.32 | 464.95 |
| ECL stage 3 | 452.52 | 608.83 | 911.25 | 918.45 | 788.93 |
| Tier I capital | 6,633.56 | 8,395.40 | 10,496.35 | 12,059.43 | 14,136.12 |
| Tier II capital | 884.38 | 1,115.12 | 2,552.96 | 3,703.91 | 3,872.99 |
| Tier I % | 21.03 | 20.37 | 16.51 | 17.48 | 19.99 |
| CRAR % | 23.83 | 23.08 | 20.53 | 22.85 | 25.47 |
| Qualifying sub debt | 490 | 600 | 1,825 | 3,255 | 3,185 |

Capital rebuild: Tier II = min(Stage-1 ECL, 1.25% of RWA) + qualifying sub debt reproduces the disclosed figure in all
five years. Tier I = net worth - DTA - intangibles - card-acquisition cost - residual (Rs 16-33 Cr). RWA is derived as
Tier I / Tier I ratio (not disclosed in rupees).

## 5. Q2FY27 call guidance (23-Oct-2026)

- Receivables growth to be seen in H2, starting Q3; no FY27 number.
- Retail spend growth mid-teens to high teens for FY27.
- More than 10 lakh new accounts a quarter.
- Cost to income 57-59% for FY27.
- Gross credit cost around 6% for FY27 (5.5-6% comfortable; little further moderation).
- NIM range-bound; at least 50 bps more repo increase expected; repricing lag 60-75 days; EMI yields raised.
- Interchange rate increase sustainable within a range; instance fees to grow with cards-in-force.
- Corporate spends below 20% of total.
- No guidance for FY28.
- Management overlay Rs 100 Cr at Sep-26 (Rs 70 Cr at Jun-26, Rs 220 Cr at Mar-26).

## 6. Data caveats and restatements

1. FY23A collection charges and professional fees use the AR2024 comparative (262.18 / 221.30; AR2023 showed
   272.34 / 211.13). Total unchanged.
2. FY24A company ratios use the AR2025 restated values (yield 16.7, NIM 11.1, CoF 7.2, gross credit cost 7.1, RoAA 4.6);
   AR2024 printed 16.9 / 11.3 / 7.3 / 7.2 / 4.7.
3. FY26 cost of funds: AR2026 narrative says 6.6%, the Q4FY26 presentation table says 6.7%; 6.7% used.
4. Online share of retail spends follows the presentation series (57.9% FY24); AR2024 narrative quotes 66%.
5. FY22 corporate spends (Rs 39,543 Cr) is derived from the rounded total of Rs 1.86 lakh crore.
6. Quarterly figures are rounded crore as presented; computed sub-totals can differ by Rs 1-4 Cr (Q2FY26 PBT 598 vs 600;
   H1FY27 total income 10,509 vs 10,505).
7. Company ratios from Q1FY27 are on four-point averages; the model uses two-point averages, so model yield / NIM /
   credit cost sit slightly above reported.
8. SBI-channel share of cards was re-tagged in Q2FY27 (Sep-26 46%); not comparable with earlier 36-42%.
9. Receivables mix (transactor / revolver / EMI) is only available from Mar-25 in the documents held.
10. Premium-card share, average credit limit and accounts-in-force KPIs of the older model are not disclosed in the
    current documents and are not carried.
11. Revolver / EMI component yields in the yield build are house estimates, not company disclosures.

## 7. Forecast drivers and outputs

| Driver | FY27E | FY28E | FY29E | FY30E |
|---|---|---|---|---|
| New accounts (lakh) | 43.8 | 46.5 | 49.5 | 52.5 |
| Attrition (% opening cards) | 9.5 | 10.0 | 10.0 | 10.0 |
| Retail spend per card growth % | 5.8 | 5.0 | 4.8 | 4.5 |
| Corporate spend growth % | -6 | 10 | 10 | 10 |
| Receivables growth % | 9.0 | 13.0 | 13.5 | 13.5 |
| Yield on avg receivables % (output) | 16.20 | 16.47 | 16.47 | 16.31 |
| Cost of funds % (output) | 6.89 | 7.22 | 7.29 | 7.25 |
| Gross credit cost % | 6.10 | 6.05 | 6.00 | 6.00 |
| Cost to income % (output) | 58.5 | 58.2 | 58.0 | 58.1 |
| PAT Rs Cr (output) | 3,026 | 3,513 | 3,974 | 4,360 |
| EPS Rs (output) | 31.8 | 36.9 | 41.7 | 45.8 |
| RoAA % (output) | 4.34 | 4.54 | 4.57 | 4.44 |
| RoAE % (output) | 17.7 | 17.5 | 16.9 | 15.9 |
| CRAR % (output) | 26.6 | 27.1 | 28.2 | 27.9 |

Judgements to review: FY27E retail spend growth (~14.6%) is below the guided band because H1 was +10%; receivables
growth is a house number; no capital raise; DPS Rs 3.0-3.5 (house); sub-debt Rs 1,000 Cr fresh issue in FY29E (house).

CMP: Rs 575.15 (NSE close 23-Nov-2026); overwrite `Ratios!B3` with a live quote.
