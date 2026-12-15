---
name: capri-qip-scenario-model
description: Capri Global Rs 4,000 Cr QIP workstream - scenario copy of the Q2FY27 model in Misc Research Work\Company Work\Capri Global QIP with a QIP Scenario tab (switch/inputs, dilution, with-vs-without comparison); wiring, results, caveats
metadata:
  type: project
---

Folder `D:\AI Work\Misc Research Work\Company Work\Capri Global QIP\`; file `Capri Global Capital - QIP Model.xlsx` = COPY of the live Q2FY27 model (live model untouched). New tab `QIP Scenario` (2nd sheet): inputs B5-B13 (switch, Rs 4,000 Cr, issue discount 5% to CMP Ratios!B3, 2% costs, raise year default FY27E (changed from FY28E on user's table request), 100% proceeds displace borrowings, promoter % blank for user), dilution block, year-wise mechanics rows 33-41 (cols F-I), snapshot status-quo block (rows 46-59, STATIC values, re-snapshot if base drivers change) vs live with-QIP (62-75) vs impact (78-91).
Wiring: BS!F:I rows 6/7/8 add new shares/premium, BS row 14 borrowings minus cumulative displaced, Capital Adequacy row 5 Tier I adds net proceeds. AUM growth NOT accelerated by the raise (pure de-levering) - it is a capital-adequacy/dilution view, not a growth case.
(SUPERSEDED first pass at CMP 275, FY28E raise:) Results at CMP 275 / 5% discount (Rs 261.25): 15.31 Cr new shares = 15.9% of pre / 13.7% of post; raise = 15% of mcap, 49% of Q2FY27 net worth; FY28E raise: CRAR 20.9%->28.5%, EPS 23.4->21.4 (-8.6%), RoAE 22.9->20.1%, D/E 4.26->2.85x; FY30E EPS -7.9%, CRAR 19.8->24.8%. Base case already holds CRAR >=19.8% with ~Rs 3-4k Cr excess over 15% - model alone does not show a capital NEED for the raise. Promoter-holding input still blank (no shareholding data in extract).

**Update 13-Nov-2026:** user set Ratios!B3 CMP to 250 and chose raise in FY27E. Current case: issue Rs 237.5, 16.84 Cr new shares = 17.5% of pre / 14.9% of post; FY27E CRAR 32.6% vs 22.4%, EPS 15.3 vs 16.6 (-7.9%); FY28E CRAR 28.9% vs 20.9%, EPS 22.2 vs 23.4 (-5.1%), RoAE 17.9% vs 22.9% (BELOW the 19-21% FY28 target); BVPS FY28E 134.8 vs 113.7. Word note `Capri Global Capital_QIP_Note.docx` (cloned from the Q2FY27 RU page-1, one page) rewritten to these numbers with a FY26A/FY27E/FY28E with-vs-without-QIP table (NII, PAT, EPS, P/E, P/BV, CRAR, ROAE); build scripts in session scratchpad only. Static snapshot block unaffected by CMP.
