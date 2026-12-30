---
name: cfhl-holdco-model
description: Cholamandalam Financial Holdings (CFHL) holdco model + report built 24-Dec-2026 in Misc Research Work\Holding Companies; stakes, SOTP results, data gaps
metadata:
  type: project
---

Folder: `D:\AI Work\Misc Research Work\Holding Companies\Cholamandalam Financial Holdings Ltd\` — `Cholamandalam Financial Holdings - Holdco Model.xlsx` (9 tabs: Summary, Inputs, Parent, Chola Fin, Chola MS, Look-through, SOTP, Holdco Peers, Sources; built by `build_cfhl_model.py`, recalculated/verified via Excel COM `recalc_dump.py`), report `...Holdco Report.docx/.pdf` (`build_report.py`, 4 dense pages, UNRATED, no broker names).

Facts (CFHL AR FY26, NSE PDF): CIC-ND-SI; holds 37.2886 Cr CIFC shares (43.75%, cost 1,009.91; de-facto control so consolidated), 60% Chola MS GI (cost 265.24; Ind AS PAT FY26 253, NW 3,234), 49.5% Chola MS Risk Services. Parent PAT 70.41 Cr, dividend income 74.88 (CIFC flat Rs 2/sh), DPS Rs 1.30, 18.78 Cr shares FV Re 1. Consolidated attributable PAT 2,441.29, EPS 130.01; NCI takes ~55%. The look-through bridge ties FY26A within Rs 4.5 Cr.

**Update 24-Dec-2026 (Q1/Q2FY27 filings added):** BSE API trick: from a bseindia.com tab, fetch `api.bseindia.com/BseIndiaAPI/api/AnnSubCategoryGetData/w?...strScrip=504973&strCat=Result` then curl `xml-data/corpfiling/AttachLive|AttachHis/<file>.pdf` with Referer. Saved in Source Data. Confirmed: Q2 owners' PAT 642.57 / total 1,520.11 (NCI 877.54); H1 owners 1,448.53; Chola MS PAT Q1 +128, Q2 -120, H1 8 (H1FY26 165); H1 GWP 4,618; insurance capital employed 3,031 at Sep-26. 'Q2FY27 Actuals' tab ties owners' PAT within Rs 0.5-2.8 Cr per quarter. Chola MS FY27E now = H1 actual + H2E PBT 60 (judgement) -> PAT 52; FY28E+ CR 115/112.5/110.5. Base fair value now 2,072, SOTP value 4,145, discount 61.3%, bear 1,293, bull 2,984.

Results before the update (CMPs CFHL 1,400.7 on 17-Dec, CIFC 1,729.4 on 22-Dec-2026, not same day): SOTP value/share base 4,154; market discount 61%; base fair value 2,077 (3.8x P/ABV on CIFC Mar-28E ABV 525, 1.8x P/B Chola MS, 50% discount), bear 1,295, bull 2,992.

**Why/gotchas:** Chola MS FY27E-30E, multiples and discount are my judgement (yellow cells). The press 1,520 vs 642.6 Cr PAT conflict was resolved by the filing: total vs attributable. Peer holdco discounts (Bajaj Holdings) are public commentary, not computed. The older note claiming the CFHL call PDFs are 'a different entity' is wrong in framing: that call is CFHL's own, focused on the insurer.

CFHL annual reports FY18-FY26 downloaded 24-Dec-2026 into `D:\AI Work\Annual Report Banks & NBFCs\FYxx\Cholamandalam Financial Holdings Ltd AR <year>.pdf` (FY18 file named TI Financial Holdings Ltd AR 2018).
Related: [[cholamandalam-finance-model-notes]], [[sotp-double-counting-methodology]].

**30-Dec-2026 change:** CIFC stake held CONSTANT at 43.75% FY27E-FY30E (user instruction). CIFC QIP Rs 5,000 Cr (Rs 3,000 Cr equity at ~Rs 1,730 + Rs 2,000 Cr CCDs) approved by shareholders 9-Dec-2026, allotted ~26-Dec-2026 per press reports (exchange filing not seen; CIFC house forecast still all-equity FY28E). User said to treat the ~Rs 2,190 Cr pro-rata outlay as real: Inputs B28:B30, debt-funded at 8.5%, deducted in SOTP row 20, interest in Parent row 18 (parent PAT negative from FY28E, cash negative). Results: attributable PAT 3,057/3,763/4,726/5,815 Cr FY27E-30E, EPS 163/200, SOTP value 4,180/share, fair value 2,090 base (+49%), bear 1,294, bull 3,021. Whether CFHL actually participates is NOT confirmed. Institutional deck (15 slides) in the same folder.
