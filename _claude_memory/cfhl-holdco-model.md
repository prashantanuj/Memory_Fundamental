---
name: cfhl-holdco-model
description: Cholamandalam Financial Holdings (CFHL) holdco model + report built 24-Dec-2026 in Misc Research Work\Company Work; stakes, SOTP results, data gaps
metadata:
  type: project
---

Folder: `D:\AI Work\Misc Research Work\Company Work\Cholamandalam Financial Holdings Ltd\` — `Cholamandalam Financial Holdings - Holdco Model.xlsx` (9 tabs: Summary, Inputs, Parent, Chola Fin, Chola MS, Look-through, SOTP, Holdco Peers, Sources; built by `build_cfhl_model.py`, recalculated/verified via Excel COM `recalc_dump.py`), report `...Holdco Report.docx/.pdf` (`build_report.py`, 4 dense pages, UNRATED, no broker names).

Facts (CFHL AR FY26, NSE PDF): CIC-ND-SI; holds 37.2886 Cr CIFC shares (43.75%, cost 1,009.91; de-facto control so consolidated), 60% Chola MS GI (cost 265.24; Ind AS PAT FY26 253, NW 3,234), 49.5% Chola MS Risk Services. Parent PAT 70.41 Cr, dividend income 74.88 (CIFC flat Rs 2/sh), DPS Rs 1.30, 18.78 Cr shares FV Re 1. Consolidated attributable PAT 2,441.29, EPS 130.01; NCI takes ~55%. The look-through bridge ties FY26A within Rs 4.5 Cr.

Results (CMPs CFHL 1,400.7 on 17-Dec, CIFC 1,729.4 on 22-Dec-2026, not same day): NAV/share base 4,154; market discount 61%; base fair value 2,077 (3.8x P/ABV on CIFC Mar-28E ABV 525, 1.8x P/B Chola MS, 50% discount), bear 1,295, bull 2,992.

**Why/gotchas:** Chola MS FY27E-30E, multiples and discount are my judgement (yellow cells). Press Q2FY27 numbers (1,520 vs 642.6 Cr PAT, insurer loss ~120 Cr) conflict and were NOT used; CFHL Q1/Q2 filings are not in the folder (only the Q1FY27 call transcript, which is the insurer call). Peer holdco discounts (Bajaj Holdings) are public commentary, not computed. The older note claiming the CFHL call PDFs are 'a different entity' is wrong in framing: that call is CFHL's own, focused on the insurer.

CFHL annual reports FY18-FY26 downloaded 24-Dec-2026 into `D:\AI Work\Annual Report Banks & NBFCs\FYxx\Cholamandalam Financial Holdings Ltd AR <year>.pdf` (FY18 file named TI Financial Holdings Ltd AR 2018).
Related: [[cholamandalam-finance-model-notes]], [[sotp-double-counting-methodology]].
