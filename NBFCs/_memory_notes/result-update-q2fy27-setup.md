---
name: result-update-q2fy27-setup
description: Q2FY27 result-update workflow & folder layout under D:\AI Work\Result Update — models pre-staged with an empty Q2FY27 column; per-model layout types
metadata:
  type: project
---

Folder: `D:\AI Work\Result Update\Q2FY27 Result Update\<Company>\` — 31 company folders, each holds that company's model (moved in 2026-10-09); `Pre Result Data\` = Q2 business-update PDFs + Banks Q2FY27 Business Updates.xlsx. Q1 reference: `Q1FY27 Result Update\` (25 folders; docs + write-ups .doc/.pdf/.docx per company).

Workflow: user drops result PDF/PPT/transcript into the company folder, then says "update"; I fill the Q2FY27 column in the model (and later write-up). Only the quarterly tab changes (Quarterly / Qtrly / Qtly); annual PL/BS/etc. tabs untouched in Q1 (verified for CanFin: Q1 vs Q2 copy identical outside Quarterly).

Layouts (Q2FY27 header + formulas already pre-built, inputs blank):
- Sequential (Q1 col then Q2 col then %YoY/%QoQ): CanFin (Quarterly AL→AM), BoB, BoI, Canara, PNB, UBI, SBI(Qtrly-new), BoM, Central, Indian, Bandhan, DCB, CUB, Equitas, IndusInd, Jana, Karnataka, KVB, RBL, Repco, SIB, TMB, Ujjivan, Utkarsh.
- Dual-column (cur + prior-yr + yoy + qoq per quarter): Axis, Federal, Yes Bank (Q2 block right after Q1 block).
- Fiscal notation F1Q27/F2Q27 (Rs Mn): HDFC Bank (Qtly CT→CU), likely Kotak/ICICI use Q1FY27/Q2FY27 in .xls (need win32com; ICICI Qtrly HT→HX, Kotak BU→BY).
- LIC HSG: NO Q2FY27 column yet (only Q1FY27 BC + Q1FY27E estimate BI) — must insert one.
- PFC: folder not created, no Q2 model.
Also "First Cut" / "Chart" tabs reference Q1/Q2 columns in many bank models.

CanFin Q2 specifics: Q2 needs rows 112-118 (6M yields, header M6FY27) and BS block rows 234-256 (half-yearly); copy Q2FY26 col AI as the Q2 pattern. Edit via Excel COM, not openpyxl (xlsm/charts; see [[openpyxl-live-file-coedit-gotchas]]). Model files may be open in Excel (~$ lock file) — ask to close first.
