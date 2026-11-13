---
name: ubi-model-notes
description: Union Bank of India model (UBI - Model.xlsx, Rs mn) Q2FY27 update - Quarterly col CZ filled, FY27E/FY28E driver cells on Model tab (AD/AE), fixes, results
metadata:
  type: project
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\Union Bank of India\UBI - Model.xlsx`. Quarterly tab Q2FY27 = col CZ (Q1 = CY), Rs mn (result PDF is Rs lakh /10; PPT Rs crore x10). Annual projections on **Model** tab (FY26=AC, FY27E=AD, FY28E=AE); Summary/Rep Tbl/Report/Final flow from it. Edited via Excel COM (scripts in session scratchpad). Backup `_backup/UBI - Model_preproj_20261020.xlsx`. Sheet "Q2FY27 Guidance Map" added. Error-cell counts per sheet identical before/after.

Quarterly gotchas: advances = global advances (PPT); BS advances row 191 is net; row 95 "Others" no longer disclosed so domestic corporate+others lumped in row 93, row 95 = 0; row 170 slippages = total NPA additions (incl. balance increase), row 173 write-off = wo + cash recovery; yields/NIM = global 3M from PPT p15.

Projection drivers (Model rows): segment growth 149-153; deposits 163-165; borrowings AD102/AE102 x1.40/x1.05 (cash row 110 is the plug, keep >=0); RBI bal row 111 3.8%/3.7% of deposits; yields 189-191, deposit/borrow rates 195-196; fee 204, treasury 208, misc AD27/AE27; opex 214-217 with AD31/AD32 rewired to rows 215/216; NPA 252-257; provisions 261/265/298; DPS 6/7; equity raise row 400 set to 0 (was 5bn/yr); Tier II AD320 90,000. Fixes: row 129-131 growth was hard-wired to $Y$147 (now follows row 143); reserves AD89/AE89 roll P&L balance net of dividend, AFS reserve row 88 carried.

Result: PAT FY27E 224bn (+20%), FY28E 259bn (+15%); NIM 2.86/2.88% (reported-adj); RoA 1.36/1.40%; RoE 16.3/16.5%; adv growth 16.0/13.7%; C/I 45.7/43.8%; GNPA 2.16/1.78%; CAR 18.2/18.4%. ECL Rs 5,500 Cr one-time NOT modelled. Model!P4 target P/B 0.8 and M4 CMP (=new ratios!U5, 185) left untouched.

**2026-11-12 re-projection (after transcript check):** Q2 actuals in Quarterly CZ verified vs PPT (all tie). Model now in `Result Update\Q2FY27 Result Update\Banks\Union Bank of India\`. FY27E advances growth lifted 16.0%->18.1% (MSME AD150 24%, corporate AD152 22%); deposits demand/savings/term 10/9/10.5%; borrowings AD102 x1.53, AE102 x1.08 so cash plug stays >=0 (FY27E only ~Rs 1bn). Result PAT 225.2/262.1bn, RoA 1.35/1.40%, RoE 16.4/16.7%. Backup `_backup/UBI - Model_preproj2_20261112.xlsx`. Quarterly row 175 "Net NPA" is a hardcoded gross-NPA copy (left). Excel COM: set Calculation only after a workbook is open.
