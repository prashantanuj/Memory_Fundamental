---
name: manappuram-ecl-build-notes
description: "Manappuram model 'ECL Build' memo tab (26-Nov-2026): PD x LGD x EAD by product/stage, sources, assumptions, results, build-script staleness"
metadata:
  node_type: memory
  type: project
  originSessionId: 13bcc75e-2ee8-4f7c-a46d-1bd28e837145
  modified: 2026-11-26T04:15:51.198Z
---

26-Nov-2026: added memo-only `ECL Build` tab (after Asset Quality) to `D:\AI Work\NBFCs Model\Manappuram Finance\Financial Model\`. User chose memo only: nothing reads from the tab; linking it to PL row 42 was offered and not chosen. Backup in `_backup\` (pre-ECL). Added via Excel COM; all existing cells verified unchanged.

**Sources (AR FY26, Rs Mn, PDF pages):** product gross loans p376; product x stage ECL p377; movement p378; Note 31 p408; PD/LGD by pool p454-456; ARC transfers p463; standalone sectoral GNPA p319; Asirvad stage split Q4FY26 PPT p26.

**Assumptions:** stage 2 by product not disclosed (vehicle/MSME backed out of ECL, standalone gold and home = residuals); MFI 65:35 new/old book weight; vehicle = CV pool; calibration factor = reported / raw ECL held forward; stress multipliers illustrative.

**Results:** disclosed PD x LGD gives 97% of stage 1 ECL (gold 99.9%), 87% of total. Base ECL Rs 813 / 925 / 1,032 / 1,162 / 1,292 Cr FY26A-30E vs Asset Quality row 22 of 1,049-1,445 for FY27E-30E (about 124-153 Cr lower). FY27E severe stress 2,057 Cr. FY26A bridge: ARC sale loss (principal less consideration ~890 Cr) is the likely explanation of the ~823 Cr gap between ECL movement + write-offs and the P&L charge (inference).

**How to apply:** `build_manappuram_model.py` (29-Aug) predates the Q2FY27 live edits and this tab - never rerun it. See [[nbfc-financial-model-workflow]], [[openpyxl-live-file-coedit-gotchas]].
