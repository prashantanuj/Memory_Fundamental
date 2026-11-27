---
name: model-update-status-files
description: "How to refresh the Q2FY27 Bank / NBFC \"Model Update Status\" Word files (worked vs not-worked rules, locations)"
metadata:
  node_type: memory
  type: project
  originSessionId: 342984c7-d471-40e1-a5aa-3042436a71fa
  modified: 2026-11-26T17:27:49.911Z
---

"Update this file as per earlier instruction" means rescan model save dates and refresh the as-of date, counts and lists.

- NBFC: `D:\AI Work\Result Update NBFC\Q2FY27 Result Update\Q2FY27 NBFC Model Update Status.docx`. Scan `D:\AI Work\NBFCs Model` AND `D:\AI Work\Result Update\Q2FY27 Result Update\NBFCs` (latest Can Fin, HDB, LIC HSG copies were only/newer in the latter). Worked = saved on or after that company's result date (dates in `...\Result Update\Q2FY27 Result Update\Q2FY27 Result Calendar - Banks and NBFCs.docx`; Manappuram/Sammaan are TBC there, use call date). 31 companies.
- Bank: `D:\AI Work\Result Update\Q2FY27 Result Update\Q2FY27 Bank Model Update Status.docx`, rule = saved on or after 9-Oct-2026. Scan `D:\AI Work\Banks Model` AND `...\Q2FY27 Result Update\Banks` + `Small Finance Banks` (skip `_backup`). 28 banks.
- As of 25-Nov-2026 banks: 20 worked, 8 pending (IndusInd, Karnataka, Kotak, RBL, Yes, Jana, Ujjivan, Utkarsh). With user's OK, copied the newer Result Update versions of BoB, BoI, BoM, Canara, Central, Indian, PNB, UBI, KVB into `Banks Model` on 25-Nov; old files in `Banks Model\_backup_pre-Q2FY27_20261125\`. Result Update and Banks Model copies can drift again after later edits; compare before relying on either, and ask before copying.
- 26-Nov-2026 (user asked): copied from `...\Q2FY27 Result Update\Banks` into `Banks Model` - Canara (post per-share fix), IndusInd, Karnataka, Kotak, RBL, Yes (the last five saved 5-7 Oct, before Q2 results); the other 18 were already identical. Old files in `Banks Model\_backup_pre-copy_20261126\`. Then (user: "copy them too") also Ujjivan, Utkarsh and Jana from the `Small Finance Banks` source folder (all saved 5 Oct, pre-results) - all 28 bank models now match in both places; only `SBI - Qtrly Chart.xlsx` is not copied. User wants the rectified Canara model kept identical in BOTH folders; mirror any further Canara edit to both.
- 26-Nov-2026 later: user asked to delete the backup folders in `Banks Model` (both `_backup_pre-*` folders, 17 files, moved to Recycle Bin; also in git history before commit 2aa53f2). Any path above that names them no longer exists.
- As of 26-Nov-2026 NBFC: all 31 worked, none pending (PNB HF, Sundaram, then Tata Capital added); all worked ones had Q2FY27 content (no Q2 Guidance Map tab found in Can Fin, HDB, Jio, Repco). The old `PNB Housing Finance- Model.xlsm` was deleted on 26-Nov at the user's request.

**Update 27-Nov-2026 (folder arrangement):** `D:\AI Work\Result Update NBFC` was merged into `D:\AI Work\Result Update\<Q> Result Update\NBFCs\<Company>\` (company folder names now match `Banks Investor Presentation & Results\<Q>`), and the NBFC model status docx sits in `Result Update\<Q> Result Update\`. Save all NBFC write-ups and concall notes there. See [[ai-work-folder-arrangement]].
