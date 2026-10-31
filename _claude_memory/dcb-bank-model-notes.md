---
name: dcb-bank-model-notes
description: DCB Bank model (DCB Bank Model.xlsm, Rs mn) Q2FY27 projection update - driver cells, results, gotchas
metadata:
  type: project
---

Model: `D:\AI Work\Result Update\Q2FY27 Result Update\DCB Bank\DCB Bank Model.xlsm` (annual tabs O=FY26, P=FY27E, Q=FY28E; Qtrly col X = Q2FY27 actuals already filled). Backup `_backup/DCB Bank Model pre-Q2FY27-guidance.xlsm`. Edited via Excel COM (win32com, AutomationSecurity=3, SaveAs fmt 52). User first said "Axis Bank" by mistake; Axis was already done.

2026-10-26 update drivers: BS P104/Q104 adv growth 18.5%/18%, CD ratio P105/Q105 83%/82.5%, CASA P34/Q34 22.5/23%; Capital Analysis P15/Q15 RWA growth; Yields P8/Q8 inv yield 6.85%; Adv Analysis P68 yield on CLOSING advances solved (9.55%, interest on adv = closing adv x yield, so far below reported 10.7%), Q68 +5bp; Resource Costs P17/Q17 TD rate SOLVED (6.66%/6.78%) to hit NII 29.4bn/34.8bn; PL P33/Q33 CEB 1.17%/1.12% avg adv, P37 treasury, P40 misc 0.04%; Operational P5 +20 branches, P13 25.7 emp/branch (12,850 emp); PL P50/P53 staff/employee x0.98/x1.077, other/branch x1.11/x1.09; Asset Quality slippage 2.95/2.7%, upgrades 49/48%, recoveries 65/64% (write-offs ~nil), NPA prov 15%/16% avg GNPA; PL P79 std prov 0.3%; P86 -500 removed; tax 25.6%.
Result: PAT 9.72bn (+33%) / 12.29bn (+26%); NII 29.4/34.8bn; C/I 58.9/56.5%; credit cost 0.43/0.42%; GNPA 2.16/2.02%, NNPA 0.81/0.57%; RoA 1.01/1.08%, RoE 13.9/15.3%; CAR 16.1/15.8%. Added tab "Q2FY27 Guidance Map". Capital raise (firm offer within a month, not below book ~203) NOT modelled. Ratios!CMP still 170 (stale). Model PCR (63%) differs from reported 81% (includes technical write-offs).
Not committed to git.

2026-10-26 later: user has the workbook OPEN in Excel (lock file ~$DCB Bank Model.xlsm, Saved=False, "Q2FY27 Guidance Map" is sheet 3 - user moved it). Wants edits made DIRECTLY in that file: attach to the live session via win32com GetActiveObject('Excel.Application'), never DispatchEx/SaveAs over it, don't close it. See [[openpyxl-live-file-coedit-gotchas]].

Conversation record (2026-10-26): (1) Wrote `DCB Bank Q2FY27 Concall Key Takeaways.docx` in the same folder (Axis-style: bold title + sub-headline + bold lead-in justified paragraphs; mn/bn units, no analyst attribution/P-E). Call facts: Q2 PAT Rs 2.36bn +28.5% (5th record qtr), adv +21%/dep +18.6%, NIM 3.25% (FCNR(B) US$194mn liquidity drag; guided up Q3/Q4, repo hike passed on from Nov, structural 3.5-3.65%), GNPA 2.29%/NNPA 0.73%/PCR 81.4%, credit cost 0.28% (guide 45-55bps), C/I 59.64%, RoA 1.03%, RoE 14.6% (FY27 13.5%/FY28 14.5% guided), CRAR 16.63%, gold capped 25% (23% incl co-lending), corporate -> ~10%, ECL via Big-4 live ~Mar-27, Rs 2.18bn floating provision, ~20 branches/yr, ~12,800-12,900 staff by Mar-27, capital raise firm commitment within ~a month, not below book (~Rs 203). (2) User first asked Axis Bank projection by mistake; Axis was already updated 20-22 Oct (Guidance Map exists). (3) DCB projection update done as above.
