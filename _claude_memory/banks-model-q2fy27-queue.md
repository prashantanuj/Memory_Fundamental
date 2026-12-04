---
name: banks-model-q2fy27-queue
description: Word status file in Banks Model with the 8 pending Q2FY27 bank models; user will ask to update them one by one - update the file after each
metadata:
  node_type: memory
  type: project
  originSessionId: 7a2ff2a7-43c1-4f16-8739-7c6ff13838c6
  modified: 2026-12-02T16:03:39.775Z
---

File: `D:\AI Work\Banks Model\Banks Model - Q2FY27 Update Status.docx` (created 26-Nov-2026 at the user's request: "I will tell you to update one by one").

Queue numbers are fixed (user may say "update No. 3"): 1 IndusInd, 2 Karnataka, 3 Kotak, 4 RBL, 5 Yes, 6 Jana SFB, 7 Ujjivan SFB, 8 Utkarsh SFB. All pending at creation; results/PPT in `D:\AI Work\Banks Investor Presentation & Results\Q2FY27\<bank>`, transcripts in `D:\AI Work\Con Call Transcript\Q2FY27 Con Call Transcripts`.

No. 3 Kotak DONE 27-Nov-2026 (see [[kotak-bank-model-notes]]); No. 1 IndusInd DONE 2-Dec-2026 (see [[indusind-bank-model-notes]]); 2, 4, 5, 6, 7, 8 still pending (Karnataka next). Kotak row on the valuation Banks tab refreshed the same day (FY24A-FY28E, TP 514.4, shares 9,946.5 mn).

**How to apply:** update only the bank the user names. After finishing it, edit the Word file (queue row Status = Updated + date; folder table Q2FY27, Model saved, Remarks; summary counts; as-of date; heading counts). Builder used: python-docx (no Node on this machine; preview via Word COM -> PDF -> pymupdf PNG). Also copy the finished model to the same bank folder under `Result Update\Q2FY27 Result Update` so both copies stay identical ([[canara-bank-model-notes]] set that preference - confirm if unsure), add a Q2FY27 Guidance Map tab when forecasts change ([[feedback-nbfc-guidance-map-tab]]), and mention that the valuation file's Banks tab may then need a refresh ([[nbfc-valuation-screener]]; Kotak is not on that tab).

- 2-Dec-2026: No.2 Karnataka Bank updated (model both folders, both status docx, RU + concall docx written, committed 294fffd). No.4 RBL updated same day (see [[rbl-bank-model-notes]]; RU + concall docx written, status docx updated, NOT yet committed). Next pending: Yes Bank (No.5), Jana SFB, Ujjivan SFB, Utkarsh SFB.
- 2-Dec-2026: No.5 Yes Bank updated (see [[yes-bank-model-notes]]; RU + concall docx, status docx updated, NOT committed; RBL committed feca56c). Remaining pending: Jana SFB, Ujjivan SFB, Utkarsh SFB.
- 2-Dec-2026: No.6 Jana SFB updated (see [[jana-sfb-model-notes]]; RU + concall docx, status docx updated; Yes Bank + Jana NOT committed; Yes Bank RU date corrected to 2-Dec). Remaining pending: Ujjivan SFB, Utkarsh SFB.
- 2-Dec-2026: Jana committed d359dd0. No.7 Ujjivan SFB updated (see [[ujjivan-sfb-model-notes]]; RU + concall docx, status docx updated; NOT committed). Remaining pending: Utkarsh SFB (No.8).
- 2-Dec-2026: No.8 Utkarsh SFB updated (see [[utkarsh-sfb-model-notes]]; RU + concall docx, both status docx updated: 28 worked / 0 pending; Ujjivan committed 424dc8a; Utkarsh NOT committed). Queue now empty.
