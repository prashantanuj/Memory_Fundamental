---
name: banks-model-q2fy27-queue
description: Word status file in Banks Model with the 8 pending Q2FY27 bank models; user will ask to update them one by one - update the file after each
metadata:
  node_type: memory
  type: project
  originSessionId: 7a2ff2a7-43c1-4f16-8739-7c6ff13838c6
  modified: 2026-11-26T17:36:04.138Z
---

File: `D:\AI Work\Banks Model\Banks Model - Q2FY27 Update Status.docx` (created 26-Nov-2026 at the user's request: "I will tell you to update one by one").

Queue numbers are fixed (user may say "update No. 3"): 1 IndusInd, 2 Karnataka, 3 Kotak, 4 RBL, 5 Yes, 6 Jana SFB, 7 Ujjivan SFB, 8 Utkarsh SFB. All pending at creation; results/PPT in `D:\AI Work\Banks Investor Presentation & Results\Q2FY27\<bank>`, transcripts in `D:\AI Work\Con Call Transcript\Q2FY27 Con Call Transcripts`.

Kotak (No. 3) extra work: the model is still on Rs 5 face value (share split 5:1, 14-Jan-2026, now Re 1) and its FY26E column is broken (CAR 2.6%, PAT +98%) with no FY27E/28E; restate per-share, add FY26A and forecasts, then complete the Kotak row on the valuation Banks tab. The user said "first of all add a row", so a Kotak update is the likely next request.

**How to apply:** update only the bank the user names. After finishing it, edit the Word file (queue row Status = Updated + date; folder table Q2FY27, Model saved, Remarks; summary counts; as-of date; heading counts). Builder used: python-docx (no Node on this machine; preview via Word COM -> PDF -> pymupdf PNG). Also copy the finished model to the same bank folder under `Result Update\Q2FY27 Result Update` so both copies stay identical ([[canara-bank-model-notes]] set that preference - confirm if unsure), add a Q2FY27 Guidance Map tab when forecasts change ([[feedback-nbfc-guidance-map-tab]]), and mention that the valuation file's Banks tab may then need a refresh ([[nbfc-valuation-screener]]; Kotak is not on that tab).
