---
name: active-bank-coverage
description: "The 7 banks in the user's active coverage; only these carry target prices in sector reports, all others are NR"
metadata:
  node_type: memory
  type: project
  originSessionId: 0481ad55-d390-42ec-ac30-11f089e3ba64
  modified: 2026-12-07T06:07:19.491Z
---

Active coverage (stated by the user, 7-Dec-2026): ICICI Bank, Axis Bank, HDFC Bank, South Indian Bank, Federal Bank, City Union Bank, SBI.

In sector reports (e.g. Banking Review Exhibit 35) show a target only for these seven; every other bank is "NR" (Not Rated).

**Why:** house rating policy - a target on a non-covered bank would read as a recommendation.

**How to apply:** take the target from that bank's latest quarterly result update note (Result Update\<quarter>\Banks\<bank>), not from the valuation file or model. Beware older drafts in the same folder carrying superseded figures (Q2FY27: ICICI 1,795 final, not the 1,821 draft; SBI 1,257 write-up, not 1,276 .doc). Text mentioning upside should also be limited to these seven. In the Banking Review builder the list is `ACTIVE` in `D:\AI Work\_Tools\banking_review\rc_doc.py`. See [[review-sheet-all-banks-roll]].
