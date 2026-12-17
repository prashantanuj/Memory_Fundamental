---
name: new-age-borrowing-unsecured-loans
description: "17-Dec-2026 age-wise unsecured loan working (age x geography x ticket x tenure) in Misc Research Work\\New Age Borrowing; sources, sheet map, tenure gaps"
metadata:
  node_type: memory
  type: project
  originSessionId: cd307357-ff95-4680-a8d7-66015af8849e
  modified: 2026-12-17T08:08:05.726Z
---

Workbook `D:\AI Work\Misc Research Work\New Age Borrowing\Age-wise Unsecured Loan Working.xlsx` (8 sheets: Summary, Age, Geography, TicketSize, Tenure, Lender Tenure Data, NTC by Product (CRIF), Sources). Folders: `01 Source Documents` (8 downloaded PDFs, git-ignored), `02 Extracted Text` (text of each).

**Data basis:** FACE "Digital Personal Loans" Apr-Jun 2026 (CRIF bureau data, 110+ digital NBFCs) gives age, tier, rural/urban, ticket band, ATS, vintage, state, dpd by sanction value. Digital NBFCs: 58% of value to <35 yrs (banks 37%), <25 share 3% (FY23) to 14%, ATS Rs 18,802. CRIF "Bridging the Gap" (Feb-26) gives NTC by product/age/BT100 city mix.

**Tenure:** NO source publishes tenure by age. Lender RHPs in D:\AI Work\IPO Notes give ticket/tenure pairs (Moneyview 20k/8m and 96k/23m, Fibe 94k/17m, Kissht 24.8k/13.5m, InCred 220k/44m); Tenure sheet fits tenure vs LN(ticket) (R2 0.78) and maps age through average ticket (weighted ~6 months by count vs 9.7 assumed). Yellow cells remain editable assumptions.

**Why:** user wanted a working on new-age (Gen Z / young) unsecured borrowing; asked to download sources first, then build, then look for lender tenure data.

**How to apply:** if extending, verify the inferred state-share pairs (Geography rows 25-34, page 22 of the Jun-26 FACE PDF) and the press-only CRIF Jan-2026 age figures; ask for KreditBee DRHP if finer tenure-by-age is needed. File was locked by Excel once - save a copy then replace when unlocked ([[openpyxl-live-file-coedit-gotchas]]). See [[feedback-no-named-source-attribution]] (no broker/research-firm names in deliverables).
