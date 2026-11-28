---
name: satin-creditcare-model-notes
description: "Satin Creditcare Network (NBFC-MFI) model built 27-Nov-2026: location, basis, source gotchas, FY27E-30E outputs and judgements; write-up still pending"
metadata:
  node_type: memory
  type: project
  originSessionId: 55782676-bf99-47a2-84e6-c4424492a47d
  modified: 2026-11-28T16:51:36.398Z
---

User asked 27-Nov-2026 to cover Satin Creditcare Network Ltd "from financial modeling to write up". Downloads and model done; **write-up not started**.

Model: `D:\AI Work\NBFCs Model\Satin Creditcare Network Ltd\Financial Model\` - `build_satin_model.py` (Home First key-based framework, see [[home-first-model-notes]]) + `SATIN_Financial_Data_Extract.md` + `Satin Creditcare - Financial Model.xlsx`. 9 house tabs + `Q2FY27 Guidance Map` ([[feedback-nbfc-guidance-map-tab]]). Recalculate after a rebuild by opening/saving through Excel COM. Do not rebuild over hand edits.

Sources: ARs FY22-26, results + decks Q1FY26-Q2FY27 (standard result / annual report folders), Q2FY27 transcript in `Con Call Transcript\Q2FY27 Con Call Transcripts`. Website satincreditcare.com also has earlier transcripts and an Analyst Meet 2026 deck (not downloaded).

**Gotchas**
- Result PDFs are scans: read P&L pages as rendered images. Annual reports are two-up landscape (split pages in half before text extraction); Rs lakh.
- Standalone primary; consolidated memo (AUM guided consolidated, credit cost and RoA guided standalone).
- Company "NII" = total income - finance cost incl. forex; model reproduces FY26A NIM 13.62 / opex 6.54 / LLR 3.82 / RoA 2.51 on average AUM.
- FY23A standalone PAT 264 Cr includes a 352 Cr fair-value gain on subsidiaries (consolidated PAT 5 Cr). FY25A re-presented in AR2026.
- Large offsetting derivative MTM and forex lines; forecast carries neither.
- Rs 100 Cr promoter warrants (38.5 lakh at Rs 260, Aug-26; 25% received; balance and shares modelled FY28E). No dividend.

**Outputs (Rs Cr):** standalone PAT FY27E 585 / FY28E 666 / FY29E 768 / FY30E 855; consolidated 609 / 728 / 874 / 1,006; consolidated AUM 18,961 FY27E, 32,779 FY30E; RoA 4.1% / 4.1%, RoE 17.0% / 16.2%; CRAR ~28%. CMP Rs 255.7 (27-Nov-2026): consolidated P/ABV 0.8x / 0.7x. No rating or target price (user's call, as on peer notes).

**Judgements to revisit:** FY27E credit cost 2.8% is below the 3.0-3.5% guide and RoA 4.1% above 3.5-4.0%; H2 implied PAT roughly equals H1 (Rs 292 Cr), so possibly conservative.

**RU note done 27-Nov-2026** (1 page, ~1,076 words, 95% fill, CreditAccess Q2FY27 RU docx as template): `Result Update\Q2FY27 Result Update\NBFCs\Satin Creditcare Network Ltd\Satin Creditcare Network_Q2FY27RU_write up.docx`. Standalone table; both standalone and consolidated P/ABV in text. Company ex-overlay credit cost 0.99% / RoA 6.0% add back the whole Rs 50 Cr stock to Q2 - only Rs 14 Cr was built in the quarter (about 2.1% / 5.2% on that basis); keep this distinction.

**Concall takeaways done 27-Nov-2026** (2 pages, ~950 words): same folder, `Satin Creditcare Network Q2FY27 Concall Key Takeaways.docx`. Transcript quirk: management speaks of a sequential fall in funding cost while the deck's financial cost ratio rose to 8.4% (marginal cost did fall, 10.52% to 10.28%).

**Added to the valuation file 27-Nov-2026** (NBFCs row 41, see [[nbfc-valuation-screener]]).

**NIM (user's choice 27-Nov-2026):** "like CreditAccess" - model (Ratios) and valuation file use NII / avg (net loans + all investments), 13.4% FY27E-28E. Subsidiary equity stays in the denominator and cash stays out (both explained to the user; excl. subsidiaries would be 14.9%). Company-basis NIM kept in the model for guidance. RU note's estimate sentence changed the same day ("change the result update note", read as the NIM basis) to show 13.4% (new basis) beside 14.8%/14.5% company basis; reported quarterly NIM (15.8%) stays company basis. The concall note is unchanged.

**One pager done 28-Nov-2026:** `One Pager Note\Satin Creditcare One Pager 28-11-2026.docx` - narrative sub-format ([[one-pager-note-format]]), Sammaan 15-11-2026 docx as template, 2 pages, ~965 words, Rs mn/bn, no rating / target price; compares P/ABV with CreditAccess.

**Capital fixes applied 28-Nov-2026 (user: "yes, fix them"; supersede the outputs above):** FY27E sub infusion 220 to 250 (H1 actual Rs 182 Cr); BVPS/ABVPS fully diluted while warrants unconverted; Tier I now formula = NW ex unconverted warrant money - sub investment above 10% of it - other deductions held at FY26A 164.6 (house approximation, RBI text not verified). New outputs: standalone PAT FY27E 585 / FY28E 665 / FY29E 767 / FY30E 854; consolidated 609 / 727 / 873 / 1,005; ABVPS 330.3 / 385.3; CRAR 27.0 / 27.6 / 27.3 / 28.0%. Valuation file row 41, RU, concall note and one pager updated to match. The user edits these documents (one pager was edited): use targeted run edits on the current file, never rebuild.

**AI Work Index rebuilt 27-Nov-2026** (`_Tools\build_index.py`, no code change; Satin picked up from the folder names). No "Call summary" file exists for Satin. Rating / target price left to the user.
