---
name: aavas-financiers-model-notes
description: Company-specific gotchas for the Aavas Financiers Ltd financial model
metadata: 
  node_type: memory
  type: project
  originSessionId: 765a5f11-925b-466d-a785-3bb23936f8fd
  modified: 2026-09-08T05:20:40.094Z
---

Aavas Financiers Ltd (NSE AAVAS / BSE 541988) model lives at
`D:\AI Work\NBFCs\Aavas Financiers Ltd\Financial Model\` —
`build_aavas_model.py` + `AAVAS_Financial_Data_Extract.md` +
`Aavas Financiers - Financial Model.xlsx`. Built 08-Sep-2026 following
[[nbfc-financial-model-workflow]]; [[india-shelter-model-notes]] / [[aadhar-housing-finance-model-notes]]
were the closest references (affordable HFC, single blended-yield + two-instrument CoF build,
Capital Adequacy DERIVED like India Shelter). FY23A-FY26A audited standalone + FY27E-FY30E
forecast (FY22A opening also hardcoded).

Gotchas:
- **Reports in Rs LAKHS.** Every hardcode restated to Rs Crore (÷100). Ratios tab Rs Mn (×10).
  Source of record: AR2026 p255/256 (FY26/FY25 BS+P&L), AR2024 p233/234 (FY24/FY23 — use the
  AR2024 *restated* FY23 presentation: Rs 1.22 Cr reclassed to Receivables from other-non-fin),
  AR2023 p193/194 (FY22 opening). RBI/NHB notes: AR2026 note 5(a) p278 (stage tables), note 45.2
  p326 (CRAR — % ONLY), note 45.12 p336 (NPA movement). Q1FY27 PPT p31 has a clean FY21-FY26
  company-basis P&L snapshot + p32 "ROE tree" DuPont.
- **PROMOTER CHANGE mid-FY26:** CVC Capital Partners took control ~48.9% via **Aquilo Universe
  Pte. Ltd. (controlling) / Aquilo House Pte. Ltd. (holding)** w.e.f. **30-Jun-2025**; erstwhile
  joint promoters **Kedaara Capital (Lake District Holdings) + Partners Group EXITED** the same
  day. Board substantially reconstituted; new MD & CEO (Manu Yeshpal Singh) is **subject to RBI
  approval**; interim CFO (Ghanshyam Gupta) + interim CRO. Sandeep Tandon = Chairperson.
- **DIVIDEND = NIL every year FY21A-FY26A** (100% retention). Modelled DPS = 0 throughout — this
  is a structural feature (like Aadhar): net worth compounds at the full retained rate, CRAR is
  very high, no capital return modelled.
- **FV Rs 10 throughout — NO split, NO bonus, NO equity raise since the Oct-2018 IPO.** EPS
  hardcoded as reported (54.44/62.03/72.54/82.72 FY23A-26A). Shares o/s (Cr) = equity capital/10:
  7.906/7.914/7.915/7.928 — moves only on ESOP exercise.
- **NO exceptional items ever. Single Ind AS 108 segment** ("lending within India", note 34).
- **NO operating subsidiary** — standalone is the ONLY basis (dormant Aavas Finserv Ltd impaired
  to nil, OCI charge Rs 2.64 Cr FY23, wound up). No consol memo column.
- **"Fees & commission expense"** (Rs 6-10 Cr — resource-mobilisation / bank charges / brokerage)
  is FOLDED into "Other Expenses" (PL row 29) so opex is complete and PBT ties exactly.
- **Model PPOP (statutory lines) ties EXACTLY to the company investor-deck PPOP** — Rs 561.4 /
  648.9 / 759.7 / **874.2 Cr** FY23A-26A (deck Rs mn 5614/6489/7597/8742). Carried as a memo row
  that matches, not a forced plug.
- **Direct-Assignment nuance:** statutory "Gain on derecognition" (PL row 16; Rs 267.3 Cr FY26A,
  +28.9% YoY — volatile) is the GROSS upfront EIS on fresh assigned pools. The company deck
  presents it NET of a "reversal income on earlier assigned loans" line (Rs 181 Cr FY26A — unwind
  of prior-year retained EIS, which in the statutory accounts nets inside Interest Income) → deck
  "net DA gain" only Rs 86 Cr. PL tab = statutory GROSS; Quarterly tab = deck presentation (which
  also GROSSES interest income and shows the negative reversal line — will NOT foot to the PL tab).
  **Co-lending discontinued from 01-Jan-2026** (note 45.44).
- **NON-deposit-taking** — no public deposits at all. Subordinated debt fully redeemed FY24
  (Rs 99.9 Cr FY23 → nil); no perpetual/AT-1 debt ever → Tier II is 0.00% from FY26.
- **Capital Adequacy is DERIVED** (like [[india-shelter-model-notes]] / PNB Housing) — Aavas
  discloses ONLY the CRAR / Tier I / Tier II PERCENTAGES, never an absolute Rs RWA or Tier-I.
  Method: **Tier I = regulatory net worth = total equity − intangible assets − intangibles-under-
  development** (this formula reproduces the disclosed "Capital management" net-worth line EXACTLY
  for FY25A Rs 4,308.82 Cr and FY26A Rs 4,996.56 Cr); RWA = Tier I ÷ (reported Tier I %). Model
  CRAR reproduces reported (46.96/43.98/44.50/44.56% FY23A-26A) by construction. RWA/TA only
  ~0.50-0.53x (affordable individual-HL risk weights 35-50% + huge equity-funded liquidity book).
  CRAR trended DOWN 51.93% FY22A → 44.56% FY26A (book growth + FY24 sub-debt redemption); model
  drifts it to ~37% by FY30E on gentle re-levering — no raise modelled/contemplated.
- **Asset quality:** low PCR by design (Stage-3 ECL / Stage-3 gross 26.9/28.8/32.4/**36.0%**
  FY23A-26A — RISING; 100% mortgage-secured, LTV ~55%). GNPA on book 0.93/0.94/1.09/1.05%
  (FY25A step-up = sector affordable-housing stress, eased FY26A). NNPA/net adv 0.68/0.67/0.73/
  0.67%. Net NPA ties exactly to Net Stage 3. Credit cost tiny ~11-19 bps ("lifetime write-off
  12 bps of Rs 425 bn lifetime disbursement"). Full FY24A-26A Ind-AS Stage 1/2/3 table (AR2026
  note 5(a); gross carrying EXCLUDES the separately-disclosed loan-commitment ECL). NO RBI/NHB
  divergence; no gold / no loans-against-shares.
- **THE central forecast thesis (Q1FY27 call):** spread compresses to **sub-5% (company basis)**
  in FY27 on PLR cuts (25 bps cumulative since Mar-26) + a deliberate re-tilt to lower-yielding
  Home Loans — BUT **RoA / RoE held STABLE** via cost-to-income improvement + a targeted DOUBLING
  of revenue per resource (Rs 8-10 lakh → Rs 20-22 lakh in ~2 yrs). Modelled by pairing a
  compressing NIM (blended yield 13.2%→12.6%) with a falling Cost-to-NTI (45%→40%) + gentle
  re-levering (borrowings/advances 0.85x→0.92x) → forecast RoE holds ~13.8-13.9% (RoE has been
  strikingly FLAT ~13.7-14.1% across FY22A-26A already, through the whole spread-compression
  cycle). Other guidance: AUM growth 17-18% FY27 (medium-term 20%), disbursement 22-23%.
- **Rajasthan ~25% of AUM** (home state) — a concentration (contrast Aadhar's <15%-any-state;
  similar to India Shelter's RJ tilt). ~62% self-employed, ATS ~Rs 10 lakh, 83% of loans ≤Rs 15
  lakh, 80%+ branches Tier-3+. 435 branches FY26A.
- Forecast: **Cash & Cash Equivalents is the BS plug** — grows to ~6% of assets by FY30E (the
  re-levering assumption pushes extra funding onto the balance sheet); combined with the
  term-deposit book in "Other Assets" total liquidity creeps to ~14% (FY26A ~11%) — a flagged
  artifact, lower the borrowings multiple (BS row 51) to tighten.
- **CMP placeholder Rs 1900** in Ratios!B3 (not a filed source — refresh for live use).
- Verified via `formulas` engine: 0 Excel error cells; BS CHECK = 0.00 every forecast year
  (historical ±0.01 of 2-dp lakh→Cr rounding, displays 0); BS ties to reported Total Assets to
  the rupee FY23A-26A; PL PBT/PAT/EPS tie to filings exactly; Segment Profile yield/CoF
  calibration = 100.00%; Capital Adequacy model CRAR = reported. `formulas` key format:
  `'[Aavas Financiers - Financial Model.xlsx]SHEETNAME'!A1` (filename original case, sheet
  UPPERCASED).

## Q2FY27 update (23-Nov-2026)
- Quarterly tab: col G = Q2FY27 (copy F then overwrite inputs); also filled RoA/RoE C:E from deck p20. Transcript is `Con Call Transcript\Q2FY27 Con Call Transcripts\Aavas Financiers Ltd Earnings Call Q2FY27.pdf`; takeaways docx in `Result Update NBFC\Q2FY27 Result Update\Aavas Financiers Ltd`.
- Drivers recalibrated to H1FY27 + call (guidance REVERSED vs Q1: spread kept >5% and expected to improve after the Oct-26 repo +25bps; FY27 AUM 16-17%, disbursement 20%+, credit cost <=25bps, C/I <40% & opex/assets <3% medium term, insurance commission regulation 1-Apr-2027 ~4% of PBT ~50% recouped): BS F50:I50 loans .178/.185/.19/.19; BS51 multiple .86->.89; BS53 2.6%, BS54 1.9%; PL73 fees +8/0/10/10%; PL74 DA +9/10/11/10%; PL77 cost/NTI 43.0/42.3/41.2/40.2%; PL78 credit cost .24/.26%; PL79 tax 22.8%; Segment Profile 16 yield 12.87/12.90/12.85/12.75%, 28/29 CoF 7.95 & 7.20-7.30%; Disbursement-AUM row 15 growth (row 14 now FORMULA off it) 23/19/17/16%, gap growth 11.5/9/8/8%; Asset Quality PCR 38->39.5%; Capital Adequacy RWA/assets .55->.57.
- Outputs: FY27E/28E PAT Rs 739/845 Cr (was 746/860), AUM 27,306 Cr (+16.4%), RoE ~13.6%, CRAR 41.8% -> 36.4% FY30E. H1FY27 PAT 352.8 Cr. Cash plug ~Rs 390 Cr FY27E -> 1,220 Cr FY30E (tamer than before). Added 'Q2FY27 Guidance Map' tab (live links). Fixed FY26A employees 7000 -> 7649.
- Gotchas: deck interest income is GROSS (adds reversal income back) vs statutory; statutory H1FY27 interest = loans+FD less reversal. Deck prints Stage-3 PCR 36.80% but ECL table computes 38.1%. CMP in Ratios!B3 = 1300 (manual, not refreshed). Heredocs with quotes can break the Bash tool - write scripts with the Write tool.
