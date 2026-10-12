---
name: nbfc-valuation-screener
description: "The consolidated NBFC valuation screener built from the in-house models — file location, sheet layout, metric-block order, build scripts, and per-company data caveats"
metadata: 
  node_type: memory
  type: project
  originSessionId: f3414ce4-004c-4f00-81c1-3143b5be4afd
  modified: 2026-09-08T11:16:16.951Z
---

`D:\AI Work\NBFCs\Prashant-Monthly Valuation Estimates Format.xlsx` — a one-row-per-company screener the user maintains. Sheet **`NBFCs`** is the screener; **`Sheet1`** is a master ticker list (leave it alone). Original pre-work template kept as `Prashant-Monthly Valuation Estimates Format (original backup).xlsx`.

**Populated from** the in-house 9-tab NBFC models (see [[nbfc-financial-model-workflow]]) — specifically each model's **Ratios** tab: the P&L block, Balance-Sheet block, Growth-Matrix block, Asset-Quality block, Capital-Adequacy block, and the Valuation Table. As of Sep 2026: 21 companies (all folders with a completed model). Still model-less / not in the screener: Angel One, CreditAccess Grameen, Home First, Poonawalla Fincorp, Tata Capital.

**Layout:**
- Cols **A–K** = identifiers: No., Name, Sector, Broker, Bloomberg Code, BSE Code, Consol/Standalone, then **H / I = the user's LIVE PRICE columns**, FV, Fully Diluted no. of shares (mn). Row 3 headers merged over rows 3:4; header text is **H3 blank, I3 "CMP"**. **H is an Excel "Stocks" linked data type; I is `=H5.Price` (`_FV(H5,"Price")`, an array formula).** NEVER touch H or I, and NEVER round-trip this workbook through openpyxl — it strips `xl/richData/*` + `xl/metadata.xml` and kills both. See [[nbfc-screener-preserve-user-columns]].
- Metric blocks start at col **L**, 6 columns each, years **FY24A FY25A FY26A FY27E FY28E FY29E**. Current order (14 blocks, grid ends at col CQ): NII · Adj PAT · EPS · DPS · Net Advances · Net Advances Growth · Adj BVPS · Price to Adj BVPS · NIM% · ROE% · ROA% · Net NPA% · Cost to Income% · CRAR. Block start cols: L R X AD AJ AP AV BB BH BN BT BZ CF CL.
- **Price to Adj BVPS is a live formula** `=IF(OR($H{r}="",{abv}="",{abv}=0),"-",$H{r}/{abv})` — live price (col H) ÷ that year's Adj BVPS. All other cells are hardcoded values pulled from the models.
- Absolute lines (NII, PAT, Net Advances) in **Rs mn**; per-share in Rs; ratios as fractions (0.0% format).

**PENDING DECISION (user to decide 2026-09-09):** user wants every metric cell (L→CQ) turned into **live cross-workbook links** to each model's `Ratios` tab. Blocked: openpyxl breaks H/I (above). A link attempt was run once, broke H/I, file was restored from a raw byte-copy. Two options offered — **A**: inject 21 externalLinks + rewrite only L:CQ at the raw-XML/zip level (not openpyxl), copying richData/metadata/H/I through byte-for-byte; **B** (recommended, zero risk): hand the user full-path link formulas to paste into L5 in Excel themselves.

**Build scripts are NOT kept on disk** (user wants no extra folders in `D:\AI Work\NBFCs\`). Rebuild the extractor from the mechanics below — it's a ~120-line label-based openpyxl reader over the 21 models' `Ratios` tabs producing one dict per company (`colmap`, `absfac`, a `rows` map of Ratios-row-number per metric, and the six-year value list per metric).

**Extraction mechanics:**
- Model column map: **FY24A=C, FY25A=D, FY26A=E, FY27E=F, FY28E=G, FY29E=H** for every model EXCEPT **Sammaan** which is B–G (its Ratios header reads FY2024A…FY2031E).
- Ratios-tab absolute figures are Rs Mn (= Rs Cr ×10) in every model EXCEPT Sammaan whose Ratios tab is Rs Cr → apply ×10.
- Rows are found by **label search** on Ratios col A (not fixed row numbers). Net Advances = first row starting "advances" or "loans (net"; its growth = the 2nd such row (Growth-Matrix). PAT/EPS/BVPS/Adj BVPS/P-ABV/ROAA/ROAE/DPS come from the Valuation Table; NII from the P&L block; NNPA / Cost-to-Income / CRAR from their sections.
- 4 models (**IIFL, Manappuram, PNB Housing, Sammaan**) ship with no cached formula values (LibreOffice unavailable on this Windows box; `recalc.py` fails on AF_UNIX). Evaluate them with the `formulas` Python pkg (`ExcelModel().loads(f).finish().calculate(); .write(dirpath=...)`), then read the calc copy (note: `formulas` uppercases sheet names). These 4 also can't be *live-linked* usefully until the user opens+saves each model in Excel once (no stored values for Excel's link refresh to read).
- Sammaan model path is `Sammaan Capital Ltd/Samman Q1FY27/Sammaan Capital - New Financial Model.xlsx`; every other company is `<folder>/Financial Model/<Company> - Financial Model.xlsx` (Chola's file is "...Investment and Finance..." not "& Finance Company"). NAC's is "...- New Financial Model.xlsx".
- **Never rebuild the sheet from scratch / never open this file in openpyxl.** Take a raw `cp` backup first; edit metric cells (L→CQ only) via ElementTree XML surgery or a user paste.

**Per-company data caveats (each is the model's own basis, transcribed as-is — flag, don't "fix"):**
- **Shriram Finance FY24A** per-share (EPS ~191, BVPS ~1292, DPS 35) is PRE the 5:1 face-value split (Rs10→Rs2); FY25A+ post-split.
- **Piramal Finance FY24A** is pre the PEL⇄PCHFL merger AND on FV Rs 10 → FY24A EPS/BVPS/Adj BVPS/P-ABV are not comparable (reported net loss year); FY24A Net Advances Growth blank (no FY23A base). FY25A+ clean (FV Rs 2, ~226 mn shares). Built Consolidated.
- **Sammaan Capital** carries deep-distress numbers (FY25A–FY26A net losses, FY26A CRAR ~7.2%, negative EPS) straight from its Q1FY27 model.
- **IIFL FY25A** and **Manappuram FY26A** are genuine reported-loss years.
- "Adj PAT" = each model's headline PAT (Valuation Table "Net Profit"), i.e. after that model's own exceptional-item treatment.
- CMP baked into `extracted.json` is each model's manual Ratios!B3 — the live sheet uses col H instead.
- Consolidated basis: Aptus, Capri, Manappuram, Piramal. Rest Standalone.
