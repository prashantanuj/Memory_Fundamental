---
name: nbfc-valuation-screener
description: "31-company NBFC valuation workbook (D:\\AI Work\\Valuation Update\\NBFC Valuation Estimates.xlsx): layout, CMP refresh routine, model row mapping gotchas, data caveats"
metadata:
  node_type: memory
  type: project
  originSessionId: 7a2ff2a7-43c1-4f16-8739-7c6ff13838c6
  modified: 2026-11-27T07:44:13.238Z
---

**Only valuation file (since 26-Nov-2026):** `D:\AI Work\Valuation Update\Banks and NBFC Valuation Estimates.xlsx` - tabs `Banks`, `NBFCs`, hidden `Sheet1` (master ticker list). At the user's request the two source files (`NBFC Valuation Estimates.xlsx`, `Banks Valuation Estimates - New.xlsx`) were moved to the Recycle Bin (also in git history); any mention of them below is history. The user calls it the "valuation file" / "word file" / "excel file".

**Routine (done 26-Nov-2026, all 31 companies, user asked):** first put the closing price into each model under `D:\AI Work\NBFCs Model`, then write CMP + all estimates into the workbook.

Banks tab: same A-L layout, J target price (dated Aug-26). Since 26-Nov-2026 all 27 banks in the MERGED file have live stock cells in H and I = `=H.Price` (user asked); the standalone Banks file still has typed/blank CMP. 26-Nov-2026: whole Banks tab re-read from `Banks Model` (2,700 values tie). Every column comes from each model's Ratios sheet ("Ratios"/"Ratio"/"new ratios"); method = match FY24A-26A history to find the row, then read FY24-FY28 (CD ratio and P/ABV are sheet formulas). Only BoB, BoI, BoM, Central, Indian, UBI had changed (FY27E-28E). Then (user: "Update target prices") J and DS were read from each model's Ratios target cell (HDFC Ratios!Q216, ICICI New ratios!V6, others row 6); 22 banks set. Blank on purpose because the model target is broken/stale: IndusInd (FY21 ABV), RBL (FY24), Yes (x0), Canara (old-year), Utkarsh (FY26) - rule: use only targets built on FY27E/28E ABV. PNB's model multiplies book value, not ABV. Later on 26-Nov the user had the last three Banks columns deleted (Target P/ABV Multiple, Upside to Target Price, Remarks) - the tab now ends at DR (Tier 1); do not re-add them. Target Price col J remains. Kotak was ADDED later on 26-Nov (user asked): Banks row 9 after Axis, 28 banks, section rows now 5/21/31, footnote B37. Superseded 27-Nov-2026: row 9 re-read from the restated Kotak model, FY24A-FY28E, J9 514.42 (SOTP), L9 9,946.5 mn, footnote (5) updated. Kotak map ('New ratios' cols O..S): NII r11, PAT r19, PAT g r50, EPS r117, adv r34, adv g r65, dep r26, dep g r57, CASA r103, ABV r123, NIM r93, RoE r127, RoA r125, leverage r112, credit cost r81, C/I r97, GNPA r71, NNPA r72, CAR r109, Tier1 r110, target N6. J9 is 600.1 since later on 27-Nov (user moved bank multiple to 2.5x; only J9 and B37 changed). See [[kotak-bank-model-notes]]. If the user has the merged file open, write into the live instance (win32com GetObject) rather than a second Excel.

**26-Nov-2026 late:** NBFCs tab now has sector heading rows (styled like Banks, merged A:L) at rows 5, 18, 21, 33, 35, 39, 41 (Diversified, Gold Finance, Housing Finance, MSME, Vehicle, Microfinance, Credit Cards); company data runs rows 6-42 - find rows by company name, never by the old fixed numbers. Add new companies inside their section.

**Layout (before the heading rows):** rows 5-35, grouped Diversified NBFC, Gold Loan, HFC, MSME, Vehicle, Microfinance, Credit Card. A-G identifiers, H = Excel Stocks data type (21 old rows only; hyperlink on India Shelter), I = CMP, J = Target Price (blank), K FV, L shares (mn, FY26A). Six-column blocks FY24A-FY29E from M: NII, PAT, EPS, DPS, Net Advances, growth, Adj BVPS, P/ABV (formula on $I), NIM, ROE, ROA, NNPA, C/I, CRAR (M..CR). Rs mn.

**CMP:** the user wants column I LIVE for all 31 companies: `=H<row>.Price` (26-Nov-2026: I first typed closes over the formulas; user said "Restore live formulas", then "add live stock prices for the other 10 too"). **Why:** the user prefers live prices. **How to apply:** never overwrite column I with values. For a new company, set H to `XNSE:SYMBOL` via COM, call `ConvertToLinkedDataType(268435456, "en-US")`, wait for LinkedDataTypeState=1, then check the ticker. See [[nbfc-screener-preserve-user-columns]]. Edit via Excel COM only (it preserves rich data); Excel rejects COM calls while refreshing stock data, so wrap calls in a retry.

**Model CMP cells:** Ratios!B3 everywhere except CanFin Ratios!I5, Repco Ratios!K5, LIC Ratios!W5; JCL unlisted. ABCL SOTP!E75 and Sammaan BS!B69 now link to B3. Chola QIP price and Sammaan funded-case issue price = CMP, so FY28E+ per-share figures move slightly with price. Price source: Screener chart API and Yahoo daily close agree (Screener rate-limits after ~40 requests).

**Extraction gotchas:** Sammaan Ratios in Rs Cr (x10, shares too), NIM row 77 (headline, matches NII incl. derecognition gain); HDB C/I = lending basis row 74; NAC DPS nil, Sammaan DPS from PL row 53, CanFin/Repco/LIC DPS from PL rows 71/68/62 and no FY29E; Jio has no Adj BVPS/NIM/NNPA/CRAR (left blank).

**Caveats shown as the models have them:** Piramal FY24A Adj BVPS 1.2 (P/ABV 1,626x, broken); Shriram FY24A per-share pre-split; CanFin NNPA negative FY26A-28E. Bloomberg codes for the ten added companies (except LIC, Repco) are not verified.
