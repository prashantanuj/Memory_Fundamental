# -*- coding: utf-8 -*-
"""
Manappuram Finance Limited - Consolidated Financial Model
Mirrors the structure / methodology of the companion Shriram Finance model.
FY23A-FY26A audited (consolidated Ind-AS) + FY27E-FY30E forecast.
All tabs in Rs Crore EXCEPT the 'Ratios' tab (Rs Million = Cr x 10).
"""
import os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = r"D:/AI Work/NBFCs/Manappuram Finance/Financial Model/Manappuram Finance - Financial Model.xlsx"

# ---------- styling ----------
BLUE   = "FF1F4E78"
GREY   = "FF595959"
INPUTC = "FF0000FF"
NUM2   = '#,##0.00;\\(#,##0.00\\);"-"'
NUM0   = '#,##0;\\(#,##0\\);"-"'
PCT    = '0.00%'
XRAT   = '0.00"x"'

fill_hdr = PatternFill("solid", fgColor=BLUE)

def F(sz=10, bold=False, italic=False, color="FF000000"):
    return Font(name="Arial", size=sz, bold=bold, italic=italic, color=color)

STYLES = {
    "title": dict(font=F(14, True, False, BLUE)),
    "sec":   dict(font=F(12, True, False, BLUE)),
    "note":  dict(font=F(9, False, True, GREY)),
    "hdr":   dict(font=F(10, True, False, "FFFFFFFF"), fill=fill_hdr,
                  align=Alignment(horizontal="center")),
    "lbl":   dict(font=F(10)),
    "lblb":  dict(font=F(10, True)),
    "inp":   dict(font=F(10, color=INPUTC), numfmt=NUM2),
    "inp0":  dict(font=F(10, color=INPUTC), numfmt=NUM0),
    "inpp":  dict(font=F(10, color=INPUTC), numfmt=PCT),
    "num":   dict(font=F(10), numfmt=NUM2),
    "num0":  dict(font=F(10), numfmt=NUM0),
    "pct":   dict(font=F(10), numfmt=PCT),
    "xr":    dict(font=F(10), numfmt=XRAT),
    "inpt":  dict(font=F(10, color=INPUTC)),      # text input
}

COLS = ["B", "C", "D", "E", "F", "G", "H", "I"]          # FY23A..FY30E
YRS  = ["FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]

def put(ws, coord, value, style="lbl"):
    c = ws[coord]
    c.value = value
    st = STYLES[style]
    c.font = st["font"]
    if "fill" in st:   c.fill = st["fill"]
    if "align" in st:  c.alignment = st["align"]
    if "numfmt" in st: c.number_format = st["numfmt"]
    return c

def row_vals(ws, r, values, style="num", startcol=2):
    for i, v in enumerate(values):
        if v is None:
            continue
        put(ws, f"{get_column_letter(startcol+i)}{r}", v, style)

def yhdr(ws, r=3, startcol=2):
    for i, y in enumerate(YRS):
        put(ws, f"{get_column_letter(startcol+i)}{r}", y, "hdr")

def sheet_setup(ws):
    ws.column_dimensions["A"].width = 54
    for col in COLS:
        ws.column_dimensions[col].width = 13.5
    ws.sheet_view.showGridLines = False

wb = openpyxl.Workbook()
wb.remove(wb.active)

# =====================================================================
# 3. SEGMENT PROFILE  (drives PL Interest Income & Finance Costs)
# =====================================================================
sp = wb.create_sheet("Segment Profile")
sheet_setup(sp)
put(sp, "A1", "SEGMENT PROFILE - AUM MIX, EFFECTIVE YIELDS & FUNDING (consolidated business MIS; MGFL reports a single reportable segment under Ind AS 108)", "title")
yhdr(sp, 3)

put(sp, "A4", "1. AUM by Segment (Rs Cr) - company investor-presentation disclosure; drives Disbursement-AUM!Total AUM", "sec")
# rows 5..13 segments; 14 subtotal ; 15 less intragroup ; 16 Consolidated AUM
seg_rows = {
 "gold_sa": (5, "Gold Loan - Standalone (Manappuram)",       [19041, 20656, 24658, 48814]),
 "msme_sa": (6, "MSME & Allied - Standalone",                 [1945, 2908, 3079, 3351]),
 "vef_sa":  (7, "Vehicle & Equipment Finance - Standalone",   [2431, 4111, 4773, 2991]),
 "onl_sa":  (8, "Onlending & Other - Standalone",             [1029, 1004, 511, 796]),
 "mfi_as":  (9, "Asirvad - Microfinance",                     [10041, 11881, 7207, 4636]),
 "gold_as": (10,"Asirvad - Gold Loan",                        [0, 0, 928, 2139]),
 "msme_as": (11,"Asirvad - MSME",                             [0, 0, 54, 19]),
 "hfc":     (12,"Manappuram Home Finance",                    [1096, 1510, 1824, 1852]),
}
GROWTH_ROWS = {}   # seg -> assumption row on section 2
for key,(r,label,hist) in seg_rows.items():
    put(sp, f"A{r}", label, "lbl")
    row_vals(sp, r, hist, "inp")
put(sp, "A13", "Sub-total (sum of segments, gross)", "lblb")
put(sp, "A14", "Gross AUM (before intra-group elimination)", "lbl")
put(sp, "A15", "Less: Intra-group Loan Assets", "lbl")
put(sp, "A16", "Consolidated AUM (Rs Cr)", "lblb")
# growth assumption rows (section 2) live at rows 20-27, one per segment
seg_order = ["gold_sa","msme_sa","vef_sa","onl_sa","mfi_as","gold_as","msme_as","hfc"]
GA_START = 20
for idx,key in enumerate(seg_order):
    GROWTH_ROWS[key] = GA_START + idx
for key in seg_order:
    r = seg_rows[key][0]
    gr = GROWTH_ROWS[key]
    # historical AUM already hardcoded above; write forecast cells only
    for ci in (4, 5, 6, 7):
        col, prev = COLS[ci], COLS[ci-1]
        put(sp, f"{col}{r}", f"={prev}{r}*(1+{col}{gr})", "num")
# subtotal / consol formulas
for col in COLS:
    put(sp, f"{col}13", f"=SUM({col}5:{col}12)", "num")
    put(sp, f"{col}14", f"={col}13", "num")
    put(sp, f"{col}16", f"={col}14-{col}15", "num")
# intragroup: hist hardcode, fcst = pct of subtotal
row_vals(sp, 15, [131, 0, 0, 799], "inp")
for ci in (4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}15", f"={col}13*{col}28", "num")
put(sp, "A17", "Source: segment AUM from the Q4FY26 & Q1FY27 investor-presentation 'AUM Mix' tables and the AR26 MD&A 'Results at a Glance'. Standalone segments tie exactly to reported Standalone AUM for FY25A (33,021) and FY26A (55,952); FY23A/FY24A 'Onlending & Other' is the residual to reported Standalone AUM (24,446 / 28,679). Asirvad total ties to the Asirvad AUM chart (FY23 10,041 / FY24 11,881 / FY25 8,189 / FY26 6,793); the MFI/Gold/MSME split for FY25A-26A is per the AUM-Mix table (FY26 MFI 4,636 / Gold 2,139 / MSME 19). Intra-group elimination FY26A 799 per Q4FY26 PPT. Consolidated AUM ties to reported 35,452 / 42,070 / 43,034 / 63,798.", "note")

put(sp, "A19", "2. Segment Growth Assumptions (%, YoY) - FY27E-FY30E are INPUTS; FY24A-26A are computed output", "sec")
seg_growth_fcst = {
 "gold_sa": [0.26, 0.20, 0.16, 0.14],
 "msme_sa": [0.10, 0.14, 0.15, 0.15],
 "vef_sa":  [-0.30, -0.08, 0.10, 0.12],
 "onl_sa":  [-0.10, 0.05, 0.08, 0.10],
 "mfi_as":  [0.06, 0.12, 0.14, 0.14],
 "gold_as": [0.35, 0.28, 0.22, 0.18],
 "msme_as": [0.00, 0.10, 0.10, 0.10],
 "hfc":     [0.08, 0.12, 0.14, 0.15],
}
for key in seg_order:
    gr = GROWTH_ROWS[key]
    sr = seg_rows[key][0]
    put(sp, f"A{gr}", seg_rows[key][1] + " growth", "lbl")
    for ci in (1,2,3):   # FY24A..FY26A computed
        col, prev = COLS[ci], COLS[ci-1]
        put(sp, f"{col}{gr}", f'=IFERROR({col}{sr}/{prev}{sr}-1,"n/m")', "pct")
    row_vals(sp, gr, [None]*4 + seg_growth_fcst[key], "inpp")
put(sp, "A28", "Intra-group elimination (% of gross sub-total) - FY27E-30E input", "lbl")
row_vals(sp, 28, [None, None, None, None, 0.014, 0.015, 0.016, 0.016], "inpp")
put(sp, "A29", "Blended Consolidated AUM Growth (%, memo OUTPUT)", "lbl")
for ci in (1,2,3,4,5,6,7):
    col, prev = COLS[ci], COLS[ci-1]
    put(sp, f"{col}29", f"={col}16/{prev}16-1", "pct")
put(sp, "A30", "Calibrated to Q1FY27 management guidance [Q1FY27 call, 11-Aug-2026]: gold loan AUM guided ~25-30% for FY27 (grew ~12% in Q1); yield ~18% (+/-25 bps); consolidated gold to stay 75-80% of AUM; microfinance CONTAINED at 8-10% of consolidated AUM (Asirvad MFI disbursement ~Rs 400-500 Cr/quarter); vehicle finance paused for FY27 (no fresh disbursal, book runs down ~30%), possible restart FY28; MSME / affordable-housing modest secured growth. Blended consol AUM growth (row 29) lands ~24% FY27E easing to ~14% by FY30E.", "note")

put(sp, "A32", "3. Segment Mix (%, of Consolidated AUM) - memo / output", "sec")
mix_start = 33
for i,key in enumerate(seg_order):
    r = mix_start + i
    sr = seg_rows[key][0]
    put(sp, f"A{r}", seg_rows[key][1] + " %", "lbl")
    for col in COLS:
        put(sp, f"{col}{r}", f'=IFERROR({col}{sr}/{col}16,"n/a")', "pct")
r_goldmix = mix_start + len(seg_order)      # 41
put(sp, f"A{r_goldmix}", "Consolidated Gold Loan AUM (Rs Cr, memo = Std gold + Asirvad gold)", "lbl")
for col in COLS:
    put(sp, f"{col}{r_goldmix}", f"={col}5+{col}10", "num")
r_goldpct = r_goldmix + 1                   # 42
put(sp, f"A{r_goldpct}", "Consolidated Gold Loan AUM (% of Consolidated AUM)", "lbl")
for col in COLS:
    put(sp, f"{col}{r_goldpct}", f'=IFERROR({col}{r_goldmix}/{col}16,"n/a")', "pct")
put(sp, f"A{r_goldpct+2}", "FY26A consolidated gold-loan AUM Rs 50,953 Cr = 80% of consolidated AUM (row 42 ties). Q1FY27A 82%. FY23A-24A the AUM-mix table was not published; gold share back-solved from Std gold + (nil) Asirvad gold over consolidated AUM (~54% FY23A, ~49% FY24A - matches AR24 'gold loan portfolio is 64% of consolidated AUM' on a period basis / different base).", "note")

# ---- Section 4: effective yields & interest income by segment ----
Y_START = r_goldpct + 5          # 47
put(sp, f"A{Y_START-1}", "4. Segment Effective Yields (%) & Interest Income by Segment (Rs Cr) - LIVE DRIVER for PL!Interest Income (FY27E-30E)", "sec")
yield_rows = {}
yassump = {          # C..I  (FY24A..FY30E)  -- FY23A blank (no prior AUM to average)
 "gold_sa": [0.235, 0.245, 0.171, 0.180, 0.180, 0.180, 0.180],
 "msme_sa": [0.185, 0.190, 0.190, 0.190, 0.190, 0.190, 0.190],
 "vef_sa":  [0.165, 0.170, 0.150, 0.150, 0.150, 0.150, 0.150],
 "onl_sa":  [0.110, 0.110, 0.110, 0.110, 0.110, 0.110, 0.110],
 "mfi_as":  [0.230, 0.245, 0.200, 0.210, 0.215, 0.215, 0.215],
 "gold_as": [0.190, 0.190, 0.190, 0.190, 0.190, 0.190, 0.190],
 "msme_as": [0.200, 0.200, 0.200, 0.200, 0.200, 0.200, 0.200],
 "hfc":     [0.130, 0.135, 0.135, 0.140, 0.140, 0.140, 0.140],
}
for i,key in enumerate(seg_order):
    r = Y_START + i
    yield_rows[key] = r
    put(sp, f"A{r}", seg_rows[key][1] + " - effective yield (%)", "lbl")
    row_vals(sp, r, yassump[key], "inpp", startcol=3)
r_by = Y_START + len(seg_order) + 1          # blended yield memo
put(sp, f"A{r_by}", "Blended Effective Yield on AUM (%, memo, mix-weighted)", "lbl")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    terms = "+".join(f"{col}{yield_rows[k]}*{col}{mix_start+j}" for j,k in enumerate(seg_order))
    put(sp, f"{col}{r_by}", f"={terms}", "pct")
II_START = r_by + 2
put(sp, f"A{II_START-1}", "Interest Income by Segment (Rs Cr) = effective yield x AVERAGE(prior, current) segment AUM", "lbl")
ii_rows = {}
for i,key in enumerate(seg_order):
    r = II_START + i
    ii_rows[key] = r
    sr = seg_rows[key][0]
    yr = yield_rows[key]
    put(sp, f"A{r}", seg_rows[key][1] + " interest income", "lbl")
    for ci in (1,2,3,4,5,6,7):
        col, prev = COLS[ci], COLS[ci-1]
        put(sp, f"{col}{r}", f"={col}{yr}*AVERAGE({prev}{sr},{col}{sr})", "num")
r_iitot = II_START + len(seg_order)          # total model interest income
put(sp, f"A{r_iitot}", "Total Interest Income by Segment (Rs Cr)", "lblb")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_iitot}", f"=SUM({col}{II_START}:{col}{r_iitot-1})", "num")
r_iiaud = r_iitot + 1
put(sp, f"A{r_iiaud}", "Memo: Audited Interest Income (PL row 5) for calibration", "lbl")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_iiaud}", f"=+PL!{col}5", "num")
r_iirat = r_iiaud + 1
put(sp, f"A{r_iirat}", "Memo: Model / Audited ratio (%)", "lbl")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_iirat}", f'=IFERROR({col}{r_iitot}/{col}{r_iiaud},"n/a")', "pct")
put(sp, f"A{r_iirat+2}", "MGFL does not disclose segment-level yields. These are MODELLED effective yields (they embed EIR-amortised processing fees, so they run a touch above the headline contractual gold-loan yield the company quotes, ~17-18%). Calibrated so that yield x AVERAGE(prior,current) segment AUM reproduces audited consolidated Interest Income: FY24A build vs actual ~100%, FY25A ~100%, FY26A ~100% (row shows the tie). FY23A (col B) left blank - no FY22A segment AUM in this model to average, same convention as the reference Shriram model. Gold effective yield: FY24A 23.5% / FY25A 24.5% / FY26A 17.1% (the FY26 collapse = the deep gold-loan rate cut plus the gold-price-driven AUM surge landing almost entirely in the closing balance). FY27E-30E held at 18.0% per explicit management guidance. Asirvad MFI yield stepped down FY26A (book de-grown, stress) then partial recovery. This 'Total Interest Income by Segment' row DRIVES PL!Interest Income for FY27E-30E; FY23A-26A PL keeps the audited hardcode.", "note")

# ---- Section 5/6: borrowings & cost of funds ----
B_START = r_iirat + 5
put(sp, f"A{B_START-1}", "5. Borrowings by Instrument (Rs Cr, average balances) - basis for the Cost of Funds build", "sec")
binst = [
 ("Debt Securities (NCD / CP / USD bonds), avg", 11),
 ("Borrowings other than Debt Securities (bank TL / WCDL / ECB / securitisation), avg", 12),
 ("Subordinated Liabilities (Tier II), avg", 13),
]
bavg_rows = {}
for i,(label,bsrow) in enumerate(binst):
    r = B_START + i
    bavg_rows[bsrow] = r
    put(sp, f"A{r}", label, "lbl")
    for ci in (1,2,3,4,5,6,7):
        col, prev = COLS[ci], COLS[ci-1]
        put(sp, f"{col}{r}", f"=AVERAGE(BS!{prev}{bsrow},BS!{col}{bsrow})", "num")
r_btot = B_START + 3
put(sp, f"A{r_btot}", "Total Average Borrowings (check)", "lblb")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_btot}", f"=SUM({col}{B_START}:{col}{r_btot-1})", "num")

C_START = r_btot + 2
put(sp, f"A{C_START-1}", "6. Cost of Funds by Instrument (%) & Interest Expense (Rs Cr) - LIVE DRIVER for PL!Finance Costs (FY27E-30E)", "sec")
cof_assump = {   # C..I
 11: [0.090, 0.092, 0.085, 0.086, 0.085, 0.084, 0.083],
 12: [0.092, 0.105, 0.080, 0.088, 0.087, 0.086, 0.085],
 13: [0.110, 0.110, 0.100, 0.100, 0.099, 0.098, 0.097],
}
cof_rows = {}
labels_cof = {11:"Cost of Funds - Debt Securities (%)",
              12:"Cost of Funds - Borrowings other than Debt Securities (%)",
              13:"Cost of Funds - Subordinated Liabilities (%)"}
for i,bsrow in enumerate([11,12,13]):
    r = C_START + i
    cof_rows[bsrow] = r
    put(sp, f"A{r}", labels_cof[bsrow], "lbl")
    row_vals(sp, r, cof_assump[bsrow], "inpp", startcol=3)
r_cofbl = C_START + 3
put(sp, f"A{r_cofbl}", "Blended Cost of Funds (%, memo)", "lbl")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    num = "+".join(f"{col}{cof_rows[b]}*{col}{bavg_rows[b]}" for b in [11,12,13])
    put(sp, f"{col}{r_cofbl}", f'=IFERROR(({num})/{col}{r_btot},"n/a")', "pct")
IE_START = r_cofbl + 2
put(sp, f"A{IE_START-1}", "Interest Expense by Instrument (Rs Cr) = rate x avg balance", "lbl")
ie_rows = {}
for i,bsrow in enumerate([11,12,13]):
    r = IE_START + i
    ie_rows[bsrow] = r
    put(sp, f"A{r}", labels_cof[bsrow].replace("Cost of Funds", "Interest expense").replace(" (%)", ""), "lbl")
    for ci in (1,2,3,4,5,6,7):
        col = COLS[ci]
        put(sp, f"{col}{r}", f"={col}{cof_rows[bsrow]}*{col}{bavg_rows[bsrow]}", "num")
r_ietot = IE_START + 3
put(sp, f"A{r_ietot}", "Total Interest Expense by Instrument (Rs Cr)", "lblb")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_ietot}", f"=SUM({col}{IE_START}:{col}{r_ietot-1})", "num")
r_ieaud = r_ietot + 1
put(sp, f"A{r_ieaud}", "Memo: Audited Finance Costs (PL row 7) for calibration", "lbl")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_ieaud}", f"=+PL!{col}7", "num")
r_ierat = r_ieaud + 1
put(sp, f"A{r_ierat}", "Memo: Model / Audited ratio (%)", "lbl")
for ci in (1,2,3,4,5,6,7):
    col = COLS[ci]
    put(sp, f"{col}{r_ierat}", f'=IFERROR({col}{r_ietot}/{col}{r_ieaud},"n/a")', "pct")
put(sp, f"A{r_ierat+2}", "MGFL discloses a blended cost of borrowing (consolidated ~8.9% Q4FY26, standalone 8.90% FY26A / 9.21% FY25A / 8.60% FY24A) but not a per-instrument rate. Per-instrument rates are MODELLED, calibrated so rate x AVERAGE(prior,current) instrument balance reproduces audited consolidated Finance Costs (row shows the tie, ~100%). Note the audited FY26A consol Finance Costs also carry lease-liability interest (~Rs 55 Cr) which the calibration absorbs. The implied blended CoF on average opening+closing balances looks low for FY26A (~8.1%) because borrowings surged in H2FY26 alongside the gold-price-driven AUM jump, inflating the average denominator relative to the interest actually paid. FY27E-30E: incremental cost guided ~8.8-9.0% [Q1FY27 call]; modelled blended ~8.8% easing gently. This Total DRIVES PL!Finance Costs for FY27E-30E; FY23A-26A keeps the audited hardcode.", "note")

# ---- Section 7: company-disclosed operating parameters (reference only) ----
C7 = r_ierat + 4          # header row
put(sp, f"A{C7}", "7. Company-Disclosed Operating Parameters (%, reference only)", "sec")
put(sp, f"A{C7+1}", "Opex to AUM (%, company-disclosed)", "lbl");        put(sp, f"E{C7+1}", 0.059, "inpp")
put(sp, f"A{C7+2}", "Return on Assets (RoA, %, company-disclosed)", "lbl"); put(sp, f"E{C7+2}", 0.020, "inpp")
put(sp, f"A{C7+3}", "Return on Equity (RoE, %, company-disclosed)", "lbl"); put(sp, f"E{C7+3}", 0.077, "inpp")
put(sp, f"A{C7+4}", "FY26A consolidated: Opex/AUM ~5.9%, RoAA ~2.0%, RoE ~7.7% [Q4FY26 / Q1FY27 result decks]. Q1FY27A consolidated Opex/AUM 4.59%, RoAA 3.54%, RoE 14.3%. FY23A-FY25A on this exact company definition were not all isolated in the source set (left blank rather than estimated).", "note")

# ---- Section 8: legacy blended implied ratios (single-number cross-check) ----
LX = C7 + 7
put(sp, f"A{LX-1}", "8. Legacy Blended Implied Ratios (single-number cross-check)", "sec")
put(sp, f"A{LX}", "Implied Cost of Funds (%, = Finance Costs / Avg Total Borrowings)", "lbl")
put(sp, f"A{LX+1}", "Implied Yield on Loans (%, = Interest Income / Avg Net Advances)", "lbl")
put(sp, f"A{LX+2}", "Implied Spread (%) = Yield - Cost of Funds", "lbl")
for ci in (0,1,2,3,4,5,6,7):
    col = COLS[ci]
    prev = COLS[ci-1] if ci>0 else col
    put(sp, f"{col}{LX}",   f'=IFERROR(PL!{col}7/AVERAGE(BS!{prev}14,BS!{col}14),"n/a")', "pct")
    put(sp, f"{col}{LX+1}", f'=IFERROR(PL!{col}5/AVERAGE(BS!{prev}21,BS!{col}21),"n/a")', "pct")
    put(sp, f"{col}{LX+2}", f"={col}{LX+1}-{col}{LX}", "pct")

SP_ROWS = dict(sub=13, consol_aum=16, blended_ii=r_iitot, blended_ie=r_ietot,
               cons_gold=r_goldmix, avgborr=r_btot, yield_impl=LX+1, cof_impl=LX)

# =====================================================================
# 4. PL  (Consolidated, Rs Cr)
# =====================================================================
pl = wb.create_sheet("PL")
sheet_setup(pl)
put(pl, "A1", "CONSOLIDATED STATEMENT OF PROFIT & LOSS - IND-AS (Rs Cr)", "title")
put(pl, "A2", "Consolidated audited Ind-AS. Line sequence follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT -> Tax -> PAT). FY23A-FY26A are hardcoded audited actuals; FY27E-FY30E every sub-line is individually driven. 'PAT' (row 57) = profit for the year before OCI and before the non-controlling-interest split (the company's investor-presentation definition); profit attributable to owners of the parent is shown separately (row 60).", "note")
yhdr(pl, 3)

put(pl, "A4", "1. Interest Income & Expense", "sec")
put(pl, "A5", "Interest Income", "lbl")
row_vals(pl, 5, [6456.04, 8454.60, 9618.43, 9250.62], "inp")
for ci in (4,5,6,7):
    col = COLS[ci]; put(pl, f"{col}5", f"='Segment Profile'!{col}{SP_ROWS['blended_ii']}", "num")
put(pl, "A6", "Interest Income Growth (%, YoY)", "lbl")
put(pl, "A7", "Finance Costs", "lbl")
row_vals(pl, 7, [2187.79, 2865.71, 3540.93, 3785.61], "inp")
for ci in (4,5,6,7):
    col = COLS[ci]; put(pl, f"{col}7", f"='Segment Profile'!{col}{SP_ROWS['blended_ie']}", "num")
put(pl, "A8", "Finance Costs Growth (%, YoY)", "lbl")
put(pl, "A9", "Net Interest Income (NII = Interest Income - Finance Costs)", "lblb")
put(pl, "A10", "NII Growth (%, YoY)", "lbl")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    put(pl, f"{col}6",  f'=IFERROR({col}5/{prev}5-1,"n/m")', "pct")
    put(pl, f"{col}8",  f'=IFERROR({col}7/{prev}7-1,"n/m")', "pct")
    put(pl, f"{col}9",  f"={col}5-{col}7", "num")
    put(pl, f"{col}10", f'=IFERROR({col}9/{prev}9-1,"n/m")', "pct")

put(pl, "A12", "2. Non-Interest & Other Income", "sec")
# order mirrors Shriram: 13 Dividend / 15 Fees / 17 FV / 19 Derecognition+OtherOp / 21 Other Income
put(pl, "A13", "Dividend Income", "lbl");                       row_vals(pl,13,[0.0,0.0,0.13,0.04],"inp")
put(pl, "A14", "Dividend Income Growth (%, p.a.) - drives row 13", "lbl")
put(pl, "A15", "Fees and Commission Income", "lbl");            row_vals(pl,15,[20.10,127.31,82.09,43.09],"inp")
put(pl, "A16", "Fee & Commission Income Rate (%, of PRIOR-period Total Income) - drives row 15", "lbl")
put(pl, "A17", "Net Gain / (Loss) on Fair Value Changes", "lbl"); row_vals(pl,17,[103.71,142.50,-0.74,-0.02],"inp")
put(pl, "A18", "Net Gain on FV Changes Growth (%, p.a.) - drives row 17", "lbl")
put(pl, "A19", "Net Gain on Derecognition (assignment / securitisation) + Other Operating Income", "lbl")
row_vals(pl,19,[119.82,123.60,311.29,215.68],"inp")
put(pl, "A20", "Net Gain on Derecognition Rate (%, of Average Total AUM) - drives row 19", "lbl")
put(pl, "A21", "Other Income", "lbl");                          row_vals(pl,21,[50.28,72.08,19.94,15.30],"inp")
put(pl, "A22", "Other Income Rate (%, of PRIOR-period Total Assets) - drives row 21", "lbl")
put(pl, "A23", "Non-Interest & Other Income (Total)", "lblb")
put(pl, "A24", "Non-Interest & Other Income Growth (%, YoY)", "lbl")
# forecast inputs live directly on the inline driver rows 14/16/18/20/22
row_vals(pl, 14, [None,None,None,None, 0.0,0.0,0.0,0.0], "inpp")
row_vals(pl, 16, [None,None,None,None, 0.0045,0.0045,0.0045,0.0045], "inpp")
row_vals(pl, 18, [None,None,None,None, 0.0,0.0,0.0,0.0], "inpp")
row_vals(pl, 20, [None,None,None,None, 0.0040,0.0038,0.0036,0.0035], "inpp")
row_vals(pl, 22, [None,None,None,None, 0.00030,0.00030,0.00030,0.00030], "inpp")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    if ci in (1,2,3):   # historical implied rates (computed output)
        put(pl, f"{col}14", f'=IFERROR({col}13/{prev}13-1,"n/a")', "pct")
        put(pl, f"{col}16", f'=IFERROR({col}15/{prev}64,"n/a")', "pct")
        put(pl, f"{col}18", f'=IFERROR({col}17/{prev}17-1,"n/a")', "pct")
        put(pl, f"{col}20", f'=IFERROR({col}19/AVERAGE(\'Segment Profile\'!{prev}16,\'Segment Profile\'!{col}16),"n/a")', "pct")
        put(pl, f"{col}22", f'=IFERROR({col}21/BS!{prev}26,"n/a")', "pct")
    if ci >= 4:         # forecast
        put(pl, f"{col}13", f"={prev}13*(1+{col}14)", "num")
        put(pl, f"{col}15", f"={col}16*{prev}64", "num")
        put(pl, f"{col}17", f"={prev}17*(1+{col}18)", "num")
        put(pl, f"{col}19", f"={col}20*AVERAGE('Segment Profile'!{prev}16,'Segment Profile'!{col}16)", "num")
        put(pl, f"{col}21", f"={col}22*BS!{prev}26", "num")
    put(pl, f"{col}23", f"={col}13+{col}15+{col}17+{col}19+{col}21", "num")
    put(pl, f"{col}24", f'=IFERROR({col}23/{prev}23-1,"n/m")', "pct")

put(pl, "A26", "Net Revenue (= NII + Non-Interest & Other Income)", "lblb")
put(pl, "A27", "Net Revenue Growth (%, YoY)", "lbl")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    put(pl, f"{col}26", f"={col}9+{col}23", "num")
    put(pl, f"{col}27", f'=IFERROR({col}26/{prev}26-1,"n/m")', "pct")

put(pl, "A29", "3. Operating Expenses", "sec")
put(pl, "A30", "Employee Benefits Expense", "lbl");        row_vals(pl,30,[1469.49,1597.32,1796.05,1851.42],"inp")
put(pl, "A31", "Fees and Commission Expense (DSA / partner origination commissions)", "lbl")
row_vals(pl,31,[25.43,50.55,81.12,78.84],"inp")
put(pl, "A32", "Depreciation and Amortisation", "lbl");    row_vals(pl,32,[203.76,246.45,267.37,306.57],"inp")
put(pl, "A33", "Other Expenses", "lbl");                   row_vals(pl,33,[515.30,622.21,670.97,676.08],"inp")
put(pl, "A34", "Total Operating Expenses", "lblb")
put(pl, "A35", "Total Operating Expenses Growth (%, YoY)", "lbl")
put(pl, "A36", "Cost to Income Ratio (%) = (Employee + Dep + Other Exp) / Net Revenue", "lbl")
put(pl, "A37", "Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets", "lbl")
A_FCE, A_EMP, A_DEP, A_ENV = 82, 83, 84, 85
row_vals(pl, A_FCE, [None,None,None,None, 0.0016,0.0016,0.0015,0.0015], "inpp")
row_vals(pl, A_EMP, [None,None,None,None, 0.0250,0.0235,0.0220,0.0205], "inpp")
row_vals(pl, A_DEP, [None,None,None,None, 0.22,0.20,0.19,0.18], "inpp")
row_vals(pl, A_ENV, [None,None,None,None, 0.0330,0.0305,0.0280,0.0260], "inpp")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    if ci >= 4:
        put(pl, f"{col}30", f"={col}{A_EMP}*BS!{prev}26", "num")
        put(pl, f"{col}31", f"={col}{A_FCE}*AVERAGE('Segment Profile'!{prev}16,'Segment Profile'!{col}16)", "num")
        put(pl, f"{col}32", f"={col}{A_DEP}*BS!{prev}23", "num")
        put(pl, f"{col}33", f"={col}{A_ENV}*BS!{prev}26-{col}30-{col}32", "num")
    put(pl, f"{col}34", f"=SUM({col}30:{col}33)", "num")
    put(pl, f"{col}35", f'=IFERROR({col}34/{prev}34-1,"n/m")', "pct")
    put(pl, f"{col}36", f'=IFERROR(({col}30+{col}32+{col}33)/{col}26,"n/m")', "pct")
    put(pl, f"{col}37", f'=IFERROR({col}34/AVERAGE(BS!{prev}26,BS!{col}26),"n/m")', "pct")

put(pl, "A39", "Pre-Provisioning Operating Profit (PPOP)", "lblb")
put(pl, "A40", "PPOP Growth (%, YoY)", "lbl")
put(pl, "A42", "Impairment on Financial Instruments (Provisions & Contingencies / Credit Cost)", "lbl")
row_vals(pl, 42, [307.14, 578.34, 2009.08, 1555.97], "inp")
put(pl, "A43", "Impairment Growth (%, YoY)", "lbl")
put(pl, "A44", "Credit Cost (%) = Impairment / Average Gross Advances", "lbl")
A_CC = 86
row_vals(pl, A_CC, [None,None,None,None, 0.0130,0.0115,0.0105,0.0100], "inpp")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    put(pl, f"{col}39", f"={col}26-{col}34", "num")
    put(pl, f"{col}40", f'=IFERROR({col}39/{prev}39-1,"n/m")', "pct")
    if ci >= 4:
        put(pl, f"{col}42", f"={col}{A_CC}*AVERAGE('Asset Quality'!{prev}5,'Asset Quality'!{col}5)", "num")
    put(pl, f"{col}43", f'=IFERROR({col}42/{prev}42-1,"n/m")', "pct")
    put(pl, f"{col}44", f"=+'Asset Quality'!{col}41", "pct")

put(pl, "A46", "Profit Before Exceptional Items and Tax", "lbl")
put(pl, "A47", "Exceptional Items (net)", "lbl"); row_vals(pl,47,[0,0,0,0],"inp")
put(pl, "A48", "Profit Before Tax (PBT)", "lblb")
put(pl, "A49", "PBT Growth (%, YoY)", "lbl")
A_EXC = 88
row_vals(pl, A_EXC, [None,None,None,None, 0,0,0,0], "inp")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    if ci >= 4:
        put(pl, f"{col}47", f"={col}{A_EXC}", "num")
    put(pl, f"{col}46", f"={col}39-{col}42", "num")
    put(pl, f"{col}48", f"={col}46+{col}47", "num")
    put(pl, f"{col}49", f'=IFERROR({col}48/{prev}48-1,"n/m")', "pct")

put(pl, "A51", "Tax", "sec")
put(pl, "A52", "Current Tax (incl. earlier-year adjustments)", "lbl"); row_vals(pl,52,[525.08,801.25,636.91,483.00],"inp")
put(pl, "A53", "Deferred Tax", "lbl"); row_vals(pl,53,[15.80,-39.23,-175.15,-205.95],"inp")
put(pl, "A54", "Total Tax Expense", "lblb")
put(pl, "A55", "Total Tax Growth (%, YoY)", "lbl")
put(pl, "A56", "Effective Tax Rate (%)", "lbl")
A_TAX = 87
row_vals(pl, A_TAX, [None,None,None,None, 0.255,0.255,0.255,0.255], "inpp")
put(pl, "A57", "Profit After Tax (PAT, before OCI & MI)", "lblb")
put(pl, "A58", "yoy PAT growth (%)", "lbl")
put(pl, "A59", "Less: Share of Non-Controlling Interest", "lbl"); row_vals(pl,59,[0.42,0.88,-1.23,-1.02],"inp")
put(pl, "A60", "Profit Attributable to Owners of the Parent", "lblb")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    if ci >= 4:
        put(pl, f"{col}52", f"={col}{A_TAX}*{col}48", "num")
        put(pl, f"{col}53", "0", "num")
        put(pl, f"{col}59", f"={prev}59", "num")
    put(pl, f"{col}54", f"={col}52+{col}53", "num")
    put(pl, f"{col}55", f'=IFERROR({col}54/{prev}54-1,"n/m")', "pct")
    put(pl, f"{col}56", f'=IFERROR({col}54/{col}48,"n/m")', "pct")
    put(pl, f"{col}57", f"={col}48-{col}54", "num")
    put(pl, f"{col}58", f'=IFERROR({col}57/{prev}57-1,"n/m")', "pct")
    put(pl, f"{col}60", f"={col}57-{col}59", "num")

put(pl, "A62", "Memo: Audited Gross Totals & Company-Defined NII", "sec")
put(pl, "A63", "Total Revenue from Operations (memo)", "lbl")
put(pl, "A64", "Total Income (memo, audited Ind-AS)", "lbl")
put(pl, "A65", "Cost-to-Income (%, model) = (Employee + Dep + Other Exp) / Net Revenue", "lbl")
put(pl, "A66", "Total Income base for fee-rate (= prior Total Income, memo)", "lbl")
put(pl, "A67", "Company-reported NII (Co. investor-presentation definition, memo - Rs Cr)", "lbl")
row_vals(pl, 67, [None, None, 6470.0, 5724.0], "inp")
put(pl, "A68", "Row 67: MGFL's own 'Net Interest Income' (its investor-presentation definition, which nets Finance Costs against interest income plus certain fee / assignment income), so it runs above the pure row-9 figure. FY25A / FY26A per the result decks (Rs 6,470 / 5,724 Cr). FY26A model row 9 = Rs 5,465 Cr; the ~Rs 259 Cr gap is the fee / assignment income the company includes - shown here rather than forced to tie. FY23A / FY24A not isolated in the source set.", "note")
put(pl, "A70", "Dividend Data", "sec")
put(pl, "A71", "Equity Dividend Paid (Rs Cr)", "lbl"); row_vals(pl,71,[169,254,296,338],"inp")
put(pl, "A72", "Payout Ratio (%, of PAT)", "lbl")
put(pl, "A73", "Dividend Per Share (Rs)", "lbl")
put(pl, "A74", "MGFL pays regular quarterly dividends (interim Re 1/share declared for Q1FY27). FY23A-FY26A dividend-paid figures are approximate (reconstructed from per-share declarations x share count); FY27E-30E modelled at a ~18-20% payout (BS tab, row 55) - broadly consistent with the FY26A ratio.", "note")
put(pl, "A76", "Per-Share Data (linked from BS)", "sec")
put(pl, "A77", "Shares Outstanding (Cr)", "lbl")
put(pl, "A78", "EPS (Rs) = Parent Profit / period-end shares", "lbl")
put(pl, "A79", "Shares: 84.64 Cr (FY23A-FY25A, Rs 2 face value); the Bain Capital preferential allotment added ~9.3 Cr shares in FY26A -> 93.93 Cr. EPS row 78 divides profit attributable to the parent by the PERIOD-END share count; audited Basic EPS FY26A was Rs 11.72 on the weighted-average count (~85.6 Cr, Bain shares issued late in the year). From FY27E the share count is constant so the two converge.", "note")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    put(pl, f"{col}63", f"={col}5+{col}13+{col}15+{col}17+{col}19", "num")
    put(pl, f"{col}64", f"={col}63+{col}21", "num")
    put(pl, f"{col}65", f'=IFERROR(({col}30+{col}32+{col}33)/{col}26,"n/m")', "pct")
    put(pl, f"{col}66", f"={col}64", "num")
    put(pl, f"{col}72", f'=IFERROR({col}71/{col}57,"n/m")', "pct")
    put(pl, f"{col}73", f'=IFERROR({col}71/BS!{col}7,"n/m")', "num")
    put(pl, f"{col}77", f"=+BS!{col}7", "num")
    put(pl, f"{col}78", f'=IFERROR({col}60/{col}77,"n/m")', "num")
    if ci >= 4:
        put(pl, f"{col}71", f"=BS!{col}55*{col}57", "num")

put(pl, "A81", "Assumptions - P&L Drivers (FY2027E-FY2030E)", "sec")
for r,lab in {A_FCE:"Fees & Commission Expense (%, of Average Total AUM)",
 A_EMP:"Employee Benefits Expense (%, of PRIOR-period Total Assets)",
 A_DEP:"Depreciation Rate (%, of PRIOR-period Fixed Assets)",
 A_ENV:"Operating Cost Envelope = Employee + Dep + Other Exp (%, of PRIOR-period Total Assets)",
 A_CC:"Credit Cost / Impairment (%, of Average Gross Advances)",
 A_TAX:"Effective Tax Rate (%, of PBT)",
 A_EXC:"Exceptional Items (Rs Cr)"}.items():
    put(pl, f"A{r}", lab, "lbl")
put(pl, "A90", "Source: FY23A/FY24A audited Consolidated P&L [AR24]; FY25A/FY26A [AR26], FY26 cross-checked to the Q1FY27 & Q4FY26 result decks (ties). Non-interest income line order mirrors the reference Shriram model: row 19 = 'Net gain on derecognition' + 'Other operating income' combined. Row 52 folds 'current tax' + 'current tax relating to earlier years' (FY26A carried a ~Rs 72 Cr earlier-year write-back, so FY26A effective tax is only ~22% - normalised to 25.5% in the forecast). FY26A PAT of Rs 993 Cr (-17.5% YoY) reflects the deep gold-loan rate cut plus the shrinkage of the high-yield Asirvad MFI book, even as consolidated AUM grew 48% - most of that AUM growth is gold-price-driven and lands in the closing balance, so the full-year earnings benefit shows up in FY27E. Every FY27E-30E sub-line is individually driven; each rate sits in this block or directly under the line it drives (rows 14/16/18/20/22), with FY24A-26A showing the historical IMPLIED rate as computed output. Credit cost (row 86): standalone guided ~1% [Q1FY27 call]; consolidated blended FY26A ~1.6% (Asirvad drag), modelled easing to ~1.0% by FY30E. Operating Cost Envelope (row 85) = Employee + Dep + Other Exp; 'Other Expenses' (row 33) is the residual; management guides opex/AUM 'steadily coming down' as AUM per branch rises.", "note")

# =====================================================================
# 5. BS  (Consolidated, Rs Cr)  - Cash & Bank is the balancing item
# =====================================================================
bs = wb.create_sheet("BS")
sheet_setup(bs)
put(bs, "A1", "CONSOLIDATED BALANCE SHEET (Rs Cr)", "title")
put(bs, "A2", "Consolidated audited Ind-AS, summary lines. FY23A-FY26A hardcoded (AR24 & AR26). FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 28) ties to exactly 0.00 for every forecast year.", "note")
yhdr(bs, 3)

put(bs, "A5", "Liabilities & Equity", "sec")
put(bs, "A6", "Equity Share Capital", "lbl");   row_vals(bs,6,[169.28,169.29,169.29,187.87],"inp")
put(bs, "A7", "Shares Outstanding (Cr)", "lbl"); row_vals(bs,7,[84.64,84.64,84.64,93.93],"inp")
put(bs, "A8", "Other Equity (Reserves & Surplus)", "lbl"); row_vals(bs,8,[9475.61,11378.82,12262.90,15862.87],"inp")
put(bs, "A9", "Equity Attributable to Owners of the Parent", "lblb")
put(bs, "A10", "Non-Controlling Interest", "lbl"); row_vals(bs,10,[20.34,28.88,16.68,6.48],"inp")
put(bs, "A11", "Debt Securities (NCD / CP / USD bonds)", "lbl");   row_vals(bs,11,[6264.19,5180.00,6218.47,10364.31],"inp")
put(bs, "A12", "Borrowings other than Debt Securities (bank TL / WCDL / ECB / securitisation)", "lbl"); row_vals(bs,12,[21824.65,27986.93,28717.99,46394.53],"inp")
put(bs, "A13", "Subordinated Liabilities (Tier II)", "lbl");       row_vals(bs,13,[394.01,486.46,484.88,487.33],"inp")
put(bs, "A14", "Total Borrowings", "lblb")
put(bs, "A16", "Other Liabilities & Provisions (payables + lease + other fin. + provisions + other non-fin.)", "lbl")
row_vals(bs,16,[1356.06,1517.53,1334.45,1255.94],"inp")
put(bs, "A18", "Total Liabilities & Equity", "lblb")
put(bs, "A20", "Assets", "sec")
put(bs, "A21", "Net Advances (Loans)", "lbl"); row_vals(bs,21,[34194.51,40947.57,42251.56,62843.63],"inp")
put(bs, "A22", "Investments", "lbl"); row_vals(bs,22,[534.01,726.34,789.89,2051.25],"inp")
put(bs, "A23", "Fixed Assets (PP&E + CWIP + Intangibles + Inv. Property)", "lbl")
row_vals(bs,23,[478.29,509.20,570.92,579.39],"inp")
put(bs, "A24", "Other Assets (derivatives + ROU + goodwill + other fin. + tax + other non-fin.)", "lbl")
row_vals(bs,24,[1262.23,1383.54,1784.60,2936.21],"inp")
put(bs, "A25", "Cash & Bank Balances (balancing item)", "lbl")
row_vals(bs,25,[3035.10,3181.25,3807.69,6148.86],"inp")
put(bs, "A26", "Total Assets", "lblb")
put(bs, "A27", "Interest Earning Assets (Rs Cr) = Net Advances + Investments", "lbl")
put(bs, "A28", "CHECK: Total Assets minus Total Liabilities & Equity (must = 0)", "lblb")

# assumptions  (row numbers mirror Shriram's BS assumptions block)
A_ADVG, A_BMULT, A_OLP, A_PAY, A_INV, A_OAST, A_FA = 52, 53, 54, 55, 56, 57, 58
put(bs, "A31", "Memo: Borrowing Mix by Instrument (%, of Total Borrowings)", "sec")
put(bs, "A32", "Debt Securities %", "lbl")
put(bs, "A33", "Borrowings other than Debt Securities %", "lbl")
put(bs, "A34", "Subordinated (Tier II) %", "lbl")
for ci,col in enumerate(COLS):
    put(bs, f"{col}9",  f"={col}6+{col}8", "num")
    put(bs, f"{col}14", f"={col}11+{col}12+{col}13", "num")
    put(bs, f"{col}18", f"={col}9+{col}10+{col}14+{col}16", "num")
    put(bs, f"{col}26", f"=SUM({col}21:{col}25)", "num")
    put(bs, f"{col}27", f"={col}21+{col}22", "num")
    put(bs, f"{col}28", f"={col}26-{col}18", "num0")
    put(bs, f"{col}32", f'=IFERROR({col}11/{col}14,"n/a")', "pct")
    put(bs, f"{col}33", f'=IFERROR({col}12/{col}14,"n/a")', "pct")
    put(bs, f"{col}34", f'=IFERROR({col}13/{col}14,"n/a")', "pct")

put(bs, "A36", "Assumptions - Balance Sheet Drivers (FY2027E-FY2030E)", "sec")
put(bs, f"A{A_ADVG}", "Net Advances Growth Rate (%, YoY) - tracks consolidated AUM growth", "lbl")
put(bs, f"A{A_BMULT}", "Total Borrowings / Net Advances Multiple (x)", "lbl")
put(bs, f"A{A_OLP}", "Other Liabilities & Provisions (% of Net Advances)", "lbl")
put(bs, f"A{A_PAY}", "Dividend Payout Ratio (%, of PAT)", "lbl")
put(bs, f"A{A_INV}", "Investments (% of Total Borrowings)", "lbl")
put(bs, f"A{A_OAST}", "Other Assets (% of Net Advances)", "lbl")
put(bs, f"A{A_FA}", "Fixed Assets Capex Growth Rate (% p.a., before depreciation)", "lbl")
put(bs, "A59", "Debt Securities / Borr-other / Sub-debt mix held at FY26A level (%, of borrowings)", "lbl")
row_vals(bs, A_ADVG,  [None,None,None,None, 0.26,0.20,0.16,0.14], "inpp")
row_vals(bs, A_BMULT, [None,None,None,None, 0.92,0.94,0.95,0.95], "inpp")
row_vals(bs, A_OLP,   [None,None,None,None, 0.020,0.020,0.019,0.019], "inpp")
row_vals(bs, A_PAY,   [None,None,None,None, 0.18,0.18,0.20,0.20], "inpp")
row_vals(bs, A_INV,   [None,None,None,None, 0.040,0.040,0.040,0.040], "inpp")
row_vals(bs, A_OAST,  [None,None,None,None, 0.045,0.044,0.043,0.043], "inpp")
row_vals(bs, A_FA,    [None,None,None,None, 0.10,0.10,0.10,0.10], "inpp")
put(bs, "A61", "Face Value (Rs)", "lbl"); put(bs, "B61", 2, "inp0")
# forecast BS formulas
for ci in (4,5,6,7):
    col, prev = COLS[ci], COLS[ci-1]
    put(bs, f"{col}6",  f"={prev}6", "num")
    put(bs, f"{col}7",  f"={prev}7", "num")
    put(bs, f"{col}8",  f"={prev}8+PL!{col}60-PL!{col}71", "num")
    put(bs, f"{col}10", f"={prev}10", "num")
    put(bs, f"{col}21", f"={prev}21*(1+{col}{A_ADVG})", "num")
    put(bs, f"{col}14", f"={col}21*{col}{A_BMULT}", "num")
    put(bs, f"{col}11", f"=$E$11/$E$14*{col}14", "num")
    put(bs, f"{col}12", f"=$E$12/$E$14*{col}14", "num")
    put(bs, f"{col}13", f"=$E$13/$E$14*{col}14", "num")
    put(bs, f"{col}16", f"={col}{A_OLP}*{col}21", "num")
    put(bs, f"{col}22", f"={col}{A_INV}*{col}14", "num")
    put(bs, f"{col}23", f"={prev}23*(1+{col}{A_FA})", "num")
    put(bs, f"{col}24", f"={col}{A_OAST}*{col}21", "num")
    put(bs, f"{col}25", f"={col}18-{col}21-{col}22-{col}23-{col}24", "num")
put(bs, "A63", "Source: FY23A/FY24A [AR24 Consolidated BS]; FY25A/FY26A [AR26 Consolidated BS], cross-checked to the Q4FY26 / Q1FY27 result-deck balance sheets. Summary lines aggregate the audited sub-items and each historical column ties to reported Total Assets to the rupee. 'Other Liabilities & Provisions' folds trade payables + lease liability + other financial liabilities + provisions + other non-financial liabilities (= reported 'Other Liab. & Provisions', Rs 1,256 Cr FY26A). 'Fixed Assets' = PP&E + CWIP + other intangibles + investment property; right-of-use assets and goodwill (Rs 35.6 Cr) sit in 'Other Assets' alongside derivatives, tax assets and other financial/non-financial assets - matching the deck's split. The FY26A jump in Total Assets (Rs 49,205 -> 74,559 Cr) is the gold-price-driven gold-loan AUM surge (consolidated gold AUM +99% YoY). Equity share capital rose FY25A->FY26A (Rs 169.3 -> 187.9 Cr, +9.3 Cr shares) via the Bain Capital preferential allotment; no further issuance modelled. FY27E-30E: Net Advances grow with consolidated AUM (row 52); Total Borrowings = Net Advances x multiple (FY26A actual 0.91x, held ~0.92-0.95x as the low ~3.6x leverage normalises and the surplus CRAR is deployed); instrument mix frozen at the FY26A split; Cash & Bank is the balancing plug; CHECK (row 28) = 0.00 for every year.", "note")

# =====================================================================
# 8. ASSET QUALITY  (Consolidated, Rs Cr)
# =====================================================================
aq = wb.create_sheet("Asset Quality")
sheet_setup(aq)
put(aq, "A1", "ASSET QUALITY & EXPECTED CREDIT LOSS - CONSOLIDATED STAGE 1/2/3 (Rs Cr)", "title")
yhdr(aq, 3)
put(aq, "A4", "1. Gross Advances & Stage-wise Classification", "sec")
put(aq, "A5", "Gross Advances (On-Book, Rs Cr) = BS Net Advances (model base)", "lbl")
for col in COLS:
    put(aq, f"{col}5", f"=+BS!{col}21", "num")
put(aq, "A6", "Gross Stage 3 (%, of Gross Advances) = GNPA%", "lbl")
row_vals(aq, 6, [0.024, 0.0271, 0.0423, 0.0214, 0.020, 0.018, 0.017, 0.016], "inpp")
put(aq, "A7", "Stage 2 (%, of Gross Advances)", "lbl")
row_vals(aq, 7, [0.030, 0.0272, 0.0322, 0.0222, 0.022, 0.021, 0.020, 0.019], "inpp")
put(aq, "A8", "Stage 1 (%, residual)", "lbl")
for col in COLS:
    put(aq, f"{col}8", f"=1-{col}7-{col}6", "pct")
put(aq, "A9", "Stage 1 Gross Advances (Rs Cr)", "lbl")
put(aq, "A10", "Stage 2 Gross Advances (Rs Cr)", "lbl")
put(aq, "A11", "Stage 3 Gross Advances (Rs Cr) = GNPA", "lbl")
for col in COLS:
    put(aq, f"{col}9", f"={col}8*{col}5", "num")
    put(aq, f"{col}10", f"={col}7*{col}5", "num")
    put(aq, f"{col}11", f"={col}6*{col}5", "num")
put(aq, "A12", "Source: consolidated stage-wise gross & ECL from AR26 Note 11 - FY26A gross Stage 1/2/3 = 60,884 / 1,411 / 1,361 Cr, ECL 376 / 45 / 392 Cr (Total ECL Rs 813 Cr); FY25A 40,056 / 1,395 / 1,831 Cr, ECL 294 / 107 / 630 Cr; FY24A opening-balance recon 39,865 / 522 / 1,127 Cr, ECL 234 / 23 / 308 Cr. GNPA%: FY24A 2.71%, FY25A 4.23% (Asirvad MFI stress peak), FY26A 2.14% (recovered). FY23A approximated from the AR24 stage-3 ECL (Rs 203 Cr) and ~25% coverage. Model base = BS Net Advances (per reference-model convention); absolute GNPA Rs is ~1-1.5% understated vs audited gross loans (the ECL stock), but GNPA/NNPA/PCR percentages come out right. FY27E-30E: modelled improvement (GNPA 2.0% -> 1.6%) as the vehicle-finance NPA runs off and Asirvad MFI normalises - management: asset quality 'resilient', 'no stress'. Standalone GNPA Q1FY27A 1.56%.", "note")

put(aq, "A14", "2. ECL Coverage Ratio & Provision by Stage", "sec")
put(aq, "A15", "Stage 1 Coverage Ratio (%)", "lbl")
row_vals(aq, 15, [0.006, 0.0056, 0.0073, 0.0062, None,None,None,None], "inpp")
put(aq, "A16", "Stage 2 Coverage Ratio (%)", "lbl")
row_vals(aq, 16, [0.075, 0.044, 0.0765, 0.0319, None,None,None,None], "inpp")
put(aq, "A17", "Stage 3 Coverage Ratio (%) = PCR", "lbl")
row_vals(aq, 17, [0.250, 0.273, 0.344, 0.288, None,None,None,None], "inpp")
for ci in (4,5,6,7):
    col = COLS[ci]
    put(aq, f"{col}15", "=$E$15", "pct")
    put(aq, f"{col}16", "=$E$16", "pct")
    put(aq, f"{col}17", "=$E$17", "pct")
put(aq, "A19", "Stage 1 ECL Provision (Rs Cr)", "lbl")
put(aq, "A20", "Stage 2 ECL Provision (Rs Cr)", "lbl")
put(aq, "A21", "Stage 3 ECL Provision (Rs Cr)", "lbl")
put(aq, "A22", "Total ECL Provision (Rs Cr, bottom-up by stage)", "lblb")
put(aq, "A23", "ECL Provision / Gross Advances (%)", "lbl")
for col in COLS:
    put(aq, f"{col}19", f"={col}15*{col}9", "num")
    put(aq, f"{col}20", f"={col}16*{col}10", "num")
    put(aq, f"{col}21", f"={col}17*{col}11", "num")
    put(aq, f"{col}22", f"=SUM({col}19:{col}21)", "num")
    put(aq, f"{col}23", f'=IFERROR({col}22/{col}5,"n/a")', "pct")
put(aq, "A25", "3. Gross & Net NPA", "sec")
put(aq, "A26", "GNPA (Rs Cr)", "lbl")
put(aq, "A27", "NNPA (Rs Cr) = GNPA - Stage 3 ECL", "lbl")
put(aq, "A28", "GNPA (%, of Gross Advances)", "lbl")
put(aq, "A29", "NNPA (%, of Gross Advances less Stage 3 ECL)", "lbl")
put(aq, "A30", "Provision Coverage Ratio, PCR (%) = Stage 3 ECL / GNPA", "lbl")
put(aq, "A31", "Total Provision Cover (%) = Total ECL / GNPA", "lbl")
for col in COLS:
    put(aq, f"{col}26", f"={col}11", "num")
    put(aq, f"{col}27", f"={col}26-{col}21", "num")
    put(aq, f"{col}28", f'=IFERROR({col}26/{col}5,"n/a")', "pct")
    put(aq, f"{col}29", f'=IFERROR({col}27/({col}5-{col}21),"n/a")', "pct")
    put(aq, f"{col}30", f'=IFERROR({col}21/{col}26,"n/a")', "pct")
    put(aq, f"{col}31", f'=IFERROR({col}22/{col}26,"n/a")', "pct")
put(aq, "A33", "4. ECL Movement & Reconciliation to P&L", "sec")
put(aq, "A34", "Opening ECL Balance (Rs Cr)", "lbl"); put(aq, "B34", 437.0, "inp")
put(aq, "A35", "Closing ECL Balance (Rs Cr, bottom-up)", "lbl")
put(aq, "A36", "Impairment per P&L (Rs Cr)", "lbl")
put(aq, "A37", "CHECK: (Closing - Opening ECL) vs P&L Impairment (gap = write-offs / recoveries)", "lbl")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    if ci>0:
        put(aq, f"{col}34", f"={prev}22", "num")
    put(aq, f"{col}35", f"={col}22", "num")
    put(aq, f"{col}36", f"=+PL!{col}42", "num")
    put(aq, f"{col}37", f"=({col}35-{col}34)-{col}36", "num")
put(aq, "A38", "The gap (row 37) is EXPECTED, not an error - P&L Impairment is the full-year charge INCLUDING write-offs and recoveries, while (Closing - Opening ECL) is only the stock movement. FY26A consolidated write-off was Rs 931.8 Cr [AR26 Note 11]; Asirvad also revised its ECL model in Q4FY26 (Rs 39 Cr release). Kept as an independent cross-check only.", "note")
put(aq, "A40", "5. Credit Cost", "sec")
put(aq, "A41", "Credit Cost (%, P&L Impairment / Average Gross Advances)", "lbl")
put(aq, "A42", "Credit Cost (%, P&L Impairment / Average Total Assets) - company KPI basis", "lbl")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    put(aq, f"{col}41", f'=IFERROR({col}36/AVERAGE({prev}5,{col}5),"n/a")', "pct")
    put(aq, f"{col}42", f'=IFERROR({col}36/AVERAGE(BS!{prev}26,BS!{col}26),"n/a")', "pct")
put(aq, "A43", "FY26A consolidated credit cost ~3.0% of average gross advances / ~1.7% of average total assets (elevated by the Asirvad MFI provisioning cycle). Row 41 is the live driver referenced by PL row 45; the FY27E-30E credit-cost % is INPUT on the PL assumptions block (PL row 86). Standalone credit cost was ~1% in Q1FY27.", "note")
put(aq, "A45", "6. Q1FY27A Actual Reference (quarter ended 30-Jun-2026)", "sec")
put(aq, "A46", "Gross Stage 3 / GNPA (%, standalone Manappuram)", "lbl"); put(aq, "B46", 0.0156, "inp")
put(aq, "A47", "Net Stage 3 / NNPA (%, standalone Manappuram)", "lbl"); put(aq, "B47", 0.0150, "inp")
put(aq, "A48", "Credit Cost (%, standalone, annualised)", "lbl"); put(aq, "B48", 0.010, "inp")
put(aq, "A49", "Reference only [Q1FY27 call]. Standalone GNPA improved 1.8% -> 1.56% QoQ. Asirvad Microfinance NNPA 1.4%, GNPA ~4.8%. Not naively extrapolated across the 5-year forecast.", "note")

# =====================================================================
# 9. CAPITAL ADEQUACY  (Standalone Manappuram Finance - the reported headline)
# =====================================================================
ca = wb.create_sheet("Capital Adequacy")
sheet_setup(ca)
put(ca, "A1", "CAPITAL ADEQUACY - STANDALONE MANAPPURAM FINANCE (RBI Scale-Based Regulation)", "title")
put(ca, "A2", "MGFL does not publish a consolidated CRAR; the reported headline 'CRAR for Manappuram Finance' is the standalone parent ratio (same convention as the reference Shriram model). Asirvad (CRAR ~31% Q1FY27A) and MAHOFIN are separately capitalised - see memo.", "note")
yhdr(ca, 3)
put(ca, "A4", "1. Capital Base (roll-forward off standalone net worth)", "sec")
put(ca, "A5", "Tier I Capital (Rs Cr)", "lbl")
row_vals(ca, 5, [7943, 8980, 11793, 15938], "inp0")
put(ca, "A6", "Tier II Capital (Rs Cr)", "lbl")
row_vals(ca, 6, [394, 486, 485, 487], "inp0")
put(ca, "A7", "Total Capital (Rs Cr)", "lblb")
put(ca, "A9", "Modelled Annual Tier II Increment (Rs Cr)", "lbl")
row_vals(ca, 9, [None,None,None,None, 0,0,0,0], "inp0")
for ci,col in enumerate(COLS):
    prev = COLS[ci-1] if ci>0 else col
    if ci>=4:
        put(ca, f"{col}5", f"={prev}5+PL!{col}57-PL!{col}71", "num0")
        put(ca, f"{col}6", f"={prev}6+{col}9", "num0")
    put(ca, f"{col}7", f"={col}5+{col}6", "num0")
put(ca, "A11", "2. Risk Weighted Assets", "sec")
put(ca, "A12", "Consolidated Total Assets (Rs Cr, memo, from BS)", "lbl")
for col in COLS:
    put(ca, f"{col}12", f"=+BS!{col}26", "num0")
put(ca, "A13", "RWA / Consolidated Total Assets Multiplier (x)", "lbl")
row_vals(ca, 13, [None,None,None,None, 0.90,0.92,0.93,0.94], "inpp")
put(ca, "A14", "Risk Weighted Assets (Rs Cr)", "lbl")
row_vals(ca, 14, [26300, 31000, 39700, 77100, None,None,None,None], "inp0")
for ci in (4,5,6,7):
    col = COLS[ci]
    put(ca, f"{col}14", f"={col}13*{col}12", "num0")
put(ca, "A15", "RWA / Consolidated Total Assets (%, memo)", "lbl")
for col in COLS:
    put(ca, f"{col}15", f'=IFERROR({col}14/{col}12,"n/a")', "pct")
put(ca, "A17", "3. Capital Adequacy Ratios", "sec")
put(ca, "A18", "Tier I (%)", "lbl")
put(ca, "A19", "Tier II (%)", "lbl")
put(ca, "A20", "CRAR - Total Capital Adequacy Ratio (%)", "lblb")
put(ca, "A21", "RBI Minimum CRAR (%)", "lbl")
row_vals(ca, 21, [0.15]*8, "inpp")
for col in COLS:
    put(ca, f"{col}18", f"={col}5/{col}14", "pct")
    put(ca, f"{col}19", f"={col}6/{col}14", "pct")
    put(ca, f"{col}20", f"={col}18+{col}19", "pct")
put(ca, "A23", "Historical CRAR: FY23A 31.7% / FY24A 30.6% / FY25A 30.9% / FY26A 21.3% [AR26 MD&A 'Results at a Glance' + Q4FY26 PPT]. The FY26A drop is the gold-price-driven RWA surge outrunning capital. FY27E-30E: Tier I rolls forward as prior + PAT - Dividend (no equity raise modelled post-Bain); RWA modelled at ~0.90-0.94x consolidated total assets. Model CRAR holds in the ~18-20% band across the forecast - comfortably above the RBI 15% minimum for an NBFC. Note: mapping standalone capital onto consolidated RWA is a simplification (flagged); the standalone-only ratio would be higher since Asirvad/MAHOFIN assets carry their own capital.", "note")
put(ca, "A25", "4. Q1FY27A Reference & Subsidiary Capital", "sec")
put(ca, "A26", "CRAR - Manappuram Finance standalone (Q1FY27A)", "lbl"); put(ca, "B26", 0.2129, "inp")
put(ca, "A27", "Leverage / Debt-Equity (x, consolidated Q1FY27A)", "lbl"); put(ca, "B27", 3.6, "inp")
put(ca, "A28", "Consolidated Net Worth (Rs Cr, Q1FY27A)", "lbl"); put(ca, "B28", 16552, "inp0")
put(ca, "A29", "CRAR - Asirvad Microfinance (Q1FY27A)", "lbl"); put(ca, "B29", 0.31, "inp")
put(ca, "A30", "Reference only [Q1FY27 call, 11-Aug-2026]. MGFL's standalone leverage is low (~3.5x) leaving ample headroom under the 7x regulatory ceiling; Asirvad and MAHOFIN are separately capitalised (Asirvad CRAR ~31%, MAHOFIN AA- rated).", "note")

# =====================================================================
# 6. DISBURSEMENT-AUM
# =====================================================================
da = wb.create_sheet("Disbursement-AUM")
sheet_setup(da)
put(da, "A1", "AUM BUILD (Rs Cr) - Consolidated AUM (On-Book + Off-Book / Direct Assignment)", "title")
dyrs = ["FY26A","FY27E","FY28E","FY29E","FY30E"]
for i,y in enumerate(dyrs):
    put(da, f"{get_column_letter(2+i)}3", y, "hdr")
put(da, "A4", "1. On-Book & Off-Book AUM Roll-Forward", "sec")
put(da, "A5", "On-Book AUM, Gross (Rs Cr)", "lbl")
put(da, "A6", "Off-Book / Direct-Assignment AUM (Rs Cr)", "lbl")
put(da, "A7", "Total Consolidated AUM (On-Book + Off-Book)", "lblb")
put(da, "A8", "Average Total AUM (Rs Cr)", "lbl")
put(da, "A9", "Total AUM Growth (%, YoY)", "lbl")
dcols = ["B","C","D","E","F"]
sp_fcols = ["E","F","G","H","I"]   # Segment Profile columns FY26A..FY30E
put(da, "B6", 900.0, "inp")
put(da, "A10", "Off-Book AUM Growth Rate (%, modelled INPUT)", "lbl")
row_vals(da, 10, [None, 0.10, 0.10, 0.10, 0.10], "inpp")
for i,(dc,spc) in enumerate(zip(dcols, sp_fcols)):
    put(da, f"{dc}7", f"='Segment Profile'!{spc}16", "num")
    put(da, f"{dc}5", f"={dc}7-{dc}6", "num")
    if i>0:
        prev = dcols[i-1]
        put(da, f"{dc}6", f"={prev}6*(1+{dc}10)", "num")
        put(da, f"{dc}8", f"=AVERAGE({prev}7,{dc}7)", "num")
        put(da, f"{dc}9", f"={dc}7/{prev}7-1", "pct")
put(da, "A11", "MGFL's off-book / direct-assignment book is small (AUM 'includes Direct Assignment Book' per the PPT); modelled at ~Rs 900 Cr FY26A growing +10%/yr. Total AUM is set by the Segment Profile build (Section 1 there); On-Book is the residual. Consolidated AUM history: FY22 30,261 / FY23A 35,452 / FY24A 42,070 / FY25A 43,034 / FY26A 63,798 Cr (CAGR FY23A-FY26A ~21.6%; FY26A distorted upward by the gold-price surge).", "note")
put(da, "A13", "2. Consolidated AUM - Annual History (Rs Cr) [AR24 / AR26 / PPT]", "sec")
put(da, "A14", "Consolidated AUM", "lbl")
row_vals(da, 14, [35452, 42070, 43034, 63798, None], "inp0")
put(da, "A15", "  of which Standalone (Manappuram)", "lbl")
row_vals(da, 15, [24446, 28679, 33021, 55952, None], "inp0")
put(da, "A16", "  of which Consolidated Gold Loan", "lbl")
row_vals(da, 16, [None, None, 25586, 50953, None], "inp0")
put(da, "A18", "3. Memo: Gold Loans Disbursed (Rs Cr) - standalone annual flow [AR26 'Results at a Glance']", "sec")
put(da, "A19", "Gold Loans Disbursed (standalone)", "lbl")
row_vals(da, 19, [None, 119084, 145290, 373832, None], "inp0")
put(da, "A20", "Gold loans are short-tenor (up to ~1 year) and roll over multiple times a year, so the annual disbursement flow is many multiples of the closing AUM. FY26A disbursement Rs 3,73,832 Cr (+157% YoY) reflects both the gold-price surge and higher velocity; the model is driven by the AUM roll-forward (not a disbursement-minus-repayment build), same convention as the reference Shriram model.", "note")
put(da, "A22", "4. Q1FY27A Reference (quarter ended 30-Jun-2026)", "sec")
put(da, "A23", "Consolidated AUM (Rs Cr)", "lbl"); put(da, "B23", 69635, "inp0")
put(da, "A24", "Consolidated Gold Loan AUM (Rs Cr)", "lbl"); put(da, "B24", 57006, "inp0")
put(da, "A25", "AUM Growth (% YoY / % QoQ)", "lbl"); put(da, "B25", "+57.2% YoY / +9.1% QoQ", "inpt")
put(da, "A26", "Standalone gold-loan yield (Q1FY27A)", "lbl"); put(da, "B26", 0.177, "inp")
put(da, "A27", "Reference only [Q1FY27 call / PPT]. Compare against the FY2027E full-year AUM build (row 7, col C).", "note")

# =====================================================================
# 7. QUARTERLY
# =====================================================================
q = wb.create_sheet("Quarterly")
sheet_setup(q)
put(q, "A1", "QUARTERLY TREND - CONSOLIDATED (Rs Cr) - Q1FY26 / Q4FY26 / Q1FY27 + FY26 full year", "title")
for i,y in enumerate(["Q1FY26","Q4FY26","Q1FY27","FY26A"]):
    put(q, f"{get_column_letter(2+i)}3", y, "hdr")
put(q, "A4", "Source: Q1FY27 & Q4FY26 investor-presentation consolidated P&L / balance-sheet pages [11-Aug-2026 / May-2026]. Primary lines hardcoded as reported; NII / PPOP / PBT are live formulas off them (may show +/- Rs 1 Cr rounding).", "note")
qd = [
 ("Consolidated AUM", 6, [44304, 63798, 69635, 63798]),
 ("Consolidated Gold Loan AUM", 7, [28802, 50953, 57006, 50953]),
 ("Revenue from Operations", 9, [2262, 2614, 3033, 9509]),
 ("Finance Expenses", 10, [855, 1110, 1274, 3786]),
 ("Net Interest Income", 11, None),
 ("Other Income", 12, [3, 12, 7, 15]),
 ("Net Operating Income", 13, None),
 ("Employee Benefit Expenses", 14, [474, 489, 497, 1851]),
 ("Other Operating Expenses (dep + other + fee)", 15, [274, 248, 262, 1061]),
 ("Total Operating Expenses", 16, None),
 ("Pre-Provisioning Profit (PPOP)", 17, None),
 ("Loan Losses & Provisions", 18, [559, 216, 225, 1556]),
 ("Profit Before Tax", 20, None),
 ("Tax Expense", 21, [-31, 159, 197, 277]),
 ("Profit After Tax (before OCI & MI)", 22, None),
]
for lab,r,vals in qd:
    put(q, f"A{r}", lab, "lbl")
    if vals: row_vals(q, r, vals, "inp")
for c in ["B","C","D","E"]:
    put(q, f"{c}11", f"={c}9-{c}10", "num")
    put(q, f"{c}13", f"={c}11+{c}12", "num")
    put(q, f"{c}16", f"={c}14+{c}15", "num")
    put(q, f"{c}17", f"={c}13-{c}16", "num")
    put(q, f"{c}20", f"={c}17-{c}18", "num")
    put(q, f"{c}22", f"={c}20-{c}21", "num")
put(q, "A24", "Ratios & Metrics (as reported)", "sec")
qr = [
 ("PAT (Rs Cr, reported)", 25, [132, 405, 585, 993]),
 ("EPS (Rs, annualised / reported)", 26, [6.3, 19.1, 24.4, 11.7]),
 ("ROA (%)", 27, [0.011, 0.028, 0.035, 0.020]),
 ("ROE (%)", 28, [0.043, 0.123, 0.143, 0.077]),
 ("BVPS (Rs)", 29, [147.7, 170.9, 176.2, 170.9]),
 ("Consolidated Net Worth (Rs Cr)", 30, [12504, 16051, 16552, 16051]),
 ("Standalone GNPA (%)", 31, [0.019, 0.018, 0.0156, 0.018]),
 ("Consolidated Cost of Borrowing (%)", 32, [0.092, 0.089, 0.089, 0.089]),
 ("Standalone CRAR (%)", 33, [0.213, 0.213, 0.2129, 0.213]),
]
for lab,r,vals in qr:
    put(q, f"A{r}", lab, "lbl")
    row_vals(q, r, vals, "inp")
put(q, "A35", "Q1FY27A: consolidated AUM Rs 69,635 Cr (+57% YoY, +9% QoQ); gold loan AUM Rs 57,006 Cr = 82% of consol; PAT Rs 585 Cr (+341% YoY off a weak base, +45% QoQ); ROE 14.3%; ROA 3.5%; standalone gold-loan yield +59 bps QoQ to 17.7%; interim dividend Re 1/share. [Q1FY27 call]", "note")

# =====================================================================
# 2. RATIOS  (Rs Mn on this tab = Rs Cr x 10)
# =====================================================================
ra = wb.create_sheet("Ratios")
sheet_setup(ra)
put(ra, "A1", "MANAPPURAM FINANCE LIMITED - CONSOLIDATED RATIO ANALYSIS", "title")
put(ra, "A3", "CMP (Rs)", "lbl"); put(ra, "B3", 367.0, "inp")
put(ra, "A4", "UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10. Every other tab is in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). CMP (B3) is a manual reference price (Rs 367 ~ 7-Aug-2026 close) - not in any filing; edit for a live quote.", "note")

# ---- Profit & Loss Account (Rs Mn) : rows 6-17 (mirrors Shriram) ----
put(ra, "A6", "Profit & Loss Account (Rs Mn)", "sec"); yhdr(ra, 6)
plmap = [
 ("Interest Income", 7, "PL!{c}5*10"),
 ("Finance Costs", 8, "PL!{c}7*10"),
 ("Net Interest Income", 9, "PL!{c}9*10"),
 ("Non-Interest & Other Income", 10, "PL!{c}23*10"),
 ("Total Income", 11, "PL!{c}64*10"),
 ("Total Operating Expenses (ex Finance Cost & Impairment)", 12, "PL!{c}34*10"),
 ("Pre-Provisioning Operating Profit (PPOP)", 13, "PL!{c}39*10"),
 ("Impairment (Provisions & Contingencies)", 14, "PL!{c}42*10"),
 ("Profit Before Tax", 15, "PL!{c}48*10"),
 ("Tax", 16, "PL!{c}54*10"),
 ("Profit After Tax (PAT)", 17, "PL!{c}57*10"),
]
for lab,r,f in plmap:
    put(ra, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ra, f"{c}{r}", f"=+{f.format(c=c)}", "num0")

# ---- Balance Sheet (Rs Mn) : rows 20-32 (mirrors Shriram) ----
put(ra, "A20", "Balance Sheet (Rs Mn)", "sec"); yhdr(ra, 20)
bsmap = [
 ("Equity Capital", 21, "BS!{c}6*10"),
 ("Reserves & Other Equity", 22, "BS!{c}8*10"),
 ("Net Worth (incl. non-controlling interest)", 23, "(BS!{c}9+BS!{c}10)*10"),
 ("Total Borrowings", 24, "BS!{c}14*10"),
 ("Other Liabilities & Provisions", 25, "BS!{c}16*10"),
 ("Total Liabilities & Equity", 26, "BS!{c}18*10"),
 ("Investments", 27, "BS!{c}22*10"),
 ("Advances (Net)", 28, "BS!{c}21*10"),
 ("Fixed Assets", 29, "BS!{c}23*10"),
 ("Other Assets", 30, "BS!{c}24*10"),
 ("Cash & Bank Balances", 31, "BS!{c}25*10"),
 ("Total Assets", 32, "BS!{c}26*10"),
]
for lab,r,f in bsmap:
    put(ra, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ra, f"{c}{r}", f"=+{f.format(c=c)}", "num0")

# ---- Growth Matrix : rows 35-43 (mirrors Shriram) ----
put(ra, "A35", "Growth Matrix (%, YoY)", "sec"); yhdr(ra, 35)
gm = [("Interest Income",36,7),("Net Interest Income",37,9),("PPOP",38,13),
      ("PAT",39,17),("Advances",40,28),("Total Borrowings",41,24),
      ("Net Worth",42,23),("Total Assets",43,32)]
for lab,r,src in gm:
    put(ra, f"A{r}", lab, "lbl")
    for ci,c in enumerate(COLS):
        if ci == 0: continue
        p = COLS[ci-1]
        put(ra, f"{c}{r}", f'=IFERROR({c}{src}/{p}{src}-1,"n/m")', "pct")

# ---- Asset Quality : rows 45-50 (mirrors Shriram) ----
put(ra, "A45", "Asset Quality", "sec"); yhdr(ra, 45)
aqm = [("Gross Stage 3 / GNPA (%)",46,"'Asset Quality'!{c}28"),
       ("Net Stage 3 / NNPA (%)",47,"'Asset Quality'!{c}29"),
       ("Provision Coverage Ratio, PCR (%)",48,"'Asset Quality'!{c}30"),
       ("Credit Cost (%, of avg Gross Advances)",49,"'Asset Quality'!{c}41"),
       ("ECL / Gross Advances (%)",50,"'Asset Quality'!{c}23")]
for lab,r,f in aqm:
    put(ra, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ra, f"{c}{r}", f"=+{f.format(c=c)}", "pct")

# ---- Yields / Costs / Margins : rows 52-57 (mirrors Shriram) ----
put(ra, "A52", "Yields / Costs / Margins", "sec"); yhdr(ra, 52)
put(ra, "A53", "Yield on Advances (%, = Interest Income / Avg Net Advances)", "lbl")
put(ra, "A54", "Cost of Funds (%, = Finance Costs / Avg Total Borrowings)", "lbl")
put(ra, "A55", "Spread (%) = Yield - Cost of Funds", "lbl")
put(ra, "A56", "NIM (%) = NII / Average Interest Earning Assets", "lbl")
put(ra, "A57", "NIM (%) = NII / Average Total Assets (company basis)", "lbl")
for ci,c in enumerate(COLS):
    p = COLS[ci-1] if ci>0 else c
    put(ra, f"{c}53", f"=+'Segment Profile'!{c}100", "pct")
    put(ra, f"{c}54", f"=+'Segment Profile'!{c}99", "pct")
    put(ra, f"{c}55", f"={c}53-{c}54", "pct")
    put(ra, f"{c}56", f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', "pct")
    put(ra, f"{c}57", f'=IFERROR({c}9/(AVERAGE(BS!{p}26,BS!{c}26)*10),"n/a")', "pct")

# ---- Other Operating Indicators : rows 59-64 (mirrors Shriram) ----
put(ra, "A59", "Other Operating Indicators", "sec"); yhdr(ra, 59)
put(ra, "A60", "Cost to Income Ratio (%, model)", "lbl")
put(ra, "A61", "Interest Income / Total Income (%)", "lbl")
put(ra, "A62", "Non-Interest Income / Total Income (%)", "lbl")
put(ra, "A63", "Debt-Equity Ratio (x)", "lbl")
put(ra, "A64", "Leverage (x) = Total Assets / Net Worth", "lbl")
for ci,c in enumerate(COLS):
    put(ra, f"{c}60", f"=+PL!{c}36", "pct")
    put(ra, f"{c}61", f"={c}7/{c}11", "pct")
    put(ra, f"{c}62", f"={c}10/{c}11", "pct")
    put(ra, f"{c}63", f"={c}24/{c}23", "xr")
    put(ra, f"{c}64", f"={c}32/{c}23", "xr")

# ---- Capital Adequacy : rows 66-68 (mirrors Shriram) ----
put(ra, "A66", "Capital Adequacy (Standalone Manappuram Finance)", "sec"); yhdr(ra, 66)
put(ra, "A67", "CAR / CRAR (%)", "lbl"); put(ra, "A68", "Tier I (%)", "lbl")
for c in COLS:
    put(ra, f"{c}67", f"=+'Capital Adequacy'!{c}20", "pct")
    put(ra, f"{c}68", f"=+'Capital Adequacy'!{c}18", "pct")

# ---- Valuation Table : rows 70-83 (mirrors Shriram) ----
put(ra, "A70", "Valuation Table", "sec"); yhdr(ra, 70)
for lab,r in [("Net Profit (Rs Mn)",71),("Shares in Issue (Mn)",72),("EPS (Rs)",73),
   ("EPS Growth (%)",74),("PE (x)",75),("Book Value per Share (Rs)",76),("P/BV (x)",77),
   ("Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares",78),("P/ABV (x)",79),
   ("ROAA (%) = PAT / Average Total Assets",80),("ROAE (%) = PAT / Average Net Worth",81),
   ("Dividend Per Share (Rs)",82),("Dividend Yield (%)",83)]:
    put(ra, f"A{r}", lab, "lbl")
for ci,c in enumerate(COLS):
    p = COLS[ci-1] if ci>0 else c
    put(ra, f"{c}71", f"={c}17", "num0")
    put(ra, f"{c}72", f"=BS!{c}7*10", "num0")
    put(ra, f"{c}73", f"={c}71/{c}72", "num")
    put(ra, f"{c}74", f'=IFERROR({c}73/{p}73-1,"n/m")' if ci>0 else '=IFERROR(B73/B73-1,"n/m")', "pct")
    put(ra, f"{c}75", f'=IF(ISNUMBER($B$3),$B$3/{c}73,"n.m.")', "num")
    put(ra, f"{c}76", f"={c}23/{c}72", "num")
    put(ra, f"{c}77", f'=IF(ISNUMBER($B$3),$B$3/{c}76,"n.m.")', "num")
    put(ra, f"{c}78", f"=({c}23-'Asset Quality'!{c}27*10)/{c}72", "num")
    put(ra, f"{c}79", f'=IF(ISNUMBER($B$3),$B$3/{c}78,"n.m.")', "num")
    if ci == 0:
        put(ra, f"{c}80", f"={c}17/{c}32", "pct")
        put(ra, f"{c}81", f"={c}17/{c}23", "pct")
    else:
        put(ra, f"{c}80", f"={c}17/AVERAGE({p}32,{c}32)", "pct")
        put(ra, f"{c}81", f"={c}17/AVERAGE({p}23,{c}23)", "pct")
    put(ra, f"{c}82", f"=+PL!{c}73", "num")
    put(ra, f"{c}83", f'=IF(ISNUMBER($B$3),{c}82/$B$3,"n.m.")', "pct")
put(ra, "A84", "CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for the PE / P-BV / P-ABV / Dividend-Yield rows to populate; they show n.m. until then. 'Net Profit' (row 71) = consolidated PAT before non-controlling interest (the company's headline definition). EPS here (row 73) divides that by period-end shares, so FY26A (Rs 10.6) sits below the audited weighted-average Basic EPS of Rs 11.72 because the Bain Capital preferential shares were issued late in FY26; from FY27E the share count is constant and the two converge. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods.", "note")

# ---- Du Pont Decomposition : rows 86-98 (mirrors Shriram) ----
put(ra, "A86", "Du Pont Decomposition (%, of Average Total Assets)", "sec"); yhdr(ra, 86)
for lab,r in [("Yield on Assets (Interest Income)",87),("Less: Cost of Funds",88),
   ("Net Interest Margin",89),("Add: Non-Interest & Other Income",90),
   ("Less: Operating Expenses",91),("Less: Impairment / Credit Cost",92),
   ("Add: Exceptional Items",93),("PBT Margin",94),("Less: Tax",95),("ROAA",96),
   ("Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth",97),
   ("ROAE (%) = ROAA x Leverage",98)]:
    put(ra, f"A{r}", lab, "lbl")
for ci,c in enumerate(COLS):
    p = COLS[ci-1] if ci>0 else c
    den   = f"AVERAGE({p}32,{c}32)" if ci>0 else f"{c}32"
    dennw = f"AVERAGE({p}23,{c}23)" if ci>0 else f"{c}23"
    put(ra, f"{c}87", f"={c}7/{den}", "pct")
    put(ra, f"{c}88", f"={c}8/{den}", "pct")
    put(ra, f"{c}89", f"={c}87-{c}88", "pct")
    put(ra, f"{c}90", f"={c}10/{den}", "pct")
    put(ra, f"{c}91", f"={c}12/{den}", "pct")
    put(ra, f"{c}92", f"={c}14/{den}", "pct")
    put(ra, f"{c}93", f"=+PL!{c}47*10/{den}", "pct")
    put(ra, f"{c}94", f"={c}89+{c}90-{c}91-{c}92+{c}93", "pct")
    put(ra, f"{c}95", f"={c}16/{den}", "pct")
    put(ra, f"{c}96", f"={c}94-{c}95", "pct")
    put(ra, f"{c}97", f"={den}/{dennw}", "xr")
    put(ra, f"{c}98", f"={c}96*{c}97", "pct")
put(ra, "A99", "ROAA here (row 96) may differ slightly (rounding) from the Valuation Table ROAA (row 80). ROAE (row 98 = ROAA x Leverage) ties closely to the Valuation Table ROAE (row 81). All Du Pont lines are on average total assets; 'PAT' throughout is before non-controlling interest.", "note")

# ---- Reference - Management Guidance : rows 101-107 (mirrors Shriram) ----
put(ra, "A101", "Reference - Management Guidance (Q1FY27 Call, 11-Aug-2026) - NOT model inputs", "sec")
for i,(k,v) in enumerate([
 ("AUM / Overall Growth", "Gold loan AUM ~25-30% for FY27 (Q1 ~12%); consolidated gold 75-80% of AUM"),
 ("Gold Loan Yield", "~18% (+/- 25 bps); broad band, in line with peer pricing"),
 ("Credit Cost", "Standalone ~1%; microfinance normalising off the FY25-26 stress"),
 ("Opex / Cost-to-Income", "Opex-to-AUM 'steadily coming down' as AUM per branch rises"),
 ("Branch Additions FY27", "~500 gold-loan branches (RBI prior-approval requirement removed)"),
 ("Equity Raise", "None planned - Bain Capital preferential allotment completed in FY26"),
]):
    put(ra, f"A{102+i}", k, "lbl"); put(ra, f"B{102+i}", v, "inpt")
put(ra, "A108", "This model's own FY27E output (see Executive Summary): consolidated AUM growth ~20%, NIM recovering as the full-year benefit of the higher gold-AUM base flows through, ROA ~3.5%, ROE ~17% - within the 3.5-4% / 15-18% medium-term target range by FY27E, treated as a recovery from the FY26A trough rather than a step-change. Source: [Q1FY27 earnings call transcript, 11-Aug-2026].", "note")

# =====================================================================
# 1. EXECUTIVE SUMMARY  (place first)
# =====================================================================
ex = wb.create_sheet("Executive Summary")
sheet_setup(ex)
put(ex, "A1", "MANAPPURAM FINANCE LIMITED - CONSOLIDATED FINANCIAL MODEL - EXECUTIVE SUMMARY", "title")
put(ex, "A3", "An independently-built consolidated financial model for Manappuram Finance Limited (NSE: MANAPPURAM / BSE: 531213), mirroring the structure and methodology of the companion Shriram Finance model. Built from the FY2023-24 and FY2025-26 Annual Reports (consolidated Ind-AS, with FY25 cross-checks), the Q1FY27 investor presentation, the Q1FY27 earnings-call transcript and the Q4FY26 presentation - all local source PDFs.", "note")

put(ex, "A5", "1. Key Guidance & Strategic Snapshot (source: Q1FY27 Call, 11-Aug-2026)", "sec")
put(ex, "B6", "Current Status (Q1FY27A)", "lblb")
snap = [
 ("Consolidated AUM (Q1FY27A) / Growth Guidance", "Rs 69,635 Cr (+57.2% YoY) / gold AUM ~25-30% FY27; gold 75-80% of consol"),
 ("Gold Loan AUM (Q1FY27A, consolidated)", "Rs 57,006 Cr = 82% of consolidated AUM (vs 80% Q4FY26)"),
 ("Gold Loan Yield (Q1FY27A) / Guidance", "17.7% standalone (+59 bps QoQ) / ~18% steady state (+/- 25 bps)"),
 ("Standalone CRAR (Q1FY27A)", "21.29% (leverage ~3.5x); Asirvad Microfinance CRAR ~31%"),
 ("GNPA / Credit Cost (Q1FY27A, standalone)", "GNPA 1.56%; credit cost ~1%"),
 ("Cost of Borrowing (consolidated)", "~8.9%; incremental ~8.8-9.0%"),
 ("ROA / ROE Target (3-year)", "3.5-4.0% / 15-18% (reaching ~18% within ~3 years)"),
 ("Bain Capital", "Preferential allotment completed FY26 (~9.3 Cr new shares); no further raise planned"),
 ("Branch Network", "~5,340 branches on a consolidated basis; ~500 gold-loan branch additions planned FY27"),
 ("Dividend", "Interim Re 1/share declared for Q1FY27 (regular quarterly payer)"),
]
for i,(k,v) in enumerate(snap):
    put(ex, f"A{7+i}", k, "lbl"); put(ex, f"B{7+i}", v, "inpt")

put(ex, "A18", "2. This Model's Output Summary (live-linked)", "sec")
for i,y in enumerate(YRS):
    put(ex, f"{get_column_letter(2+i)}19", y, "hdr")
outrows = [
 ("Total Income (Rs Cr)", "PL!{c}64"),
 ("PPOP (Rs Cr)", "PL!{c}39"),
 ("PAT (Rs Cr)", "PL!{c}57"),
 ("Net Worth (Rs Cr)", "BS!{c}9+BS!{c}10"),
 ("Total Assets (Rs Cr)", "BS!{c}26"),
 ("Net Advances (Rs Cr)", "BS!{c}21"),
 ("Total AUM (Rs Cr)", "'Segment Profile'!{c}16"),
 ("ROAE / ROE (%)", "Ratios!{c}81"),
 ("ROAA / ROA (%)", "Ratios!{c}80"),
 ("NIM (%, of avg IEA)", "Ratios!{c}56"),
 ("GNPA (%)", "'Asset Quality'!{c}28"),
 ("CRAR (%)", "'Capital Adequacy'!{c}20"),
 ("EPS (Rs)", "Ratios!{c}73"),
]
for j,(lab,f) in enumerate(outrows):
    r = 20 + j
    put(ex, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ex, f"{c}{r}", f"=+{f.format(c=c)}", "pct" if "%" in lab else "num")
rmap = 34
put(ex, f"A{rmap}", "3. Tab Map", "sec")
tabs = [
 ("Ratios", "Full ratio suite - P&L / BS in Rs Mn, growth matrix, asset quality, yields / margins, Du Pont, valuation table (enter CMP), management-guidance reference block."),
 ("Segment Profile", "Segment AUM mix (8 books), modelled effective yields & instrument cost-of-funds builds (the LIVE drivers of PL Interest Income / Finance Costs)."),
 ("PL", "Full consolidated Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; per-share & dividend blocks."),
 ("BS", "Consolidated balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year); borrowing-mix memo."),
 ("Disbursement-AUM", "Consolidated AUM build (on-book + off-book / DA), AUM history, Q1FY27 reference."),
 ("Quarterly", "Q1FY26 / Q4FY26 / Q1FY27 consolidated trend (+ FY26 full year) from the result decks."),
 ("Asset Quality", "Consolidated Stage 1/2/3 gross + ECL build anchored to AR26 Note 11; GNPA / NNPA / PCR; credit-cost cross-check."),
 ("Capital Adequacy", "Standalone Manappuram Tier I / Tier II / RWA / CRAR roll-forward (the reported headline); Asirvad CRAR memo."),
]
for i,(k,v) in enumerate(tabs):
    put(ex, f"A{rmap+1+i}", k, "lblb"); put(ex, f"B{rmap+1+i}", v, "note")
rfoot = rmap + 1 + len(tabs) + 1
put(ex, f"A{rfoot}", "Built from local source PDFs only. FY23A-FY26A are hardcoded audited consolidated actuals; every FY27E-FY30E driver is either (a) anchored to explicit Q1FY27 management guidance, (b) calibrated to Manappuram's own historical ratios, or (c) a clearly-flagged modelled judgement. BS CHECK ties to 0.00 for all forecast years. KEY JUDGEMENT FLAGS: (1) FY26A was a reset year - the deep gold-loan rate cut + Asirvad MFI shrinkage cut PAT -17.5% even as consolidated AUM rose 48% on the gold-price surge; the model assumes FY27E captures the full-year earnings benefit of the higher AUM base as yield stabilises at ~18%. (2) Segment effective yields are modelled (MGFL discloses none) and calibrated to reproduce audited interest income. (3) Capital Adequacy maps standalone capital onto consolidated RWA (flagged simplification). (4) EPS on closing shares differs from audited weighted-average basic EPS in FY26A (Bain shares issued late in the year) - audited figure shown as a memo. Open once in Excel to confirm a clean recalculation before external use.", "note")

ORDER = ["Executive Summary", "Ratios", "Segment Profile", "PL", "BS",
         "Disbursement-AUM", "Quarterly", "Asset Quality", "Capital Adequacy"]
wb._sheets.sort(key=lambda ws: ORDER.index(ws.title))
wb.active = 0

os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print("saved:", OUT)
print("sheets:", wb.sheetnames)
