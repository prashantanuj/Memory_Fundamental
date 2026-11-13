# -*- coding: utf-8 -*-
"""
BASELINE BUILD ONLY (Sep-2026). The live workbook has since been edited in Excel and recalibrated to Q2FY27
(13-Nov-2026: FY27E drivers, reference blocks, new 'Q2FY27 Guidance Map' tab). Do NOT re-run this script over it -
make surgical edits to the live file via Excel COM instead.

Capri Global Capital Limited - Consolidated Financial Model
Mirrors the structure / methodology of the companion Manappuram Finance &
Northern Arc Capital models.
FY23A-FY26A audited (consolidated Ind-AS) + FY27E-FY30E forecast.
All tabs in Rs Crore EXCEPT the 'Ratios' tab (Rs Million = Cr x 10).
Source PDFs: Annual Reports FY22-FY26, Q1FY27 & Q4FY26 investor presentations,
Q1FY27 earnings-call summary.  See CGCL_Financial_Data_Extract.md.
"""
import os, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

OUT = r"D:/AI Work/NBFCs/Capri Global Capital Ltd/Financial Model/Capri Global Capital - Financial Model.xlsx"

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
    "inpt":  dict(font=F(10, color=INPUTC)),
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
    ws.column_dimensions["A"].width = 56
    for col in COLS:
        ws.column_dimensions[col].width = 13.5
    ws.sheet_view.showGridLines = False

wb = openpyxl.Workbook()
wb.remove(wb.active)

# =====================================================================
# SEGMENT PROFILE  (drives PL Interest Income & Finance Costs FY27E-30E)
# =====================================================================
sp = wb.create_sheet("Segment Profile")
sheet_setup(sp)
put(sp, "A1", "SEGMENT PROFILE - AUM MIX, EFFECTIVE YIELDS & FUNDING (consolidated business MIS; CGCL reports a single reportable segment under Ind AS 108)", "title")
yhdr(sp, 3)

put(sp, "A4", "1. AUM by Segment (Rs Cr) - company investor-presentation disclosure; drives Disbursement-AUM!Total AUM. AUM is INCLUSIVE of co-lending / directly-assigned book.", "sec")
seg_rows = {
 "msme":  (5,  "MSME (incl. Micro-LAP & Solar)",   [4358.0, 5017.4, 5278.9, 6485.9]),
 "gold":  (6,  "Gold Loan",                         [1125.6, 3491.0, 8042.2, 16964.6]),
 "hf":    (7,  "Housing Finance (CGHFL)",            [2665.7, 4209.1, 5201.9, 7446.9]),
 "cf":    (8,  "Construction Finance",              [1830.1, 2621.3, 4132.9, 5708.1]),
 "oth":   (9,  "Others",                            [341.2, 315.2, 204.2, 17.8]),
}
seg_order = ["msme", "gold", "hf", "cf", "oth"]
for key in seg_order:
    r, label, hist = seg_rows[key]
    put(sp, f"A{r}", label, "lbl")
    row_vals(sp, r, hist, "inp")
put(sp, "A10", "Total AUM (Rs Cr)", "lblb")

GA_START = 14           # growth-assumption rows 14..18
GROWTH_ROWS = {key: GA_START + i for i, key in enumerate(seg_order)}
for key in seg_order:
    r = seg_rows[key][0]
    gr = GROWTH_ROWS[key]
    for ci in (4, 5, 6, 7):                     # FY27E..FY30E forecast cells
        col, prev = COLS[ci], COLS[ci - 1]
        put(sp, f"{col}{r}", f"={prev}{r}*(1+{col}{gr})", "num")
for col in COLS:
    put(sp, f"{col}10", f"=SUM({col}5:{col}9)", "num")
put(sp, "A11", "Source: segment AUM reconstructed from the Q1FY27 & Q4FY26 investor-presentation 'AUM Break Up' slides and the AR26 'Our Track Record of Growth' / 'Composition of AuM' pages. Each year's 5 segments tie to reported Total AUM (FY23A 10,321 / FY24A 15,654 / FY25A 22,860 / FY26A 36,623). FY26A mix: MSME 17.7% / Gold 46.3% / Housing 20.3% / Construction 15.6% / Others 0.05%. Gold-loan business commenced Aug-2022. Net advances on the BS (Rs 28,150 Cr FY26A) = 77% of Total AUM; the rest is co-lending / direct-assignment.", "note")

put(sp, "A13", "2. Segment Growth Assumptions (%, YoY) - FY27E-FY30E are INPUTS; FY24A-26A computed", "sec")
seg_growth_fcst = {
 "msme": [0.18, 0.22, 0.22, 0.20],
 "gold": [0.55, 0.36, 0.32, 0.28],
 "hf":   [0.30, 0.28, 0.25, 0.22],
 "cf":   [0.25, 0.22, 0.20, 0.18],
 "oth":  [0.00, 0.00, 0.00, 0.00],
}
for key in seg_order:
    gr = GROWTH_ROWS[key]
    sr = seg_rows[key][0]
    put(sp, f"A{gr}", seg_rows[key][1] + " growth", "lbl")
    for ci in (1, 2, 3):
        col, prev = COLS[ci], COLS[ci - 1]
        put(sp, f"{col}{gr}", f'=IFERROR({col}{sr}/{prev}{sr}-1,"n/m")', "pct")
    row_vals(sp, gr, [None] * 4 + seg_growth_fcst[key], "inpp")
put(sp, "A19", "Blended Total AUM Growth (%, memo OUTPUT)", "lblb")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col, prev = COLS[ci], COLS[ci - 1]
    put(sp, f"{col}19", f"={col}10/{prev}10-1", "pct")
put(sp, "A20", "Calibrated to Q1FY27 management guidance [call 29-Jul-2026]: AUM ~Rs 50,000 Cr FY27E, Rs 65,000 Cr FY28E (>30% CAGR); PPT target Rs 650 bn FY28 / Rs 1,250 bn+ FY31 at 28-30% CAGR. Gold to reach ~55% of AUM medium term (Q1FY27 ~48%) => modelled fastest; MSME de-prioritised for capital allocation (grows but mix falls); housing & construction steady. Blended lands ~39% FY27E easing to ~24% FY30E. Gold mix by FY30E ~ 57%.", "note")

put(sp, "A22", "3. Segment Mix (%, of Total AUM) - memo / output", "sec")
mix_start = 23
for i, key in enumerate(seg_order):
    r = mix_start + i
    sr = seg_rows[key][0]
    put(sp, f"A{r}", seg_rows[key][1] + " %", "lbl")
    for col in COLS:
        put(sp, f"{col}{r}", f'=IFERROR({col}{sr}/{col}10,"n/a")', "pct")

# ---- Section 4: effective yields & interest income by segment ----
Y_START = mix_start + len(seg_order) + 2        # 30
put(sp, f"A{Y_START-1}", "4. Segment Effective Yields (%) & Interest Income by Segment (Rs Cr) - LIVE DRIVER for PL!Interest Income (FY27E-30E)", "sec")
yield_rows = {}
yassump = {          # C..I  (FY24A..FY30E)  -- FY23A blank (no prior AUM to average)
 "msme": [0.150, 0.140, 0.135, 0.138, 0.140, 0.140, 0.140],
 "gold": [0.145, 0.145, 0.125, 0.128, 0.132, 0.133, 0.134],
 "hf":   [0.120, 0.110, 0.105, 0.108, 0.110, 0.110, 0.110],
 "cf":   [0.150, 0.145, 0.140, 0.145, 0.148, 0.148, 0.148],
 "oth":  [0.100, 0.090, 0.080, 0.085, 0.085, 0.085, 0.085],
}
for i, key in enumerate(seg_order):
    r = Y_START + i
    yield_rows[key] = r
    put(sp, f"A{r}", seg_rows[key][1] + " - effective yield (%)", "lbl")
    row_vals(sp, r, yassump[key], "inpp", startcol=3)
r_by = Y_START + len(seg_order) + 1              # blended yield memo
put(sp, f"A{r_by}", "Blended Effective Yield on AUM (%, memo, mix-weighted)", "lbl")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    terms = "+".join(f"{col}{yield_rows[k]}*{col}{mix_start+j}" for j, k in enumerate(seg_order))
    put(sp, f"{col}{r_by}", f"={terms}", "pct")

II_START = r_by + 2
put(sp, f"A{II_START-1}", "Interest Income by Segment (Rs Cr) = effective yield x AVERAGE(prior, current) segment AUM", "lbl")
ii_rows = {}
for i, key in enumerate(seg_order):
    r = II_START + i
    ii_rows[key] = r
    sr = seg_rows[key][0]
    yr = yield_rows[key]
    put(sp, f"A{r}", seg_rows[key][1] + " interest income", "lbl")
    for ci in (1, 2, 3, 4, 5, 6, 7):
        col, prev = COLS[ci], COLS[ci - 1]
        put(sp, f"{col}{r}", f"={col}{yr}*AVERAGE({prev}{sr},{col}{sr})", "num")
r_iitot = II_START + len(seg_order)
put(sp, f"A{r_iitot}", "Total Interest Income by Segment (Rs Cr)", "lblb")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_iitot}", f"=SUM({col}{II_START}:{col}{r_iitot-1})", "num")
r_iiaud = r_iitot + 1
put(sp, f"A{r_iiaud}", "Memo: Audited Interest Income (PL row 5) for calibration", "lbl")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_iiaud}", f"=+PL!{col}5", "num")
r_iirat = r_iiaud + 1
put(sp, f"A{r_iirat}", "Memo: Model / Audited ratio (%)", "lbl")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_iirat}", f'=IFERROR({col}{r_iitot}/{col}{r_iiaud},"n/a")', "pct")
put(sp, f"A{r_iirat+2}", "CGCL does not disclose segment-level EIR yields. These are MODELLED effective yields calibrated so that yield x AVERAGE(prior,current) segment AUM reproduces audited consolidated Interest Income (row above ties ~100% for FY24A-26A). They run BELOW the company's headline segment yields (MSME ~16.7%, Housing ~13.2%, Gold ~17.8%, Construction ~17.9% in FY26A) for two reasons: (i) ~20-23% of segment AUM is off-book co-lending / DA that earns only a servicing spread on this model's base, and (ii) FY26A AUM (esp. gold, +111%) landed heavily in the closing balance on the gold-price surge, so AVERAGE(open,close) overstates the earning base. FY27E-30E yields step back up toward headline as that timing distortion fades. Company 'Yield on Net Advances': FY24A 15.8% / FY25A 16.2% / FY26A 16.4% / Q1FY27A 17.0%.", "note")

# ---- Section 5/6: borrowings & cost of funds ----
B_START = r_iirat + 5
put(sp, f"A{B_START-1}", "5. Borrowings by Instrument (Rs Cr, average balances) - basis for the Cost of Funds build", "sec")
binst = [
 ("Debt Securities (NCD / CP / PTC), avg", 11),
 ("Borrowings other than Debt Securities (bank TL / WCDL / NHB refi / ICD), avg", 12),
]
bavg_rows = {}
for i, (label, bsrow) in enumerate(binst):
    r = B_START + i
    bavg_rows[bsrow] = r
    put(sp, f"A{r}", label, "lbl")
    for ci in (1, 2, 3, 4, 5, 6, 7):
        col, prev = COLS[ci], COLS[ci - 1]
        put(sp, f"{col}{r}", f"=AVERAGE(BS!{prev}{bsrow},BS!{col}{bsrow})", "num")
r_btot = B_START + 2
put(sp, f"A{r_btot}", "Total Average Borrowings (check)", "lblb")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_btot}", f"=SUM({col}{B_START}:{col}{r_btot-1})", "num")

C_START = r_btot + 2
put(sp, f"A{C_START-1}", "6. Cost of Funds by Instrument (%) & Interest Expense (Rs Cr) - LIVE DRIVER for PL!Finance Costs (FY27E-30E)", "sec")
cof_assump = {   # C..I
 11: [0.085, 0.085, 0.080, 0.081, 0.081, 0.081, 0.081],
 12: [0.0935, 0.0975, 0.0875, 0.0895, 0.0890, 0.0885, 0.0885],
}
cof_rows = {}
labels_cof = {11: "Cost of Funds - Debt Securities (%)",
              12: "Cost of Funds - Borrowings other than Debt Securities (%)"}
for i, bsrow in enumerate([11, 12]):
    r = C_START + i
    cof_rows[bsrow] = r
    put(sp, f"A{r}", labels_cof[bsrow], "lbl")
    row_vals(sp, r, cof_assump[bsrow], "inpp", startcol=3)
r_cofbl = C_START + 2
put(sp, f"A{r_cofbl}", "Blended Cost of Funds (%, memo)", "lbl")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    num = "+".join(f"{col}{cof_rows[b]}*{col}{bavg_rows[b]}" for b in [11, 12])
    put(sp, f"{col}{r_cofbl}", f'=IFERROR(({num})/{col}{r_btot},"n/a")', "pct")
IE_START = r_cofbl + 2
put(sp, f"A{IE_START-1}", "Interest Expense by Instrument (Rs Cr) = rate x avg balance", "lbl")
ie_rows = {}
for i, bsrow in enumerate([11, 12]):
    r = IE_START + i
    ie_rows[bsrow] = r
    put(sp, f"A{r}", labels_cof[bsrow].replace("Cost of Funds", "Interest expense").replace(" (%)", ""), "lbl")
    for ci in (1, 2, 3, 4, 5, 6, 7):
        col = COLS[ci]
        put(sp, f"{col}{r}", f"={col}{cof_rows[bsrow]}*{col}{bavg_rows[bsrow]}", "num")
r_ietot = IE_START + 2
put(sp, f"A{r_ietot}", "Total Interest Expense by Instrument (Rs Cr)", "lblb")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_ietot}", f"=SUM({col}{IE_START}:{col}{r_ietot-1})", "num")
r_ieaud = r_ietot + 1
put(sp, f"A{r_ieaud}", "Memo: Audited Finance Costs (PL row 7) for calibration", "lbl")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_ieaud}", f"=+PL!{col}7", "num")
r_ierat = r_ieaud + 1
put(sp, f"A{r_ierat}", "Memo: Model / Audited ratio (%)", "lbl")
for ci in (1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    put(sp, f"{col}{r_ierat}", f'=IFERROR({col}{r_ietot}/{col}{r_ieaud},"n/a")', "pct")
put(sp, f"A{r_ierat+2}", "CGCL discloses a blended cost of borrowings (9.5% FY26A, 9.1% Q1FY27A) but not a clean per-instrument rate. Per-instrument rates are MODELLED, calibrated so rate x AVERAGE(prior,current) balance reproduces audited consolidated Finance Costs (row above ties ~100%). FY26A borr-other rate looks low (~8.75%) because H2FY26 borrowings ramped sharply alongside the AUM surge, inflating the average denominator relative to interest actually paid (bank WAC was 9.79%, NHB refi 7.01%). FY27E-30E: incremental cost guided broadly stable [Q1FY27 call: 'no significant scope for further reduction']; modelled blended ~8.9-9.0%. This Total DRIVES PL!Finance Costs for FY27E-30E; FY23A-26A keeps the audited hardcode.", "note")

# ---- Section 7: company-disclosed operating parameters (reference only) ----
C7 = r_ierat + 4
put(sp, f"A{C7}", "7. Company-Disclosed Ratios (%, reference only - [Q1FY27 PPT])", "sec")
put(sp, f"A{C7+1}", "Yield on Net Advances (%, FY26A / Q1FY27A)", "lbl"); put(sp, f"E{C7+1}", 0.164, "inpp"); put(sp, f"F{C7+1}", 0.170, "inpp")
put(sp, f"A{C7+2}", "Cost of Borrowings (%, FY26A / Q1FY27A)", "lbl");    put(sp, f"E{C7+2}", 0.095, "inpp"); put(sp, f"F{C7+2}", 0.091, "inpp")
put(sp, f"A{C7+3}", "Spread YoA-CoB (%, FY26A / Q1FY27A)", "lbl");        put(sp, f"E{C7+3}", 0.069, "inpp"); put(sp, f"F{C7+3}", 0.078, "inpp")
put(sp, f"A{C7+4}", "NIM on avg interest-earning assets (%, FY26A / Q1FY27A)", "lbl"); put(sp, f"E{C7+4}", 0.086, "inpp"); put(sp, f"F{C7+4}", 0.097, "inpp")
put(sp, f"A{C7+5}", "Reference only [Q1FY27 PPT p.18/37]. Management guidance: spreads to stay 7.8-8.0% (8% if gold >52-53% of AUM); cost of funds stable through FY27; gold yield +50-75 bps from ~18.5%.", "note")

# ---- Section 8: legacy blended implied ratios (single-number cross-check) ----
LX = C7 + 8
put(sp, f"A{LX-1}", "8. Legacy Blended Implied Ratios (single-number cross-check)", "sec")
put(sp, f"A{LX}",   "Implied Cost of Funds (%, = Finance Costs / Avg Total Borrowings)", "lbl")
put(sp, f"A{LX+1}", "Implied Yield on Loans (%, = Interest Income / Avg Net Advances)", "lbl")
put(sp, f"A{LX+2}", "Implied Spread (%) = Yield - Cost of Funds", "lbl")
for ci in (0, 1, 2, 3, 4, 5, 6, 7):
    col = COLS[ci]
    prev = COLS[ci - 1] if ci > 0 else col
    put(sp, f"{col}{LX}",   f'=IFERROR(PL!{col}7/AVERAGE(BS!{prev}14,BS!{col}14),"n/a")', "pct")
    put(sp, f"{col}{LX+1}", f'=IFERROR(PL!{col}5/AVERAGE(BS!{prev}21,BS!{col}21),"n/a")', "pct")
    put(sp, f"{col}{LX+2}", f"={col}{LX+1}-{col}{LX}", "pct")

SP_ROWS = dict(total_aum=10, blended_ii=r_iitot, blended_ie=r_ietot,
               avgborr=r_btot, yield_impl=LX + 1, cof_impl=LX,
               yld_blend=r_by)

# =====================================================================
# PL  (Consolidated, Rs Cr)
# =====================================================================
pl = wb.create_sheet("PL")
sheet_setup(pl)
put(pl, "A1", "CONSOLIDATED STATEMENT OF PROFIT & LOSS - IND-AS (Rs Cr)", "title")
put(pl, "A2", "Consolidated audited Ind-AS. FY23A-FY26A hardcoded audited actuals (FY23-24 per AR24; FY25-26 per AR26). FY27E-FY30E every sub-line individually driven. Capri consolidates five 100%-owned subsidiaries so there is NO non-controlling interest - 'Net profit after tax' = profit for the year attributable entirely to owners.", "note")
yhdr(pl, 3)

put(pl, "A4", "1. Interest Income & Expense", "sec")
put(pl, "A5", "Interest Income", "lbl")
row_vals(pl, 5, [1168.20, 1822.78, 2605.01, 3727.69], "inp")
for ci in (4, 5, 6, 7):
    col = COLS[ci]; put(pl, f"{col}5", f"='Segment Profile'!{col}{SP_ROWS['blended_ii']}", "num")
put(pl, "A6", "Interest Income Growth (%, YoY)", "lbl")
put(pl, "A7", "Finance Costs", "lbl")
row_vals(pl, 7, [533.04, 835.90, 1273.60, 1729.81], "inp")
for ci in (4, 5, 6, 7):
    col = COLS[ci]; put(pl, f"{col}7", f"='Segment Profile'!{col}{SP_ROWS['blended_ie']}", "num")
put(pl, "A8", "Finance Costs Growth (%, YoY)", "lbl")
put(pl, "A9", "Net Interest Income (NII = Interest Income - Finance Costs)", "lblb")
put(pl, "A10", "NII Growth (%, YoY)", "lbl")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    put(pl, f"{col}6",  f'=IFERROR({col}5/{prev}5-1,"n/m")', "pct")
    put(pl, f"{col}8",  f'=IFERROR({col}7/{prev}7-1,"n/m")', "pct")
    put(pl, f"{col}9",  f"={col}5-{col}7", "num")
    put(pl, f"{col}10", f'=IFERROR({col}9/{prev}9-1,"n/m")', "pct")

put(pl, "A12", "2. Non-Interest & Other Income", "sec")
put(pl, "A13", "Fees & Commission Income (car-loan distn, insurance, processing)", "lbl")
row_vals(pl, 13, [154.10, 230.64, 413.43, 574.84], "inp")
put(pl, "A14", "Fee & Commission Income Rate (%, of PRIOR-period Total Income) - drives row 13", "lbl")
put(pl, "A15", "Net Gain on Derecognition (co-lending / direct assignment)", "lbl")
row_vals(pl, 15, [55.79, 101.81, 163.26, 364.00], "inp")
put(pl, "A16", "Net Gain on Derecognition Rate (%, of Average Total AUM) - drives row 15", "lbl")
put(pl, "A17", "Net Gain / (Loss) on Fair Value Changes (treasury)", "lbl")
row_vals(pl, 17, [21.34, 41.26, 65.99, 18.25], "inp")
put(pl, "A18", "Net Gain on FV Changes Growth (%, p.a.) - drives row 17", "lbl")
put(pl, "A19", "Sale of Services + Other Operating Income", "lbl")
row_vals(pl, 19, [64.83, 116.37, 0.00, 46.35], "inp")
put(pl, "A20", "Sale of Services + Other Op Income Rate (%, of Average Total AUM) - drives row 19", "lbl")
put(pl, "A21", "Dividend + Other Income", "lbl")
row_vals(pl, 21, [1.65, 1.34, 3.15, 10.88], "inp")
put(pl, "A22", "Dividend + Other Income Rate (%, of PRIOR-period Total Assets) - drives row 21", "lbl")
put(pl, "A23", "Non-Interest & Other Income (Total)", "lblb")
put(pl, "A24", "Non-Interest & Other Income Growth (%, YoY)", "lbl")
row_vals(pl, 14, [None, None, None, None, 0.150, 0.145, 0.140, 0.135], "inpp")
row_vals(pl, 16, [None, None, None, None, 0.0110, 0.0110, 0.0100, 0.0100], "inpp")
row_vals(pl, 18, [None, None, None, None, 0.05, 0.05, 0.05, 0.05], "inpp")
row_vals(pl, 20, [None, None, None, None, 0.0016, 0.0016, 0.0015, 0.0015], "inpp")
row_vals(pl, 22, [None, None, None, None, 0.00035, 0.00035, 0.00035, 0.00035], "inpp")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    if ci in (1, 2, 3):
        put(pl, f"{col}14", f'=IFERROR({col}13/{prev}64,"n/a")', "pct")
        put(pl, f"{col}16", f'=IFERROR({col}15/AVERAGE(\'Segment Profile\'!{prev}10,\'Segment Profile\'!{col}10),"n/a")', "pct")
        put(pl, f"{col}18", f'=IFERROR({col}17/{prev}17-1,"n/a")', "pct")
        put(pl, f"{col}20", f'=IFERROR({col}19/AVERAGE(\'Segment Profile\'!{prev}10,\'Segment Profile\'!{col}10),"n/a")', "pct")
        put(pl, f"{col}22", f'=IFERROR({col}21/BS!{prev}26,"n/a")', "pct")
    if ci >= 4:
        put(pl, f"{col}13", f"={col}14*{prev}64", "num")
        put(pl, f"{col}15", f"={col}16*AVERAGE('Segment Profile'!{prev}10,'Segment Profile'!{col}10)", "num")
        put(pl, f"{col}17", f"={prev}17*(1+{col}18)", "num")
        put(pl, f"{col}19", f"={col}20*AVERAGE('Segment Profile'!{prev}10,'Segment Profile'!{col}10)", "num")
        put(pl, f"{col}21", f"={col}22*BS!{prev}26", "num")
    put(pl, f"{col}23", f"={col}13+{col}15+{col}17+{col}19+{col}21", "num")
    put(pl, f"{col}24", f'=IFERROR({col}23/{prev}23-1,"n/m")', "pct")

put(pl, "A26", "Net Revenue (= NII + Non-Interest & Other Income)", "lblb")
put(pl, "A27", "Net Revenue Growth (%, YoY)", "lbl")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    put(pl, f"{col}26", f"={col}9+{col}23", "num")
    put(pl, f"{col}27", f'=IFERROR({col}26/{prev}26-1,"n/m")', "pct")

put(pl, "A29", "3. Operating Expenses", "sec")
put(pl, "A30", "Employee Benefits Expense", "lbl");        row_vals(pl, 30, [406.08, 623.69, 742.86, 1008.70], "inp")
put(pl, "A31", "Fees & Commission Expense (DSA / co-lending partner origination)", "lbl")
row_vals(pl, 31, [25.78, 109.35, 144.42, 154.03], "inp")
put(pl, "A32", "Depreciation and Amortisation", "lbl");    row_vals(pl, 32, [43.91, 87.87, 101.71, 109.55], "inp")
put(pl, "A33", "Other Expenses", "lbl");                   row_vals(pl, 33, [123.73, 200.47, 254.11, 292.96], "inp")
put(pl, "A34", "Total Operating Expenses", "lblb")
put(pl, "A35", "Total Operating Expenses Growth (%, YoY)", "lbl")
put(pl, "A36", "Cost to Income Ratio (%) = (Employee + Dep + Other Exp) / Net Revenue", "lbl")
put(pl, "A37", "Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets", "lbl")
A_FCE, A_EMP, A_DEP, A_ENV = 82, 83, 84, 85
row_vals(pl, A_FCE, [None, None, None, None, 0.0055, 0.0053, 0.0050, 0.0048], "inpp")
row_vals(pl, A_EMP, [None, None, None, None, 0.0360, 0.0340, 0.0320, 0.0300], "inpp")
row_vals(pl, A_DEP, [None, None, None, None, 0.30, 0.28, 0.26, 0.24], "inpp")
row_vals(pl, A_ENV, [None, None, None, None, 0.0580, 0.0540, 0.0505, 0.0475], "inpp")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    if ci >= 4:
        put(pl, f"{col}30", f"={col}{A_EMP}*BS!{prev}26", "num")
        put(pl, f"{col}31", f"={col}{A_FCE}*AVERAGE('Segment Profile'!{prev}10,'Segment Profile'!{col}10)", "num")
        put(pl, f"{col}32", f"={col}{A_DEP}*BS!{prev}23", "num")
        put(pl, f"{col}33", f"={col}{A_ENV}*BS!{prev}26-{col}30-{col}32", "num")
    put(pl, f"{col}34", f"=SUM({col}30:{col}33)", "num")
    put(pl, f"{col}35", f'=IFERROR({col}34/{prev}34-1,"n/m")', "pct")
    put(pl, f"{col}36", f'=IFERROR(({col}30+{col}32+{col}33)/{col}26,"n/m")', "pct")
    put(pl, f"{col}37", f'=IFERROR({col}34/AVERAGE(BS!{prev}26,BS!{col}26),"n/m")', "pct")

put(pl, "A39", "Pre-Provisioning Operating Profit (PPOP)", "lblb")
put(pl, "A40", "PPOP Growth (%, YoY)", "lbl")
put(pl, "A42", "Impairment on Financial Instruments (ECL + write-offs / credit cost)", "lbl")
row_vals(pl, 42, [65.09, 91.28, 100.82, 189.55], "inp")
put(pl, "A43", "Impairment Growth (%, YoY)", "lbl")
put(pl, "A44", "Credit Cost (%) = Impairment / Average Gross Advances", "lbl")
A_CC = 86
row_vals(pl, A_CC, [None, None, None, None, 0.0080, 0.0085, 0.0078, 0.0072], "inpp")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    put(pl, f"{col}39", f"={col}26-{col}34", "num")
    put(pl, f"{col}40", f'=IFERROR({col}39/{prev}39-1,"n/m")', "pct")
    if ci >= 4:
        put(pl, f"{col}42", f"={col}{A_CC}*AVERAGE('Asset Quality'!{prev}5,'Asset Quality'!{col}5)", "num")
    put(pl, f"{col}43", f'=IFERROR({col}42/{prev}42-1,"n/m")', "pct")
    put(pl, f"{col}44", f"=+'Asset Quality'!{col}41", "pct")

put(pl, "A46", "Profit Before Tax (PBT)", "lblb")
put(pl, "A47", "PBT Growth (%, YoY)", "lbl")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    put(pl, f"{col}46", f"={col}39-{col}42", "num")
    put(pl, f"{col}47", f'=IFERROR({col}46/{prev}46-1,"n/m")', "pct")

put(pl, "A49", "4. Tax", "sec")
put(pl, "A50", "Current Tax (incl. earlier-year adjustments)", "lbl"); row_vals(pl, 50, [64.27, 108.98, 168.97, 313.00], "inp")
put(pl, "A51", "Deferred Tax", "lbl"); row_vals(pl, 51, [-0.64, -22.75, -14.18, -4.74], "inp")
put(pl, "A52", "Total Tax Expense", "lblb")
put(pl, "A53", "Total Tax Growth (%, YoY)", "lbl")
put(pl, "A54", "Effective Tax Rate (%)", "lbl")
A_TAX = 87
row_vals(pl, A_TAX, [None, None, None, None, 0.245, 0.245, 0.245, 0.245], "inpp")
put(pl, "A55", "Profit After Tax (PAT)", "lblb")
put(pl, "A56", "yoy PAT growth (%)", "lbl")
put(pl, "A57", "Other Comprehensive Income (net)", "lbl"); row_vals(pl, 57, [-3.15, -5.11, -7.93, -0.43], "inp")
put(pl, "A58", "Total Comprehensive Income", "lblb")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    if ci >= 4:
        put(pl, f"{col}50", f"={col}{A_TAX}*{col}46", "num")
        put(pl, f"{col}51", "0", "num")
        put(pl, f"{col}57", f"={prev}57", "num")
    put(pl, f"{col}52", f"={col}50+{col}51", "num")
    put(pl, f"{col}53", f'=IFERROR({col}52/{prev}52-1,"n/m")', "pct")
    put(pl, f"{col}54", f'=IFERROR({col}52/{col}46,"n/m")', "pct")
    put(pl, f"{col}55", f"={col}46-{col}52", "num")
    put(pl, f"{col}56", f'=IFERROR({col}55/{prev}55-1,"n/m")', "pct")
    put(pl, f"{col}58", f"={col}55+{col}57", "num")

put(pl, "A60", "5. Memo: Gross Totals & Company-Defined Metrics", "sec")
put(pl, "A61", "Total Revenue from Operations (memo)", "lbl")
put(pl, "A62", "Total Income (memo, audited Ind-AS)", "lbl")
put(pl, "A63", "Cost-to-Income (%, model) = (Employee + Dep + Other Exp) / Net Revenue", "lbl")
put(pl, "A64", "Total Income base for fee-rate (= prior Total Income, memo)", "lbl")
put(pl, "A65", "Company-reported NII (Co. investor-presentation definition, Rs Cr)", "lbl")
row_vals(pl, 65, [635.4, 837.2, 1331.4, 1997.9], "inp")
put(pl, "A66", "Row 65: CGCL's own 'Net Interest Income' from the result decks (Rs mn 5,074 / 6,354 / 13,314 / 19,979 for FY22-FY26; FY23A 6,354, FY24A 8,372...). It nets interest expense against interest income only, so it is very close to model row 9. FY26A model row 9 = Rs 1,997.9 Cr (ties). Q1FY27A company NII Rs 736 Cr (+79% YoY).", "note")
put(pl, "A68", "6. Dividend & Per-Share", "sec")
put(pl, "A69", "Equity Dividend Paid (Rs Cr)", "lbl"); row_vals(pl, 69, [10.31, 10.31, 12.37, 19.23], "inp")
put(pl, "A70", "Payout Ratio (%, of PAT)", "lbl")
put(pl, "A71", "Dividend Per Share (Rs)", "lbl")
put(pl, "A72", "Shares Outstanding (Cr)", "lbl")
put(pl, "A73", "EPS (Rs) = PAT / period-end shares", "lbl")
put(pl, "A74", "CGCL pays a token dividend (Rs 0.20/share FY26A, ~2% payout). FY23A-26A dividend-paid figures per AR26 Note 26 (Rs 123.74 mn FY25, Rs 192.33 mn FY26). FY27E-30E modelled at a 3% payout (BS row 55). Shares: 82.49 Cr FY23A-FY25A (restated for the 2:1 sub-division + 1:1 bonus of 07-Mar-2024, FV Re 1); the Jun-2025 QIP added 13.65 Cr shares (Rs 20,000 mn at Rs 146.50) -> 96.22 Cr FY26A. Audited Basic EPS FY26A Rs 10.15 on the weighted-average count; row 73 uses period-end shares so it converges from FY27E once the count is constant.", "note")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    put(pl, f"{col}61", f"={col}5+{col}13+{col}15+{col}17+{col}19", "num")
    put(pl, f"{col}62", f"={col}61+{col}21", "num")
    put(pl, f"{col}63", f'=IFERROR(({col}30+{col}32+{col}33)/{col}26,"n/m")', "pct")
    put(pl, f"{col}64", f"={col}62", "num")
    put(pl, f"{col}70", f'=IFERROR({col}69/{col}55,"n/m")', "pct")
    put(pl, f"{col}72", f"=+BS!{col}7", "num")
    put(pl, f"{col}71", f'=IFERROR({col}69/{col}72,"n/m")', "num")
    put(pl, f"{col}73", f'=IFERROR({col}55/{col}72,"n/m")', "num")
    if ci >= 4:
        put(pl, f"{col}69", f"=BS!{col}55*{col}55", "num")

put(pl, "A81", "Assumptions - P&L Drivers (FY2027E-FY2030E)", "sec")
for r, lab in {A_FCE: "Fees & Commission Expense (%, of Average Total AUM)",
 A_EMP: "Employee Benefits Expense (%, of PRIOR-period Total Assets)",
 A_DEP: "Depreciation Rate (%, of PRIOR-period Fixed Assets)",
 A_ENV: "Operating Cost Envelope = Employee + Dep + Other Exp (%, of PRIOR-period Total Assets)",
 A_CC:  "Credit Cost / Impairment (%, of Average Gross Advances)",
 A_TAX: "Effective Tax Rate (%, of PBT)"}.items():
    put(pl, f"A{r}", lab, "lbl")
put(pl, "A89", "Source: FY23A/FY24A audited Consolidated P&L [AR24 p.165]; FY25A/FY26A [AR26 p.395], cross-checked to the Q1FY27 result deck (ties). Row 50 folds current tax + earlier-year adjustments. Every FY27E-30E sub-line is individually driven; each rate sits in this block or under the line it drives (rows 14/16/18/20/22), with FY24A-26A showing the historical IMPLIED rate as computed output. Operating Cost Envelope (row 85) is calibrated to the guided cost-to-income of 44-45% [Q1FY27 call] - FY26A C/I was 49.4% (model row 63), falling toward ~44% as gold branches season and tech productivity flows through. 'Other Expenses' (row 33) is the residual of the envelope after Employee + Depreciation. Credit cost (row 86): FY26A ~0.7% of avg gross advances (100% secured book); modelled ~0.85-0.90% as the fast-grown gold and MSME books season and gold-price volatility feeds Stage 2. Non-interest income is fee-rich (car-loan distribution, insurance, co-lending gains) - FY26A ~21% of net revenue.", "note")

# =====================================================================
# BS  (Consolidated, Rs Cr)  - Cash & Bank is the balancing item
# =====================================================================
bs = wb.create_sheet("BS")
sheet_setup(bs)
put(bs, "A1", "CONSOLIDATED BALANCE SHEET (Rs Cr)", "title")
put(bs, "A2", "Consolidated audited Ind-AS, summary lines. FY23A-FY26A hardcoded (AR24 & AR26). FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 28) ties to 0.00 for every forecast year. No non-controlling interest (all subsidiaries 100% owned).", "note")
yhdr(bs, 3)

put(bs, "A5", "Liabilities & Equity", "sec")
put(bs, "A6", "Equity Share Capital", "lbl");   row_vals(bs, 6, [41.23, 82.49, 82.51, 96.22], "inp")
put(bs, "A7", "Shares Outstanding (Cr)", "lbl"); row_vals(bs, 7, [82.49, 82.49, 82.51, 96.22], "inp")
put(bs, "A8", "Other Equity (Reserves & Surplus)", "lbl"); row_vals(bs, 8, [3524.24, 3754.08, 4221.59, 7107.27], "inp")
put(bs, "A9", "Total Equity (Net Worth)", "lblb")
put(bs, "A11", "Debt Securities (NCD / CP / PTC)", "lbl");   row_vals(bs, 11, [438.61, 152.17, 508.66, 2273.32], "inp")
put(bs, "A12", "Borrowings other than Debt Securities (bank TL / WCDL / NHB refi / ICD)", "lbl"); row_vals(bs, 12, [7072.69, 10254.75, 15068.15, 21838.78], "inp")
put(bs, "A13", "Subordinated Liabilities (Tier II)", "lbl");       row_vals(bs, 13, [0, 0, 0, 0], "inp")
put(bs, "A14", "Total Borrowings", "lblb")
put(bs, "A16", "Other Liabilities & Provisions (payables + lease + other fin. + provisions + tax + other non-fin.)", "lbl")
row_vals(bs, 16, [724.55, 906.21, 951.98, 1360.42], "inp")
put(bs, "A18", "Total Liabilities & Equity", "lblb")
put(bs, "A20", "Assets", "sec")
put(bs, "A21", "Net Advances (Loans)", "lbl"); row_vals(bs, 21, [9481.62, 13421.18, 18251.49, 28149.92], "inp")
put(bs, "A22", "Investments", "lbl"); row_vals(bs, 22, [215.52, 216.23, 160.42, 1236.10], "inp")
put(bs, "A23", "Fixed Assets (PP&E + CWIP + Intangibles + IAUD)", "lbl")
row_vals(bs, 23, [308.29, 368.68, 344.49, 364.26], "inp")
put(bs, "A24", "Other Assets (bank bal. other + derivatives + receivables + tax + other fin./non-fin.)", "lbl")
row_vals(bs, 24, [319.38, 503.96, 569.95, 843.91], "inp")
put(bs, "A25", "Cash & Bank Balances (balancing item)", "lbl")
row_vals(bs, 25, [1476.51, 639.65, 1506.55, 2081.81], "inp")
put(bs, "A26", "Total Assets", "lblb")
put(bs, "A27", "Interest Earning Assets (Rs Cr) = Net Advances + Investments", "lbl")
put(bs, "A28", "CHECK: Total Assets minus Total Liabilities & Equity (must = 0)", "lblb")

A_ADVG, A_BMULT, A_OLP, A_PAY, A_INV, A_OAST, A_FA = 52, 53, 54, 55, 56, 57, 58
put(bs, "A31", "Memo: Borrowing Mix by Instrument (%, of Total Borrowings)", "sec")
put(bs, "A32", "Debt Securities %", "lbl")
put(bs, "A33", "Borrowings other than Debt Securities %", "lbl")
put(bs, "A34", "Subordinated (Tier II) %", "lbl")
for ci, col in enumerate(COLS):
    put(bs, f"{col}9",  f"={col}6+{col}8", "num")
    put(bs, f"{col}14", f"={col}11+{col}12+{col}13", "num")
    put(bs, f"{col}18", f"={col}9+{col}14+{col}16", "num")
    put(bs, f"{col}26", f"=SUM({col}21:{col}25)", "num")
    put(bs, f"{col}27", f"={col}21+{col}22", "num")
    put(bs, f"{col}28", f"={col}26-{col}18", "num0")
    put(bs, f"{col}32", f'=IFERROR({col}11/{col}14,"n/a")', "pct")
    put(bs, f"{col}33", f'=IFERROR({col}12/{col}14,"n/a")', "pct")
    put(bs, f"{col}34", f'=IFERROR({col}13/{col}14,"n/a")', "pct")

put(bs, "A36", "Assumptions - Balance Sheet Drivers (FY2027E-FY2030E)", "sec")
put(bs, f"A{A_ADVG}", "Net Advances Growth Rate (%, YoY) - tracks Total AUM growth", "lbl")
put(bs, f"A{A_BMULT}", "Total Borrowings / Net Advances Multiple (x)", "lbl")
put(bs, f"A{A_OLP}", "Other Liabilities & Provisions (% of Net Advances)", "lbl")
put(bs, f"A{A_PAY}", "Dividend Payout Ratio (%, of PAT)", "lbl")
put(bs, f"A{A_INV}", "Investments (% of Total Borrowings)", "lbl")
put(bs, f"A{A_OAST}", "Other Assets (% of Net Advances)", "lbl")
put(bs, f"A{A_FA}", "Fixed Assets Capex Growth Rate (% p.a., before depreciation)", "lbl")
put(bs, "A59", "Debt Securities / Borr-other mix held at FY26A level (%, of borrowings)", "lbl")
row_vals(bs, A_ADVG,  [None, None, None, None, 0.38, 0.31, 0.28, 0.25], "inpp")
row_vals(bs, A_BMULT, [None, None, None, None, 0.88, 0.91, 0.93, 0.94], "inpp")
row_vals(bs, A_OLP,   [None, None, None, None, 0.048, 0.047, 0.046, 0.045], "inpp")
row_vals(bs, A_PAY,   [None, None, None, None, 0.03, 0.03, 0.03, 0.03], "inpp")
row_vals(bs, A_INV,   [None, None, None, None, 0.040, 0.040, 0.040, 0.040], "inpp")
row_vals(bs, A_OAST,  [None, None, None, None, 0.030, 0.030, 0.029, 0.029], "inpp")
row_vals(bs, A_FA,    [None, None, None, None, 0.12, 0.12, 0.12, 0.12], "inpp")
put(bs, "A61", "Face Value (Rs)", "lbl"); put(bs, "B61", 1, "inp0")

for ci in (4, 5, 6, 7):
    col, prev = COLS[ci], COLS[ci - 1]
    put(bs, f"{col}6",  f"={prev}6", "num")
    put(bs, f"{col}7",  f"={prev}7", "num")
    put(bs, f"{col}8",  f"={prev}8+PL!{col}55-PL!{col}69", "num")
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
put(bs, "A63", "Source: FY23A/FY24A [AR24 Consolidated BS p.165]; FY25A/FY26A [AR26 Consolidated BS p.394], cross-checked to the Q1FY27 result-deck balance sheet. Each historical column ties to reported Total Assets. 'Other Liabilities & Provisions' folds trade & other payables + lease liability + other financial liabilities + provisions + current-tax liability + other non-financial liabilities (= Total Assets - Equity - Total Borrowings). 'Fixed Assets' = PP&E + CWIP + intangibles + intangibles under development. FY25A->FY26A equity step-up = the Jun-2025 QIP (Rs 20,000 mn / 13.65 Cr shares at Rs 146.50) plus retained profit. FY27E-30E: Net Advances grow with Total AUM (row 52, ~77% of AUM stays on-book, co-lending flat per Q1FY27 RBI-guideline commentary); Total Borrowings = Net Advances x multiple (FY26A 0.86x, rising to ~0.94x as post-QIP leverage normalises (model D/E reaches ~4.5x by FY30E - a modelling assumption; management states no D/E ceiling)); instrument mix frozen at FY26A; Cash & Bank is the balancing plug; CHECK (row 28) = 0.00 every year.", "note")

# =====================================================================
# ASSET QUALITY  (Consolidated, Rs Cr)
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
row_vals(aq, 6, [0.0170, 0.0190, 0.0150, 0.0090, 0.0100, 0.0100, 0.0095, 0.0090], "inpp")
put(aq, "A7", "Stage 2 (%, of Gross Advances)", "lbl")
row_vals(aq, 7, [0.0512, 0.0433, 0.0486, 0.0285, 0.0300, 0.0290, 0.0280, 0.0270], "inpp")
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
put(aq, "A12", "Source: consolidated Stage 1/2/3 gross & ECL from the Q1FY27 PPT 'Asset Quality' annual table (p.40): total gross Rs mn 97,732 / 138,227 / 187,784 / 288,396 (FY23-FY26); Stage 3 gross 1,704 / 2,661 / 2,867 / 2,643; total ECL 1,794 / 2,567 / 2,678 / 3,633. GNPA%: FY23A 1.7% / FY24A 1.9% / FY25A 1.5% / FY26A 0.9%; NNPA% 1.2% / 1.1% / 0.9% / 0.5%. Stage-2 % ratios are computed vs the model base (BS Net Advances Rs 9,482 / 13,421 / 18,251 / 28,150 Cr) which is ~2-5% below the PPT gross-loan figure (co-lending / investment inclusions), so absolute Stage-2/3 Rs are a touch understated but the % ratios come out right. FY27E-30E: GNPA modelled ~1.0% (slight uptick as the fast-grown gold & MSME books season and gold-price volatility feeds Stage 2) easing to 0.9%; 100% secured book. Q1FY27A GNPA 1.1% / NNPA 0.6%.", "note")

put(aq, "A14", "2. ECL Coverage Ratio & Provision by Stage", "sec")
put(aq, "A15", "Stage 1 Coverage Ratio (%)", "lbl")
row_vals(aq, 15, [0.0051, 0.0048, 0.0044, 0.0057, None, None, None, None], "inpp")
put(aq, "A16", "Stage 2 Coverage Ratio (%)", "lbl")
row_vals(aq, 16, [0.158, 0.125, 0.077, 0.118, None, None, None, None], "inpp")
put(aq, "A17", "Stage 3 Coverage Ratio (%) = PCR", "lbl")
row_vals(aq, 17, [0.309, 0.452, 0.417, 0.412, None, None, None, None], "inpp")
for ci in (4, 5, 6, 7):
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
put(aq, "A34", "Opening ECL Balance (Rs Cr, FY22 close)", "lbl"); put(aq, "B34", 170.70, "inp")
put(aq, "A35", "Closing ECL Balance (Rs Cr, bottom-up)", "lbl")
put(aq, "A36", "Impairment per P&L (Rs Cr)", "lbl")
put(aq, "A37", "CHECK: (Closing - Opening ECL) vs P&L Impairment (gap = write-offs / recoveries)", "lbl")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    if ci > 0:
        put(aq, f"{col}34", f"={prev}22", "num")
    put(aq, f"{col}35", f"={col}22", "num")
    put(aq, f"{col}36", f"=+PL!{col}42", "num")
    put(aq, f"{col}37", f"=({col}35-{col}34)-{col}36", "num")
put(aq, "A38", "The gap (row 37) is EXPECTED - P&L Impairment is the full-year charge INCLUDING write-offs and recoveries, while (Closing - Opening ECL) is only the stock movement. CGCL's company-defined 'Credit Cost = Write-off + ECL Provisions' (FY26A Rs 189.5 Cr); standalone CGCL wrote off Rs 21.7 Cr (MSME) + small amounts in FY26A [AR26 Note 47.A.2]. Kept as an independent cross-check only.", "note")
put(aq, "A40", "5. Credit Cost", "sec")
put(aq, "A41", "Credit Cost (%, P&L Impairment / Average Gross Advances)", "lbl")
put(aq, "A42", "Credit Cost (%, P&L Impairment / Average Total Assets) - company KPI basis", "lbl")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    put(aq, f"{col}41", f'=IFERROR({col}36/AVERAGE({prev}5,{col}5),"n/a")', "pct")
    put(aq, f"{col}42", f'=IFERROR({col}36/AVERAGE(BS!{prev}26,BS!{col}26),"n/a")', "pct")
put(aq, "A43", "FY26A consolidated credit cost ~0.7% of average total assets ([Q1FY27 PPT RoAA tree]) / ~0.8% of average gross advances. Row 41 is the live driver referenced by PL row 44; the FY27E-30E credit-cost % is INPUT on the PL assumptions block (PL row 86). Segment GNPA (Q1FY27A): MSME 3.1% / Housing 1.2% / Gold 0.3% / Construction 0.7%.", "note")
put(aq, "A45", "6. Q1FY27A Actual Reference (quarter ended 30-Jun-2026)", "sec")
put(aq, "A46", "GNPA (%, consolidated)", "lbl"); put(aq, "B46", 0.011, "inp")
put(aq, "A47", "NNPA (%, consolidated)", "lbl"); put(aq, "B47", 0.006, "inp")
put(aq, "A48", "Total ECL provision (Rs Cr)", "lbl"); put(aq, "B48", 443.8, "inp")
put(aq, "A49", "Reference only [Q1FY27 PPT p.40]. Total gross Rs 31,985 Cr, Stage 3 gross Rs 338.7 Cr, total ECL Rs 443.8 Cr, PCR (Stage 3) 43.3%.", "note")

# =====================================================================
# CAPITAL ADEQUACY  (CGCL Standalone - the reported headline)
# =====================================================================
ca = wb.create_sheet("Capital Adequacy")
sheet_setup(ca)
put(ca, "A1", "CAPITAL ADEQUACY - CAPRI GLOBAL CAPITAL LTD STANDALONE (RBI Scale-Based Regulation)", "title")
put(ca, "A2", "The reported headline 'CRAR' is the CGCL standalone parent ratio (25.85% FY26A). CGHFL (the housing subsidiary) is separately capitalised under HFC norms. This tab rolls a Tier-I proxy off CONSOLIDATED net worth and models RWA as a multiple of consolidated total assets, calibrated so modelled CRAR reproduces the reported standalone headline (flagged simplification - same convention as the reference Manappuram model).", "note")
yhdr(ca, 3)
put(ca, "A4", "1. Capital Base (roll-forward off consolidated net worth, less intangibles & DTA)", "sec")
put(ca, "A5", "Tier I Capital (Rs Cr, proxy = Net Worth - Intangibles - DTA)", "lbl")
row_vals(ca, 5, [3209.71, 3374.86, 3799.65, 7096.83], "inp0")
put(ca, "A6", "Tier II Capital (Rs Cr)", "lbl")
row_vals(ca, 6, [41.56, 62.15, 68.16, 151.51, None, None, None, None], "inp0")
put(ca, "A7", "Total Capital (Rs Cr)", "lblb")
put(ca, "A9", "Modelled Annual Tier II Increment (Rs Cr)", "lbl")
row_vals(ca, 9, [None, None, None, None, 20, 20, 20, 20], "inp0")
for ci, col in enumerate(COLS):
    prev = COLS[ci - 1] if ci > 0 else col
    if ci >= 4:
        put(ca, f"{col}5", f"={prev}5+PL!{col}55-PL!{col}69", "num0")
        put(ca, f"{col}6", f"={prev}6+{col}9", "num0")
    put(ca, f"{col}7", f"={col}5+{col}6", "num0")
put(ca, "A11", "2. Risk Weighted Assets", "sec")
put(ca, "A12", "Consolidated Total Assets (Rs Cr, memo, from BS)", "lbl")
for col in COLS:
    put(ca, f"{col}12", f"=+BS!{col}26", "num0")
put(ca, "A13", "RWA / Consolidated Total Assets Multiplier (x)", "lbl")
row_vals(ca, 13, [None, None, None, None, 0.86, 0.88, 0.89, 0.90], "inpp")
put(ca, "A14", "Risk Weighted Assets (Rs Cr)", "lbl")
row_vals(ca, 14, [8153, 12678, 16960, 28061, None, None, None, None], "inp0")
for ci in (4, 5, 6, 7):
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
row_vals(ca, 21, [0.15] * 8, "inpp")
for col in COLS:
    put(ca, f"{col}18", f"={col}5/{col}14", "pct")
    put(ca, f"{col}19", f"={col}6/{col}14", "pct")
    put(ca, f"{col}20", f"={col}18+{col}19", "pct")
put(ca, "A23", "Reported CGCL standalone CRAR: FY23A 39.86% / FY24A 26.62% / FY25A 22.84% / FY26A 25.85% [AR23/AR24/AR25/AR26 CRAR notes]. Tier I: 39.35% / 26.15% / 22.43% / 25.31%. FY23A spike = Rs 14.4bn rights issue; FY26A recovery = Rs 20bn QIP. Historical RWA here is back-solved from the reported ratio and the Tier-I proxy; FY27E-30E RWA modelled at ~0.86-0.90x consolidated total assets and Tier I rolls forward as prior + PAT - Dividend (no fresh equity modelled post-QIP). Model CRAR holds ~19-22% across the forecast - above the RBI 15% NBFC minimum. Consolidated D/E FY26A 3.3x rising to ~4.5x by FY30E in the model (a modelling assumption - management describes leverage as comfortable but states no ceiling) [Q1FY27 call].", "note")
put(ca, "A25", "4. Q1FY27A Reference & Leverage", "sec")
put(ca, "A26", "CRAR - CGCL standalone (Q1FY27A)", "lbl"); put(ca, "B26", 0.247, "inp")
put(ca, "A27", "Debt / Equity (x, consolidated Q1FY27A)", "lbl"); put(ca, "B27", 3.7, "inp")
put(ca, "A28", "Consolidated Net Worth (Rs Cr, Q1FY27A)", "lbl"); put(ca, "B28", 7469, "inp0")
put(ca, "A29", "Reference only [Q1FY27 PPT p.24 / call]. USD 1bn GMTN programme set up; NCD/CP ~10% of borrowings; no fresh equity is modelled post-QIP (modelling assumption; the calls do not address an equity raise).", "note")

# =====================================================================
# DISBURSEMENT-AUM
# =====================================================================
da = wb.create_sheet("Disbursement-AUM")
sheet_setup(da)
put(da, "A1", "AUM BUILD (Rs Cr) - Total Consolidated AUM (On-Book + Co-Lending / Direct Assignment)", "title")
dyrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]
for i, y in enumerate(dyrs):
    put(da, f"{get_column_letter(2+i)}3", y, "hdr")
put(da, "A4", "1. On-Book & Off-Book AUM Roll-Forward", "sec")
put(da, "A5", "On-Book AUM, Gross (Rs Cr)", "lbl")
put(da, "A6", "Off-Book / Co-Lending / DA AUM (Rs Cr)", "lbl")
put(da, "A7", "Total Consolidated AUM (On-Book + Off-Book)", "lblb")
put(da, "A8", "Average Total AUM (Rs Cr)", "lbl")
put(da, "A9", "Total AUM Growth (%, YoY)", "lbl")
dcols = ["B", "C", "D", "E", "F"]
sp_fcols = ["E", "F", "G", "H", "I"]   # Segment Profile columns FY26A..FY30E
put(da, "B6", 8473.0, "inp")
put(da, "A10", "Off-Book AUM Growth Rate (%, modelled INPUT)", "lbl")
row_vals(da, 10, [None, 0.10, 0.12, 0.14, 0.14], "inpp")
for i, (dc, spc) in enumerate(zip(dcols, sp_fcols)):
    put(da, f"{dc}7", f"='Segment Profile'!{spc}10", "num")
    put(da, f"{dc}5", f"={dc}7-{dc}6", "num")
    if i > 0:
        prev = dcols[i - 1]
        put(da, f"{dc}6", f"={prev}6*(1+{dc}10)", "num")
        put(da, f"{dc}8", f"=AVERAGE({prev}7,{dc}7)", "num")
        put(da, f"{dc}9", f"={dc}7/{prev}7-1", "pct")
put(da, "A11", "CGCL's co-lending / direct-assignment book is ~20% of Total AUM (Rs 8,126 Cr Q1FY27A; MSME + Gold + Housing partnerships with 11 banks). Total AUM is set by the Segment Profile build (Section 1 there); On-Book is the residual. Co-lending growth modelled at a modest ~10-14%/yr - management flagged co-lending volumes slowed in Q1FY27 on new RBI co-lending guidelines. Total AUM history (Rs Cr): FY22 6,635 / FY23 10,321 / FY24 15,654 / FY25 22,860 / FY26 36,623 (CAGR ~53%).", "note")
put(da, "A13", "2. Total AUM - Annual History (Rs Cr) [AR26 / Q1FY27 PPT]", "sec")
put(da, "A14", "Total AUM", "lbl")
row_vals(da, 14, [6635, 10321, 15654, 22860, 36623], "inp0")
put(da, "A15", "  MSME (incl. Micro-LAP & Solar)", "lbl")
row_vals(da, 15, [3307, 4358, 5017, 5279, 6486], "inp0")
put(da, "A16", "  Gold Loan", "lbl")
row_vals(da, 16, [0, 1126, 3491, 8042, 16965], "inp0")
put(da, "A17", "  Housing Finance (CGHFL)", "lbl")
row_vals(da, 17, [1747, 2666, 4209, 5202, 7447], "inp0")
put(da, "A18", "  Construction Finance", "lbl")
row_vals(da, 18, [1268, 1830, 2621, 4133, 5708], "inp0")
put(da, "A19", "  Others", "lbl")
row_vals(da, 19, [313, 341, 315, 204, 18], "inp0")
put(da, "A20", "Columns are FY22 / FY23 / FY24 / FY25 / FY26. Segments sum to Total AUM each year. FY26A mix: MSME 17.7% / Gold 46.3% / Housing 20.3% / Construction 15.6% / Others 0.05%.", "note")
put(da, "A22", "3. Memo: Disbursements / Originations (Rs Cr) [AR26 p.12-13]", "sec")
put(da, "A23", "Gold Loans Disbursed", "lbl")
row_vals(da, 23, [None, 1883, 7903, 16741, 34797], "inp0")
put(da, "A24", "Car-Loan Originations (Value, distribution fee business)", "lbl")
row_vals(da, 24, [1734, 5694, 9742, 10552, 11910], "inp0")
put(da, "A25", "Insurance Distribution Premium", "lbl")
row_vals(da, 25, [None, None, 10, 129, 273], "inp0")
put(da, "A26", "Columns FY22-FY26. Gold loans are short-tenor and roll over several times a year, so annual disbursal is many multiples of closing AUM. Car-loan distribution is an origination-for-partner-banks FEE business - the loan is not carried on CGCL's book (fee flows through PL row 13).", "note")
put(da, "A28", "4. Q1FY27A Reference (quarter ended 30-Jun-2026)", "sec")
put(da, "A29", "Total Consolidated AUM (Rs Cr)", "lbl"); put(da, "B29", 40112, "inp0")
put(da, "A30", "Gold Loan AUM (Rs Cr) / % of AUM", "lbl"); put(da, "B30", 19179, "inp0"); put(da, "C30", 0.478, "inp")
put(da, "A31", "AUM Growth (% YoY / % QoQ)", "lbl"); put(da, "B31", "+62% YoY / +10% QoQ", "inpt")
put(da, "A32", "FY27E AUM guidance / FY28E target (Rs Cr)", "lbl"); put(da, "B32", 50000, "inp0"); put(da, "C32", 65000, "inp0")
put(da, "A33", "Reference only [Q1FY27 call 29-Jul-2026]. Gold +111% YoY; MSME +24%; Housing +42%; Construction +40%. Compare against the FY2027E full-year AUM build (row 7, col C).", "note")

# =====================================================================
# QUARTERLY
# =====================================================================
q = wb.create_sheet("Quarterly")
sheet_setup(q)
put(q, "A1", "QUARTERLY TREND - CONSOLIDATED (Rs Cr) - Q1FY26 / Q4FY26 / Q1FY27 + FY26 full year", "title")
for i, y in enumerate(["Q1FY26", "Q4FY26", "Q1FY27", "FY26A"]):
    put(q, f"{get_column_letter(2+i)}3", y, "hdr")
put(q, "A4", "Source: Q1FY27 investor-presentation consolidated income statement (p.30) [29-Jul-2026]. Primary lines hardcoded as reported; NII / PPOP / PBT / PAT are live formulas off them (may show +/- Rs 1 Cr rounding).", "note")
qd = [
 ("Total Consolidated AUM", 6, [24754, 36623, 40112, 36623]),
 ("Interest Earned", 8, [806.4, 1094.2, 1322.9, 3727.7]),
 ("Interest Expense", 9, [394.0, 498.6, 586.5, 1729.8]),
 ("Net Interest Income", 10, None),
 ("Non-Interest Income", 11, [169.2, 248.1, 216.9, 859.7]),
 ("Net Total Income", 12, None),
 ("Operating Expenses", 13, [270.2, 416.8, 421.2, 1411.2]),
 ("Pre-Provisioning Operating Profit (PPOP)", 14, None),
 ("Total Provisions (ECL + write-offs)", 15, [81.5, 53.8, 62.2, 189.5]),
 ("Profit Before Tax", 16, None),
 ("Tax Expense", 17, [55.1, 90.3, 116.6, 308.3]),
 ("Profit After Tax", 18, None),
]
for lab, r, vals in qd:
    put(q, f"A{r}", lab, "lbl")
    if vals:
        row_vals(q, r, vals, "inp")
for c in ["B", "C", "D", "E"]:
    put(q, f"{c}10", f"={c}8-{c}9", "num")
    put(q, f"{c}12", f"={c}10+{c}11", "num")
    put(q, f"{c}14", f"={c}12-{c}13", "num")
    put(q, f"{c}16", f"={c}14-{c}15", "num")
    put(q, f"{c}18", f"={c}16-{c}17", "num")
put(q, "A20", "Ratios & Metrics (as reported)", "sec")
qr = [
 ("PAT (Rs Cr, reported)", 21, [174.9, 282.8, 353.4, 948.6]),
 ("Cost-to-Income Ratio (%)", 22, [0.465, 0.494, 0.442, 0.494]),
 ("NNPA (%)", 23, [0.010, 0.005, 0.006, 0.005]),
 ("RoAA (%, annualised)", 24, [0.032, 0.038, 0.041, 0.036]),
 ("RoAE (%, annualised)", 25, [0.130, 0.160, 0.191, 0.165]),
 ("Cost of Borrowings (%)", 26, [0.096, 0.094, 0.091, 0.095]),
 ("CRAR - CGCL standalone (%)", 27, [0.345, 0.258, 0.247, 0.258]),
 ("Debt / Equity (x, consolidated)", 28, [2.5, 3.3, 3.7, 3.3]),
]
for lab, r, vals in qr:
    put(q, f"A{r}", lab, "lbl")
    row_vals(q, r, vals, "inp")
put(q, "A30", "Q1FY27A: consolidated AUM Rs 40,112 Cr (+62% YoY, +10% QoQ); gold loan AUM Rs 19,179 Cr = 48% of AUM (+111% YoY); NII Rs 736 Cr (+79% YoY); PPOP Rs 532 Cr (+71% YoY); PAT Rs 353 Cr (+102% YoY); blended yield 17.0%, spread 7.8%; RoAE 19.1%, RoAA 4.1%. Q1FY26 / Q1FY27 lines are as reported in the Q1FY27 deck; the Q4FY26 column is reconstructed to tie to reported Q4FY26 PAT (Rs 283 Cr) and NII (Rs 596 Cr) - the deck's Q4FY26 detail extracts with garbled digits. [Q1FY27 PPT p.30 / call]", "note")

# =====================================================================
# RATIOS  (Rs Mn on this tab = Rs Cr x 10)
# =====================================================================
ra = wb.create_sheet("Ratios")
sheet_setup(ra)
put(ra, "A1", "CAPRI GLOBAL CAPITAL LIMITED - CONSOLIDATED RATIO ANALYSIS", "title")
put(ra, "A3", "CMP (Rs)", "lbl"); put(ra, "B3", 184.0, "inp")
put(ra, "A4", "UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10. Every other tab is in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected. CMP (B3) is a manual reference price (~Rs 184, market cap ~Rs 177bn / 96.2 Cr shares at FY26A close) - not in any filing; edit for a live quote.", "note")

put(ra, "A6", "Profit & Loss Account (Rs Mn)", "sec"); yhdr(ra, 6)
plmap = [
 ("Interest Income", 7, "PL!{c}5*10"),
 ("Finance Costs", 8, "PL!{c}7*10"),
 ("Net Interest Income", 9, "PL!{c}9*10"),
 ("Non-Interest & Other Income", 10, "PL!{c}23*10"),
 ("Total Income", 11, "PL!{c}62*10"),
 ("Total Operating Expenses (ex Finance Cost & Impairment)", 12, "PL!{c}34*10"),
 ("Pre-Provisioning Operating Profit (PPOP)", 13, "PL!{c}39*10"),
 ("Impairment (Provisions & Contingencies)", 14, "PL!{c}42*10"),
 ("Profit Before Tax", 15, "PL!{c}46*10"),
 ("Tax", 16, "PL!{c}52*10"),
 ("Profit After Tax (PAT)", 17, "PL!{c}55*10"),
]
for lab, r, f in plmap:
    put(ra, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ra, f"{c}{r}", f"=+{f.format(c=c)}", "num0")

put(ra, "A20", "Balance Sheet (Rs Mn)", "sec"); yhdr(ra, 20)
bsmap = [
 ("Equity Capital", 21, "BS!{c}6*10"),
 ("Reserves & Other Equity", 22, "BS!{c}8*10"),
 ("Net Worth", 23, "BS!{c}9*10"),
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
for lab, r, f in bsmap:
    put(ra, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ra, f"{c}{r}", f"=+{f.format(c=c)}", "num0")

put(ra, "A35", "Growth Matrix (%, YoY)", "sec"); yhdr(ra, 35)
gm = [("Interest Income", 36, 7), ("Net Interest Income", 37, 9), ("PPOP", 38, 13),
      ("PAT", 39, 17), ("Advances", 40, 28), ("Total Borrowings", 41, 24),
      ("Net Worth", 42, 23), ("Total Assets", 43, 32)]
for lab, r, src in gm:
    put(ra, f"A{r}", lab, "lbl")
    for ci, c in enumerate(COLS):
        if ci == 0:
            continue
        p = COLS[ci - 1]
        put(ra, f"{c}{r}", f'=IFERROR({c}{src}/{p}{src}-1,"n/m")', "pct")

put(ra, "A45", "Asset Quality", "sec"); yhdr(ra, 45)
aqm = [("Gross Stage 3 / GNPA (%)", 46, "'Asset Quality'!{c}28"),
       ("Net Stage 3 / NNPA (%)", 47, "'Asset Quality'!{c}29"),
       ("Provision Coverage Ratio, PCR (%)", 48, "'Asset Quality'!{c}30"),
       ("Credit Cost (%, of avg Gross Advances)", 49, "'Asset Quality'!{c}41"),
       ("ECL / Gross Advances (%)", 50, "'Asset Quality'!{c}23")]
for lab, r, f in aqm:
    put(ra, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ra, f"{c}{r}", f"=+{f.format(c=c)}", "pct")

put(ra, "A52", "Yields / Costs / Margins", "sec"); yhdr(ra, 52)
put(ra, "A53", "Yield on Advances (%, = Interest Income / Avg Net Advances)", "lbl")
put(ra, "A54", "Cost of Funds (%, = Finance Costs / Avg Total Borrowings)", "lbl")
put(ra, "A55", "Spread (%) = Yield - Cost of Funds", "lbl")
put(ra, "A56", "NIM (%) = NII / Average Interest Earning Assets", "lbl")
put(ra, "A57", "NIM (%) = NII / Average Total Assets", "lbl")
for ci, c in enumerate(COLS):
    p = COLS[ci - 1] if ci > 0 else c
    put(ra, f"{c}53", f"=+'Segment Profile'!{c}{SP_ROWS['yield_impl']}", "pct")
    put(ra, f"{c}54", f"=+'Segment Profile'!{c}{SP_ROWS['cof_impl']}", "pct")
    put(ra, f"{c}55", f"={c}53-{c}54", "pct")
    put(ra, f"{c}56", f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', "pct")
    put(ra, f"{c}57", f'=IFERROR({c}9/(AVERAGE(BS!{p}26,BS!{c}26)*10),"n/a")', "pct")

put(ra, "A59", "Other Operating Indicators", "sec"); yhdr(ra, 59)
put(ra, "A60", "Cost to Income Ratio (%, model)", "lbl")
put(ra, "A61", "Interest Income / Total Income (%)", "lbl")
put(ra, "A62", "Non-Interest Income / Total Income (%)", "lbl")
put(ra, "A63", "Debt-Equity Ratio (x)", "lbl")
put(ra, "A64", "Leverage (x) = Total Assets / Net Worth", "lbl")
for ci, c in enumerate(COLS):
    put(ra, f"{c}60", f"=+PL!{c}36", "pct")
    put(ra, f"{c}61", f"={c}7/{c}11", "pct")
    put(ra, f"{c}62", f"={c}10/{c}11", "pct")
    put(ra, f"{c}63", f"={c}24/{c}23", "xr")
    put(ra, f"{c}64", f"={c}32/{c}23", "xr")

put(ra, "A66", "Capital Adequacy (CGCL Standalone)", "sec"); yhdr(ra, 66)
put(ra, "A67", "CAR / CRAR (%)", "lbl"); put(ra, "A68", "Tier I (%)", "lbl")
for c in COLS:
    put(ra, f"{c}67", f"=+'Capital Adequacy'!{c}20", "pct")
    put(ra, f"{c}68", f"=+'Capital Adequacy'!{c}18", "pct")

put(ra, "A70", "Valuation Table", "sec"); yhdr(ra, 70)
for lab, r in [("Net Profit (Rs Mn)", 71), ("Shares in Issue (Mn)", 72), ("EPS (Rs)", 73),
   ("EPS Growth (%)", 74), ("PE (x)", 75), ("Book Value per Share (Rs)", 76), ("P/BV (x)", 77),
   ("Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares", 78), ("P/ABV (x)", 79),
   ("ROAA (%) = PAT / Average Total Assets", 80), ("ROAE (%) = PAT / Average Net Worth", 81),
   ("Dividend Per Share (Rs)", 82), ("Dividend Yield (%)", 83)]:
    put(ra, f"A{r}", lab, "lbl")
for ci, c in enumerate(COLS):
    p = COLS[ci - 1] if ci > 0 else c
    put(ra, f"{c}71", f"={c}17", "num0")
    put(ra, f"{c}72", f"=BS!{c}7*10", "num0")
    put(ra, f"{c}73", f"={c}71/{c}72", "num")
    put(ra, f"{c}74", f'=IFERROR({c}73/{p}73-1,"n/m")' if ci > 0 else '=IFERROR(B73/B73-1,"n/m")', "pct")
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
    put(ra, f"{c}82", f"=+PL!{c}71", "num")
    put(ra, f"{c}83", f'=IF(ISNUMBER($B$3),{c}82/$B$3,"n.m.")', "pct")
put(ra, "A84", "CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for the PE / P-BV / P-ABV / Dividend-Yield rows. 'Net Profit' (row 71) = consolidated PAT. EPS here (row 73) divides by period-end shares; audited Basic EPS FY26A Rs 10.15 was on the weighted-average count (Bain-style QIP shares issued Jun-2025), so model FY26A EPS (Rs 9.87 on 96.2 Cr closing shares) sits a touch below - the two converge from FY27E once the count is constant. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods.", "note")

put(ra, "A86", "Du Pont Decomposition (%, of Average Total Assets)", "sec"); yhdr(ra, 86)
for lab, r in [("Yield on Assets (Interest Income)", 87), ("Less: Cost of Funds", 88),
   ("Net Interest Margin", 89), ("Add: Non-Interest & Other Income", 90),
   ("Less: Operating Expenses", 91), ("Less: Impairment / Credit Cost", 92),
   ("PBT Margin", 93), ("Less: Tax", 94), ("ROAA", 95),
   ("Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth", 96),
   ("ROAE (%) = ROAA x Leverage", 97)]:
    put(ra, f"A{r}", lab, "lbl")
for ci, c in enumerate(COLS):
    p = COLS[ci - 1] if ci > 0 else c
    den   = f"AVERAGE({p}32,{c}32)" if ci > 0 else f"{c}32"
    dennw = f"AVERAGE({p}23,{c}23)" if ci > 0 else f"{c}23"
    put(ra, f"{c}87", f"={c}7/{den}", "pct")
    put(ra, f"{c}88", f"={c}8/{den}", "pct")
    put(ra, f"{c}89", f"={c}87-{c}88", "pct")
    put(ra, f"{c}90", f"={c}10/{den}", "pct")
    put(ra, f"{c}91", f"={c}12/{den}", "pct")
    put(ra, f"{c}92", f"={c}14/{den}", "pct")
    put(ra, f"{c}93", f"={c}89+{c}90-{c}91-{c}92", "pct")
    put(ra, f"{c}94", f"={c}16/{den}", "pct")
    put(ra, f"{c}95", f"={c}93-{c}94", "pct")
    put(ra, f"{c}96", f"={den}/{dennw}", "xr")
    put(ra, f"{c}97", f"={c}95*{c}96", "pct")
put(ra, "A99", "ROAA here (row 95) may differ slightly (rounding) from the Valuation Table ROAA (row 80). ROAE (row 97 = ROAA x Leverage) ties closely to the Valuation Table ROAE (row 81). All Du Pont lines are on average total assets.", "note")

put(ra, "A101", "Reference - Management Guidance (Q1FY27 Call, 29-Jul-2026) - NOT model inputs", "sec")
for i, (k, v) in enumerate([
 ("AUM / Growth", "~Rs 50,000 Cr FY27E; Rs 65,000 Cr by FY28 (>30% CAGR); PPT Rs 650 bn FY28 / Rs 1,250 bn+ FY31 at 28-30% CAGR"),
 ("Return targets (by FY28)", "RoAE 19-21%; RoAA 4.2-4.7%"),
 ("Gold loan", "Yield +50-75 bps from ~18.5%; gold to ~55% of AUM medium term; +400 branches FY27"),
 ("Spreads / Cost of funds", "Spreads stable 7.8-8.0% (8% if gold >52-53% of AUM); CoF stable through FY27"),
 ("Cost-to-Income", "44-45% over the next 12-18 months"),
 ("Capital / Leverage", "Post-QIP D/E 3.7x ('comfortable leverage' per mgmt; no ceiling stated); USD 1bn GMTN programme"),
]):
    put(ra, f"A{102+i}", k, "lbl"); put(ra, f"B{102+i}", v, "inpt")
put(ra, "A108", "This model's own FY27E-FY30E output (see Executive Summary): Total AUM growth ~38% easing to ~25%; NIM ~9.5-9.8%; cost-to-income easing toward ~44%; credit cost ~0.85-0.90%; RoAA ~4.3-4.6% and RoAE ~19-21% - i.e. reaching the management target band by FY27E-FY28E and holding. Source: [Q1FY27 earnings-call summary, 29-Jul-2026].", "note")

# =====================================================================
# EXECUTIVE SUMMARY  (place first)
# =====================================================================
ex = wb.create_sheet("Executive Summary")
sheet_setup(ex)
put(ex, "A1", "CAPRI GLOBAL CAPITAL LIMITED - CONSOLIDATED FINANCIAL MODEL - EXECUTIVE SUMMARY", "title")
put(ex, "A3", "An independently-built consolidated financial model for Capri Global Capital Limited (BSE: 531595 / NSE: CGCL), mirroring the structure and methodology of the companion Manappuram Finance and Northern Arc Capital models. Built from the FY2021-22 to FY2025-26 Annual Reports (consolidated Ind-AS), the Q1FY27 and Q4FY26 investor presentations and the Q1FY27 earnings-call summary - all local source PDFs. FY23A-FY26A audited actuals; FY27E-FY30E forecast.", "note")

put(ex, "A5", "1. Key Guidance & Strategic Snapshot (source: Q1FY27 Call / PPT, 29-Jul-2026)", "sec")
put(ex, "B6", "Current Status (Q1FY27A / FY26A)", "lblb")
snap = [
 ("Total Consolidated AUM (Q1FY27A) / Growth Guidance", "Rs 40,112 Cr (+62% YoY) / ~Rs 50,000 Cr FY27E, Rs 65,000 Cr FY28"),
 ("Gold Loan AUM (Q1FY27A) / Medium-term mix", "Rs 19,179 Cr = 48% of AUM (+111% YoY) / target ~55%"),
 ("Blended Yield / Spread (Q1FY27A)", "17.0% / 7.8% (spread guided 7.8-8.0%)"),
 ("Cost of Borrowings (Q1FY27A)", "9.1% (stable for rest of FY27)"),
 ("Cost-to-Income (Q1FY27A) / Guidance", "44.2% / 44-45% over 12-18 months"),
 ("GNPA / NNPA (Q1FY27A)", "1.1% / 0.6%; 100% secured book"),
 ("CRAR - CGCL standalone (Q1FY27A) / D/E", "24.7% / 3.7x"),
 ("RoAA / RoAE (Q1FY27A) / Target by FY28", "4.1% / 19.1% -- target RoAA 4.2-4.7%, RoAE 19-21%"),
 ("Capital raise", "Rs 20bn QIP completed Jun-2025 (13.65 Cr shares at Rs 146.50); USD 1bn GMTN set up"),
 ("Segments", "Gold, MSME (incl Micro-LAP), Housing (CGHFL), Construction Finance + fee businesses (car-loan distribution, insurance)"),
 ("Dividend", "Rs 0.20/share FY26A (~2% payout)"),
]
for i, (k, v) in enumerate(snap):
    put(ex, f"A{7+i}", k, "lbl"); put(ex, f"B{7+i}", v, "inpt")

put(ex, "A19", "2. This Model's Output Summary (live-linked)", "sec")
for i, y in enumerate(YRS):
    put(ex, f"{get_column_letter(2+i)}20", y, "hdr")
outrows = [
 ("Total Income (Rs Cr)", "PL!{c}62"),
 ("PPOP (Rs Cr)", "PL!{c}39"),
 ("PAT (Rs Cr)", "PL!{c}55"),
 ("Net Worth (Rs Cr)", "BS!{c}9"),
 ("Total Assets (Rs Cr)", "BS!{c}26"),
 ("Net Advances (Rs Cr)", "BS!{c}21"),
 ("Total AUM (Rs Cr)", "'Segment Profile'!{c}10"),
 ("ROAE / ROE (%)", "Ratios!{c}81"),
 ("ROAA / ROA (%)", "Ratios!{c}80"),
 ("NIM (%, of avg IEA)", "Ratios!{c}56"),
 ("Cost-to-Income (%)", "PL!{c}36"),
 ("GNPA (%)", "'Asset Quality'!{c}28"),
 ("CRAR (%)", "'Capital Adequacy'!{c}20"),
 ("EPS (Rs)", "Ratios!{c}73"),
]
for j, (lab, f) in enumerate(outrows):
    r = 21 + j
    put(ex, f"A{r}", lab, "lbl")
    for c in COLS:
        put(ex, f"{c}{r}", f"=+{f.format(c=c)}", "pct" if "%" in lab else "num")
rmap = 37
put(ex, f"A{rmap}", "3. Tab Map", "sec")
tabs = [
 ("Ratios", "Full ratio suite - P&L / BS in Rs Mn, growth matrix, asset quality, yields / margins, Du Pont, valuation table (enter CMP), management-guidance reference block."),
 ("Segment Profile", "5-segment AUM mix (MSME / Gold / Housing / Construction / Others), modelled effective yields & 2-instrument cost-of-funds builds (the LIVE drivers of PL Interest Income / Finance Costs)."),
 ("PL", "Full consolidated Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; fee-income detail; per-share & dividend blocks."),
 ("BS", "Consolidated balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year); borrowing-mix memo."),
 ("Disbursement-AUM", "Total AUM build (on-book + co-lending / DA), AUM & segment history FY22-FY26, disbursement memo, Q1FY27 reference."),
 ("Quarterly", "Q1FY26 / Q4FY26 / Q1FY27 consolidated trend (+ FY26 full year) from the result deck."),
 ("Asset Quality", "Consolidated Stage 1/2/3 gross + ECL build anchored to the Q1FY27 PPT asset-quality table; GNPA / NNPA / PCR; credit-cost cross-check."),
 ("Capital Adequacy", "CGCL standalone Tier I / Tier II / RWA / CRAR roll-forward (the reported headline); consolidated D/E and Q1FY27 reference."),
]
for i, (k, v) in enumerate(tabs):
    put(ex, f"A{rmap+1+i}", k, "lblb"); put(ex, f"B{rmap+1+i}", v, "note")
rfoot = rmap + 1 + len(tabs) + 1
put(ex, f"A{rfoot}", "Built from local source PDFs only. FY23A-FY26A are hardcoded audited consolidated actuals; every FY27E-FY30E driver is either (a) anchored to explicit Q1FY27 management guidance, (b) calibrated to Capri's own historical ratios, or (c) a clearly-flagged modelled judgement. BS CHECK ties to 0.00 for all forecast years. KEY JUDGEMENT FLAGS: (1) FY26A was a step-change year - the gold book grew +111% (mostly late, on the gold-price surge) and PAT nearly doubled; segment effective yields are MODELLED (CGCL discloses none) and calibrated to reproduce audited interest income, so they read below headline segment yields (off-book co-lending + average-balance timing). (2) Cost-of-funds per instrument is modelled and calibrated to audited finance costs. (3) Capital Adequacy maps a consolidated-net-worth Tier-I proxy onto modelled RWA and is calibrated to the reported CGCL-standalone CRAR (flagged simplification; CGHFL is separately capitalised). (4) Model EPS is on period-end shares and differs from audited weighted-average basic EPS in FY26A (QIP shares issued Jun-2025). Open once in Excel to confirm a clean recalculation before external use.", "note")

ORDER = ["Executive Summary", "Ratios", "Segment Profile", "PL", "BS",
         "Disbursement-AUM", "Quarterly", "Asset Quality", "Capital Adequacy"]
wb._sheets.sort(key=lambda ws: ORDER.index(ws.title))
wb.active = 0

os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print("saved:", OUT)
print("sheets:", wb.sheetnames)
