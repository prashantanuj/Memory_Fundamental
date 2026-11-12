# -*- coding: utf-8 -*-
"""
Builds "Muthoot Finance - Financial Model.xlsx"
Mirrors the structure / mechanics of the companion Northern Arc Capital,
Manappuram Finance and Sundaram Finance models (9 tabs: Executive Summary,
Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality,
Capital Adequacy), adapted to Muthoot Finance Ltd's actual STANDALONE
disclosure set (a single-segment gold-loan NBFC-Upper Layer).
Real data: MUTHOOT_Financial_Data_Extract.md (this folder).
FY23A-FY26A audited (standalone Ind-AS) + FY27E-FY30E forecast. Rs Crore on
every tab EXCEPT 'Ratios' (Rs Million = Cr x 10).  Muthoot reports natively in
Rs Million; every hardcode below is already restated to Rs Crore (Mn / 10).
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP
typed into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Muthoot Finance - Financial Model.xlsx"

EXISTING_CMP = None
try:
    _prev = openpyxl.load_workbook(OUTFILE, data_only=False)
    if 'Ratios' in _prev.sheetnames:
        _v = _prev['Ratios']['B3'].value
        if isinstance(_v, (int, float)):
            EXISTING_CMP = _v
    _prev.close()
except Exception:
    pass

wb = openpyxl.Workbook()
wb.remove(wb.active)

# ---------- styling (matches the reference models) ----------
NAVY = "1F4E78"; BLUE_INPUT = "0000FF"; RED_CHECK = "C00000"
NUMFMT = '#,##0.00;(#,##0.00);"-"'
NUMFMT0 = '#,##0;(#,##0);"-"'
PCTFMT = '0.00%'
XRAT = '0.00"x"'
fill_hdr = PatternFill("solid", fgColor=NAVY)

def f_title():   return Font(name="Arial", size=14, bold=True, color=NAVY)
def f_section(): return Font(name="Arial", size=12, bold=True, color=NAVY)
def f_yearhdr(): return Font(name="Arial", size=10, bold=True, color="FFFFFF")
def f_input():   return Font(name="Arial", size=10, bold=False, color=BLUE_INPUT)
def f_formula(bold=False): return Font(name="Arial", size=10, bold=bold, color="000000")
def f_check():   return Font(name="Arial", size=10, bold=True, color=RED_CHECK)
def f_note():    return Font(name="Arial", size=9, italic=True, color="595959")

def new_sheet(name):
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 52
    ws.sheet_view.showGridLines = False
    return ws
def set_title(ws, text): ws['A1'] = text; ws['A1'].font = f_title()
def set_years(ws, row, cols, labels):
    for c, lab in zip(cols, labels):
        cell = ws[f'{c}{row}']; cell.value = lab; cell.font = f_yearhdr()
        cell.fill = fill_hdr; cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[c].width = 13
def section(ws, row, text): ws[f'A{row}'] = text; ws[f'A{row}'].font = f_section()
def label(ws, row, text, bold=False): ws[f'A{row}'] = text; ws[f'A{row}'].font = f_formula(bold=bold)
def note(ws, row, text): ws[f'A{row}'] = text; ws[f'A{row}'].font = f_note()
def put(ws, cell, value, kind='input', numfmt=NUMFMT, bold=False):
    c = ws[cell]; c.value = value
    if kind == 'input': c.font = f_input()
    elif kind == 'formula': c.font = f_formula(bold=bold)
    elif kind == 'check': c.font = f_check()
    c.number_format = numfmt

HIST = ['B', 'C', 'D', 'E']              # FY23A FY24A FY25A FY26A
FCST = ['F', 'G', 'H', 'I']              # FY27E..FY30E
ALLC = HIST + FCST
YH = ['FY23A', 'FY24A', 'FY25A', 'FY26A']
YF = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
YALL = YH + YF

def prev_col(c):
    i = ALLC.index(c)
    return c if i == 0 else ALLC[i - 1]

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Million to Rs Crore (Muthoot reports in Rs Mn). Line SEQUENCE follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT -> Tax -> PAT). FY23A-FY26A hardcoded audited actuals [AR24 p.183; AR26 p.132; Q4FY26 Result p.26]; FY27E-FY30E every sub-line individually driven. Muthoot is a SINGLE-SEGMENT gold-loan NBFC - no segment P&L to build. NOTE: FY26A was an extraordinary year - reported gold-loan yield ~20.1% (FY25 ~18.5%) on a gold-price surge (Rs 8,167 -> Rs 13,441 /gm), large NPA recoveries / roll-overs ahead of the new regulatory regime, ARC receipts and top-up/bounce charges; management calls it "a windfall, one-time" and guides steady-state yield 18.0-18.5% (Q1FY27 already 17.93%).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Net Gain on Fair Value Changes')
label(ws, 14, 'Net Gain on FV Changes Growth (%, YoY) - drives row 13')
label(ws, 15, 'Service Charges (gold-loan documentation / valuation / processing)')
label(ws, 16, 'Service Charges Growth (%, YoY) - drives row 15')
label(ws, 17, 'Dividend Income (from subsidiaries)')
label(ws, 18, 'Dividend Income Growth (%, YoY) - drives row 17')
label(ws, 19, 'Sale of Services + Other Income')
label(ws, 20, 'Sale of Services + Other Income Rate (%, of PRIOR-period Total Assets) - drives row 19')
label(ws, 21, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 22, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 24, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 25, 'Net Revenue Growth (%, YoY)')

section(ws, 27, '3. Operating Expenses')
label(ws, 28, 'Employee Benefits Expense (incl. Director Remuneration)')
label(ws, 29, 'Other Expenses (administrative, IT, advertisement, security, rent)')
label(ws, 30, 'Depreciation & Amortisation')
label(ws, 31, 'Total Operating Expenses', bold=True)
label(ws, 32, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 33, 'Cost to Income Ratio (%) = Total Opex / Net Revenue')
label(ws, 34, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 36, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 37, 'PPOP Growth (%, YoY)')

label(ws, 39, 'Impairment / Provisions on Financial Instruments (Credit Cost)')
label(ws, 40, 'Impairment Growth (%, YoY)')
label(ws, 41, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 43, 'Profit Before Tax (PBT)', bold=True)
label(ws, 44, 'PBT Growth (%, YoY)')

section(ws, 46, 'Tax')
label(ws, 47, 'Current Tax')
label(ws, 48, 'Deferred Tax')
label(ws, 49, 'Taxes relating to Prior Years')
label(ws, 50, 'Total Tax Expense', bold=True)
label(ws, 51, 'Effective Tax Rate (%)')

label(ws, 53, 'Profit After Tax (PAT)', bold=True)
label(ws, 54, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr = audited Rs Mn / 10) ----
hist_ii  = [10368.611, 12447.566, 16877.014, 27066.475]
hist_fc  = [3699.140, 4654.762, 6428.839, 9941.005]
hist_fv  = [67.270, 82.087, 100.213, 265.446]
hist_svc = [67.521, 89.394, 109.908, 207.715]
hist_div = [2.377, 7.074, 4.741, 5.650]
hist_sos = [37.969, 67.923, 43.264, 54.587]     # Sale of services + Other income
hist_emp = [1199.441, 1386.916, 1566.552, 1966.831]
hist_oth = [859.900, 940.187, 1246.359, 1489.469]
hist_dep = [58.314, 65.625, 76.855, 87.228]
hist_imp = [60.527, 197.771, 745.935, 469.849]
hist_ct  = [1206.987, 1410.962, 1880.730, 3575.127]
hist_dt  = [-5.847, -11.844, 1.949, -92.751]
hist_pt  = [-8.245, 0.0, -12.831, 29.036]
for c, v in zip(HIST, hist_ii): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fv): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_svc): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_div): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_sos): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oth): put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}39', v)
for c, v in zip(HIST, hist_ct): put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_dt): put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_pt): put(ws, f'{c}49', v)

# subtotals / ratios for every column
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}21', f'={c}13+{c}15+{c}17+{c}19', 'formula', bold=True)
    put(ws, f'{c}24', f'={c}9+{c}21', 'formula', bold=True)
    put(ws, f'{c}31', f'=SUM({c}28:{c}30)', 'formula', bold=True)
    put(ws, f'{c}36', f'={c}24-{c}31', 'formula', bold=True)
    put(ws, f'{c}43', f'={c}36-{c}39', 'formula', bold=True)
    put(ws, f'{c}50', f'={c}47+{c}48+{c}49', 'formula', bold=True)
    put(ws, f'{c}53', f'={c}43-{c}50', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/{p}21-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}24/{p}24-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}31/{p}31-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}37', f'=IFERROR({c}36/{p}36-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}40', f'=IFERROR({c}39/{p}39-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'=IFERROR({c}43/{p}43-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'=IFERROR({c}53/{p}53-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}31/{c}24,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}31/AVERAGE(BS!{p}21,BS!{c}21),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', f'=IFERROR({c}50/{c}43,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied driver rows (C,D,E) - computed OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 56, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield and instrument-cost-of-funds builds (Sections 2 & 3 there) - the LIVE drivers. FY24A-26A columns on rows 14/16/18/20 show the historical IMPLIED rate as a computed OUTPUT (FY23A/col B blank - no FY22A base in this model). Muthoot has NO exceptional items and NO public deposits. Effective tax rate FY26A 25.7% - forecast held at 25.5% (~ the 25.17% statutory rate).')

section(ws, 58, 'Memo: Audited Gross Totals')
label(ws, 59, 'Total Revenue from Operations (memo, audited Ind-AS)')
label(ws, 60, 'Total Income (memo, audited Ind-AS)')
hist_trevops = [10514.849, 12635.008, 17099.093, 27558.249]
hist_totinc  = [10543.748, 12694.044, 17135.140, 27599.873]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}59', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}60', v)
for c in FCST:
    put(ws, f'{c}59', f'={c}5+{c}13+{c}15+{c}17+{c}19', 'formula')
    put(ws, f'{c}60', f'={c}59', 'formula')
note(ws, 61, 'Rows 59/60 are the audited Ind-AS "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). For FY27E-30E rows 59 and 60 collapse to the same figure (the full revenue base); nothing downstream keys off row 59 - the Ratios tab uses row 60.')

section(ws, 63, 'Dividend Data (FY2023A-26A audited)')
label(ws, 64, 'Equity Dividend for the Year (Rs Cr)')
label(ws, 65, 'Payout Ratio (%, of PAT)')
label(ws, 66, 'Dividend Per Share (Rs)')
hist_divp = [883.2, 963.5, 1043.8, 1204.0]
for c, v in zip(HIST, hist_divp): put(ws, f'{c}64', v)
for c in ALLC:
    put(ws, f'{c}65', f'=IFERROR({c}64/{c}53,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f'=IFERROR({c}64/BS!{c}7,"n/m")', 'formula')
    if c in FCST:
        put(ws, f'{c}64', f'=BS!{c}49*{c}53', 'formula')
note(ws, 67, 'Dividend per share on Rs 10 FV: FY23 Rs 22 / FY24 Rs 24 / FY25 Rs 26 / FY26 Rs 30 (a single interim, declared 10-Apr-2026) [Q1FY26 PPT p.28; Q4FY26 PPT p.8]. Payout ratio fell to ~12% in FY26 as PAT nearly doubled. FY27E-30E modelled at an 18-20% payout (BS tab row 49). Cash-flow "dividend paid" differs from the declared amount for the year due to timing.')

section(ws, 69, 'Per-Share Data (linked from BS)')
label(ws, 70, 'Shares Outstanding (Cr)')
label(ws, 71, 'EPS (Rs)')
for c in ALLC:
    put(ws, f'{c}70', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}71', f'={c}53/{c}70', 'formula')

section(ws, 73, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 74, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 75, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 76, 'Total Opex Envelope = Employee+Other+Dep (%, of PRIOR-period Total Assets)')
label(ws, 77, 'Credit Cost / Impairment (%, of Average Gross Advances)')
label(ws, 78, 'Effective Tax Rate (%, of PBT)')
label(ws, 79, 'Net Gain on FV Changes Growth (%, YoY)')
label(ws, 80, 'Service Charges Growth (%, YoY)')
label(ws, 81, 'Dividend Income Growth (%, YoY)')
label(ws, 82, 'Sale of Services + Other Income (%, of PRIOR-period Total Assets)')
emp_rate  = [0.0150, 0.0145, 0.0140, 0.0138]
dep_rate  = [0.18, 0.18, 0.17, 0.17]
env_rate  = [0.0290, 0.0280, 0.0272, 0.0265]
cc_rate   = [0.0040, 0.0040, 0.0038, 0.0035]
tax_rate  = [0.2550, 0.2550, 0.2550, 0.2550]
fv_g      = [0.05, 0.05, 0.05, 0.05]
svc_g     = [0.15, 0.13, 0.12, 0.11]
div_g     = [0.05, 0.05, 0.05, 0.05]
sos_r     = [0.0005, 0.0005, 0.0005, 0.0005]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}74', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, env_rate): put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):  put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, svc_g): put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, sos_r): put(ws, f'{c}82', v, numfmt=PCTFMT)
note(ws, 84, 'All FY27E-30E drivers are MODELLED and calibrated to Muthoot\'s own FY24A-26A history plus Q1FY27 management commentary (no numeric profit guidance is given): Employee cost ~1.50% of prior assets easing on operating leverage (staff ~31,600, +~500-600 group branches guided for FY27); Depreciation ~18% of prior Fixed Assets; Opex envelope 2.90% -> 2.65% of prior assets keeps Cost-to-Income in the ~20-23% band (FY26A ~20%, down from ~31% FY23A on the AUM doubling) - "Other Expenses" (row 29) is the residual inside the envelope. Credit Cost 0.35-0.40% of average gross advances - ABOVE management\'s "gross loss ~0.05%" because the ECL stock still builds with the book; FY26A credit cost was 0.35% and FY25A 0.75% (the FY25 figure carried a Rs 323 Cr RBI-divergence ECL overlay, see Asset Quality Section 6). Tax rate 25.5%.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, summarised to model lines (restated Rs Mn -> Rs Cr). FY23A-FY26A hardcoded [AR24 p.182; AR26 p.130; Q4FY26 Result p.27]; each historical column ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 23) = exactly 0.00 every forecast year. Muthoot standalone carries NO public deposits - "Borrowings" is entirely wholesale (NCDs + bank loans + USD Senior Secured Notes + CP + sub-debt).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs 10 FV)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Bank & Other + Subordinated + Lease Liability)')
label(ws, 12, 'Other Liabilities & Provisions')
label(ws, 13, 'Total Liabilities & Equity', bold=True)
hist_esc = [401.448, 401.462, 401.464, 401.468]
hist_sh  = [40.1448, 40.1462, 40.1464, 40.1468]
hist_oe  = [20660.480, 23888.827, 28036.060, 37340.977]
hist_bor = [49734.307, 58783.078, 89820.133, 138443.363]
hist_olp = [1823.579, 1955.054, 2991.191, 3758.741]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oe): put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_bor): put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}12', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}9+{c}11+{c}12', 'formula', bold=True)

section(ws, 15, 'Assets')
label(ws, 16, 'Loans (Net Advances)')
label(ws, 17, 'Investments')
label(ws, 18, 'Fixed Assets (PP&E + CWIP + Right-of-Use + Intangibles)')
label(ws, 19, 'Other Assets (Derivative asset + Receivables + Other fin. + Deferred tax + Other non-fin.)')
label(ws, 20, 'Cash & Bank Balances (balancing item)')
label(ws, 21, 'Total Assets', bold=True)
hist_loan = [64264.880, 77001.449, 108680.972, 161602.140]
hist_inv  = [1316.859, 2268.327, 4499.082, 3854.639]
hist_fa   = [339.196, 438.397, 492.473, 524.384]
hist_oa   = [237.683, 274.388, 385.073, 2256.752]
hist_cash = [6461.196, 5045.860, 7191.248, 11706.634]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_inv): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fa): put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_oa): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}20', v)
for c in ALLC:
    put(ws, f'{c}21', f'=SUM({c}16:{c}20)', 'formula', bold=True)
label(ws, 22, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 23, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}16+{c}17', 'formula')
    put(ws, f'{c}23', f'={c}21-{c}13', 'check', numfmt=NUMFMT0)
note(ws, 24, 'Summary lines aggregate the audited sub-items: Borrowings = Debt securities (listed NCDs) + Borrowings other than debt securities (bank term loans + USD Senior Secured Notes + commercial paper + director loans) + Subordinated liabilities + Lease liability; Other Liabilities & Provisions = trade/other payables + other financial liabilities + provisions + current-tax & other non-financial liabilities + derivative liability; Fixed Assets = PP&E + capital WIP + right-of-use assets + intangibles; Other Assets = derivative financial-instrument asset (Rs 1,754.9 Cr FY26A - FX/CCS MTM on the USD notes; nil earlier) + trade receivables + other financial assets + deferred-tax asset + other non-financial assets. Each FY23A-26A column ties to reported Total Assets to the rupee. FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 26, 'Memo: Borrowing Mix by Instrument (%, of principal borrowings) - FY26A (Mar-26)')
label(ws, 27, 'Secured NCDs (Listed) %')
label(ws, 28, 'Bank & FI Borrowings %')
label(ws, 29, 'ECB / USD Senior Secured Notes %')
label(ws, 30, 'Commercial Paper %')
label(ws, 31, 'Subordinated Debt + Director Loans %')
put(ws, 'E27', 0.260, numfmt=PCTFMT); put(ws, 'E28', 0.490, numfmt=PCTFMT)
put(ws, 'E29', 0.188, numfmt=PCTFMT); put(ws, 'E30', 0.053, numfmt=PCTFMT)
put(ws, 'E31', 0.009, numfmt=PCTFMT)
note(ws, 32, 'Mar-26 principal borrowings ~Rs 1,38,517 Cr [Q4FY26 PPT p.32]: Secured listed NCDs Rs 36,072 Cr, Bank/FI borrowings Rs 67,713 Cr, USD Senior Secured Notes Rs 26,080 Cr (Muthoot re-entered the dollar market in FY25/26 - it was NIL at Mar-24 after redeeming the 2019 bond), Commercial Paper Rs 7,395 Cr, Subordinated debt Rs 300 Cr (one Rs 300 Cr 10-yr issue Jan-2026 at 8.70%, Tier-II eligible) + director loans Rs 957 Cr. Held at the FY26A mix for FY27E-30E on the Segment Profile tab (the live Finance-Cost driver).')

section(ws, 34, 'Memo: Credit Ratings (Q4FY26)')
label(ws, 35, 'Domestic Long-Term (NCDs / Bank Loans / Sub-debt)')
label(ws, 36, 'Domestic Short-Term (Commercial Paper)')
label(ws, 37, 'International Long-Term')
ws['E35'] = 'CRISIL AA+/Stable ; ICRA AA+ (Stable)'
ws['E36'] = 'CRISIL A1+ ; ICRA A1+'
ws['E37'] = "Moody's Ba1 (Stable) ; Fitch BB+ (Stable) ; S&P BB+/Stable"
for r in (35, 36, 37): ws[f'E{r}'].font = f_input()
note(ws, 38, 'Domestic long-term "AA+"/Stable from both CRISIL and ICRA. Management is engaging the agencies on a possible upgrade (Q1FY27 call) - not committed. The "AA+" (one notch below AAA) is the main structural gap vs a AAA peer like Sundaram Finance and keeps Muthoot\'s cost of funds ~40-60 bp higher than it would otherwise be.')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'CMP (Rs)')
label(ws, 42, 'BSE / NSE Scrip Code')
put(ws, 'E41', 'n/a - not disclosed in filings', numfmt='General'); ws['E41'].font = f_input()
ws['E42'] = 'BSE 533398 / NSE MUTHOOTFIN'; ws['E42'].font = f_input()
note(ws, 43, 'No CMP is carried in any source filing. The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV, dividend yield. Market-cap reference from the Q1FY27 call: ~Rs 1.25 trillion (Aug-2026).')

section(ws, 45, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 46, 'Net Advances Growth Rate (%, YoY)')
label(ws, 47, 'Borrowings / Net Advances Multiple (x)')
label(ws, 48, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 49, 'Dividend Payout Ratio (%)')
label(ws, 50, 'Investments (% of Total Borrowings)')
label(ws, 51, 'Other Assets (% of Net Advances)')
label(ws, 52, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 54, 'Face Value (Rs)')
put(ws, 'B54', 10)
loan_g   = [0.18, 0.15, 0.13, 0.12]
bor_mult = [0.87, 0.88, 0.88, 0.89]
olp_pct  = [0.023, 0.023, 0.023, 0.023]
div_pay  = [0.18, 0.20, 0.22, 0.25]
inv_pct  = [0.028, 0.028, 0.028, 0.028]
oa_pct   = [0.010, 0.009, 0.008, 0.008]
fa_g     = [0.12, 0.12, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}46', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}47', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_pay):  put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}52', v, numfmt=PCTFMT)
note(ws, 56, 'Net Advances growth: FY26A actual +48.7% (BS Loans 1,08,681 -> 1,61,602; loan AUM +49.9%) on the gold-price surge + volume. Management guides ~15% AUM growth for FY27 off the March-26 base, "to be revised after H1FY27". Modelled 18% (H1 momentum) tapering to 12%. Borrowings / Net Advances multiple: FY26A actual 0.86x - lifted to ~0.87-0.89x as leverage normalises toward ~4x Debt/Equity (FY26A 3.67x, Q1FY27A 3.83x). Investments ~2.8% of borrowings (a lean liquidity book - Muthoot holds cash, not securities). Other Liabilities anchored to the FY26A ratio of Net Advances; Other Assets normalised DOWN from the FY26A 1.4% (which was inflated by the Rs 1,755 Cr derivative asset) to ~0.8-1.0%. Fixed Assets: +10-12%/yr capex net of depreciation. Cash & Bank is the balancing plug (FY26A 6.5% of assets) and stays comfortably positive (~4-7% of assets) across the forecast.')

# forecast BS formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$54', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}53-PL!{c}64', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}46)', 'formula')
    put(ws, f'{c}11', f'={c}47*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}48*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}50*{c}11', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}52)-PL!{c}30', 'formula')
    put(ws, f'{c}19', f'={c}51*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'GOLD-LOAN YIELD & FUNDING PROFILE (Muthoot reports ONE segment - "financing" - under Ind AS 108; asset-class detail is company MIS)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Loan Book Composition & Gold Holding (company MIS / investor deck)')
label(ws, 5, 'Gold Loan AUM (Rs Cr, period-end)')
label(ws, 6, 'Other Loans - digital PL / BL pilot (Rs Cr, period-end)')
label(ws, 7, 'Standalone Loan AUM (Rs Cr, period-end)', bold=True)
label(ws, 8, 'Gold held as security (tonnes)')
label(ws, 9, 'Gold price (Rs / gm, period-end)')
label(ws, 10, 'Loan AUM / BS Net Advances (%, memo tie)')
gold_aum = [60172, 71003, 102956, 154084]
oth_loans = [3038, 4824, 5692, 8742]
tot_aum  = [63210, 75827, 108648, 162826]
tonnes   = [187, 199, 208, 196]
price_gm = [None, None, 8167, 13441]
for c, v in zip(HIST, gold_aum): put(ws, f'{c}5', v, numfmt=NUMFMT0)
for c, v in zip(HIST, oth_loans): put(ws, f'{c}6', v, numfmt=NUMFMT0)
for c, v in zip(HIST, tot_aum): put(ws, f'{c}7', v, numfmt=NUMFMT0, kind='formula', bold=True)
for c, v in zip(HIST, tonnes): put(ws, f'{c}8', v, numfmt=NUMFMT0)
for c, v in zip(HIST, price_gm):
    if v is not None: put(ws, f'{c}9', v, numfmt=NUMFMT0)
for c in HIST:
    put(ws, f'{c}10', f'=IFERROR({c}7/BS!{c}16,"n/a")', 'formula', numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f"=+'Disbursement-AUM'!{ {'F':'C','G':'D','H':'E','I':'F'}[c] }7", 'formula', numfmt=NUMFMT0, bold=True)
note(ws, 12, 'FY23A/FY24A gold-loan-AUM & tonnage are approximate (deck-chart reads / AR24 "18% YoY gold-loan-AUM growth to ~Rs 71,003 Cr"); FY25A/FY26A are as disclosed [Q4FY26 PPT p.19-20, p.27-29; AR26 p.26-27]. Note the tonnage FELL FY25->FY26 (208 -> 196 t) while gold-loan AUM rose 50% - the book grew on a higher gold price + wider customer acceptance, not more pledged metal. ~95% of the standalone book is gold loans; the small "Other Loans" line is a digital personal-/business-loan pilot. Forecast Loan AUM is on the Disbursement-AUM tab (row 7 links back from there).')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
yld = [0.1762, 0.1818, 0.2003, 0.1825, 0.1800, 0.1800, 0.1790]   # C..I
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}16', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}15', f'=AVERAGE(BS!{p}16,BS!{c}16)', 'formula')
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula', bold=True)
    put(ws, f'{c}18', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}18,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 21, 'The blended yield on AVERAGE net advances is calibrated so that yield x average book reproduces audited Interest Income: FY24A build 100.0%, FY25A 100.0%, FY26A 100.0% (row 19 shows the tie). The implied yields - 17.6% (FY24A) / 18.2% (FY25A) / 20.0% (FY26A) - are a genuine, useful series: the ~180bp jump into FY26A is the "windfall" (gold-price surge letting NPA accounts be recovered / rolled at full interest, ARC receipts, top-up & bounce charges). The total Interest Income line also carries a little interest on the investment / bank-deposit book (~Rs 250-450 Cr) - folded into this single blended yield rather than modelled separately (loans are ~98% of interest-earning assets). FY23A/col B blank - no FY22A average base. FY27E-30E held at 18.25% -> 17.90% (management steady-state guidance 18.0-18.5%; Q1FY27A already 17.93%). This Model Interest Income (row 17) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Secured NCDs (Listed) - average balance (Rs Cr)')
label(ws, 25, 'Bank & FI Borrowings - average balance')
label(ws, 26, 'ECB / USD Senior Secured Notes - average balance')
label(ws, 27, 'Commercial Paper - average balance')
label(ws, 28, 'Subordinated Debt + Director Loans - average balance')
label(ws, 29, 'Total Average Borrowings (check)', bold=True)
label(ws, 31, 'Cost of Funds - NCDs (%)')
label(ws, 32, 'Cost of Funds - Bank & FI Borrowings (%)')
label(ws, 33, 'Cost of Funds - ECB / Senior Secured Notes (%, all-in incl. hedge)')
label(ws, 34, 'Cost of Funds - Commercial Paper (%)')
label(ws, 35, 'Cost of Funds - Subordinated + Director Loans (%)')
label(ws, 36, 'Blended Cost of Funds (%, memo, weighted by mix)')
label(ws, 38, 'Interest Expense - NCDs (Rs Cr)')
label(ws, 39, 'Interest Expense - Bank & FI Borrowings (Rs Cr)')
label(ws, 40, 'Interest Expense - ECB / Senior Secured Notes (Rs Cr)')
label(ws, 41, 'Interest Expense - Commercial Paper (Rs Cr)')
label(ws, 42, 'Interest Expense - Subordinated + Director Loans (Rs Cr)')
label(ws, 43, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 44, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 45, 'Memo: Model / Audited ratio (%)')
label(ws, 47, '4. Instrument Mix (%, of Total Borrowings)')
label(ws, 48, 'Secured NCDs (Listed) %')
label(ws, 49, 'Bank & FI Borrowings %')
label(ws, 50, 'ECB / USD Senior Secured Notes %')
label(ws, 51, 'Commercial Paper %')
label(ws, 52, 'Subordinated Debt + Director Loans %')
mix_ncd = [0.2762, 0.2785, 0.262, 0.260]
mix_bk  = [0.5954, 0.6302, 0.530, 0.490]
mix_ecb = [0.0908, 0.0000, 0.133, 0.188]
mix_cp  = [0.0232, 0.0785, 0.069, 0.053]
mix_so  = [0.0143, 0.0128, 0.006, 0.009]
for c, v in zip(HIST, mix_ncd): put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_bk):  put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_ecb): put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_cp):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_so):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}48', '=$E$48', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', '=$E$49', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}50', '=$E$50', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', '=$E$51', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', '=$E$52', 'formula', numfmt=PCTFMT)
cof_ncd = [0.0892, 0.0920, 0.0905, 0.0900, 0.0895, 0.0895, 0.0890]
cof_bk  = [0.0861, 0.0855, 0.0860, 0.0855, 0.0850, 0.0850, 0.0845]
cof_ecb = [0.0850, 0.0860, 0.0887, 0.0875, 0.0870, 0.0870, 0.0865]
cof_cp  = [0.0700, 0.0730, 0.0745, 0.0740, 0.0735, 0.0735, 0.0730]
cof_so  = [0.0950, 0.0950, 0.0900, 0.0895, 0.0890, 0.0890, 0.0885]
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ncd): put(ws, f'{c}31', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_bk):  put(ws, f'{c}32', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ecb): put(ws, f'{c}33', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_cp):  put(ws, f'{c}34', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_so):  put(ws, f'{c}35', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}24', f'={c}48*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}25', f'={c}49*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}26', f'={c}50*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}27', f'={c}51*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}28', f'={c}52*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}29', f'=SUM({c}24:{c}28)', 'formula', bold=True)
    put(ws, f'{c}36', f'={c}31*{c}48+{c}32*{c}49+{c}33*{c}50+{c}34*{c}51+{c}35*{c}52', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'={c}31*{c}24', 'formula')
    put(ws, f'{c}39', f'={c}32*{c}25', 'formula')
    put(ws, f'{c}40', f'={c}33*{c}26', 'formula')
    put(ws, f'{c}41', f'={c}34*{c}27', 'formula')
    put(ws, f'{c}42', f'={c}35*{c}28', 'formula')
    put(ws, f'{c}43', f'=SUM({c}38:{c}42)', 'formula', bold=True)
    put(ws, f'{c}44', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}45', f'=IFERROR({c}43/{c}44,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 54, 'Muthoot discloses interest expense in total, not a per-instrument RATE. Rates (rows 31-35) are MODELLED - calibrated so rate x AVERAGE(prior,current) instrument balance reproduces audited Finance Costs: FY24A build vs actual ~100%, FY25A ~99-100%, FY26A ~100% (row 45 shows the tie). Ordering: Commercial Paper cheapest (~7.0-7.5%), Bank & FI borrowings ~8.5-8.6%, USD Senior Secured Notes ~8.5-8.9% all-in (coupon ~6.4% + full hedge cost on the INR-USD swap), NCDs ~8.7-9.2%, Subordinated + director loans priciest (~9.0-9.5%). Instrument mix (rows 48-52) is the audited principal-borrowings split [Q4FY26 PPT p.32; AR24 Liquidity-Risk note] - note the USD Senior Secured Notes line was NIL at Mar-24 (2019 bond redeemed) and rebuilt to ~19% of borrowings by Mar-26. FY23A/col B blank - no FY22A average base. FY27E-30E: rates held broadly flat (management: cost of funds "will mostly remain at these levels", maybe +5-7bp, RBI-dependent); blended CoF ~8.6% -> ~8.5%. A CRISIL/ICRA upgrade from "AA+" to "AAA" (management is engaging the agencies) is NOT modelled - it would take ~30-50bp off this build. This Total (row 43) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 56, '5. Company-Disclosed Operating Parameters (%, reference only)')
label(ws, 57, 'Yield on Loan Assets (company-reported, %)')
label(ws, 58, 'Cost of Funds on avg Borrowings (company-reported, %)')
label(ws, 59, 'Net Interest Margin (company-reported, %)')
label(ws, 60, 'Return on Average Loan Assets (company-reported, %)')
label(ws, 61, 'Return on Average Equity (company-reported, %)')
co_yield = [0.177, 0.179, 0.185, 0.201]
co_cof   = [0.081, 0.080, 0.085, 0.087]
co_nim   = [0.130, 0.128, 0.122, 0.134]
co_roa   = [0.0570, 0.0584, 0.0593, 0.0724]
co_roe   = [0.1763, 0.1786, 0.1973, 0.3063]
for c, v in zip(HIST, co_yield): put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_cof):   put(ws, f'{c}58', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_nim):   put(ws, f'{c}59', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_roa):   put(ws, f'{c}60', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_roe):   put(ws, f'{c}61', v, numfmt=PCTFMT)
note(ws, 63, 'Source: Q1FY27 PPT p.38-42 "Ratios" (yearly Yield / CoF / NIM / ROA / ROE) + AR "10-year review". Muthoot quotes ROA on AVERAGE LOAN ASSETS (not average total assets) - so its 7.24% FY26A ROA is on a narrower base than this model\'s Du Pont ROAA (~6.4% on average total assets). Both are shown, flagged as distinct definitions. "~" yearly yield / CoF are deck-chart reads.')

section(ws, 65, '6. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 66, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 67, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 68, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}16,BS!{c}16),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}11,BS!{c}11),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)

section(ws, 70, '7. Subsidiary Snapshot (memo - consolidated group, FY26A; Rs Cr)')
label(ws, 71, 'Muthoot Money Ltd (100%) - gold-loan NBFC, separate brand')
label(ws, 72, 'Belstar Microfinance Ltd (66.13%) - NBFC-MFI')
label(ws, 73, 'Muthoot Homefin (India) Ltd (100%) - affordable housing finance')
label(ws, 74, 'Asia Asset Finance PLC (72.92%) - listed Sri Lankan NBFC')
label(ws, 75, 'Muthoot Insurance Brokers Pvt Ltd (100%) - insurance distribution')
subs = {71: 'Loan AUM Rs 9,794 Cr (+151% YoY) ; PAT Rs 337.5 Cr (+366%)',
        72: 'Loan AUM Rs 8,222 Cr (+3%) ; PAT Rs 24.7 Cr (recovering; Rs 340 Cr FY24A pre MFI-crash)',
        73: 'Loan AUM Rs 3,485 Cr (+17%) ; PAT Rs 45.4 Cr',
        74: 'Loan AUM ~Rs 1,479 Cr (+63%) ; PAT Rs 30.1 Cr',
        75: 'PAT Rs 28.8 Cr ; premium collection ~Rs 700 Cr'}
for r, v in subs.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 30
note(ws, 77, 'Muthoot Finance standalone = ~87% of consolidated group loan AUM and ~94-96% of consolidated PAT [Q4FY26 PPT p.17-21]. The consolidated group is a MEMO only (Disbursement-AUM tab row 24, Ratios tab) - its housing / microfinance / Sri-Lanka businesses have materially different capital, margin and asset-quality profiles from the core gold-loan NBFC. Belstar in particular went through a deep FY25 MFI-sector downcycle (PAT Rs 340 Cr FY24A -> Rs 46 Cr FY25A) and is only now recovering.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}43", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}79)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}80)', 'formula')
    put(ws, f'{c}17', f'={p}17*(1+{c}81)', 'formula')
    put(ws, f'{c}19', f'={c}82*BS!{p}21', 'formula')
    put(ws, f'{c}28', f'={c}74*BS!{p}21', 'formula')
    put(ws, f'{c}30', f'={c}75*BS!{p}18', 'formula')
    put(ws, f'{c}29', f'={c}76*BS!{p}21-{c}28-{c}30', 'formula')
    put(ws, f'{c}39', f"={c}77*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}47', f'={c}78*{c}43', 'formula')
    put(ws, f'{c}48', 0, 'formula')
    put(ws, f'{c}49', 0, 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & EXPECTED CREDIT LOSS - STANDALONE IND-AS STAGE 1/2/3 (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances & Stage-wise Classification')
label(ws, 5, 'Gross Advances (On-Book, = BS Loans - model convention, treated as gross)')
label(ws, 6, 'Stage 3 (%, of Gross Advances)')
label(ws, 7, 'Stage 2 (%, of Gross Advances)')
label(ws, 8, 'Stage 1 (%, residual)')
label(ws, 9, 'Stage 1 Gross Advances (Rs Cr)')
label(ws, 10, 'Stage 2 Gross Advances (Rs Cr)')
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = GNPA (Ind-AS)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}16', 'formula')
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.0379, 0.0328, 0.0341, 0.0235, 0.0230, 0.0220, 0.0210, 0.0205]
s2 = [0.0153, 0.0200, 0.0054, 0.0070, 0.0080, 0.0080, 0.0080, 0.0080]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Stage % anchored to the audited Note-8 stage-wise gross carrying amounts, FY23A-FY26A [AR24 Note 8.1.1 p.336; AR26 Note 8.1-8.2 p.132-133]: Stage 3 gross Rs 2,399 / 2,485 / 3,700 / 3,824 Cr; Stage 2 gross Rs 994 / 1,556 / 597 / 1,139 Cr; total gross carrying Rs 65,063 / 78,008 / 1,10,388 / 1,63,789 Cr. Model base (row 5) = BS Net Advances (per reference-model convention), so absolute Rs figures run ~1% below the audited gross carrying amount; GNPA/NNPA/PCR PERCENTAGES come out right. Company-reported Gross Stage 3 %: FY23A 3.79% / FY24A 3.28% / FY25A 3.41% / FY26A 2.35%; Net Stage 3 %: FY25A 2.79% / FY26A 2.04% (see Section 3). FY27E-30E: modelled gradual improvement (Stage 3 2.35% -> 2.05%) as the FY26 gold-price-driven recovery normalises and the book seasons - Q3FY26 briefly touched 1.58% before rising back on the new regime\'s Stage-1/2 re-classification.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.0083, 0.0084, 0.0082, 0.0079]
cov2 = [0.0101, 0.0177, 0.0595, 0.0357]
cov3 = [0.1028, 0.1158, 0.1794, 0.1308]
for c, v in zip(HIST, cov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}15', '=+$E$15', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', '=+$E$16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', '=+$E$17', 'formula', numfmt=PCTFMT)
label(ws, 19, 'Stage 1 ECL Provision (Rs Cr)')
label(ws, 20, 'Stage 2 ECL Provision (Rs Cr)')
label(ws, 21, 'Stage 3 ECL Provision (Rs Cr)')
label(ws, 22, 'Total ECL Provision (Rs Cr, bottom-up by stage)', bold=True)
label(ws, 23, 'ECL Provision / Gross Advances (%)')
for c in ALLC:
    put(ws, f'{c}19', f'={c}15*{c}9', 'formula')
    put(ws, f'{c}20', f'={c}16*{c}10', 'formula')
    put(ws, f'{c}21', f'={c}17*{c}11', 'formula')
    put(ws, f'{c}22', f'=SUM({c}19:{c}21)', 'formula', bold=True)
    put(ws, f'{c}23', f'=IFERROR({c}22/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 24, 'Coverage ratios from the audited Note-8.3 ECL allowance by stage [AR24 p.337; AR26 p.134]: total ECL Rs 766 / 935 / 1,573 / 1,798 Cr FY23A-26A; Stage 3 coverage (PCR) 10.3% / 11.6% / 17.9% / 13.1% (company-quoted "provision coverage" 17.94% Mar-25, 13.08% Mar-26 - ties). PCR is STRUCTURALLY LOW because every Stage 3 loan is fully secured by gold jewellery in Muthoot\'s vaults valued below the loan at origination - the ECL only provides for the small expected post-auction shortfall, not the whole exposure. Actual bad-debt write-offs run ~0.10-0.15% of loans. Held flat at the FY26A level for FY27E-30E (modelled). Applied to the model base (BS Net Advances) the bottom-up Total ECL reproduces the audited figure to within ~1-2%.')

section(ws, 26, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 27, 'GNPA (Rs Cr)')
label(ws, 28, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 29, 'GNPA (%, of Gross Advances)')
label(ws, 30, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Total ECL / GNPA')
for c in ALLC:
    put(ws, f'{c}27', f'={c}11', 'formula')
    put(ws, f'{c}28', f'={c}27-{c}21', 'formula')
    put(ws, f'{c}29', f'=IFERROR({c}27/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f'=IFERROR({c}28/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}22/{c}27,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 33, '4. ECL Provision Movement & Reconciliation to PL')
label(ws, 34, 'Opening ECL Balance (Rs Cr)')
label(ws, 35, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 36, 'Impairment per PL (Rs Cr)')
label(ws, 37, 'CHECK: Bottom-Up ECL Movement vs PL Impairment (gap = write-offs / recoveries / RBI-divergence overlay)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}34', 721.891 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}35', f'={c}22', 'formula')
    put(ws, f'{c}36', f'=+PL!{c}39', 'formula')
    put(ws, f'{c}37', f'=({c}35-{c}34)-{c}36', 'check', numfmt=NUMFMT0)
note(ws, 38, 'The gap (row 37) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge including write-offs and recoveries, while (Closing - Opening ECL) is only the loan-ECL stock movement. FY26 write-off was Rs 235.27 Cr; FY25 Rs 126.86 Cr. FY23A opening ECL is the audited FY22-end figure (Rs 721.89 Cr). Kept as an independent cross-check only - same convention as the reference models.')

section(ws, 40, '5. Credit Cost')
label(ws, 41, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}36/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 43, '6. Memo: RBI Divergence (FY25) & Bad-Debt Write-offs')
label(ws, 44, 'RBI additional-ECL suggested on renewed NPA gold loans - FY25 (Rs Cr)')
label(ws, 45, 'Incremental RBI-divergence ECL taken in the FY26 P&L (Rs Cr)')
label(ws, 46, 'Bad Debts Written Off (Rs Cr)')
label(ws, 47, 'Write-off (%, of Gross Advances)')
put(ws, 'D44', 485.45, numfmt=NUMFMT0)
put(ws, 'E45', 323.33, numfmt=NUMFMT0)
wo = [16.916, 26.480, 126.862, 235.267]
for c, v in zip(HIST, wo): put(ws, f'{c}46', v)
for c in ALLC:
    put(ws, f'{c}47', f'=IFERROR({c}46/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 48, 'RBI Inspection for Supervisory Evaluation for FY25 found Muthoot had renewed 0.62 mn NPA gold-loan accounts (Rs 4,934 Cr outstanding) without actual cash inflow / with part payment and upgraded them to "Standard"; RBI suggested Rs 485.45 Cr additional ECL and assessed FY25 PAT at Rs 4,715 Cr (vs reported Rs 5,201 Cr), FY25 CRAR 23.29% (vs 23.71%). In FY26 Muthoot identified all such accounts still outstanding (Rs 3,673 Cr) and carried an incremental Rs 323.33 Cr ECL in the FY26 Impairment line; it holds 4.98 mn gms (net) of gold against them [AR26 Note 52.11-52.12 p.176]. This is the same "extraordinary renewals" phenomenon management cites for the FY26 yield / profit windfall - now visible in the RBI note. Muthoot does NOT publish a separate RBI-IRACP GNPA series (the Ind-AS Stage 3 build is the reported NPA).')

section(ws, 50, '7. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 51, 'Gross Stage 3 (%)')
label(ws, 52, 'Net Stage 3 (%)')
label(ws, 53, 'Provision Coverage Ratio / PCR (%)')
put(ws, 'B51', 0.0228, numfmt=PCTFMT); put(ws, 'B52', 0.0199, numfmt=PCTFMT); put(ws, 'B53', 0.1301)
note(ws, 54, 'Reference only [Q1FY27 Result Annexure p.10-11]. Gross Stage 3 2.28% Jun-26 vs 2.35% Mar-26; Net Stage 3 1.99%; PCR 13.01%. Management: "credit losses on gross loans stood at an absolute minimum of 0.05%" in Q1FY27; auctions "negligible" (23,830 accounts in all of FY26 vs 82,068 in FY25). Not naively extrapolated across the forecast.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC - Upper Layer)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (real audited actuals, FY23A-26A)')
label(ws, 5, 'Tier I Capital / CET1 (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [20894.381, 24157.084, 26572.484, 33797.640]
hist_t2 = [513.036, 623.661, 873.828, 1557.439]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment / (Run-off) (Rs Cr)')
t2_inc = [50, 50, 50, 50]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}53-PL!{c}64', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Source: audited Standalone Note "Capital" [AR24 Note 40; AR26 Note 40 p.157 + Note 52.9(a) p.332]. CET1 / Tier I FY23A-26A Rs 20,894 / 24,157 / 26,572 / 33,798 Cr; Tier II Rs 513 / 624 / 874 / 1,557 Cr (mostly the standard-asset / excess ECL element - Muthoot carried almost no subordinated debt until a Rs 300 Cr Tier-II issue in Jan-2026). FY27E-30E: Tier I rolls forward as prior + PAT - Dividend (no equity raise since the 2011 IPO - share capital constant at ~Rs 401 Cr); Tier II modelled with a small Rs 50 Cr/yr increment.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [67375.871, 81590.047, 115779.942, 170357.325]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}21', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.95, 0.95, 0.95, 0.95]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'RWA / Total Assets has been stable at ~93-96% (FY23A 92.8% / FY24A 96.0% / FY25A 95.5% / FY26A 94.7%) - Muthoot\'s book is almost entirely 100%-risk-weighted retail gold loans and the balance sheet carries little else. FY27E-30E simply continues that observed ~0.95x (a low-uncertainty extrapolation of a directly-observed ratio).')

section(ws, 20, '3. Capital Adequacy Ratios')
label(ws, 21, 'Tier I (%)')
label(ws, 22, 'Tier II (%)')
label(ws, 23, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 24, 'RBI Minimum CRAR (%)')
for c in ALLC:
    put(ws, f'{c}21', f'={c}5/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'={c}6/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}21+{c}22', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}24', 0.15, 'input', numfmt=PCTFMT)
note(ws, 25, 'Historical CRAR (31.77% / 30.37% / 23.71% / 20.75% FY23A-26A) ties exactly to the audited disclosure. The steep decline is RWA compounding at ~36%/yr over FY24->FY26 (loan book +49% in FY26 alone) against Tier I that grows only via retained profit (Muthoot pays out ~12-25% and has raised no fresh equity since 2011). Model CRAR troughs ~20.75% (FY26A) then drifts back up toward ~22-24% across the forecast as loan growth moderates to ~12-18% and retained profit (payout modelled 18%->25%) outpaces RWA - still well above the RBI 15% NBFC-UL minimum. FY26A was the thinnest cushion in Muthoot\'s listed history. Q1FY27A CRAR = 20.30% [Q1FY27 Result].')

section(ws, 27, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 28, 'CRAR (%)')
label(ws, 29, 'Debt / Equity (x)')
label(ws, 30, 'Net Worth (Rs Cr)')
put(ws, 'B28', 0.2030, numfmt=PCTFMT); put(ws, 'B29', 3.83, numfmt=XRAT); put(ws, 'B30', 38908.324)
note(ws, 31, 'Reference only [Q1FY27 Result Annexure]. Debt/Equity 3.83x (Mar-26 3.67x) on the Note-2 definition (Debt securities + Borrowings other than debt securities + Subordinated liabilities, over total assets basis); the model holds leverage near this level via the Borrowings/Net-Advances multiple on the BS tab.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'LOAN AUM BUILD - GOLD + OTHER (Rs Cr)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Loan AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (assignment / DA pool + principal-vs-carrying) (Rs Cr)')
label(ws, 7, 'Standalone Loan AUM (principal)', bold=True)
label(ws, 8, 'Average Loan AUM (Rs Cr)')
label(ws, 9, 'Loan AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 161602.140)
put(ws, 'B6', 1223.860)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.05, 0.05, 0.05, 0.05]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}16', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 1,61,602 Cr (BS Loans); the small Rs 1,224 Cr "gap" reconciles to Muthoot\'s disclosed standalone Loan AUM (principal) of Rs 1,62,826 Cr [Q4FY26 PPT p.6, p.27] - it is the difference between reported principal AUM and the Ind-AS net carrying amount (Muthoot does very little assignment / securitisation - almost the entire book is on balance sheet). FY27E-30E: on-book from the BS build; the gap grown at a token 5%/yr. This row 7 feeds Segment Profile row 7.')

section(ws, 13, '2. Gold Loan AUM (memo)')
label(ws, 14, 'Gold Loan AUM (period-end, Rs Cr)')
label(ws, 15, 'Gold Loan AUM Growth (%, YoY)')
label(ws, 16, 'Gold Loan as % of total standalone Loan AUM')
put(ws, 'B14', 154084)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}14', f'={p}14*(1+{c}9)*0.99', 'formula')
    put(ws, f'{c}15', f'={c}14/{p}14-1', 'formula', numfmt=PCTFMT)
for c in DA_ALL:
    put(ws, f'{c}16', f'=IFERROR({c}14/{c}7,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 17, 'Gold-loan AUM Rs 1,54,084 Cr Mar-26 = ~95% of the standalone loan book (the residual is a digital personal-/business-loan pilot growing a shade faster). Modelled to grow ~1 pt/yr slower than total Loan AUM (row 9) across the forecast. Memo series - the P&L / BS are driven off BS Net Advances.')

section(ws, 19, '3. Memo: Annual History (Rs Cr / tonnes)')
ws['B20'] = 'FY22A'; ws['C20'] = 'FY23A'; ws['D20'] = 'FY24A'; ws['E20'] = 'FY25A'; ws['F20'] = 'FY26A'
for cc in ['B20', 'C20', 'D20', 'E20', 'F20']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 21, 'Standalone Loan AUM (Rs Cr)')
label(ws, 22, 'Gold Loan AUM (Rs Cr)')
label(ws, 23, 'Gold held as security (tonnes)')
label(ws, 24, 'Consolidated Loan AUM - group (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [58053, 63210, 75827, 108648, 162826]): put(ws, f'{cc}21', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [54700, 60172, 71003, 102956, 154084]): put(ws, f'{cc}22', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [176, 187, 199, 208, 196]): put(ws, f'{cc}23', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [64660, 78000, 93000, 122181, 181916]): put(ws, f'{cc}24', v, numfmt=NUMFMT0)
note(ws, 25, 'Standalone Loan AUM 3-yr CAGR (FY23A-26A) ~37%; FY26 alone +49.9%. Gold-loan-AUM CAGR similar. Gold tonnage peaked at 208 t (Mar-25) then FELL to 196 t (Mar-26) despite 50% AUM growth - a price effect, not a volume surge. Consolidated group AUM Rs 1,81,916 Cr Mar-26 (+49% YoY); Muthoot Finance standalone is ~87% of it. Sources: [AR24 "10-year review" p.20; Q4FY26 PPT p.5-6, p.18-20; Q1FY27 PPT p.17]. FY22A-FY24A gold-AUM / tonnage and FY22A-FY24A consolidated AUM are approximate (deck-chart reads).')

section(ws, 27, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 28, 'Standalone Loan AUM (Rs Cr)')
label(ws, 29, 'Standalone Gold Loan AUM (Rs Cr)')
label(ws, 30, 'Consolidated Loan AUM - group (Rs Cr)')
put(ws, 'B28', 172053, numfmt=NUMFMT0); put(ws, 'B29', 163299, numfmt=NUMFMT0); put(ws, 'B30', 191532, numfmt=NUMFMT0)
note(ws, 31, 'Q1FY27 standalone Loan AUM Rs 1,72,053 Cr (+43% YoY, +6% QoQ); gold-loan AUM Rs 1,63,299 Cr (+44% YoY); consolidated group AUM Rs 1,91,532 Cr (+43% YoY). Gold-loan disbursement to new customers Q1FY27 Rs 8,937 Cr / 4.18 lakh customers. Management guides ~15% AUM growth for FY27 off the March-26 base, to be revised after H1 [Q1FY27 PPT p.5-6, p.16; Q1FY27 Call]. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'FY26A']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q4FY26 & Q1FY27 investor presentations + Result Annexures. P&L lines as-reported; Q2FY26 splits are the H1 / 9M cumulative differences where a quarter was not stated directly. FY26A = audited full year.')

qd = {
 6:  ('Interest Income', [5592.3, 6304.4, 7113.8, 8056.0, 7506.0, 27066.5]),
 7:  ('Total Income', [5711.1, 6432.6, 7253.3, 8193.9, 7603.0, 27599.9]),
 8:  ('Finance Costs', [2119.1, 2312.6, 2646.7, 2862.6, 3145.9, 9941.0]),
 9:  ('Impairment / Credit Cost', [34.4, 85.9, 101.2, 239.5, 51.0, 469.8]),
 10: ('Profit Before Tax', [2745.5, 3151.4, 3581.7, 4166.9, 3423.0, 13645.5]),
 11: ('Profit After Tax', [2046.3, 2345.2, 2656.4, 3086.2, 2550.5, 10134.1]),
 12: ('EPS (Rs, not annualised)', [50.97, 58.42, 66.16, 76.88, 63.53, 252.43]),
 13: ('Standalone Loan AUM (period-end)', [120031, 132305, 147552, 162826, 172053, 162826]),
 14: ('Gold Loan AUM (period-end)', [113194, 124918, 139658, 154084, 163299, 154084]),
 15: ('Gold held as security (tonnes)', [209, 209, 205, 196, 197, 196]),
 16: ('Gross Stage 3 (%)', [0.0258, 0.0225, 0.0158, 0.0235, 0.0228, 0.0235]),
 17: ('Net Stage 3 (%)', [0.0210, None, 0.0130, 0.0204, 0.0199, 0.0204]),
 18: ('Provision Coverage Ratio (%)', [0.1852, None, 0.1772, 0.1308, 0.1301, 0.1308]),
 19: ('CRAR (%)', [0.2196, None, 0.2027, 0.2075, 0.2030, 0.2075]),
 20: ('Debt / Equity (x)', [3.51, None, 3.69, 3.67, 3.83, 3.67]),
 21: ('Return on Avg Loan Assets (%, annualised)', [0.0795, None, None, 0.0716, 0.0609, 0.0724]),
 22: ('Return on Avg Equity (%, annualised)', [0.3417, None, None, 0.2828, 0.2660, 0.3063]),
 23: ('Net Worth (period-end)', [29400, None, 34447, 37742, 38908, 37742]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (16, 17, 18, 19, 21, 22):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 20:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        elif r in (13, 14, 15, 23):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
        else:
            put(ws, f'{c}{r}', v)
ws.column_dimensions['A'].width = 44
note(ws, 25, 'The quarter-on-quarter profit shape tells the FY26 "windfall" story: PAT rose every quarter of FY26 (Rs 2,046 -> 3,086 Cr) on the gold-price surge, then FELL to Rs 2,550 Cr in Q1FY27 as the yield normalised ~300 bp to 17.93%. Net Worth Q1FY26 is approximate. CRAR fell 21.96% -> 20.30% over the five quarters as RWA outgrew retained profit.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'MUTHOOT FINANCE LIMITED - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 3100
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Total Income', 60), 12: ('Total Operating Expenses (ex Finance Cost & Impairment)', 31),
         14: ('Impairment (Provisions & Contingencies)', 39), 15: ('Profit Before Tax', 43),
         16: ('Tax', 50), 17: ('Profit After Tax (PAT)', 53)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}21*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}36*10', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Capital', 6), 22: ('Reserves & Other Equity', 8), 23: ('Net Worth', 9),
         24: ('Borrowings', 11), 25: ('Other Liabilities & Provisions', 12), 26: ('Total Liabilities', 13),
         27: ('Investments', 17), 28: ('Advances (Net)', 16), 29: ('Fixed Assets', 18),
         30: ('Other Assets', 19), 31: ('Cash & Bank Balances', 20), 32: ('Total Assets', 21)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 32)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 32)))

section(ws, 35, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 35, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 29, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 49, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 49, ALLC, YALL)
for r in [21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32]:
    put(ws, f'A{r + 29}', ws[f'A{r}'].value); ws[f'A{r + 29}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 63, 'Asset Quality')
set_years(ws, 63, ALLC, YALL)
label(ws, 64, 'Gross Stage 3 / GNPA (%)')
label(ws, 65, 'Net Stage 3 / NNPA (%)')
label(ws, 66, 'Provision Coverage Ratio, PCR (%)')
label(ws, 67, 'Credit Provisions (Rs Mn)')
label(ws, 68, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 69, 'Bad-Debt Write-off (%, of Gross Advances)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}36*10", 'formula')
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f"=+'Asset Quality'!{c}47", 'formula', numfmt=PCTFMT)

section(ws, 71, 'Yields / Costs / Margins')
set_years(ws, 71, ALLC, YALL)
label(ws, 72, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 73, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 74, 'Spread (%) = Yield - Cost of Funds')
label(ws, 75, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 76, 'NIM (%) = NII / Average Total Assets')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f"=+'Segment Profile'!{c}66", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}67", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'={c}72-{c}73', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR({c}9/(AVERAGE(BS!{p}22,BS!{c}22)*10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'=IFERROR({c}9/(AVERAGE(BS!{p}21,BS!{c}21)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 78, 'Other Operating Indicators')
set_years(ws, 78, ALLC, YALL)
label(ws, 79, 'Cost to Income Ratio (%, model = Total Opex / Net Revenue)')
label(ws, 80, 'Interest Income / Total Income (%)')
label(ws, 81, 'Non-Interest & Other Income / Total Income (%)')
label(ws, 82, 'Debt-Equity Ratio (x)')
label(ws, 83, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}79', f"=+PL!{c}33", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f'={c}7/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f'={c}10/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'={c}24/{c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}83', f'={c}32/{c}23', 'formula', numfmt=XRAT)

section(ws, 85, 'Capital Adequacy')
set_years(ws, 85, ALLC, YALL)
label(ws, 86, 'CRAR (%)')
label(ws, 87, 'Tier I (%)')
label(ws, 88, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}86', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}87', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}88', f'={c}32/{c}23', 'formula', numfmt=XRAT)

section(ws, 91, 'Valuation Table')
set_years(ws, 91, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 92), ('Shares in Issue (Mn)', 93), ('EPS (Rs)', 94),
               ('EPS Growth (%)', 95), ('PE (x)', 96), ('Book Value per Share (Rs)', 97), ('P/BV (x)', 98),
               ('Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares', 99), ('P/ABV (x)', 100),
               ('ROAA (%) = PAT / Average Total Assets', 101), ('ROAE (%) = PAT / Average Net Worth', 102),
               ('Dividend Per Share (Rs)', 103), ('Dividend Yield (%)', 104)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}92', f'={c}17', 'formula')
    put(ws, f'{c}93', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}94', f'={c}92/{c}93', 'formula')
    put(ws, f'{c}95', f'=IFERROR({c}94/{p}94-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}96', f'=IF(ISNUMBER($B$3),$B$3/{c}94,"n.m.")', 'formula')
    put(ws, f'{c}97', f'={c}23/{c}93', 'formula')
    put(ws, f'{c}98', f'=IF(ISNUMBER($B$3),$B$3/{c}97,"n.m.")', 'formula')
    put(ws, f'{c}99', f"=({c}23-'Asset Quality'!{c}28*10)/{c}93", 'formula')
    put(ws, f'{c}100', f'=IF(ISNUMBER($B$3),$B$3/{c}99,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}101', f'={c}17/{c}32', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}102', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}101', f'={c}17/AVERAGE({p}32,{c}32)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}102', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'=+PL!{c}66', 'formula')
    put(ws, f'{c}104', f'=IF(ISNUMBER($B$3),{c}103/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 105, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield to populate. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods. NOTE: FY26A EPS / ROE are boosted by the gold-price "windfall" (see PL / Segment Profile) - FY26A ROAE ~30% is unlikely to repeat; the forecast normalises toward ~18-20%.')

section(ws, 107, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 107, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 108), ('Less: Cost of Funds (Finance Costs)', 109),
               ('Net Interest Margin', 110), ('Add: Non-Interest & Other Income', 111),
               ('Less: Operating Expenses', 112), ('Less: Impairment / Credit Cost', 113),
               ('PBT Margin', 114), ('Less: Tax', 115),
               ('ROAA', 116), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 117),
               ('ROAE (%) = ROAA x Leverage', 118)]:
    label(ws, r, lab, bold=(r == 118))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}32,{c}32)' if c != 'B' else f'{c}32'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}108', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}108-{c}109', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'={c}110+{c}111-{c}112-{c}113', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={c}114-{c}115', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}118', f'={c}116*{c}117', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 120, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. This model\'s ROAA (row 116, ~5.0-6.4%) runs BELOW Muthoot\'s company-reported "Return on Average Loan Assets" (Segment Profile Section 5: 5.9% FY25A / 7.2% FY26A) because the company quotes ROA on the narrower loan-asset base while this model uses total assets (which include the ~Rs 12,000 Cr cash & liquidity book). ROAE (row 118) ties closely to the Valuation-Table ROAE (row 102). Both the model figure and the company figure are shown - flagged as distinct definitions rather than forced to tie.')

section(ws, 122, 'Reference - Management Commentary & Guidance (Q1FY27 Earnings Call, 01-Aug-2026)')
label(ws, 123, 'AUM / Growth')
label(ws, 124, 'Yield / Margins')
label(ws, 125, 'Cost of Funds')
label(ws, 126, 'Asset Quality')
label(ws, 127, 'Capital / Rating')
label(ws, 128, 'Regulation')
ref = {123: '~15% AUM growth guidance for FY27 off the March-26 base (consol ~Rs 1.82 lakh Cr -> ~Rs 2.09 lakh Cr); "to be revised after H1FY27". No profit guidance - "loan growth is the primary factor".',
       124: 'FY26 ~20% yield was "a windfall, one-time" (gold-price surge, NPA recoveries/roll-overs, ARC receipts, top-up & bounce charges). Steady-state guidance 18.0-18.5%; Q1FY27 already 17.93%. Shorter-tenure schemes allow faster re-pricing.',
       125: '"Will mostly remain at these levels", potential +5-7 bp depending on RBI benchmark-rate moves. No reduction expected.',
       126: '"Credit losses on gross loans at an absolute minimum of 0.05%"; auctions "negligible" (23,830 accounts FY26 vs 82,068 FY25). Gross Stage 3 2.28% Jun-26.',
       127: 'CRAR 20.30% Jun-26 vs 15% minimum; no equity raise since 2011 IPO; ~500-600 group branch adds in FY27. Actively engaging CRISIL/ICRA on an upgrade from "AA+" - not committed.',
       128: 'New RBI gold-loan directions effective 1-Apr-2026: tiered LTV 85%/80%/75% by loan size, across the loan life. Viewed as a STRUCTURAL POSITIVE favouring large, focused players. Only ~4% of disbursements at 85% LTV; originating LTV "has really not gone up" (~65-66% incl. accrued interest).'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 30
note(ws, 130, 'Muthoot holds quarterly earnings calls and gives AUM-growth (not profit) guidance. The FY27E-30E drivers in this model are calibrated to Muthoot\'s own FY24A-26A history and the qualitative commentary above; each is flagged as a modelled judgement on its own tab. This model\'s own FY27E output (see Executive Summary): Loan AUM growth ~18%, blended yield ~18.25%, ROA (on total assets) ~5.1%, ROE ~24% easing to ~20% by FY30E, CRAR ~21% rising toward ~24% - a normalisation from the FY26A windfall (FY27E PAT roughly flat on FY26A despite ~18% book growth), broadly in line with the analyst exchange on the call ("single-digit bottom-line growth this year").')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'MUTHOOT FINANCE LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Muthoot Finance Limited (NSE: MUTHOOTFIN / BSE: 533398), '
            'mirroring the structure and methodology of the companion Northern Arc Capital, Manappuram Finance and Sundaram '
            'Finance models. Built 04-Sep-2026 from the FY2024 & FY2026 Annual Reports (standalone Ind-AS), the Q1FY26-Q1FY27 '
            'quarterly results + investor presentations, and the Q1FY27 earnings-call transcript - all local source PDFs. '
            'See MUTHOOT_Financial_Data_Extract.md for full sourcing. Muthoot reports in Rs Million; every figure here is '
            'restated to Rs Crore (Ratios tab: Rs Million). Standalone = the pure gold-loan NBFC; consolidated is a memo only.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q4FY26 / Q1FY27 PPT + Q1FY27 Call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 36
guid = {
 7:  ('Business', 'India\'s largest gold-loan NBFC (NBFC - Upper Layer). ~95% of the standalone book is gold loans; ~47% NBFC gold-loan market share. 4,968 branches, 31,613 staff, 6.41 mn active customers.'),
 8:  ('Credit Rating', 'Domestic "AA+"/Stable (CRISIL & ICRA); short-term "A1+". International: Moody\'s Ba1, Fitch BB+, S&P BB+. Engaging agencies on an upgrade.'),
 9:  ('Loan AUM', 'Standalone Loan AUM Rs 1,62,826 Cr FY26A (+49.9%); gold-loan AUM Rs 1,54,084 Cr (+50%); 196 t of gold held. Consolidated group AUM Rs 1,81,916 Cr.'),
 10: ('Q1FY27 momentum', 'Standalone Loan AUM Rs 1,72,053 Cr (+43% YoY); PAT Rs 2,550 Cr (+25% YoY but -17% QoQ as the yield normalised ~300 bp to 17.93%).'),
 11: ('Asset Quality', 'Gross Stage 3 2.35% / Net 2.04% Mar-26 (PCR 13% - thin by design, book is fully gold-secured). Write-offs ~0.14% of loans. RBI FY25 divergence: Rs 323 Cr extra ECL taken in FY26.'),
 12: ('Profitability (FY26A - windfall)', 'PAT Rs 10,134 Cr (+95%); ROA (on loan assets) 7.24%; ROE 30.63%; Cost-to-Income ~20% (down from ~31% FY23A). Management: FY26 yield was "a windfall, one-time".'),
 13: ('Capital', 'CRAR 20.75% Mar-26 (Tier I 19.84%) vs 15% minimum; Debt/Equity 3.67x; no equity raise since the 2011 IPO. CRAR down from 31.8% FY23A on rapid RWA growth.'),
 14: ('Dividend', 'Rs 30/share FY26A (single interim, 300% of face value); ~12% payout (fell as PAT doubled). Consistent payer (Rs 22 -> Rs 30 over FY23A-26A).'),
 15: ('Group', 'Consolidated (memo) also holds Muthoot Money (gold, 100%), Belstar Microfinance (MFI, 66%), Muthoot Homefin (housing, 100%), Asia Asset Finance (Sri Lanka, 73%) - modelled standalone only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 60), 20: ('PPOP (Rs Cr)', 'PL', 36), 21: ('PAT (Rs Cr)', 'PL', 53),
          22: ('Net Worth (Rs Cr)', 'BS', 9), 23: ('Total Assets (Rs Cr)', 'BS', 21), 24: ('Net Advances (Rs Cr)', 'BS', 16)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Standalone Loan AUM (Rs Cr)')
label(ws, 26, 'ROAE / ROE (%)')
label(ws, 27, 'ROAA / ROA (%, on avg total assets)')
label(ws, 28, 'NIM (%, of avg IEA)')
label(ws, 29, 'Gross Stage 3 (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [63210, 75827, 108648]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}26', f'=+Ratios!{c}102', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}101', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}75', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}94', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, management-commentary block.'),
 35: ('Segment Profile', 'Gold-loan book composition & gold holding, blended-yield build and instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E. Subsidiary snapshot memo.'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; dividend & per-share blocks.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + borrowing-mix / credit-rating memos.'),
 38: ('Disbursement-AUM', 'Loan-AUM build (on-book + small AUM-vs-BS gap), gold-loan-AUM memo, annual history, Q1FY27 reference.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 (+ FY26 full year) company-disclosed quarterly trend - shows the FY26 windfall / Q1FY27 normalisation.'),
 40: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build anchored to the audited Note-8 disclosure; GNPA/NNPA/PCR; RBI-divergence & write-off memo; bottom-up-vs-PL cross-check.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - anchored to 4 years of real audited disclosures.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 43, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years). Every FY27E-FY30E driver is either (a) calibrated to Muthoot\'s own FY24A-26A ratio history or (b) a clearly-flagged modelled judgement (Muthoot gives AUM-growth, not profit, guidance). KEY JUDGEMENT FLAGS: (1) FY26A was a "windfall" year - reported gold-loan yield ~20% vs a management steady-state of 18.0-18.5% (Q1FY27 already 17.93%); the forecast normalises the blended yield to ~18.25% -> ~17.9%, so FY27E PAT is roughly flat-to-modestly-up on FY26A despite ~18% book growth. (2) PCR is structurally low (~13%) because the book is fully gold-secured - the real loss buffer is the collateral, and write-offs run ~0.14%; the model carries a conservative ~0.35-0.40% credit cost. (3) CRAR fell from 31.8% (FY23A) to 20.75% (FY26A) on ~36%/yr RWA growth - it troughs at the FY26A 20.75% and drifts back up toward ~22-24% in the forecast as growth moderates and payout normalises; a "AA+"->"AAA" rating upgrade (being pursued) is upside not modelled. (4) Consolidated is memo-only - Belstar Microfinance in particular had a deep FY25 downcycle. Open once in real Excel to confirm a clean recalculation before external use.')

###############################################################################
# order & save
###############################################################################
ORDER = ['Executive Summary', 'Ratios', 'Segment Profile', 'PL', 'BS',
         'Disbursement-AUM', 'Quarterly', 'Asset Quality', 'Capital Adequacy']
wb._sheets = [wb[name] for name in ORDER]
wb.active = 0
wb.save(OUTFILE)
print("saved:", OUTFILE)
print("sheets:", wb.sheetnames)
