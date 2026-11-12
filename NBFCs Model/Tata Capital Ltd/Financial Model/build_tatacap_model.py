# -*- coding: utf-8 -*-
"""
Builds "Tata Capital Ltd - Financial Model.xlsx"
9 tabs (Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM,
Quarterly, Asset Quality, Capital Adequacy), mirroring the Northern Arc / Manappuram
house pattern, adapted to Tata Capital's disclosure set
(real data: TATACAP_Financial_Data_Extract.md).

Basis: STANDALONE, Ind-AS. Columns B-E = FY23A-FY26A audited; F-I = FY27E-FY30E forecast.
FY23A = merged TCFSL+TCCL+TCL restated (P&L/BS real; asset-quality & CRAR n/a - RBI
disclosures not restated from the CIC parent basis).
FY24A -> FY25A is a BASIS CHANGE (Tata Motors Finance amalgamated from 1-Apr-2024).
Cash & Bank is the BS balancing plug for forecast years (CHECK row ties to 0.00).
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Tata Capital Ltd - Financial Model.xlsx"

# --- preserve a manually-entered CMP in Ratios!B3 across rebuilds ---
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

# ---------- styling ----------
NAVY = "1F4E78"; BLUE_INPUT = "0000FF"; RED_CHECK = "C00000"
NUMFMT = '#,##0.00;(#,##0.00);"-"'
PCTFMT = '0.00%'
XFMT = '0.00"x"'

def f_title():   return Font(name="Arial", size=14, bold=True, color=NAVY)
def f_section(): return Font(name="Arial", size=12, bold=True, color=NAVY)
def f_yearhdr(): return Font(name="Arial", size=10, bold=True, color="FFFFFF")
def f_input():   return Font(name="Arial", size=10, color=BLUE_INPUT)
def f_formula(bold=False): return Font(name="Arial", size=10, bold=bold, color="000000")
def f_check():   return Font(name="Arial", size=10, bold=True, color=RED_CHECK)
def f_note():    return Font(name="Arial", size=9, italic=True, color="595959")
fill_hdr = PatternFill("solid", fgColor=NAVY)

def new_sheet(name):
    ws = wb.create_sheet(name)
    ws.column_dimensions['A'].width = 52
    return ws

def set_title(ws, text):
    ws['A1'] = text; ws['A1'].font = f_title()

def set_years(ws, row, cols, labels):
    for c, lab in zip(cols, labels):
        cell = ws[f'{c}{row}']
        cell.value = lab; cell.font = f_yearhdr(); cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[c].width = 13

def section(ws, row, text):
    ws[f'A{row}'] = text; ws[f'A{row}'].font = f_section()

def label(ws, row, text, bold=False):
    ws[f'A{row}'] = text; ws[f'A{row}'].font = f_formula(bold=bold)

def note(ws, row, text):
    ws[f'A{row}'] = text; ws[f'A{row}'].font = f_note()

def put(ws, cell, value, kind='input', numfmt=NUMFMT, bold=False):
    c = ws[cell]; c.value = value
    if kind == 'input':   c.font = f_input()
    elif kind == 'formula': c.font = f_formula(bold=bold)
    elif kind == 'check':   c.font = f_check()
    c.number_format = numfmt

HIST = ['B', 'C', 'D', 'E']            # FY23A FY24A FY25A FY26A
FCST = ['F', 'G', 'H', 'I']            # FY27E FY28E FY29E FY30E
ALLC = HIST + FCST
YH = ['FY23A', 'FY24A', 'FY25A', 'FY26A']
YF = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
YALL = YH + YF

def prev_col(c):
    i = ALLC.index(c)
    return c if i == 0 else ALLC[i-1]

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'STANDALONE. B=FY23A (merged TCFSL+TCCL+TCL, restated) | C=FY24A (merged, pre-TMFL) | '
            'D=FY25A (+ Tata Motors Finance from 1-Apr-2024 - BASIS CHANGE C->D) | E=FY26A (fully merged, post-IPO). '
            'Line sequence follows the operating flow (Interest -> NII -> Other Income -> Net Revenue -> Opex -> PPOP -> '
            'Impairment -> PBT -> Tax -> PAT), same as the Quarterly tab.')

section(ws, 4, '1. Net Interest Income')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees and Commission Income')
label(ws, 14, 'Fee & Commission Income Rate (%, of PRIOR-period Total Income) - drives row 13')
label(ws, 15, 'Dividend Income')
label(ws, 16, 'Dividend Income Growth (%, p.a.) - drives row 15')
label(ws, 17, 'Rental Income (operating lease + branch co-share)')
label(ws, 18, 'Rental Income Growth (%, p.a.) - drives row 17')
label(ws, 19, 'Net Gain on Fair Value Changes')
label(ws, 20, 'Net Gain on FV Changes Growth (%, p.a.) - drives row 19')
label(ws, 21, 'Net Gain on Derecognition (assignment / securitisation, incl. at-cost)')
label(ws, 22, 'Net Gain on Derecognition Rate (%, of Average Gross Loans) - drives row 21')
label(ws, 23, 'Other Income')
label(ws, 24, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 23')
label(ws, 25, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 26, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 28, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 29, 'Net Revenue Growth (%, YoY)')

section(ws, 31, '3. Operating Expenses')
label(ws, 32, 'Employee Benefit Expenses')
label(ws, 33, 'Depreciation, Amortisation & Impairment')
label(ws, 34, 'Other Expenses')
label(ws, 35, 'Total Operating Expenses', bold=True)
label(ws, 36, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 37, 'Cost to Income Ratio (%) = Total Opex / Net Revenue')
label(ws, 38, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 40, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 41, 'PPOP Growth (%, YoY)')

label(ws, 43, 'Impairment on Financial Instruments (Provisions & Contingencies)')
label(ws, 44, 'Impairment Growth (%, YoY)')
label(ws, 45, 'Credit Cost (%) = Impairment / Average Gross Loans')

label(ws, 47, 'Profit Before Exceptional Items & Tax', bold=True)
label(ws, 48, 'Exceptional Items [Charge / (Credit)]')
label(ws, 49, 'Profit Before Tax (PBT)', bold=True)
label(ws, 50, 'PBT Growth (%, YoY)')

section(ws, 52, 'Tax')
label(ws, 53, 'Current Tax')
label(ws, 54, 'Deferred Tax')
label(ws, 55, 'Total Tax Expense', bold=True)
label(ws, 56, 'Effective Tax Rate (%)')

label(ws, 58, 'Profit After Tax (PAT)', bold=True)
label(ws, 59, 'PAT Growth (%, YoY)')

# ---- historical actuals ----
hist_ii   = [8276.39, 11513.89, 19203.46, 20704.19]
hist_fc   = [4557.38, 6645.67, 10889.48, 11022.86]
hist_fee  = [434.05, 712.45, 1231.80, 1314.50]
hist_div  = [79.49, 122.86, 85.80, 158.69]
hist_rent = [278.71, 209.18, 286.89, 464.80]
hist_fv   = [1102.33, 177.67, 335.74, 224.62]
hist_der  = [0.00, 553.80, 740.60, 184.70]     # FY25 = 539.73+200.87 ; FY26 = 2.53+182.17
hist_oi   = [3.00, 19.26, 55.79, 37.88]
hist_emp  = [969.21, 1385.37, 2327.79, 2253.01]
hist_dep  = [197.93, 243.67, 340.42, 483.10]
hist_oe   = [848.13, 1077.32, 1935.38, 2085.51]
hist_imp  = [552.01, 748.45, 3071.63, 2951.39]
hist_exc  = [0.00, 0.00, 0.00, 36.15]
hist_ct   = [801.33, 786.58, 758.52, 1089.35]
hist_dt   = [-73.12, -70.40, 22.58, -33.13]
for c, v in zip(HIST, hist_ii):   put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):  put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_div):  put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_rent): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fv):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_der):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_oi):   put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_emp):  put(ws, f'{c}32', v)
for c, v in zip(HIST, hist_dep):  put(ws, f'{c}33', v)
for c, v in zip(HIST, hist_oe):   put(ws, f'{c}34', v)
for c, v in zip(HIST, hist_imp):  put(ws, f'{c}43', v)
for c, v in zip(HIST, hist_exc):  put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_ct):   put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_dt):   put(ws, f'{c}54', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}25', f'={c}13+{c}15+{c}17+{c}19+{c}21+{c}23', 'formula', bold=True)
    put(ws, f'{c}28', f'={c}9+{c}25', 'formula', bold=True)
    put(ws, f'{c}35', f'=SUM({c}32:{c}34)', 'formula', bold=True)
    put(ws, f'{c}40', f'={c}28-{c}35', 'formula', bold=True)
    put(ws, f'{c}47', f'={c}40-{c}43', 'formula', bold=True)
    put(ws, f'{c}49', f'={c}47-{c}48', 'formula', bold=True)
    put(ws, f'{c}55', f'={c}53+{c}54', 'formula', bold=True)
    put(ws, f'{c}58', f'={c}49-{c}55', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=IFERROR({c}25/{p}25-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=IFERROR({c}28/{p}28-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}35/{p}35-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f'=IFERROR({c}40/{p}40-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'=IFERROR({c}43/{p}43-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}50', f'=IFERROR({c}49/{p}49-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}59', f'=IFERROR({c}58/{p}58-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}37', f'=IFERROR({c}35/{c}28,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR({c}35/AVERAGE(BS!{p}21,BS!{c}21),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=IFERROR({c}55/{c}49,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied rates (C-E) for the driver rows - OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}61,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/{p}19-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f"=IFERROR({c}21/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/BS!{p}20,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 61, 'Source: audited Standalone Ind-AS P&L [AR2024 p.319 (FY23A merged-restated & FY24A); AR2025 p.339 (FY24A & FY25A); '
             'AR2026 p.176 (FY25A restated & FY26A)]. All four historical years tie exactly to the filed accounts. '
             'FY25A is on the AR2026 restated basis (post TMFL purchase-price-allocation). "Net Gain on Derecognition" row 21 '
             'combines the audited "at cost" and "amortised cost" derecognition lines. Row 48 Exceptional Item FY26A = Rs 36.15 Cr '
             'one-time New Labour Codes past-service cost [AR2026 Note 56]. FY27E-30E: every line individually driven; the assumption '
             'sits directly below the line it drives (rows 14/16/18/20/22/24). Interest Income (row 5) and Finance Costs (row 7) for '
             'FY27E-30E are driven by the blended-yield and instrument-cost-of-funds builds on the Segment Profile tab. Credit Cost '
             '(row 45) links to the Asset Quality tab. Cost-to-Income here is Opex / Net Revenue (a stricter denominator than the '
             'company PPT metric, which is Opex / Net Total Income on a consolidated basis - shown side by side on Ratios).')

section(ws, 63, 'Memo: Audited Gross Totals & Consolidated Cross-check')
label(ws, 64, 'Total Revenue from Operations (memo)')
label(ws, 65, 'Total Income (memo, audited Ind-AS)')
for c in ALLC:
    put(ws, f'{c}64', f'={c}5+{c}13+{c}15+{c}17+{c}19+{c}21', 'formula')
    put(ws, f'{c}65', f'={c}64+{c}23', 'formula')
note(ws, 66, 'Row 65 reproduces the audited "Total Income" line (FY23A 10,173.97 | FY24A 13,309.11 | FY25A 21,940.08 | '
             'FY26A 23,089.38). CONSOLIDATED (as reported): Total Income FY25A 28,369.87 / FY26A 31,582.62; '
             'PAT attributable to owners FY25A 3,665.02 / FY26A 4,890.91 (consol Basic EPS 9.32 / 11.76). The consolidated '
             'entity adds Tata Capital Housing Finance (TCHFL, ~100%-owned) + smaller subs; it is a Quarterly-tab / memo view '
             'only - this model is standalone.')

section(ws, 68, 'Dividend')
label(ws, 69, 'Equity Dividend (Rs Cr)')
label(ws, 70, 'Dividend Payout Ratio (%, of PAT)')
div_hist = [0.0, 0.0, 0.0, 242.0]     # FY26A: Re 0.57/sh x ~424.5 Cr sh ~= Rs 242 Cr (first-ever dividend)
for c, v in zip(HIST, div_hist):
    put(ws, f'{c}69', v)
for c in ALLC:
    put(ws, f'{c}70', f'=IFERROR({c}69/{c}58,"n/m")', 'formula', numfmt=PCTFMT)
note(ws, 71, 'NIL dividend FY23A-FY25A. First-ever dividend FY26A: final Re 0.57 per Equity Share (~Rs 242 Cr, ~7.6% '
             'standalone payout) [AR2026 Board Report]. FY27E modeled at 0% (retention for growth), FY28E-30E at ~10% '
             '(nascent policy - a judgement call, revisit).')

section(ws, 73, 'Per-Share Data (linked from BS)')
label(ws, 74, 'Shares Outstanding (Cr, period-end)')
label(ws, 75, 'EPS (Rs, on period-end shares)')
label(ws, 76, 'EPS (Rs, reported basic - weighted-avg shares) [memo]')
eps_rep = [6.47, 6.78, 6.60, 7.77]
for c in ALLC:
    put(ws, f'{c}74', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}75', f'=IFERROR({c}58/{c}74,"n/a")', 'formula')
for c, v in zip(HIST, eps_rep):
    put(ws, f'{c}76', v)
note(ws, 77, 'Reported basic EPS uses weighted-average shares (358.89 / 367.65 / 393.19 / 411.99 Cr for FY23A-26A); '
             'row 75 uses period-end shares so it will differ, especially FY26A (IPO + rights + TMFL-merger shares all '
             'issued mid-year: 44.49 Cr shares added, period-end 424.49 Cr).')

section(ws, 79, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 80, 'Employee Benefit Expenses (%, of PRIOR-period Total Assets)')
label(ws, 81, 'Depreciation (%, of PRIOR-period Fixed Assets)')
label(ws, 82, 'Total Opex (%, of Net Revenue) - Cost-to-Income anchor (guided 33-34% by FY28)')
label(ws, 83, 'Effective Tax Rate (%, of PBT)')
emp_rate = [0.0132, 0.0124, 0.0117, 0.0110]
dep_rate = [0.22, 0.22, 0.21, 0.20]
cti_rate = [0.385, 0.360, 0.345, 0.335]
tax_rate = [0.248, 0.248, 0.248, 0.248]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_rate): put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}83', v, numfmt=PCTFMT)
# forecast driver inputs sitting under their line items
fee_rate = [0.0570, 0.0575, 0.0580, 0.0585]     # % of prior Total Income
div_g    = [0.05, 0.05, 0.05, 0.05]
rent_g   = [0.12, 0.10, 0.09, 0.08]
fv_g     = [0.00, 0.03, 0.03, 0.03]
der_rate = [0.0011, 0.0011, 0.0011, 0.0011]     # % of avg gross loans
oi_rate  = [0.00020, 0.00020, 0.00020, 0.00020] # % of prior total assets
for c, v in zip(FCST, fee_rate): put(ws, f'{c}14', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g):    put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(FCST, rent_g):   put(ws, f'{c}18', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):     put(ws, f'{c}20', v, numfmt=PCTFMT)
for c, v in zip(FCST, der_rate): put(ws, f'{c}22', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_rate):  put(ws, f'{c}24', v, numfmt=PCTFMT)
note(ws, 85, 'Fees & Commission Income: FY26A actual ~5.7% of prior-year Total Income; held ~flat (loan-servicing, '
             'foreclosure, VAS fees scale with the book). Dividend / Rental / FV-change / Derecognition / Other Income: '
             'small, volatile lines - modeled off their own recent ratios, not guided. Employee cost: FY26A ~1.25% of prior '
             'Total Assets (headcount +5% YoY vs AUM +22% - meaningful productivity gains, "3-4 bps/yr" opex-to-assets '
             'improvement guided); glided down. Total Opex row 82 is the live driver = Cost-to-Income x Net Revenue, glided '
             'from ~FY26A level (Opex/Net Revenue ~40%) toward the guided consolidated 33-34% by FY28E (standalone converges '
             'a touch slower). "Other Expenses" (row 34) is the residual = this envelope minus Employee minus Depreciation. '
             'Tax rate 24.8% = FY26A normalised effective rate, held.')

wb.save(OUTFILE); print("PL sheet written.")

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs10 FV)')
label(ws, 8, 'Other Equity (incl. shares pending issuance & instruments entirely equity in nature)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Other Borrowings + Subordinated + Lease)')
label(ws, 12, 'Other Liabilities & Provisions')
label(ws, 13, 'Total Liabilities & Equity', bold=True)

hist_sc   = [3560.12, 3746.41, 3799.93, 4244.87]
hist_so   = [356.012, 374.641, 379.993, 424.487]
hist_oeq  = [11181.36, 15706.01, 24153.59, 34767.72]   # incl shares-pending + PDI so NW ties
hist_borr = [78880.58, 101124.78, 147649.92, 161849.46]
hist_ol   = [3179.54, 3135.91, 4488.50, 6029.51]
for c, v in zip(HIST, hist_sc):   put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_so):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oeq):  put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_borr): put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_ol):   put(ws, f'{c}12', v)
for c in ALLC:
    put(ws, f'{c}9',  f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}9+{c}11+{c}12', 'formula', bold=True)

section(ws, 15, 'Assets')
label(ws, 16, 'Loans (Net Advances)')
label(ws, 17, 'Investments')
label(ws, 18, 'Fixed Assets (PP&E + ROU + Intangibles + CWIP + Inv. Property)')
label(ws, 19, 'Other Assets (Derivatives + Receivables + Tax assets/DTA + Other fin/non-fin assets)')
label(ws, 20, 'Cash & Bank Balances (balancing item in forecast)')
label(ws, 21, 'Total Assets', bold=True)
hist_loan = [80390.34, 106436.92, 155623.56, 184474.77]
hist_inv  = [12009.68, 9492.97, 11500.66, 11239.92]
hist_fa   = [614.89, 1005.31, 1814.98, 2448.02]
hist_oa   = [1282.93, 1792.63, 3935.76, 5814.00]
hist_cash = [2503.76, 4985.28, 7216.98, 2914.85]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}20', v)
for c in ALLC:
    put(ws, f'{c}21', f'=SUM({c}16:{c}20)', 'formula', bold=True)

label(ws, 22, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}21-{c}13', 'check')

note(ws, 24, 'Source: audited Standalone Balance Sheet [AR2024 p.317; AR2025 p.337; AR2026 p.175]. Historical columns tie '
             'to reported Total Assets to the rupee (FY25A on the AR2026 restated basis: Total Assets 2,06,891.56... FY25A '
             '1,80,091.94 not the AR2025 1,80,237.27). "Other Equity" (row 8) bundles reported Other Equity + "Shares pending '
             'for issuance" (FY25A Rs 4,162.76 Cr, the TMFL merger consideration issued in FY26) + "Instruments entirely '
             'equity in nature" (perpetual debt classified as equity: FY25A Rs 1,808 Cr / FY26A Rs 1,203 Cr) so Net Worth '
             'ties exactly to reported Total Equity (14,741.48 / 19,452.42 / 27,953.52 / 39,012.59). Borrowings (row 11) = '
             'Debt Securities + Borrowings other than debt securities + Subordinated liabilities + Lease liabilities. Other '
             'Liabilities (row 12) = derivative liab + trade payables + other financial liab + current-tax liab + provisions '
             '+ other non-financial liab (ties exactly). Cash & Bank is the deliberate balancing item for FY27E-30E; CHECK '
             'row = 0.00 by construction every forecast year.')

section(ws, 26, 'Memo: Capital Structure & Ratings')
label(ws, 27, 'IPO (Oct-2025)')
label(ws, 28, 'Rights Issue (Jul-2025)')
label(ws, 29, 'Domestic Credit Rating')
label(ws, 30, 'International Credit Rating')
label(ws, 31, 'Foreign borrowings (% of total, consolidated)')
ws['E27'] = 'Fresh issue 21.0 Cr sh @ Rs326 (Rs 6,846 Cr primary); total issue Rs 15,512 Cr'
ws['E28'] = '5.11 Cr sh @ Rs343 (~Rs 1,752 Cr)'
ws['E29'] = 'AAA / Stable (CRISIL, ICRA, CARE)'
ws['E30'] = 'S&P BBB (upgraded from BBB-); Fitch BBB-'
for r in (27, 28, 29, 30):
    ws[f'E{r}'].font = f_input()
put(ws, 'E31', 0.126, numfmt=PCTFMT)
note(ws, 32, 'IPO was RBI-mandated (NBFC-Upper-Layer listing requirement; short extension granted). CRPS classified under '
             'subordinated liabilities per Ind AS. USD 400m Reg-S bond raised Q1FY27 (3.5-yr, T-bill +107 bps).')

section(ws, 34, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 35, 'Net Advances Growth Rate (%, YoY)')
label(ws, 36, 'Borrowings / Net Advances Multiple (x)')
label(ws, 37, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 38, 'Investments (% of Net Advances)')
label(ws, 39, 'Other Assets (% of Net Advances)')
label(ws, 40, 'Fixed Assets Capex Growth (% p.a.)')
label(ws, 41, 'Equity Raise (Rs Cr, primary)')
label(ws, 42, 'Equity Raise - New Shares Issued (Cr)')
label(ws, 44, 'Face Value (Rs)')
put(ws, 'B44', 10)
loan_g   = [0.200, 0.180, 0.170, 0.150]
borr_m   = [0.910, 0.910, 0.900, 0.905]
ol_pct   = [0.032, 0.032, 0.031, 0.030]
inv_pct  = [0.058, 0.056, 0.054, 0.052]
oa_pct   = [0.031, 0.030, 0.029, 0.028]
fa_g     = [0.12, 0.10, 0.10, 0.10]
eq_raise = [0.0, 0.0, 7000.0, 0.0]
eq_sh    = [0.0, 0.0, 20.0, 0.0]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}35', v, numfmt=PCTFMT)
for c, v in zip(FCST, borr_m):   put(ws, f'{c}36', v, numfmt=XFMT)
for c, v in zip(FCST, ol_pct):   put(ws, f'{c}37', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}38', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}39', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}40', v, numfmt=PCTFMT)
for c, v in zip(FCST, eq_raise): put(ws, f'{c}41', v)
for c, v in zip(FCST, eq_sh):    put(ws, f'{c}42', v)
note(ws, 46, 'Net Advances growth: FY23A-26A actual CAGR ~32% (distorted by BOTH mergers). Consolidated guidance is 23-25% '
             'AUM CAGR to FY28 - but that includes the faster-growing TCHFL book (not in this standalone model) and treats '
             'the recovering Motor Finance book as growth; standalone MF is a near-term drag (book shrank Rs 33.5k->24.4k Cr '
             'Mar-25 to Jun-26, guided to resume growth Q2/Q3 FY27). Standalone modeled at 20% FY27E tapering to 15% FY30E. '
             'Borrowings/Net Advances multiple: FY26A actual 0.877x (borrowings incl. lease 1,61,849 / net advances 1,84,475); '
             'held ~0.90-0.91x - i.e. borrowings roughly track the book, with Net Worth + the FY29E raise funding the rest, '
             'solved so Cash & Bank (the plug) stays positive and grows sensibly. Consolidated D/E guidance is 6.2-6.3x; '
             'standalone runs lower-levered (post-IPO Tier I 15.9%, CRAR 19.0%). Equity Raise Rs 7,000 Cr in FY29E: '
             'management guided "well capitalised till June-September 2028" - one raise placed in FY29E, ~34 Cr new shares at '
             'a notional ~Rs 350; timing/size is a modeled placeholder, not guidance. Investments held ~5-6% of net advances '
             '(mostly strategic stakes in subs/JV + treasury). Fixed Assets: capex roll-forward net of Depreciation.')

wb.save(OUTFILE); print("BS assumptions written.")

# BS forecast formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7',  f'={p}7+{c}42', 'formula')
    put(ws, f'{c}6',  f'={c}7*$B$44', 'formula')
    put(ws, f'{c}8',  f'={p}8+PL!{c}58-PL!{c}69+{c}41-{c}42*$B$44', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}35)', 'formula')
    put(ws, f'{c}11', f'={c}36*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}37*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}38*{c}16', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}40)-PL!{c}33', 'formula')
    put(ws, f'{c}19', f'={c}39*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')
wb.save(OUTFILE); print("BS forecast formulas written.")

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & ECL - STAGE 1/2/3 (Rs Cr) - Standalone, On-Book Loans')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances & Stage-wise Classification')
label(ws, 5, 'Gross Advances (On-Book, Rs Cr) = BS Loans + Total ECL Allowance')
label(ws, 6, 'Total ECL Allowance (Rs Cr)')
label(ws, 7, 'Stage 3 (%, of Gross Advances)')
label(ws, 8, 'Stage 2 (%, of Gross Advances)')
label(ws, 9, 'Stage 1 (%, of Gross Advances, residual)')
label(ws, 10, 'Stage 3 Gross (Rs Cr) = GNPA')
label(ws, 11, 'Stage 2 Gross (Rs Cr)')
label(ws, 12, 'Stage 1 Gross (Rs Cr)')
# historical ECL allowance (S1&2 + S3): FY23A n/a (pre-merger RBI basis not restated)
ecl_hist = [None, 2632.61, 3864.26, 4372.34]
s3_hist  = [None, 0.01712, 0.02331, 0.02606]
s2_hist  = [None, 0.01574, 0.02105, 0.01572]
for c, v in zip(HIST, ecl_hist):
    if v is not None: put(ws, f'{c}6', v)
for c, v in zip(HIST, s3_hist):
    if v is not None: put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, s2_hist):
    if v is not None: put(ws, f'{c}8', v, numfmt=PCTFMT)
put(ws, 'B6', 0, 'input')                 # FY23A: ECL not restated -> treat gross == net
put(ws, 'B7', 'n/a', 'input', numfmt='General')   # FY23A stage-wise deliberately n/a
put(ws, 'B8', 'n/a', 'input', numfmt='General')
s3_f = [0.0250, 0.0235, 0.0220, 0.0210]
s2_f = [0.0150, 0.0145, 0.0140, 0.0135]
for c, v in zip(FCST, s3_f): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(FCST, s2_f): put(ws, f'{c}8', v, numfmt=PCTFMT)
for c in HIST:
    put(ws, f'{c}5', f'=BS!{c}16+{c}6', 'formula')          # gross = net + (known) ECL
for c in FCST:
    # gross derived from net and the implied ECL rate (no feedback loop):
    # net = gross*(1 - [PCR*s3% + cov12*(s2%+s1%)])  ->  gross = net / (1 - k)
    put(ws, f'{c}5', f'=BS!{c}16/(1-({c}19*{c}7+{c}18*({c}8+(1-{c}7-{c}8))))', 'formula')
    put(ws, f'{c}6', f'={c}5-BS!{c}16', 'formula')          # total ECL = gross - net (ties by construction)
for c in ALLC:
    put(ws, f'{c}9', f'=IFERROR(1-{c}7-{c}8,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}7*{c}5,"n/a")', 'formula')
    put(ws, f'{c}11', f'=IFERROR({c}8*{c}5,"n/a")', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}9*{c}5,"n/a")', 'formula')
note(ws, 13, 'FY23A stage-wise is deliberately BLANK - the RBI IRACP disclosure for FY23 was not restated for the '
             'TCFSL/TCCL merger (it still shows the erstwhile CIC parent: Stage-1 gross Rs 453.72 Cr only), so no meaningful '
             'merged FY23A staging exists [AR2024 p.497, "*Refer note 49"]. FY24A-FY26A from the audited RBI IRACP-comparison '
             'tables [AR2025 p.531/536; AR2026 p.330-331]: Stage-3 gross 1,870.42 / 3,721.75 / 4,925.89 on total gross '
             '1,09,265 / 1,59,675 / 1,89,029. The FY24A->FY25A jump in GNPA% (1.71% -> 2.33%) is the Tata Motors Finance '
             'stressed CV/PV book entering the standalone entity. Standalone GNPA (2.6% FY26A) sits ABOVE the company-reported '
             'CONSOLIDATED GNPA (2.03%) because the low-NPA TCHFL home-loan book dilutes the consolidated ratio and Motor '
             'Finance (~8% GNPA) is the standalone drag ("1.5% GNPA / 0.5% NNPA excluding Motor Finance", Q1FY27). FY27E-30E '
             'modeled improving (MF book normalising, unsecured stress addressed pre-emptively via CGTMSE/CGFMU cover) - not '
             'a guided multi-year staging path.')

section(ws, 15, '2. ECL Coverage & Provision by Stage')
label(ws, 16, 'Stage 1 & 2 ECL Provision (Rs Cr)')
label(ws, 17, 'Stage 3 ECL Provision (Rs Cr)')
label(ws, 18, 'Stage 1 & 2 Coverage (%, of Stage 1+2 Gross)')
label(ws, 19, 'Stage 3 Coverage / PCR (%)')
s12cov_h = [None, 0.01088, 0.01080, 0.00867]   # S1&2 allowance / (S1+S2 gross)
pcr_h    = [None, 0.78374, 0.58601, 0.56363]
s12_prov_h = [None, 1166.68, 1683.26, 1595.98]
s3_prov_h  = [None, 1465.93, 2181.00, 2776.36]
for c, v in zip(HIST, s12_prov_h):
    if v is not None: put(ws, f'{c}16', v)
for c, v in zip(HIST, s3_prov_h):
    if v is not None: put(ws, f'{c}17', v)
for c, v in zip(HIST, s12cov_h):
    if v is not None: put(ws, f'{c}18', v, numfmt=PCTFMT)
for c, v in zip(HIST, pcr_h):
    if v is not None: put(ws, f'{c}19', v, numfmt=PCTFMT)
s12cov_f = [0.0090, 0.0090, 0.0090, 0.0090]
pcr_f    = [0.5700, 0.5700, 0.5800, 0.5800]
for c, v in zip(FCST, s12cov_f): put(ws, f'{c}18', v, numfmt=PCTFMT)
for c, v in zip(FCST, pcr_f):    put(ws, f'{c}19', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}16', f'={c}18*({c}11+{c}12)', 'formula')
    put(ws, f'{c}17', f'={c}19*{c}10', 'formula')
for c in ['C', 'D', 'E']:
    put(ws, f'{c}18', f'=IFERROR({c}16/({c}11+{c}12),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}10,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 20, 'FY24A-26A provisions from the audited stage split (S1&2 allowance 1,166.68/1,683.26/1,595.98; S3 allowance '
             '1,465.93/2,181.00/2,776.36). PCR fell 78% -> 56% FY24A->FY26A as the TMFL book (lower PCR on secured CV '
             'collateral, ~37% PCR) was absorbed. FY27E-30E: PCR held ~57-58% (modeled), S1&2 coverage ~0.90%.')

section(ws, 22, '3. GNPA / NNPA / Credit Cost')
label(ws, 23, 'GNPA (Rs Cr)')
label(ws, 24, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 25, 'GNPA (%, of Gross Advances)')
label(ws, 26, 'NNPA (%, of net of Stage 3 ECL)')
label(ws, 27, 'PCR (%) = Stage 3 ECL / GNPA (standard PCR)')
label(ws, 28, 'Impairment charge to P&L (Rs Cr)')
label(ws, 29, 'Credit Cost input (%, of Average Gross Advances) - drives forecast impairment')
label(ws, 30, 'Credit Cost (%, actual = P&L Impairment / Average Gross Advances) - feeds PL row 45', bold=True)
cc_f = [0.0155, 0.0145, 0.0138, 0.0130]
for c, v in zip(FCST, cc_f):
    put(ws, f'{c}29', v, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}23', f'=IFERROR({c}10,"n/a")', 'formula')
    put(ws, f'{c}24', f'=IFERROR({c}10-{c}17,"n/a")', 'formula')
    put(ws, f'{c}25', f'=IFERROR({c}23/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=IFERROR({c}24/({c}5-{c}17),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=IFERROR({c}17/{c}23,"n/a")', 'formula', numfmt=PCTFMT)
for c in HIST:
    put(ws, f'{c}28', f'=+PL!{c}43', 'formula')
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}28', f'={c}29*AVERAGE({p}5,{c}5)', 'formula')
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}5,{c}5)' if c != 'B' else f'{c}5'
    put(ws, f'{c}30', f'=IFERROR({c}28/{base},"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 31, 'Row 28 (impairment) for FY23A-26A links to the audited PL charge; for FY27E-30E it is credit-cost input '
             '(row 29) x average gross advances, and PL row 43 pulls row 28 back. FY27E credit cost 1.55% of average gross '
             'advances easing to 1.30% by FY30E - consolidated guidance is < 1.0%, but standalone runs ~50-60 bps higher on '
             'the Motor Finance drag, narrowing as MF normalises and the unsecured book (secured by CGTMSE/CGFMU) seasons. '
             'FY25A standalone credit cost was ~2.3% (TMFL front-loaded ECL); FY26A ~1.6%.')

section(ws, 33, '4. Consolidated Asset Quality (as reported) - reference only [PPTs]')
label(ws, 34, 'Consol GNPA (%)')
label(ws, 35, 'Consol NNPA (%)')
label(ws, 36, 'Consol PCR - Stage 3 (%)')
label(ws, 37, 'Consol Credit Cost (%, annualised, avg net loan book)')
con_gnpa = [None, 0.0147, 0.0187, 0.0203]
con_nnpa = [None, 0.0038, 0.0078, 0.0090]
con_pcr  = [None, None, None, 0.562]
con_cc   = [None, None, 0.014, 0.012]
for c, v in zip(HIST, con_gnpa):
    if v is not None: put(ws, f'{c}34', v, numfmt=PCTFMT)
for c, v in zip(HIST, con_nnpa):
    if v is not None: put(ws, f'{c}35', v, numfmt=PCTFMT)
for c, v in zip(HIST, con_pcr):
    if v is not None: put(ws, f'{c}36', v, numfmt=PCTFMT)
for c, v in zip(HIST, con_cc):
    if v is not None: put(ws, f'{c}37', v, numfmt=PCTFMT)
note(ws, 38, 'Consolidated (incl. Motor Finance): GNPA 1.47% (FY24) -> 1.87% (FY25) -> 2.03% (FY26); NNPA 0.38 -> 0.78 -> '
             '0.90%. Latest quarterly (Jun-26): GNPA 1.9%, NNPA 0.8%, PCR 56.9%. Motor Finance GNPA ~8%, PCR ~37%; Retail '
             'ex-MF ~1.5%, Home loans 0.7%, SME 0.6%, Corporate 0.1%. FY28 guidance: Net NPA < 1.0%.')

wb.save(OUTFILE); print("Asset Quality sheet written.")

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'SEGMENT PROFILE - YIELD & COST-OF-FUNDS BUILD, SEGMENT & AUM-MIX MEMO (Standalone)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Blended Yield on Loans (%) - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 5, 'Interest Income (Rs Cr, from PL)')
label(ws, 6, 'Average Gross Advances (Rs Cr)')
label(ws, 7, 'Blended Yield on Gross Advances (%) = Interest Income / Avg Gross Advances')
label(ws, 8, 'Blended Yield - FORECAST INPUT (%)')
yld_f = [0.1200, 0.1210, 0.1220, 0.1230]
for c, v in zip(FCST, yld_f):
    put(ws, f'{c}8', v, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE(\'Asset Quality\'!{p}5,\'Asset Quality\'!{c}5)' if c != 'B' else "'Asset Quality'!B5"
    put(ws, f'{c}5', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}6', f'={base}', 'formula')
    put(ws, f'{c}7', f'=IFERROR({c}5/{c}6,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 9, 'Historical implied blended yield: FY24A ~12.3%, FY25A ~14.7% (denominator understated - only a part-year of '
            'the Rs ~33k Cr TMFL book in the FY25 average), FY26A ~12.2%. This is a whole-book blend of low-yield secured '
            'corporate/SME/home-equity and higher-yield vehicle/unsecured retail. FY27E-30E input glides 12.00% -> 12.30% (~+10 bps/yr): '
            'management guides yields rising ~10 bps faster than cost of funds ("NIM +~10 bps for FY27"), driven by a higher '
            'mix of high-yield products and better pricing on incremental lending, with the unsecured book set to outgrow '
            'the overall book from Q3/Q4 FY27. Row 8 x Avg Gross Advances drives PL!Interest Income for FY27E-30E; '
            'FY23A-26A PL!Interest Income stays the audited hardcoded actual.')

section(ws, 11, '2. Instrument-level Cost of Funds (%) - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 12, 'Debt Securities (NCD + CP + MTN) - Mix (%)')
label(ws, 13, 'Bank Loans + WCDL + ICD + TL-from-others - Mix (%)')
label(ws, 14, 'ECB / Foreign Currency Borrowings - Mix (%)')
label(ws, 15, 'Subordinated + Perpetual + CRPS + Lease - Mix (%)')
label(ws, 16, 'Cost of Funds - Debt Securities (%)')
label(ws, 17, 'Cost of Funds - Bank Loans etc. (%)')
label(ws, 18, 'Cost of Funds - ECB / Foreign (%)')
label(ws, 19, 'Cost of Funds - Subordinated etc. (%)')
label(ws, 20, 'Blended Cost of Funds (%, weighted by mix)')
label(ws, 21, 'Average Borrowings (Rs Cr, from BS)')
label(ws, 22, 'Total Finance Costs by Instrument (Rs Cr)', bold=True)
# mix - FY26A exact from Note 14/15/16; FY24A/FY25A approximate; FY23A blank
mix_ds = {'C': 0.360, 'D': 0.353, 'E': 0.3485}
mix_bk = {'C': 0.470, 'D': 0.455, 'E': 0.4623}
mix_ec = {'C': 0.110, 'D': 0.135, 'E': 0.1412}
for c in ['C', 'D', 'E']:
    put(ws, f'{c}12', mix_ds[c], numfmt=PCTFMT)
    put(ws, f'{c}13', mix_bk[c], numfmt=PCTFMT)
    put(ws, f'{c}14', mix_ec[c], numfmt=PCTFMT)
    put(ws, f'{c}15', f'=1-{c}12-{c}13-{c}14', 'formula', numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}12', '=$E$12', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}13', '=$E$13', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}14', '=$E$14', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}15', f'=1-{c}12-{c}13-{c}14', 'formula', numfmt=PCTFMT)
# per-instrument CoF - calibrated so blended reproduces audited finance costs
cof_ds = {'C': 0.0751, 'D': 0.0920, 'E': 0.0722}
cof_bk = {'C': 0.0761, 'D': 0.0900, 'E': 0.0742}
cof_ec = {'C': 0.0554, 'D': 0.0633, 'E': 0.0541}
cof_sb = {'C': 0.0821, 'D': 0.0969, 'E': 0.0872}
for c in ['C', 'D', 'E']:
    put(ws, f'{c}16', cof_ds[c], numfmt=PCTFMT)
    put(ws, f'{c}17', cof_bk[c], numfmt=PCTFMT)
    put(ws, f'{c}18', cof_ec[c], numfmt=PCTFMT)
    put(ws, f'{c}19', cof_sb[c], numfmt=PCTFMT)
cof_ds_f = [0.0730, 0.0735, 0.0735, 0.0730]
cof_bk_f = [0.0750, 0.0755, 0.0755, 0.0750]
cof_ec_f = [0.0550, 0.0555, 0.0555, 0.0550]
cof_sb_f = [0.0880, 0.0885, 0.0885, 0.0880]
for c, v in zip(FCST, cof_ds_f): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(FCST, cof_bk_f): put(ws, f'{c}17', v, numfmt=PCTFMT)
for c, v in zip(FCST, cof_ec_f): put(ws, f'{c}18', v, numfmt=PCTFMT)
for c, v in zip(FCST, cof_sb_f): put(ws, f'{c}19', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}20', f'={c}12*{c}16+{c}13*{c}17+{c}14*{c}18+{c}15*{c}19', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}22', f'={c}20*{c}21', 'formula', bold=True)
note(ws, 23, 'Tata Capital discloses the borrowing composition (Note 14/15/16 - FY26A: Debt Securities 56,404 incl. CP '
             '7,153 & MTN 3,807 | Bank/WCDL/ICD/TL-others 74,817 | ECB/foreign 22,858 | Sub/Perpetual/CRPS/Lease 7,771) and '
             'a blended average cost of borrowings (PPT: ~7.8% FY24, ~8.7% FY25, ~7.1-7.4% recent) but NOT a per-instrument '
             'rate. Per-instrument rates (rows 16-19) are MODELED - calibrated so mix x rate x average borrowings reproduces '
             'the audited Finance Costs: FY24A Rs 6,645.67 Cr, FY25A Rs 10,889.48 Cr, FY26A Rs 11,022.86 Cr (model within '
             '~1-2% - see the check row on Ratios). FY25A rates are elevated (full inheritance of the higher-cost TMFL book '
             'before repricing); FY26A rates fall (repricing + policy-rate cuts + IPO deleveraging). FY27E: +8-10 bps '
             '(management guidance for the year) then broadly flat. Row 22 x nothing - it IS the finance-cost total that '
             'drives PL!Finance Costs for FY27E-30E; FY23A-26A PL!Finance Costs stays the audited hardcoded actual. '
             'FY23A mix/rates left blank (no FY22A borrowings base).')

section(ws, 25, '3. Ind AS 108 Operating Segments (standalone) - memo, Rs Cr [AR2024 p.426; AR2026 p.262]')
label(ws, 26, 'Segment Revenue - Financing Activity')
label(ws, 27, 'Segment Revenue - Investment Activity')
label(ws, 28, 'Segment Revenue - Others')
label(ws, 29, 'Segment Result (PBT) - Financing Activity')
label(ws, 30, 'Segment Result (PBT) - Investment Activity')
label(ws, 31, 'Segment Result (PBT) - Others')
label(ws, 32, 'Segment Assets - Financing Activity')
seg_rev_fin = [8558.31, 11967.90, 20480.63, 22210.37]
seg_rev_inv = [1244.36, 911.20, 1020.28, 227.01]
seg_rev_oth = [369.24, 427.23, 428.08, 627.60]
seg_res_fin = [1923.12, 2308.86, 2561.29, 3973.94]
seg_res_inv = [997.78, 719.47, 738.61, 172.37]
seg_res_oth = [126.34, 177.52, 64.39, 122.80]
seg_ast_fin = [87133.44, 115481.72, 170846.49, 196486.30]
for c, v in zip(HIST, seg_rev_fin): put(ws, f'{c}26', v)
for c, v in zip(HIST, seg_rev_inv): put(ws, f'{c}27', v)
for c, v in zip(HIST, seg_rev_oth): put(ws, f'{c}28', v)
for c, v in zip(HIST, seg_res_fin): put(ws, f'{c}29', v)
for c, v in zip(HIST, seg_res_inv): put(ws, f'{c}30', v)
for c, v in zip(HIST, seg_res_oth): put(ws, f'{c}31', v)
for c, v in zip(HIST, seg_ast_fin): put(ws, f'{c}32', v)
note(ws, 33, 'Financing Activity is ~93-96% of segment result and ~95%+ of segment assets across all four years - so the '
             'model treats Tata Capital as effectively single-segment (Investment Activity = strategic-stake dividends + '
             'PE gains, volatile and shrinking; Others = advisory / wealth / distribution / operating lease). No forecast '
             'by segment - the yield/cost builds above drive the whole-entity P&L.')

section(ws, 35, '4. Consolidated Business-line Net AUM (Rs Cr) - non-GAAP MIS, reference memo [Q1FY27 PPT p.19-20]')
label(ws, 36, 'Retail excl. Motor Finance (incl. TCHFL home loans & LAP)')
label(ws, 37, 'SME')
label(ws, 38, 'Corporate')
label(ws, 39, 'Motor Finance')
label(ws, 40, 'Total Consolidated Net AUM')
# only Mar-25 (D) and Mar-26 (E) are period-end fiscal points
put(ws, 'D36', 115405); put(ws, 'E36', 136280)
put(ws, 'D37', 56148);  put(ws, 'E37', 75965)
put(ws, 'D38', 25389);  put(ws, 'E38', 39640)
put(ws, 'D39', 33513);  put(ws, 'E39', 25390)
for c in ['D', 'E']:
    put(ws, f'{c}40', f'=SUM({c}36:{c}39)', 'formula', bold=True)
note(ws, 41, 'CONSOLIDATED (TCL + TCHFL + subs) business-line mix - deliberately NOT tied to the standalone model (consol '
             'Net AUM Mar-26 Rs 2,77,275 Cr vs standalone net loans Rs 1,84,475 Cr; the ~Rs 87k Cr gap is mostly TCHFL). '
             'Retail + SME = 85.4% of consol Net AUM (target 85-88%); unsecured retail 10.3%. Jun-26: Retail-ex-MF 1,43,035 '
             '| SME 80,567 | Corporate 42,456 | Motor Finance 24,445 | Total 2,90,502. Consol Net AUM history: Mar-23 '
             '~1,16,944 | Mar-24 ~1,57,875 | Mar-25 2,30,455 | Mar-26 2,77,275.')

section(ws, 43, '5. Company-disclosed Operating Parameters (consolidated, %) - reference [PPTs]')
label(ws, 44, 'Cost of Borrowings (%, avg)')
label(ws, 45, 'Net Interest Margin (%)')
label(ws, 46, 'Cost to Income (%, PPT definition)')
label(ws, 47, 'Return on Assets (%)')
label(ws, 48, 'Return on Equity (%)')
cob_d  = [None, 0.078, 0.087, 0.073]
nim_d  = [None, None, None, None]
cti_d  = [None, None, 0.416, 0.383]
roa_d  = [None, None, 0.017, 0.020]
roe_d  = [None, None, 0.123, 0.129]
for c, v in zip(HIST, cob_d):
    if v is not None: put(ws, f'{c}44', v, numfmt=PCTFMT)
for c, v in zip(HIST, cti_d):
    if v is not None: put(ws, f'{c}46', v, numfmt=PCTFMT)
for c, v in zip(HIST, roa_d):
    if v is not None: put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(HIST, roe_d):
    if v is not None: put(ws, f'{c}48', v, numfmt=PCTFMT)
note(ws, 49, 'Consolidated. FY28 guidance: RoA 2.5-2.7%, RoE 17-18%, Cost-to-Income 33-34%, Credit cost < 1.0%, Net NPA '
             '< 1.0%, AUM CAGR 23-25% (FY25-28E), PAT CAGR > 30%. Q1FY27A actuals (consol, incl. MF): RoA 2.3%, RoE 13.7%, '
             'Cost-to-Income 36.4%, Credit cost 1.0%, cost of borrowings 7.3%.')

wb.save(OUTFILE); print("Segment Profile sheet written.")

###############################################################################
# PL forecast formulas (now that BS, Asset Quality, Segment Profile exist)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}8*'Segment Profile'!{c}6", 'formula')     # Interest Income = yield x avg gross adv
    put(ws, f'{c}7',  f"='Segment Profile'!{c}22", 'formula')                            # Finance Costs = instrument build total
    put(ws, f'{c}13', f'={c}14*{p}65', 'formula')                                        # Fees (rate x prior Total Income)
    put(ws, f'{c}15', f'={p}15*(1+{c}16)', 'formula')                                    # Dividend Income
    put(ws, f'{c}17', f'={p}17*(1+{c}18)', 'formula')                                    # Rental Income
    put(ws, f'{c}19', f'={p}19*(1+{c}20)', 'formula')                                    # Net Gain on FV Changes
    put(ws, f'{c}21', f"={c}22*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')  # Derecognition
    put(ws, f'{c}23', f'={c}24*BS!{p}21', 'formula')                                     # Other Income
    put(ws, f'{c}32', f'={c}80*BS!{p}21', 'formula')                                     # Employee expense
    put(ws, f'{c}33', f'={c}81*BS!{p}18', 'formula')                                     # Depreciation
    put(ws, f'{c}34', f'={c}82*{c}28-{c}32-{c}33', 'formula')                            # Other Expenses (residual to hit Opex/NetRev)
    put(ws, f'{c}43', f"=+'Asset Quality'!{c}28", 'formula')                             # Impairment
    put(ws, f'{c}48', 0, 'formula')                                                       # Exceptional items
    put(ws, f'{c}53', f'={c}83*{c}49', 'formula')                                        # Current tax
    put(ws, f'{c}54', 0, 'formula')                                                       # Deferred tax
wb.save(OUTFILE); print("PL forecast formulas written.")

###############################################################################
# Disbursement-AUM sheet
###############################################################################
ws = new_sheet('Disbursement-AUM')
set_title(ws, 'LOAN BOOK / AUM (Rs Cr) - Standalone book roll-forward + Consolidated AUM memo')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Standalone On-Book Loans')
label(ws, 5, 'Gross Advances (On-Book, Rs Cr) = Asset Quality tab')
label(ws, 6, 'Net Advances (Rs Cr) = BS Loans')
label(ws, 7, 'Gross Advances Growth (%, YoY)')
label(ws, 8, 'Average Gross Advances (Rs Cr)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}5', f"=+'Asset Quality'!{c}5", 'formula')
    put(ws, f'{c}6', f'=+BS!{c}16', 'formula')
    put(ws, f'{c}7', f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8', f"=AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)" if c != 'B' else "='Asset Quality'!B5", 'formula')
note(ws, 9, 'Standalone gross on-book loans: FY23A ~80,390 (merged-restated) | FY24A 1,09,265 | FY25A 1,59,675 (+ TMFL) | '
            'FY26A 1,89,029. The FY24A->FY25A step is the TMFL amalgamation, not organic growth. No standalone disbursement '
            'time-series is disclosed (only consolidated AUM and indexed disbursement trends), so the book is rolled forward '
            'off a growth-rate assumption (BS tab), not a disbursement build.')

section(ws, 11, '2. Consolidated Net AUM (as reported) - memo, deliberately NOT tied to the standalone book')
label(ws, 12, 'Consolidated Net AUM (Rs Cr)')
label(ws, 13, 'Consolidated Net AUM Growth (%, YoY)')
label(ws, 14, 'Standalone Net Advances as % of Consolidated Net AUM')
con_aum = [116944, 157875, 230455, 277275]
for c, v in zip(HIST, con_aum):
    put(ws, f'{c}12', v)
for c in HIST:
    p = prev_col(c)
    put(ws, f'{c}13', f'=IFERROR({c}12/{p}12-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}14', f'=IFERROR({c}6/{c}12,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 15, 'Consolidated Net AUM (TCL + TCHFL + subs, MIS/investor-presentation basis): Mar-23 ~1,16,944 | Mar-24 '
             '~1,57,875 | Mar-25 2,30,455 | Mar-26 2,77,275 | Jun-26 2,90,502 Cr. Standalone net advances are ~63-67% of '
             'consolidated Net AUM - the balance is overwhelmingly Tata Capital Housing Finance. Management guides '
             'consolidated AUM CAGR of 23-25% to FY28.')

section(ws, 17, '3. Q1FY27A Reference (Jun-2026, most recent disclosed quarter) - consolidated')
label(ws, 18, 'Consolidated Net AUM (Rs Cr)')
label(ws, 19, 'Consolidated Gross Loans (Rs Cr)')
label(ws, 20, 'Consolidated PAT for the quarter (Rs Cr)')
label(ws, 21, 'TCHFL Net AUM (Rs Cr)')
put(ws, 'B18', 290502); put(ws, 'B19', 286381); put(ws, 'B20', 1547); put(ws, 'B21', 89416)
note(ws, 22, 'Reference only. Consol AUM +22.3% YoY (+28% ex-Motor Finance); PAT +56% YoY. TCHFL AUM +24% YoY, PAT Rs 532 Cr '
             '(+29% YoY), RoA 2.5%, RoE 18.4%.')

wb.save(OUTFILE); print("Disbursement-AUM sheet written.")

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND (Rs Cr) - CONSOLIDATED, as company-disclosed (incl. Motor Finance)')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 2, 'Source: "Consolidated Financial Performance" pages of the Q2FY26-Q1FY27 investor PPTs. TMFL merger effective '
            '8-May-2025, so Q1FY26 is the first combined quarter and earlier quarters are not comparable - only 5 quarters '
            'shown. Primary reported lines hardcoded; NII/PPOP/PBT are as-reported (PPT gives them directly). GNPA%/NNPA%/'
            'CRAR are STANDALONE regulatory ratios shown alongside the consolidated P&L for trend reading.')

qd = {
 5:  ('Net AUM', [237508, 243896, 260698, 277275, 290502]),
 6:  ('Gross Loans', [233399, 239960, 257140, 273392, 286381]),
 7:  ('Net Loans', [228579, 234991, 251890, 268203, 281083]),
 9:  ('Net Interest Income', [2866, 3006, 3318, 3477, 3571]),
 10: ('Fee Income', [576, 663, 668, 701, 692]),
 11: ('Investment Income', [184, 105, 66, -32, 193]),
 12: ('Net Total Income', [3626, 3774, 4052, 4146, 4455]),
 13: ('Operating Expense', [1335, 1497, 1555, 1586, 1621]),
 14: ('Pre-Provisioning Operating Profit', [2291, 2277, 2497, 2560, 2835]),
 15: ('Loan Losses & Provisions', [909, 773, 759, 582, 676]),
 16: ('Profit Before Tax', [1383, 1503, 1738, 1978, 2159]),
 17: ('Profit After Tax (owners)', [990, 1097, 1257, 1502, 1547]),
 19: ('Cost to Income Ratio (%)', [0.368, 0.397, 0.384, 0.383, 0.364]),
 20: ('Credit Cost (%, ann., avg net loans)', [0.016, 0.013, 0.012, 0.009, 0.010]),
 21: ('Return on Assets (%, ann.)', [0.018, 0.019, 0.021, 0.023, 0.023]),
 22: ('Return on Equity (%, ann.)', [0.125, 0.130, 0.131, 0.139, 0.137]),
 24: ('Gross Stage 2 (Rs Cr)', [4734, 4544, 4243, 3621, 3633]),
 25: ('Gross Stage 3 (Rs Cr)', [4788, 5369, 5747, 5541, 5494]),
 26: ('Total Provisions (Rs Cr)', [4639, 4780, 5040, 5080, 5148]),
 27: ('GNPA (%)', [0.021, 0.022, 0.022, 0.020, 0.019]),
 28: ('NNPA (%)', [0.010, 0.011, 0.010, 0.009, 0.008]),
 29: ('PCR - Stage 3 (%)', [0.539, 0.528, 0.536, 0.562, 0.569]),
 30: ('Avg Cost of Borrowings (%)', [0.078, 0.072, 0.071, 0.072, 0.073]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab, bold=(r in (12, 14, 16, 17)))
    pct = r in (19, 20, 21, 22, 27, 28, 29, 30)
    for c, v in zip(QCOLS, vals):
        put(ws, f'{c}{r}', v, numfmt=(PCTFMT if pct else NUMFMT), bold=(r in (12, 14, 16, 17)))
label(ws, 8, 'NII margin check (NTI - Opex - Provisions vs PBT)')
for c in QCOLS:
    put(ws, f'{c}8', f'={c}12-{c}13-{c}15-{c}16', 'check')
note(ws, 32, 'Full-year consolidated (incl. Motor Finance): FY25 -> FY26 -- NII 10,694 -> 12,667 | Net Total Income 12,978 '
             '-> 15,597 | Opex 5,404 -> 5,973 | PPOP 7,574 -> 9,624 | Provisions 2,806 -> 3,023 | PBT 4,768 -> 6,602 | PAT '
             '(owners) 3,665 -> 4,846. Row 8 is a small rounding check (each PPT line independently rounded to Rs Cr).')

ws.column_dimensions['A'].width = 46
wb.save(OUTFILE); print("Quarterly sheet written.")

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY (RBI Scale-Based Regulation, Standalone)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Funds (Rs Cr)')
label(ws, 5, 'Tier I Capital')
label(ws, 6, 'Tier II Capital')
label(ws, 7, 'Total Capital', bold=True)
t1_h = [None, 14265.51, 21572.86, 32126.27]
t2_h = [None, 5838.14, 6993.44, 6292.06]
for c, v in zip(HIST, t1_h):
    if v is not None: put(ws, f'{c}5', v)
for c, v in zip(HIST, t2_h):
    if v is not None: put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'=IFERROR({c}5+{c}6,"n/a")', 'formula', bold=True)
label(ws, 9, 'Modeled Annual Tier II Increment (Rs Cr)')
t2_inc = [200, 300, 400, 400]
for c, v in zip(FCST, t2_inc):
    put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}58-PL!{c}69+BS!{c}41', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 10, 'Source: audited "Capital to Risk Assets Ratio" disclosures [AR2024 p.~497; AR2025 p.~537; AR2026 p.268/331]. '
             'FY23A blank - CIC parent basis, not restated for the merger (disclosed CRAR was 64.34%). FY26A Tier I '
             '32,126.27 (CET1 30,230.27 + perpetual 1,896.00) rebuilt by the IPO (Rs 6,846 Cr fresh) + rights (Rs 1,752 Cr). '
             'FY27E-30E: Tier I rolls forward as prior + PAT - dividend + FY29E equity raise (Rs 7,000 Cr per the '
             '"capitalised till Jun-Sep 2028" guidance); Tier II a modeled Rs 200-400 Cr/yr sub-debt increment.')

section(ws, 12, '2. Risk Weighted Assets')
label(ws, 13, 'Total Assets (Rs Cr, from BS)')
label(ws, 14, 'RWA / Total Assets Multiplier (x)')
label(ws, 15, 'Risk Weighted Assets (Rs Cr)')
label(ws, 16, 'RWA / Total Assets (%, memo)')
rwa_h = [None, 120237.0, 170037.0, 202629.0]
for c in ALLC:
    put(ws, f'{c}13', f'=+BS!{c}21', 'formula')
for c, v in zip(HIST, rwa_h):
    if v is not None: put(ws, f'{c}15', v)
rwa_m = [0.96, 0.96, 0.96, 0.96]
for c, v in zip(FCST, rwa_m):
    put(ws, f'{c}14', v, numfmt=XFMT)
for c in FCST:
    put(ws, f'{c}15', f'={c}14*{c}13', 'formula')
for c in ALLC:
    put(ws, f'{c}16', f'=IFERROR({c}15/{c}13,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 17, 'RWA back-solved from the disclosed ratios (Tier I capital / Tier I %): FY24A ~1,20,237 | FY25A ~1,70,037 | '
             'FY26A ~2,02,629 Cr - a stable 94-98% of Total Assets. FY27E-30E held at 0.96x Total Assets (modeled).')

section(ws, 19, '3. Capital Adequacy Ratios')
label(ws, 20, 'Tier I (%)')
label(ws, 21, 'Tier II (%)')
label(ws, 22, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 23, 'CRAR - as disclosed (%) [memo]')
crar_disc = [0.6434, 0.1672, 0.1680, 0.1896]
for c in ALLC:
    put(ws, f'{c}20', f'=IFERROR({c}5/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}6/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}20+{c}21,"n/a")', 'formula', numfmt=PCTFMT, bold=True)
for c, v in zip(HIST, crar_disc):
    put(ws, f'{c}23', v, numfmt=PCTFMT)
note(ws, 24, 'Historical CRAR ties to the audited disclosure: FY24A 16.72% (Tier I 11.86%), FY25A 16.80% (Tier I 12.69%; '
             'AR2025 first reported 16.91%, AR2026 restated to 16.80% post-PPA), FY26A 18.96% (Tier I 15.85%). FY23A 64.34% '
             'shown as memo only - erstwhile CIC parent, not comparable. RBI minimum for NBFC-Upper-Layer = 15%; management '
             'targets 200-250 bps above the mandated CET-1 threshold. Model CRAR eases toward ~16-17% by FY30E as ~16-20% '
             'RWA growth outpaces retained-earnings capital, with the single FY29E raise (Rs 7,000 Cr) the swing factor.')

section(ws, 26, '4. Q1FY27A Reference (Jun-2026)')
label(ws, 27, 'CRAR (%, standalone)')
label(ws, 28, 'Total Equity (Rs Cr, consolidated)')
label(ws, 29, 'Total Borrowings / Total Equity (x, consolidated)')
put(ws, 'B27', 0.1850, numfmt=PCTFMT)
put(ws, 'B28', 46237)
put(ws, 'B29', 5.3, numfmt=XFMT)
note(ws, 30, 'Consolidated D/E guidance 6.2-6.3x (housing 7.2-7.3x, NBFC 5.5-5.6x). "Well capitalised till June-September '
             '2028."')

wb.save(OUTFILE); print("Capital Adequacy sheet written.")

###############################################################################
# Ratios sheet  (Rs Million on this tab)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'TATA CAPITAL LIMITED - RATIO ANALYSIS')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 326
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
ws['B3'].font = f_input()
ws['A4'] = ('UNITS: absolute Rs figures on THIS TAB ONLY are in Rs MILLION (= Rs Crore x 10). Every other tab is in '
            'Rs Crore. Percentages, x-ratios and per-share values are unaffected. CMP default = Rs 326 (IPO price) - '
            'overwrite B3 with a live quote; it is preserved across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         10: ('Non-Interest & Other Income', 25), 11: ('Net Revenue', 28), 12: ('Total Operating Expenses', 35),
         13: ('Pre-Provisioning Operating Profit', 40), 14: ('Impairment / Provisions', 43),
         15: ('Profit Before Tax', 49), 16: ('Tax', 55), 17: ('Profit After Tax', 58),
         18: ('Total Income (audited)', 65)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Share Capital', 6), 22: ('Other Equity', 8), 23: ('Net Worth', 9), 24: ('Borrowings', 11),
         25: ('Other Liabilities', 12), 26: ('Loans (Net Advances)', 16), 27: ('Investments', 17),
         28: ('Fixed Assets', 18), 29: ('Other Assets', 19), 30: ('Cash & Bank', 20), 31: ('Total Assets', 21)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 31)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 31)))

section(ws, 33, 'Growth (%, YoY)')
set_years(ws, 33, ALLC, YALL)
gr = {34: ('Interest Income', 7), 35: ('Net Interest Income', 9), 36: ('Net Revenue', 11),
      37: ('PPOP', 13), 38: ('PAT', 17), 39: ('Loans (Net Advances)', 26), 40: ('Net Worth', 23),
      41: ('Total Assets', 31)}
for r, (lab, src) in gr.items():
    label(ws, r, lab)
    for c in ALLC:
        p = prev_col(c)
        put(ws, f'{c}{r}', f'=IFERROR({c}{src}/{p}{src}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 43, 'Asset Quality & Capital')
set_years(ws, 43, ALLC, YALL)
label(ws, 44, 'GNPA (%)')
label(ws, 45, 'NNPA (%)')
label(ws, 46, 'PCR (%)')
label(ws, 47, 'Credit Cost (%, of avg gross advances)')
label(ws, 48, 'CRAR (%)')
label(ws, 49, 'Tier I (%)')
for c in ALLC:
    put(ws, f'{c}44', f"=+'Asset Quality'!{c}25", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f"=+'Asset Quality'!{c}26", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}46', f"=+'Asset Quality'!{c}27", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}47', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}48', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', f"=+'Capital Adequacy'!{c}20", 'formula', numfmt=PCTFMT)

section(ws, 51, 'Yields / Margins')
set_years(ws, 51, ALLC, YALL)
label(ws, 52, 'Yield on Gross Advances (%) = Interest Income / Avg Gross Advances')
label(ws, 53, 'Cost of Funds (%) = Finance Costs / Avg Borrowings')
label(ws, 54, 'Spread (%) = Yield - Cost of Funds')
label(ws, 55, 'NIM (%) = NII / Avg Gross Advances')
label(ws, 56, 'Cost to Income (%, model = Opex / Net Revenue)')
label(ws, 57, 'Cost to Average Assets (%)')
label(ws, 58, 'Debt / Equity (x)')
label(ws, 59, 'CoF build check: Model Finance Cost / Audited (%) [hist only]')
for c in ALLC:
    p = prev_col(c)
    b_ga = f"AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)" if c != 'B' else "'Asset Quality'!B5"
    b_bo = f'AVERAGE(BS!{p}11,BS!{c}11)' if c != 'B' else 'BS!B11'
    put(ws, f'{c}52', f'=IFERROR(PL!{c}5/{b_ga},"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}53', f'=IFERROR(PL!{c}7/{b_bo},"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'={c}52-{c}53', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR(PL!{c}9/{b_ga},"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=+PL!{c}37', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}57', f'=+PL!{c}38', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}58', f'=+BS!{c}11/BS!{c}9', 'formula', numfmt=XFMT)
for c in ['C', 'D', 'E']:
    put(ws, f'{c}59', f"=IFERROR('Segment Profile'!{c}22/PL!{c}7,\"n/a\")", 'formula', numfmt=PCTFMT)

section(ws, 61, 'Valuation Table')
set_years(ws, 61, ALLC, YALL)
label(ws, 62, 'Net Profit (Rs Mn)')
label(ws, 63, 'Shares in Issue (Mn)')
label(ws, 64, 'EPS (Rs)')
label(ws, 65, 'PE (x)')
label(ws, 66, 'Book Value per Share (Rs)')
label(ws, 67, 'P/BV (x)')
label(ws, 68, 'Adj. Book Value per Share (Rs) = (Net Worth - NNPA) / Shares')
label(ws, 69, 'P/ABV (x)')
label(ws, 70, 'RoAA (%) = PAT / Avg Total Assets')
label(ws, 71, 'RoAE (%) = PAT / Avg Net Worth')
label(ws, 72, 'Dividend per Share (Rs)')
label(ws, 73, 'Dividend Yield (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}62', f'={c}17', 'formula')
    put(ws, f'{c}63', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}64', f'=IFERROR({c}62/{c}63,"n/a")', 'formula')
    put(ws, f'{c}65', f'=IFERROR($B$3/{c}64,"n.m.")', 'formula')
    put(ws, f'{c}66', f'=IFERROR({c}23/{c}63,"n/a")', 'formula')
    put(ws, f'{c}67', f'=IFERROR($B$3/{c}66,"n.m.")', 'formula')
    put(ws, f'{c}68', f"=IFERROR(({c}23-'Asset Quality'!{c}24*10)/{c}63,\"n/a\")", 'formula')
    put(ws, f'{c}69', f'=IFERROR($B$3/{c}68,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}70', f'=IFERROR({c}17/{c}31,"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}71', f'=IFERROR({c}17/{c}23,"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}70', f'=IFERROR({c}17/AVERAGE({p}31,{c}31),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}71', f'=IFERROR({c}17/AVERAGE({p}23,{c}23),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}72', f'=IFERROR(PL!{c}69/BS!{c}7,"n/a")', 'formula')
    put(ws, f'{c}73', f'=IFERROR({c}72/$B$3,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 74, 'CMP (B3) defaults to the Rs 326 IPO price - overwrite with a live quote (preserved across rebuilds). '
             'RoAA/RoAE for FY23A use closing balances (no prior column); FY24A onward use two-period averages. '
             'FY26A per-share metrics use period-end shares (424.49 Cr) - EPS here will read low vs the reported basic '
             'EPS of Rs 7.77 (weighted-avg 411.99 Cr) because the IPO/rights/merger shares were issued mid-year.')

section(ws, 76, 'Du Pont (%, of Average Total Assets)')
set_years(ws, 76, ALLC, YALL)
label(ws, 77, 'Net Interest Income')
label(ws, 78, 'Add: Non-Interest & Other Income')
label(ws, 79, 'Less: Operating Expenses')
label(ws, 80, 'Less: Impairment / Provisions')
label(ws, 81, 'Less: Exceptional Items')
label(ws, 82, 'PBT Margin')
label(ws, 83, 'Less: Tax')
label(ws, 84, 'RoAA')
label(ws, 85, 'Leverage (x) = Avg Total Assets / Avg Net Worth')
label(ws, 86, 'RoAE (%) = RoAA x Leverage', bold=True)
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE(BS!{p}21,BS!{c}21)' if c != 'B' else 'BS!B21'
    bnw = f'AVERAGE(BS!{p}9,BS!{c}9)' if c != 'B' else 'BS!B9'
    put(ws, f'{c}77', f'=PL!{c}9/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}78', f'=PL!{c}25/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}79', f'=PL!{c}35/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f'=PL!{c}43/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f'=PL!{c}48/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'={c}77+{c}78-{c}79-{c}80-{c}81', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}83', f'=PL!{c}55/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}84', f'={c}82-{c}83', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}85', f'={base}/{bnw}', 'formula', numfmt=XFMT)
    put(ws, f'{c}86', f'={c}84*{c}85', 'formula', numfmt=PCTFMT, bold=True)

section(ws, 88, 'Reference - Management Guidance (Q1FY27 Call / FY28 Guidance slide) - CONSOLIDATED, not model inputs')
gd = {89: ('AUM CAGR (FY25-28E)', '23% - 25%'),
      90: ('PAT CAGR (FY25-28E)', '> 30%'),
      91: ('RoA (FY28E)', '2.5% - 2.7%'),
      92: ('RoE (FY28E)', '17% - 18%'),
      93: ('Cost-to-Income (FY28E)', '33% - 34%'),
      94: ('Credit Cost (FY28E)', '< 1.0%'),
      95: ('Net NPA (FY28E)', '< 1.0%'),
      96: ('Cost of Funds (FY27E)', '+8 - 10 bps for the year'),
      97: ('NIM (FY27E)', '+~10 bps for the year'),
      98: ('Consolidated D/E', '6.2x - 6.3x (housing 7.2-7.3x, NBFC 5.5-5.6x)'),
      99: ('Equity capital', 'Well capitalised till June-September 2028')}
for r, (k, v) in gd.items():
    label(ws, r, k)
    ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()
note(ws, 100, 'Guidance is CONSOLIDATED (incl. Motor Finance). This model is STANDALONE - its FY27E-30E output (see '
              'Executive Summary) will read below the consolidated targets because it excludes the faster-growing, '
              'higher-RoA TCHFL book and carries the full Motor Finance drag. Standalone RoA drifts toward ~1.8-2.0% and '
              'CRAR eases toward ~16-17% by FY30E on the modeled single FY29E raise.')

wb.save(OUTFILE); print("Ratios sheet written.")

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'TATA CAPITAL LIMITED - FINANCIAL MODEL EXECUTIVE SUMMARY')
ws['A3'] = ('Independently-built standalone financial model for Tata Capital Limited (NSE: TATACAP / BSE: 544574), '
            'following the Northern Arc / Manappuram house pattern. Built 09-Sep-2026 from 5 Annual Reports (FY22-FY26), '
            '4 quarterly investor presentations, 5 quarterly result filings and the Q1FY27 earnings call - see '
            'TATACAP_Financial_Data_Extract.md for full sourcing.')
ws['A3'].font = f_note()

section(ws, 5, '1. Entity history (why the columns are what they are)')
eh = {6: ('TCFSL + TCCL -> TCL', 'Common control, pooling. Appointed 1-Apr-2023, effective 1-Jan-2024. TCL '
                                 'ceased to be a CIC, became NBFC-ICC / Upper Layer. FY23A P&L/BS restated; RBI '
                                 'disclosures (CRAR, stage-wise) NOT restated.'),
      7: ('TMFL -> TCL', 'Tata Motors Finance amalgamated (Ind AS 103 acquisition). Appointed 1-Apr-2024, effective '
                         '8-May-2025. Swap 37:100 -> 18.39 Cr shares to TMF Holdings. Prior periods NOT restated -> '
                         'FY24A -> FY25A is a BASIS CHANGE.'),
      8: ('IPO', 'Oct-2025. Fresh issue 21.0 Cr sh @ Rs 326 (Rs 6,846 Cr primary); total issue Rs 15,512 Cr. RBI-mandated '
                 'NBFC-UL listing. Plus a Jul-2025 rights issue (5.11 Cr sh @ Rs 343).'),
      9: ('Modelling basis', 'STANDALONE (house default). TCHFL (~100% sub, ~1/3 of consolidated AUM) is a memo. All '
                             'investor-PPT headline KPIs are consolidated - flagged where they diverge.')}
for r, (k, v) in eh.items():
    ws[f'A{r}'] = k; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = v; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}')
    ws.row_dimensions[r].height = 42
ws.column_dimensions['B'].width = 24

section(ws, 11, "2. Model Output Summary (live-linked)")
set_years(ws, 12, ALLC, YALL)
om = {13: ('Total Income (Rs Cr)', 'PL', 65), 14: ('Net Revenue (Rs Cr)', 'PL', 28),
      15: ('PPOP (Rs Cr)', 'PL', 40), 16: ('PAT (Rs Cr)', 'PL', 58),
      17: ('Net Worth (Rs Cr)', 'BS', 9), 18: ('Net Advances (Rs Cr)', 'BS', 16),
      19: ('Total Assets (Rs Cr)', 'BS', 21)}
for r, (lab, sh, src) in om.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 20, 'Gross Advances (Rs Cr)')
label(ws, 21, 'EPS (Rs, period-end shares)')
label(ws, 22, 'RoAA (%)')
label(ws, 23, 'RoAE (%)')
label(ws, 24, 'NIM (%)')
label(ws, 25, 'GNPA (%) / Credit Cost (%)')
label(ws, 26, 'CRAR (%) / Tier I (%)')
for c in ALLC:
    put(ws, f'{c}20', f"=+'Asset Quality'!{c}5", 'formula')
    put(ws, f'{c}21', f'=+Ratios!{c}64', 'formula')
    put(ws, f'{c}22', f'=+Ratios!{c}70', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'=+Ratios!{c}71', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=+Ratios!{c}55', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=+Ratios!{c}44', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=+Ratios!{c}48', 'formula', numfmt=PCTFMT)

section(ws, 28, '3. Tab Map')
tm = {29: ('Ratios', 'P&L/BS in Rs Mn, growth, asset-quality & capital, yields/margins, valuation, Du Pont, guidance block.'),
      30: ('Segment Profile', 'Blended-yield build (drives PL Interest Income) + instrument cost-of-funds build (drives PL '
                              'Finance Costs); Ind AS 108 segment memo; consolidated business-line AUM-mix memo.'),
      31: ('PL', 'Full audited standalone Ind-AS P&L FY23A-26A + FY27E-30E, every line individually driven.'),
      32: ('BS', 'Standalone balance sheet, Cash & Bank the balancing plug (CHECK = 0 every forecast year); capital-'
                 'structure & ratings memo.'),
      33: ('Disbursement-AUM', 'Standalone loan-book roll-forward + consolidated Net AUM memo (deliberately unreconciled).'),
      34: ('Quarterly', '5 quarters (Q1FY26-Q1FY27) of consolidated as-reported trend - the first 5 combined-entity quarters.'),
      35: ('Asset Quality', 'Standalone Stage 1/2/3, GNPA/NNPA/PCR, credit-cost driver; consolidated asset-quality memo.'),
      36: ('Capital Adequacy', 'Tier I/II capital funds, RWA (back-solved from disclosed ratios), CRAR roll-forward.')}
for r, (k, v) in tm.items():
    ws[f'A{r}'] = k; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = v; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}')
    ws.row_dimensions[r].height = 30

note(ws, 38, 'Not modelled separately (small / subsidiary-level): the Yogloans gold-loan acquisition (~88.6% for up to '
             'Rs 318 Cr + Rs 93 Cr primary infusion; target > Rs 4,000 Cr book / +500 branches in 2.5-3 yrs) and the FY27 '
             'micro-housing acceleration (+100% FY27, +50-60% FY28) which sits in TCHFL. Standalone model output reads '
             'below the consolidated FY28 guidance (RoA 2.5-2.7%, RoE 17-18%) by design - it excludes the higher-RoA TCHFL '
             'book and carries the full Motor Finance drag. Verify a clean recalculation in Excel before external use; '
             'BS!CHECK ties to 0.00 every forecast column.')

wb.save(OUTFILE)
order = ['Executive Summary', 'Ratios', 'Segment Profile', 'PL', 'BS', 'Disbursement-AUM',
         'Quarterly', 'Asset Quality', 'Capital Adequacy']
wb._sheets = [wb[n] for n in order]
wb.save(OUTFILE)
print("Executive Summary written. Tab order:", wb.sheetnames)
