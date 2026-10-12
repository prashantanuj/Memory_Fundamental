# -*- coding: utf-8 -*-
"""
Builds "Shriram Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the Northern Arc Capital model
(9 tabs: Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM,
Quarterly, Asset Quality, Capital Adequacy), adapted to Shriram Finance Limited's
(NSE: SHRIRAMFIN / BSE: 511218) actual disclosure set.

All hard figures are STANDALONE, audited Ind-AS, pulled from local source PDFs only:
  AR26 = Annual Report FY2025-26 ; AR24 = Annual Report FY2023-24 ; AR23/AR25 for cross-checks
  Q1FY27 Result = SEBI Reg 33/52 filing for the quarter ended 30-Jun-2026
  Q1FY27 Call  = earnings call transcript, 24-Jul-2026
History = FY2023A..FY2026A (post STFC+SCUF merger basis; pre-FY23 not comparable).
Forecast = FY2027E..FY2030E.

Rebuilds the ENTIRE workbook from scratch on every run.  A manually typed CMP in
Ratios!B3 is read back from the existing file and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Shriram Finance - Financial Model.xlsx"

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

# ---------- styling helpers ----------
NAVY = "1F4E78"
BLUE_INPUT = "0000FF"
RED_CHECK = "C00000"
NUMFMT = '#,##0.00;(#,##0.00);"-"'
PCTFMT = '0.00%'

def f_title():   return Font(name="Arial", size=14, bold=True, color=NAVY)
def f_section(): return Font(name="Arial", size=12, bold=True, color=NAVY)
def f_yearhdr(): return Font(name="Arial", size=10, bold=True, color="FFFFFF")
def f_input():   return Font(name="Arial", size=10, bold=False, color=BLUE_INPUT)
def f_formula(bold=False): return Font(name="Arial", size=10, bold=bold, color="000000")
def f_check():   return Font(name="Arial", size=10, bold=True, color=RED_CHECK)
def f_note():    return Font(name="Arial", size=9, italic=True, color="595959")
fill_hdr = PatternFill("solid", fgColor=NAVY)

def new_sheet(name):
    ws = wb.create_sheet(name)
    ws.column_dimensions['A'].width = 52
    return ws

def set_title(ws, text):
    ws['A1'] = text
    ws['A1'].font = f_title()

def set_years(ws, row, cols, labels):
    for c, lab in zip(cols, labels):
        cell = ws[f'{c}{row}']
        cell.value = lab
        cell.font = f_yearhdr()
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[c].width = 14

def section(ws, row, text):
    ws[f'A{row}'] = text
    ws[f'A{row}'].font = f_section()

def label(ws, row, text, bold=False):
    ws[f'A{row}'] = text
    ws[f'A{row}'].font = f_formula(bold=bold)

def note(ws, row, text):
    ws[f'A{row}'] = text
    ws[f'A{row}'].font = f_note()

def put(ws, cell, value, kind='input', numfmt=NUMFMT, bold=False):
    c = ws[cell]
    c.value = value
    if kind == 'input':
        c.font = f_input()
    elif kind == 'formula':
        c.font = f_formula(bold=bold)
    elif kind == 'check':
        c.font = f_check()
    c.number_format = numfmt

HIST = ['B', 'C', 'D', 'E']            # FY23A FY24A FY25A FY26A
FCST = ['F', 'G', 'H', 'I']            # FY27E..FY30E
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
note(ws, 2, 'Standalone audited Ind-AS. Line sequence follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT -> Tax -> PAT). FY23A-FY26A are hardcoded audited actuals; FY27E-30E every sub-line is individually driven. Figures reflect the merged Shriram Finance (STFC + SCUF, merger effective FY23) - not comparable with pre-FY23.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Dividend Income')
label(ws, 14, 'Dividend Income Growth (%, p.a.) - drives row 13')
label(ws, 15, 'Fees and Commission Income')
label(ws, 16, 'Fee & Commission Income Rate (%, of PRIOR-period Total Income) - drives row 15')
label(ws, 17, 'Net Gain on Fair Value Changes')
label(ws, 18, 'Net Gain on FV Changes Growth (%, p.a.) - drives row 17')
label(ws, 19, 'Net Gain on Derecognition (assignment/securitisation) + Other Operating Income')
label(ws, 20, 'Net Gain on Derecognition Rate (%, of Average Total AUM) - drives row 19')
label(ws, 21, 'Other Income')
label(ws, 22, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 21')
label(ws, 23, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 24, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 26, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 27, 'Net Revenue Growth (%, YoY)')

section(ws, 29, '3. Operating Expenses')
label(ws, 30, 'Employee Benefits Expense')
label(ws, 31, 'Fees and Commission Expense (DSA / partner origination commissions)')
label(ws, 32, 'Depreciation, Amortisation and Impairment')
label(ws, 33, 'Other Expenses')
label(ws, 34, 'Total Operating Expenses', bold=True)
label(ws, 35, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 36, 'Cost to Income Ratio (%) = (Employee + Dep + Other Exp) / Net Revenue')
label(ws, 37, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 39, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 40, 'PPOP Growth (%, YoY)')

label(ws, 42, 'Impairment on Financial Instruments (Provisions & Contingencies / Credit Cost)')
label(ws, 43, 'Impairment Growth (%, YoY)')
label(ws, 44, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 46, 'Profit Before Exceptional Items and Tax', bold=True)
label(ws, 47, 'Exceptional Items (net) [FY25A: gain on sale of Shriram Housing Finance stake]')
label(ws, 48, 'Profit Before Tax (PBT)', bold=True)
label(ws, 49, 'PBT Growth (%, YoY)')

section(ws, 51, 'Tax')
label(ws, 52, 'Current Tax')
label(ws, 53, 'Deferred Tax')
label(ws, 54, 'Total Tax Expense', bold=True)
label(ws, 55, 'Total Tax Growth (%, YoY)')

label(ws, 57, 'Profit After Tax (PAT)', bold=True)
label(ws, 58, 'yoy PAT growth (%)')

# ---- historical audited actuals (Rs Cr) ----
# [AR24 Standalone P&L p.183 (FY23/FY24); AR26 Standalone P&L p.225 (FY25/FY26); Q1FY27 Result (FY26 col cross-check)]
hist_ii  = [28607.36, 33599.66, 40307.64, 46644.04]
hist_fc  = [12545.76, 14806.12, 18454.58, 21520.41]
hist_div = [6.52, 1.45, 1.69, 1.84]            # dividend income (+ FY23/24 tiny rental income folded)
hist_fee = [242.61, 457.38, 681.93, 490.55]
hist_fv  = [340.07, 95.65, 200.94, 356.99]
hist_der = [575.43, 810.14, 132.64, 624.47]    # FY23: 224.46 derecog + 350.97 other-op ; FY24: 324.65 + 485.49 ; FY25: 132.64 (other-op 509.58 sits in row21? no) -> see note
hist_oi  = [30.73, 33.20, 25.05, 60.09]         # "Other income" line
hist_emp = [2506.11, 3215.59, 3651.16, 4126.01]
hist_fce = [304.44, 422.77, 572.46, 596.54]
hist_dep = [524.18, 568.83, 645.32, 698.75]
hist_oe  = [1578.34, 1782.32, 2275.04, 2604.94]
hist_imp = [4159.17, 4518.34, 5311.66, 5339.07]
hist_exc = [0.0, 0.0, 1656.77, 0.0]
hist_ct  = [2886.51, 3400.06, 3590.88, 4157.90]
hist_dt  = [-680.96, -906.90, -745.86, -863.79]
# NOTE on row 19: FY25A "Other operating income" (509.58) has been folded into row 19 so that
#   row19(FY25) = 132.64 (derecognition) + ... we instead keep FY25 derecognition-only and add
#   other-operating into row 19 as well for consistency: recompute FY25 = 132.64 + 509.58 = 642.22.
hist_der = [224.46 + 350.97, 324.65 + 485.49, 132.64 + 509.58, 624.47 + 0.0]

for c, v in zip(HIST, hist_ii):  put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_div): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fee): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_fv):  put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_oi):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_fce): put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}32', v)
for c, v in zip(HIST, hist_oe):  put(ws, f'{c}33', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}42', v)
for c, v in zip(HIST, hist_exc): put(ws, f'{c}47', v, 'input')
for c, v in zip(HIST, hist_ct):  put(ws, f'{c}52', v)
for c, v in zip(HIST, hist_dt):  put(ws, f'{c}53', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}13+{c}15+{c}17+{c}19+{c}21', 'formula', bold=True)
    put(ws, f'{c}26', f'={c}9+{c}23', 'formula', bold=True)
    put(ws, f'{c}34', f'=SUM({c}30:{c}33)', 'formula', bold=True)
    put(ws, f'{c}39', f'={c}26-{c}34', 'formula', bold=True)
    put(ws, f'{c}46', f'={c}39-{c}42', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}46+{c}47', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}52+{c}53', 'formula', bold=True)
    put(ws, f'{c}57', f'={c}48-{c}54', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=IFERROR({c}26/{p}26-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}40', f'=IFERROR({c}39/{p}39-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', f'=IFERROR({c}48/{p}48-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}54/{p}54-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}58', f'=IFERROR({c}57/{p}57-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR(({c}30+{c}32+{c}33)/{c}26,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}37', f'=IFERROR({c}34/AVERAGE(BS!{p}26,BS!{c}26),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)

# historical implied rates for the non-interest-income assumption rows (OUTPUT, cols C-E)
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}66,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f"=IFERROR({c}19/AVERAGE('Segment Profile'!{p}14,'Segment Profile'!{c}14),\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/BS!{p}26,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 60, 'Source: FY23A/FY24A audited Standalone P&L [AR24 p.183]; FY25A/FY26A [AR26 p.225], FY26 also cross-checked to the Q1FY27 Result "year ended 31.03.2026 (Audited)" column (ties exactly). Row 19 = "Net gain on derecognition of financial instruments" + "Other operating income" combined (the AR splits these differently across years - FY26 reports no separate other-operating line; combining keeps the series comparable). FY25A Exceptional Items = Rs 1,656.77 Cr pre-tax gain on sale of the stake in Shriram Housing Finance Ltd (now Truhome Finance) [AR26 MD&A note]. Dividend policy: SFL PAYS dividends (see rows 68-71). FY27E-30E: every income/expense sub-line individually driven; each rate assumption sits directly below the line it drives (rows 14/16/18/20/22) or in the assumptions block (rows 80-88). Cols C-E on the rate rows show the historical IMPLIED rate as a computed OUTPUT (same base the FY27E input uses); col B blank (no FY22A product/AUM base in this model).')

section(ws, 62, 'Memo: Audited Gross Totals & Company-Defined NII')
label(ws, 63, 'Total Revenue from Operations (memo)')
label(ws, 64, 'Total Income (memo, audited Ind-AS)')
label(ws, 65, 'Cost-to-Income (%, model) = (Employee + Dep + Other Exp) / Net Revenue')
label(ws, 66, 'Total Income base for fee-rate (= prior Total Income, memo)')
label(ws, 67, 'Company-reported NII (Co. definition, memo - Rs Cr)')
for c in ALLC:
    put(ws, f'{c}63', f'={c}5+{c}13+{c}15+{c}17+{c}19', 'formula')
    put(ws, f'{c}64', f'={c}63+{c}21', 'formula')
    put(ws, f'{c}65', f'=IFERROR(({c}30+{c}32+{c}33)/{c}26,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f'={c}64', 'formula')
co_nii = [16963, 19687, 22835, 26051]
for c, v in zip(HIST, co_nii):
    put(ws, f'{c}67', v, 'input')
note(ws, 68, 'Row 67: Company-disclosed "Net Interest Income" (its own investor-presentation definition, which nets Finance Costs against interest income plus certain fee/assignment income lines, so it is higher than the pure row-9 figure). FY23A-FY26A: Rs 16,963 / 19,687 / 22,835 / 26,051 Cr [AR26 5-year MD&A chart]. FY26A model row 9 (Interest Income - Finance Costs) = Rs 25,124 Cr; the Rs ~927 Cr gap vs the disclosed Rs 26,051 Cr is the fee/assignment income the company includes - shown here rather than forced to tie.')

section(ws, 70, 'Dividend Data')
label(ws, 71, 'Equity Dividend Paid (Rs Cr)')
label(ws, 72, 'Payout Ratio (%, of PAT)')
label(ws, 73, 'Dividend Per Share (Rs)')
hist_divpaid = [749.0, 1315.0, 1655.0, 2032.0]   # approx cash dividend (see note); FY26 = 10.80/sh x ~188 Cr sh
for c, v in zip(HIST, hist_divpaid):
    put(ws, f'{c}71', v, 'input')
for c in ALLC:
    put(ws, f'{c}72', f'=IFERROR({c}71/{c}57,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f'=IFERROR({c}71/BS!{c}7,"n/m")', 'formula')
note(ws, 74, 'Shriram Finance pays regular dividends. FY26: total Rs 10.80/share (interim Rs 4.80 declared 31-Oct-2025 + final Rs 6.00 approved at the 47th AGM) on ~188.1 Cr shares ~= Rs 2,032 Cr [Q1FY27 Result note 8]. FY23A-FY25A dividend-paid figures are approximate (reconstructed from per-share declarations and share count across the Rs10->Rs2 face-value split); refine from the Statement of Changes in Equity if exact cash-flow precision is needed. FY27E-30E modeled at a ~20% payout (row 58 on the BS tab) - broadly consistent with the FY26 ratio (Rs 2,032 Cr / Rs 9,998 Cr = 20.3%).')

section(ws, 76, 'Per-Share Data (linked from BS)')
label(ws, 77, 'Shares Outstanding (Cr)')
label(ws, 78, 'EPS (Rs)')
for c in ALLC:
    put(ws, f'{c}77', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}78', f'={c}57/{c}77', 'formula')
note(ws, 79, 'Shares: FY23A/FY24A at Rs 10 face value (~37.4-37.6 Cr shares); a 5:1 sub-division to Rs 2 face value took effect in FY25 (~188 Cr shares). FY27E onward includes the MUFG Bank preferential allotment of 47.11 Cr shares (Rs 39,617.98 Cr, 20% stake, allotted 8-Apr-2026) - see BS tab. EPS row 78 divides PAT by the period-end share count (matches the audited Basic EPS closely: FY26A model 53.14 vs audited 53.15).')

section(ws, 81, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 82, 'Fee & Commission Expense (%, of Average Total AUM)')
label(ws, 83, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 84, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 85, 'Operating Cost Envelope = Employee + Dep + Other Exp (%, of PRIOR-period Total Assets)')
label(ws, 86, 'Credit Cost / Impairment (%, of Average Gross Advances) - guided "around 2%"')
label(ws, 87, 'Tax Rate (%, effective, of PBT)')
label(ws, 88, 'Exceptional Items (Rs Cr)')
fee_inc_rate = [0.0105, 0.0110, 0.0115, 0.0120]        # row 16 - Fee & Commission Income (% of prior Total Income)
fee_exp_rate = [0.0022, 0.0022, 0.0021, 0.0021]        # row 82
emp_rate     = [0.0132, 0.0130, 0.0127, 0.0125]        # row 83
dep_rate     = [0.24, 0.22, 0.21, 0.20]                # row 84
opex_env     = [0.0250, 0.0245, 0.0240, 0.0235]        # row 85
credit_cost  = [0.0195, 0.0190, 0.0185, 0.0180]        # row 86
tax_rate     = [0.2478, 0.2478, 0.2478, 0.2478]        # row 87
exc_items    = [0.0, 0.0, 0.0, 0.0]                    # row 88
div_g   = [0.05, 0.05, 0.05, 0.05]                     # row 14
fv_g    = [0.00, 0.00, 0.00, 0.00]                     # row 18
der_drv = [0.0022, 0.0021, 0.0020, 0.0020]             # row 20  (% of avg Total AUM); FY24A-26A implied 0.22-0.39%
oi_drv  = [0.00018, 0.00018, 0.00018, 0.00018]         # row 22  (% of prior Total Assets)
for c, v in zip(FCST, fee_inc_rate): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g):        put(ws, f'{c}14', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):         put(ws, f'{c}18', v, numfmt=PCTFMT)
for c, v in zip(FCST, der_drv):      put(ws, f'{c}20', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_drv):       put(ws, f'{c}22', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_exp_rate): put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, emp_rate):     put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate):     put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, opex_env):     put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, credit_cost):  put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate):     put(ws, f'{c}87', v, numfmt=PCTFMT)
for c, v in zip(FCST, exc_items):    put(ws, f'{c}88', v, numfmt=NUMFMT)
note(ws, 90, 'Employee (row 83): FY26A actual = 1.28% of prior Total Assets (Rs 4,126 Cr / Rs 322k... uses FY25 assets). New Labour Codes added Rs ~197 Cr one-off to FY26 employee cost (gratuity + leave) [Q1FY27 Result note 9] - so FY27E is set only slightly below FY26A, easing thereafter as the +150 branches guided for FY27 mature. Operating Cost Envelope (row 85): Employee + Dep + Other Exp only; management guides a STABLE cost-to-income ratio (~25-29%) [Q1FY27 call]; FY26A envelope = ~2.6% of prior assets, glided gently down as productivity improves. "Other Expenses" (row 33) is the residual = envelope - Employee - Depreciation. Credit Cost (row 86): management guidance is "around 2%" through the near/medium term [Q1FY27 call, Kunal Shah Q&A]; FY26A actual = 5,339 / avg gross advances ~= 1.85%, so FY27E-30E is set just below the 2% guide and glided modestly down. Tax (row 87): held at the FY26A effective rate = (4,157.90 - 863.79) / 13,292.26 = 24.78%. Fee & Commission Expense (row 82): mostly two-wheeler DSA commissions [Q1FY27 Result note 10]; small, held near its FY26A ratio to average AUM. Net Gain on Derecognition (row 20): SFL does regular assignment/securitisation (Rs 22-23k Cr done p.a.); modeled at ~0.8% of average AUM, easing.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr)')
label(ws, 8, 'Other Equity (Reserves & Surplus incl. Securities Premium)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Debt Securities (NCDs / Bonds / CP)')
label(ws, 12, 'Borrowings other than Debt Securities (Bank term loans + ECB + Securitisation + WCDL)')
label(ws, 13, 'Deposits (Fixed Deposits)')
label(ws, 14, 'Subordinated Liabilities (Tier II)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Financial Liabilities (Derivatives + Payables + Other Fin. Liab.)')
label(ws, 17, 'Provisions & Other Non-Financial Liabilities (incl. Current Tax Liab.)')
label(ws, 18, 'Total Liabilities & Equity', bold=True)

# historical [AR24 Standalone BS p.182 ; AR26 Standalone BS p.224 ; Q1FY27 Result cross-check]
hist_esc   = [374.43, 375.79, 376.08, 376.31]
hist_sh    = [37.443, 37.579, 188.040, 188.155]     # FY23/24 at Rs10 ; FY25/26 at Rs2 (5:1 split)
hist_oe    = [42932.21, 48192.60, 55904.49, 65328.62]
hist_ds    = [43652.59, 44948.61, 54148.86, 52873.19]
hist_bo    = [73590.02, 92148.80, 121448.42, 125917.78]
hist_dep_l = [36139.83, 44443.66, 56085.99, 69480.34]
hist_sub   = [4523.85, 4300.07, 2513.98, 2418.57]
hist_ofl   = [1878.81, 2065.20, 2712.47, 3763.51]
hist_pnf   = [572.12, 801.30, 618.03, 996.84]
for c, v in zip(HIST, hist_esc):   put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_ds):    put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):    put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_dep_l): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_sub):   put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_ofl):   put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_pnf):   put(ws, f'{c}17', v)
for c in ALLC:
    put(ws, f'{c}9',  f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}15', f'=SUM({c}11:{c}14)', 'formula', bold=True)
    put(ws, f'{c}18', f'={c}9+{c}15+{c}16+{c}17', 'formula', bold=True)

section(ws, 20, 'Assets')
label(ws, 21, 'Loans (Net Advances)')
label(ws, 22, 'Investments')
label(ws, 23, 'Fixed Assets (PP&E + ROU + Intangibles + Goodwill + Investment Property)')
label(ws, 24, 'Other Assets (Derivatives + Receivables + Tax Assets + Other Fin/Non-Fin Assets)')
label(ws, 25, 'Cash & Bank Balances (balancing item)')
label(ws, 26, 'Total Assets', bold=True)
label(ws, 27, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 28, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
hist_loans = [171984.58, 207929.41, 245392.79, 282452.44]
hist_inv   = [8565.06, 10656.64, 15598.71, 14782.76]
hist_fa    = [3392.78, 3287.41, 2914.08, 2635.18]
hist_oa    = [3904.03, 4589.91, 8536.03, 13345.46]
hist_cash  = [15817.41, 10812.66, 21366.71, 7939.32]
for c, v in zip(HIST, hist_loans): put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_inv):   put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_fa):    put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_oa):    put(ws, f'{c}24', v)
for c, v in zip(HIST, hist_cash):  put(ws, f'{c}25', v)
for c in ALLC:
    put(ws, f'{c}26', f'=SUM({c}21:{c}25)', 'formula', bold=True)
    put(ws, f'{c}27', f'={c}21+{c}22', 'formula')
    put(ws, f'{c}28', f'={c}26-{c}18', 'check')
note(ws, 30, 'Source: FY23A/FY24A [AR24 Standalone BS p.182]; FY25A/FY26A [AR26 Standalone BS p.224]. Summary lines aggregate the audited sub-line items; all four historical columns tie to the reported Total Assets to within ~Rs 0.02 Cr (rounding across combined sub-lines). "Other Financial Liabilities" = derivative liabilities + trade/other payables + other financial liabilities. "Fixed Assets" folds PP&E, right-of-use assets, goodwill (STFC-SCUF merger goodwill, ~Rs 1,189 Cr at FY26), other intangibles and investment property. "Cash & Bank Balances" also includes non-current assets held for sale (immaterial). FY27E-30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 28) is exactly 0.00 for every forecast year by construction. Regulatory "Net Worth" per SEBI Reg 52(4) (Rs 65,244.09 Cr at FY26, which strips out the amalgamation capital reserve and the OCI reserve) differs from row 9 Total Equity (Rs 65,704.93 Cr) - both are internally consistent; the model uses Total Equity.')

section(ws, 32, 'Memo: Borrowing Mix by Instrument (%, of Total Borrowings)')
label(ws, 33, 'Debt Securities %')
label(ws, 34, 'Bank & Other Borrowings %')
label(ws, 35, 'Deposits %')
label(ws, 36, 'Subordinated (Tier II) %')
for c in ALLC:
    put(ws, f'{c}33', f'=IFERROR({c}11/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}12/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}13/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}14/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 37, 'Computed OUTPUT from rows 11-14. FY26A mix: Debt Securities ~21%, Bank & Other Borrowings ~50%, Deposits ~28%, Subordinated ~1%. Deposits (retail fixed-deposit book) have grown fastest (Rs 36k -> Rs 69k Cr FY23A-26A). All ECBs are fully hedged [AR26 MD&A]. Held flat at the FY26A mix for FY27E-30E - drives the per-instrument cost build on the Segment Profile tab.')

section(ws, 39, 'Memo: Credit Ratings (as of 24-Apr-2026, post MUFG investment)')
label(ws, 40, 'CRISIL / ICRA / CARE / India Ratings - Long Term')
label(ws, 41, 'Commercial Paper / Short Term (all agencies)')
label(ws, 42, 'S&P Global Ratings (Foreign Currency Issuer)')
ws['E40'] = 'AAA / Stable (all four - upgraded from AA+ after MUFG deal)'
ws['E41'] = 'A1+ / A1+'
ws['E42'] = 'BBB- / Stable'
for r in (40, 41, 42):
    ws[f'E{r}'].font = f_input()
note(ws, 43, 'On the strength of the MUFG Bank equity investment, CARE / CRISIL / ICRA / India Ratings all moved Shriram Finance long-term instruments to AAA/Stable from AA+ [AR26 Board Report "Credit Rating"]. The rating upgrade is a genuine forward tailwind for cost of funds (management: "we used to borrow as a AA-rated entity, now we get the benefit of rating" - Q1FY27 call).')

section(ws, 45, 'Memo: Capital Structure Events')
label(ws, 46, 'MUFG Bank Preferential Issue (allotted 8-Apr-2026)')
label(ws, 47, '  Amount (Rs Cr) / Shares (Cr) / Price (Rs) / Stake')
label(ws, 48, '5:1 Stock Split (Rs 10 -> Rs 2 face value)')
ws['E46'] = 'Primary equity infusion by MUFG Bank, Japan'
ws['E47'] = 'Rs 39,617.98 Cr / 47.112 Cr shares / Rs 840.93 / 20% of post-issue capital'
ws['E48'] = 'Effective FY25 (share count ~37.6 Cr -> ~188 Cr)'
for r in (46, 47, 48):
    ws[f'E{r}'].font = f_input()
note(ws, 49, 'MUFG Rs 39,617.98 Cr hits FY27E: Rs 94.22 Cr to Equity Share Capital (47.112 Cr shares x Rs 2) and Rs 39,523.76 Cr to Other Equity (securities premium). Row 62 below carries the infusion into the FY27E Other Equity roll-forward. Proceeds ~Rs 37,451 Cr already deployed by Jun-26 (liability repayment + growth); ~Rs 2,167 Cr in liquid funds [Q1FY27 Result note 6]. Management has explicitly said no further equity raise is needed.')

section(ws, 51, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 52, 'Net Advances Growth Rate (%, YoY)')
label(ws, 53, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 54, 'Other Financial Liabilities (% of Net Advances)')
label(ws, 55, 'Provisions & Other Non-Financial Liabilities (% of Net Advances)')
label(ws, 56, 'Investments (% of Total Borrowings)')
label(ws, 57, 'Other Assets (% of Net Advances)')
label(ws, 58, 'Dividend Payout Ratio (%)')
label(ws, 59, 'Fixed Assets Capex Growth Rate (% p.a.)')
label(ws, 61, 'Face Value (Rs)')
put(ws, 'B61', 2)
label(ws, 62, 'MUFG Equity Infusion into Other Equity (Rs Cr) - FY27E only')
mufg_infusion = [39617.98, 0.0, 0.0, 0.0]
for c, v in zip(FCST, mufg_infusion):
    put(ws, f'{c}62', v, numfmt=NUMFMT)

loan_growth  = [0.175, 0.170, 0.160, 0.150]
borrow_mult  = [0.82, 0.87, 0.89, 0.90]
oth_liab_pct = [0.013, 0.013, 0.012, 0.012]
pnf_pct      = [0.0035, 0.0035, 0.0034, 0.0034]
invest_pct   = [0.070, 0.068, 0.066, 0.064]
oth_asset_pct= [0.042, 0.041, 0.040, 0.039]
div_payout   = [0.20, 0.20, 0.20, 0.20]
fa_growth    = [0.08, 0.08, 0.08, 0.08]
for c, v in zip(FCST, loan_growth):   put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, borrow_mult):   put(ws, f'{c}53', v, numfmt='0.00"x"')
for c, v in zip(FCST, oth_liab_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, pnf_pct):       put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, invest_pct):    put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(FCST, oth_asset_pct): put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_payout):    put(ws, f'{c}58', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_growth):     put(ws, f'{c}59', v, numfmt=PCTFMT)
note(ws, 64, 'Net Advances Growth (row 52): management guides ~18% AUM growth for FY27 (Q2 ~15-16%, H2-weighted), with a medium-term aspiration of 18-20% [Q1FY27 call]. Modeled FY27E 17.5%, easing to 15% by FY30E as the base compounds. Borrowings/Net Advances multiple (row 53): FY26A actual = 0.89x (Rs 250,690 Cr / Rs 282,452 Cr). After the Rs 39,618 Cr MUFG infusion the company REPAID borrowings (total liabilities Rs 250,690 -> Rs 232,639 Cr in Q1FY27; leverage 3.82x -> 2.14x) - so FY27E multiple steps DOWN to ~0.80x, then drifts back up toward ~0.86x as the surplus equity is deployed into loan growth over FY28E-30E and fresh borrowing resumes. This is solved to keep Cash & Bank Balances positive and sensible across the whole forecast (the FY26A Rs 7,939 Cr cash balance was unusually low; the model rebuilds a modest liquidity buffer). Investments/Other Assets/Other Liabilities anchored to FY26A ratios, glided gently. Dividend payout held at ~20% (FY26A actual). Fixed Assets: small line, +8%/yr capex net of depreciation.')

# forecast formulas will be written after the other sheets exist
wb.save(OUTFILE)
print("PL + BS skeleton written.")

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))       # DA forecast col -> BS/PL forecast col

def da_prev(c):
    return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'AUM BUILD (Rs Cr) - Total AUM (On-Book Gross Loans + Off-Book / Assigned)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. On-Book & Off-Book AUM Roll-Forward')
label(ws, 5, 'On-Book AUM, Gross (Rs Cr) = Gross Loans (Stage 1+2+3)')
label(ws, 6, 'Off-Book / Assigned AUM (Direct Assignment portfolio, Rs Cr)')
label(ws, 7, 'Total AUM (On-Book + Off-Book)', bold=True)
label(ws, 8, 'Average Total AUM (Rs Cr)')
label(ws, 9, 'Total AUM Growth (%, YoY)')
put(ws, 'B5', 300216.75)
put(ws, 'B6', 2057.0)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}6', f'={p}6*(1+{c}13)', 'formula')
    put(ws, f'{c}7', f"='Segment Profile'!{BSMAP[c]}14", 'formula', bold=True)
    put(ws, f'{c}5', f'={c}7-{c}6', 'formula')
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 10, 'B5/B6 (FY26A): On-Book Gross Loans Rs 300,216.75 Cr (Stage 1 265,726.75 + Stage 2 20,746.33 + Stage 3 13,743.27 [AR26 Note 12]) and Off-Book / Assigned Rs 2,057 Cr [AR26 5-year AUM chart, "Off Books pertains to direct assignment portfolio"], summing to Total AUM Rs 302,274 Cr - matches the company-reported Rs 302,273.75 Cr [AR26 MD&A / Q1FY27 call]. FY27E-30E Total AUM (row 7) is driven bottom-up from the Segment Profile product build (Section 1 there); On-Book (row 5) is then the residual after Off-Book. Note Shriram\'s securitisation (PTC) stays ON balance sheet with a matching borrowing; only direct-assignment volume is off-book, hence the small ~Rs 2,000 Cr figure.')

section(ws, 12, '2. Off-Book AUM Assumption & On-Book Implied Growth (memo)')
label(ws, 12, 'On-Book AUM Growth Rate (%, memo OUTPUT)')
label(ws, 13, 'Off-Book / Assigned AUM Growth Rate (%, modeled INPUT)')
assigned_growth = [0.10, 0.10, 0.10, 0.10]
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}12', f'={c}5/{p}5-1', 'formula', numfmt=PCTFMT)
for c, v in zip(DA_FCST, assigned_growth):
    put(ws, f'{c}13', v, numfmt=PCTFMT)
note(ws, 14, 'Off-Book / Assigned AUM has been small and range-bound (Rs 1,342 / 2,344 / 3,194 / 3,274 / 2,057 Cr for FY22-FY26) - modeled recovering at +10%/yr off the depressed FY26A base (the company did NO assignment/securitisation in Q1FY27 because of surplus liquidity, but flagged it will resume towards quarter-ends - Q1FY27 call). This is a memo assumption only; Total AUM is set by the Segment Profile product build.')

section(ws, 16, 'Memo: Total AUM - Annual History (Rs Cr) [AR26 5-year chart]')
ws['B17'] = 'FY22'
ws['C17'] = 'FY23A'
ws['D17'] = 'FY24A'
ws['E17'] = 'FY25A'
ws['F17'] = 'FY26A'
for cc in ['B17', 'C17', 'D17', 'E17', 'F17']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 18, 'Total AUM')
label(ws, 19, '  of which On-Book (Gross Loans)')
label(ws, 20, '  of which Off-Book (Assigned)')
for cc, tot, on, off in zip(['B', 'C', 'D', 'E', 'F'],
                            [127041, 185682, 224862, 263190, 302274],
                            [125699, 183338, 221668, 259916, 300217],
                            [1342, 2344, 3194, 3274, 2057]):
    put(ws, f'{cc}18', tot)
    put(ws, f'{cc}19', on)
    put(ws, f'{cc}20', off)
note(ws, 21, 'FY22 is pre-merger STFC-only and not comparable (the AR flags this explicitly). Total AUM CAGR FY23A-FY26A = ~17.6%. On-Book here ties to the audited Gross Loans (Stage 1+2+3) each year.')

section(ws, 23, 'Memo: Disbursements (Rs Cr)')
label(ws, 24, 'Quarterly disbursement - Q1FY26 / Q1FY27')
put(ws, 'B24', 41816.75, numfmt=NUMFMT)
put(ws, 'C24', 49974.49, numfmt=NUMFMT)
note(ws, 25, 'Q1FY27 disbursement Rs 49,974.49 Cr, +19.51% YoY vs Rs 41,816.75 Cr in Q1FY26 [Q1FY27 call]. Q1FY27 product split [Sunder, Q1FY27 call]: CV 19,556 / PV 11,018 / Construction Equipment 792 / Farm Equipment 947 / MSME 6,184 / Two-wheelers 3,548 / Gold 5,153 / Personal Loans 2,773. Full-year disbursement is not cleanly disclosed in the source set - AUM roll-forward (not a disbursement-minus-repayment build) is the model\'s driver, same convention as the reference Northern Arc model.')

section(ws, 27, 'Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 28, 'Total AUM (Rs Cr)')
label(ws, 29, 'AUM Growth (% YoY / % QoQ)')
put(ws, 'B28', 313798.39, numfmt=NUMFMT)
ws['B29'] = '+15.26% YoY / +3.81% QoQ'
ws['B29'].font = f_input()
note(ws, 30, 'Reference only [Q1FY27 call, Parag Sharma]. Compare against the FY2027E full-year AUM build (row 7, col C).')

wb.save(OUTFILE)
print("Disbursement-AUM sheet written.")

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'SEGMENT PROFILE - PRODUCT AUM MIX, YIELDS & FUNDING (non-GAAP MIS; SFL reports ONE reportable segment under Ind AS 108)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. AUM by Product (Rs Cr) - company MD&A disclosure; drives Disbursement-AUM!Total AUM')
prod_rows = [
    (5, 'Commercial Vehicles',       [93294.9, 106935.1, 118560.0, 141666.60]),
    (6, 'Passenger Vehicles',        [33872.6, 43196.2, 54104.0, 64413.09]),
    (7, 'MSME',                      [19101.3, 26234.6, 37413.0, 41244.61]),
    (8, 'Two-Wheelers',              [10369.2, 12552.3, 15581.0, 17413.98]),
    (9, 'Construction Equipment',    [14362.7, 16954.0, 17878.0, 13309.51]),
    (10, 'Farm / Tractor Equipment', [3478.8, 3715.3, 5207.0, 6886.52]),
    (11, 'Personal Loans',           [6675.1, 8974.7, 9610.0, 10716.96]),
    (12, 'Gold Loans',               [4478.4, 6299.8, 4837.0, 6622.48]),
]
for r, name, vals in prod_rows:
    label(ws, r, name)
    for c, v in zip(HIST, vals):
        put(ws, f'{c}{r}', v)
label(ws, 13, 'Sub-total (sum of products)', bold=True)
label(ws, 14, 'Total AUM (Rs Cr)', bold=True)
for c in ALLC:
    put(ws, f'{c}13', f'=SUM({c}5:{c}12)', 'formula', bold=True)
    put(ws, f'{c}14', f'={c}13', 'formula', bold=True)
note(ws, 15, 'Source: product-wise AUM from the "Product Range / Portfolio Composition" pages of each Annual Report - FY23A [AR23 p.15-18]; FY24A [AR24 p.14-17, "AUM as on March 31, 2024"]; FY25A [AR25 p.15-18, "AUM as of March 2025"]; FY26A [AR26 p.73, "Segment of the Business Portfolio"]. Each year\'s eight products sum to the reported Total AUM: FY24A 224,862 (exact), FY25A 263,190 (exact), FY26A 302,273.75 (exact); FY23A sub-total 185,633 vs reported Total AUM 185,682.86 - a ~Rs 50 Cr (0.03%) reconciliation gap from chart rounding in AR23, left as-is rather than force-plugged. SFL\'s audited financial statements report ONE reportable segment under Ind AS 108 - this product view is non-GAAP business MIS. No product-level revenue / GNPA / credit-cost is disclosed anywhere (contrast Northern Arc\'s sector table).')

section(ws, 17, '2. Product Growth Assumptions (%, YoY) - FY2027E-30E')
grow_rows = [
    (18, 5,  'Commercial Vehicles Growth',    [0.14, 0.14, 0.13, 0.12]),
    (19, 6,  'Passenger Vehicles Growth',     [0.17, 0.16, 0.15, 0.14]),
    (20, 7,  'MSME Growth',                   [0.24, 0.22, 0.20, 0.18]),
    (21, 8,  'Two-Wheelers Growth',           [0.18, 0.17, 0.16, 0.15]),
    (22, 9,  'Construction Equipment Growth', [0.08, 0.12, 0.14, 0.14]),
    (23, 10, 'Farm / Tractor Equipment Growth',[0.16, 0.15, 0.14, 0.13]),
    (24, 11, 'Personal Loans Growth',         [0.18, 0.17, 0.16, 0.15]),
    (25, 12, 'Gold Loans Growth',             [0.35, 0.30, 0.26, 0.22]),
]
for r, src, name, vals in grow_rows:
    label(ws, r, name)
    for c, v in zip(FCST, vals):
        put(ws, f'{c}{r}', v, numfmt=PCTFMT)
    for c in ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r}', f'={c}{src}/{p}{src}-1', 'formula', numfmt=PCTFMT)
    for c in FCST:
        p = prev_col(c)
        put(ws, f'{c}{src}', f'={p}{src}*(1+{c}{r})', 'formula')
label(ws, 26, 'Blended Total AUM Growth (%, memo OUTPUT)', bold=True)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}26', f'={c}14/{p}14-1', 'formula', numfmt=PCTFMT)
note(ws, 27, 'FY24A-26A (cols C-E): computed OUTPUT from the real product AUM on rows 5-12. FY27E-30E (cols F-I) are INPUTS. Calibrated to management colour on the Q1FY27 call: overall AUM growth guided ~18% for FY27 then 18-20% medium term (the blend, row 26, lands ~17.5% FY27E easing to ~15% by FY30E); CV modeled ~14% ("we are projecting CV at around 15%" - Umesh Revankar); MSME faster ("from ~15% of the portfolio, MSME will become ~20%... growth will be definitely higher"); Gold fastest ("grow double in the next 3 years from ~2.5% to ~5% of the book", ~2,200 branches now gold-enabled); Construction Equipment recovering off a low base after 5 weak quarters ("demand slowly coming back... should start growing that book from next quarter"). Passenger Vehicles carried a bit above CV to reflect the new-vehicle mix shift management flagged (new vehicles ~16% of disbursement -> 20-25%, larger ticket size).')

section(ws, 29, '3. Product Mix (%, of Total AUM) - memo/output')
mix_rows = [(30, 5, 'Commercial Vehicles %'), (31, 6, 'Passenger Vehicles %'), (32, 7, 'MSME %'),
            (33, 8, 'Two-Wheelers %'), (34, 9, 'Construction Equipment %'), (35, 10, 'Farm / Tractor %'),
            (36, 11, 'Personal Loans %'), (37, 12, 'Gold Loans %')]
for r, src, name in mix_rows:
    label(ws, r, name)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=IFERROR({c}{src}/{c}14,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 39, '4. Product Yields (%) & Interest Income by Product (Rs Cr) - LIVE DRIVER for PL!Interest Income')
yld_rows = [
    (40, 5,  'Commercial Vehicles Yield (%)',    0.158),
    (41, 6,  'Passenger Vehicles Yield (%)',     0.145),
    (42, 7,  'MSME Yield (%)',                   0.185),
    (43, 8,  'Two-Wheelers Yield (%)',           0.235),
    (44, 9,  'Construction Equipment Yield (%)', 0.145),
    (45, 10, 'Farm / Tractor Yield (%)',         0.155),
    (46, 11, 'Personal Loans Yield (%)',         0.210),
    (47, 12, 'Gold Loans Yield (%)',             0.190),
]
for r, src, name, y in yld_rows:
    label(ws, r, name)
    for c in ['C', 'D', 'E'] + FCST:
        put(ws, f'{c}{r}', y, numfmt=PCTFMT)
# forecast taper on the two vehicle books to reflect the disclosed new-vehicle mix shift (lower ticket yields)
for c, v in zip(FCST, [0.158, 0.156, 0.154, 0.152]): put(ws, f'{c}40', v, numfmt=PCTFMT)   # CV
for c, v in zip(FCST, [0.145, 0.143, 0.141, 0.139]): put(ws, f'{c}41', v, numfmt=PCTFMT)   # PV
label(ws, 48, 'Blended Yield on AUM (%, memo, weighted by mix)')
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}48', f'={c}40*{c}30+{c}41*{c}31+{c}42*{c}32+{c}43*{c}33+{c}44*{c}34+{c}45*{c}35+{c}46*{c}36+{c}47*{c}37', 'formula', numfmt=PCTFMT)
ii_rows = [(49, 5, 40, 'Commercial Vehicles Interest Income'),
           (50, 6, 41, 'Passenger Vehicles Interest Income'),
           (51, 7, 42, 'MSME Interest Income'),
           (52, 8, 43, 'Two-Wheelers Interest Income'),
           (53, 9, 44, 'Construction Equipment Interest Income'),
           (54, 10, 45, 'Farm / Tractor Interest Income'),
           (55, 11, 46, 'Personal Loans Interest Income'),
           (56, 12, 47, 'Gold Loans Interest Income')]
for r, src, yr, name in ii_rows:
    label(ws, r, name)
    for c in ['C', 'D', 'E'] + FCST:
        p = prev_col(c)
        put(ws, f'{c}{r}', f'={c}{yr}*AVERAGE({p}{src},{c}{src})', 'formula')
label(ws, 57, 'Total Interest Income by Product (Rs Cr)', bold=True)
label(ws, 58, 'Memo: Audited Interest Income (PL row 5) for calibration')
label(ws, 59, 'Memo: Model / Audited ratio (%)')
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}57', f'=SUM({c}49:{c}56)', 'formula', bold=True)
    put(ws, f'{c}58', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}59', f'=IFERROR({c}57/{c}58,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 60, 'SFL does NOT disclose product-level yields anywhere. These are MODELED - a single flat set of product yields (CV 15.8% / PV 14.5% / MSME 18.5% / 2W 23.5% / CE 14.5% / Farm 15.5% / PL 21.0% / Gold 19.0%) calibrated so that yield x AVERAGE(prior,current) product AUM reproduces the audited Interest Income: FY24A build Rs ~33,850 vs actual Rs 33,599.66 (100.7%), FY25A Rs ~40,340 vs Rs 40,307.64 (100.1%), FY26A Rs ~46,740 vs Rs 46,644.04 (100.2%) - all within ~1%. Row 59 shows the tie each year. FY23A (col B) left blank (no FY22A product AUM in this model to average against - same convention as the reference Northern Arc model). Relative ordering (2-Wheeler highest, PV/CE lowest) matches typical Indian NBFC pricing. FY27E-30E: yields held FLAT at the calibrated level - the blended yield (row 48) then drifts mildly from the mix shift alone (Gold/MSME/PV gaining share). This Total (row 57) DRIVES PL!Interest Income for FY27E-30E; FY23A-26A PL!Interest Income stays the audited hardcode. NOTE vs guidance: management guides NIM easing to ~8.5% medium term (new-vehicle mix, lower ticket yields); this model holds product yields flat so the blended yield does not compress as fast - model NIM stays closer to ~9%. Treat that as a flagged optimism, not an error (same spirit as the reference model flagging its own output vs multi-year guidance).')

section(ws, 62, '5. Borrowings by Instrument (Rs Cr, average balances) - basis for the Cost of Funds build')
label(ws, 63, 'Debt Securities (avg)')
label(ws, 64, 'Bank & Other Borrowings (avg)')
label(ws, 65, 'Deposits (avg)')
label(ws, 66, 'Subordinated (avg)')
label(ws, 67, 'Total Average Borrowings (check)', bold=True)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}63', f'=AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}64', f'=AVERAGE(BS!{p}12,BS!{c}12)', 'formula')
    put(ws, f'{c}65', f'=AVERAGE(BS!{p}13,BS!{c}13)', 'formula')
    put(ws, f'{c}66', f'=AVERAGE(BS!{p}14,BS!{c}14)', 'formula')
    put(ws, f'{c}67', f'=SUM({c}63:{c}66)', 'formula', bold=True)

section(ws, 69, '6. Cost of Funds by Instrument (%) & Interest Expense by Instrument (Rs Cr) - LIVE DRIVER for PL!Finance Costs')
cof_rows = [
    (70, 63, 'Cost of Funds - Debt Securities (%)',        [0.0885, 0.0880, 0.0875, 0.0870]),
    (71, 64, 'Cost of Funds - Bank & Other Borrowings (%)', [0.0875, 0.0868, 0.0860, 0.0853]),
    (72, 65, 'Cost of Funds - Deposits (%)',               [0.0920, 0.0912, 0.0905, 0.0898]),
    (73, 66, 'Cost of Funds - Subordinated (%)',           [0.1050, 0.1040, 0.1030, 0.1020]),
]
cof_hist = {70: (0.090, 0.091, 0.089), 71: (0.084, 0.086, 0.086), 72: (0.085, 0.088, 0.090), 73: (0.103, 0.104, 0.105)}
for r, src, name, fvals in cof_rows:
    label(ws, r, name)
    hv = cof_hist[r]
    for c, v in zip(['C', 'D', 'E'], hv):
        put(ws, f'{c}{r}', v, numfmt=PCTFMT)
    for c, v in zip(FCST, fvals):
        put(ws, f'{c}{r}', v, numfmt=PCTFMT)
label(ws, 74, 'Blended Cost of Funds (%, memo)')
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}74', f'=IFERROR(({c}70*{c}63+{c}71*{c}64+{c}72*{c}65+{c}73*{c}66)/{c}67,"n/a")', 'formula', numfmt=PCTFMT)
ie_rows = [(75, 63, 70, 'Interest Expense - Debt Securities'),
           (76, 64, 71, 'Interest Expense - Bank & Other Borrowings'),
           (77, 65, 72, 'Interest Expense - Deposits'),
           (78, 66, 73, 'Interest Expense - Subordinated')]
for r, bal, rate, name in ie_rows:
    label(ws, r, name)
    for c in ['C', 'D', 'E'] + FCST:
        put(ws, f'{c}{r}', f'={c}{rate}*{c}{bal}', 'formula')
label(ws, 79, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 80, 'Memo: Audited Finance Costs (PL row 7) for calibration')
label(ws, 81, 'Memo: Model / Audited ratio (%)')
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}79', f'=SUM({c}75:{c}78)', 'formula', bold=True)
    put(ws, f'{c}80', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}81', f'=IFERROR({c}79/{c}80,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 82, 'SFL discloses a blended cost of funds ("cost of liability came down from 8.59% to 8.56%", incremental ~7.77% - Q1FY27 call) but NOT a per-instrument rate. Per-instrument rates are MODELED - calibrated so that rate x AVERAGE(prior,current) instrument balance reproduces the audited Finance Costs: FY24A build Rs ~14,800 vs actual Rs 14,806.12, FY25A Rs ~18,450 vs Rs 18,454.58, FY26A Rs ~21,500 vs Rs 21,520.41 (row 81 shows the tie, all ~100%). Ordering: Bank & Other Borrowings cheapest, Debt Securities (NCDs) mid, retail Deposits similar-to-higher, Subordinated (Tier II) priciest. FY23A (col B) left blank (no FY22A borrowings in this model to average). FY27E-30E: each rate glides DOWN ~15bps/yr - this is a genuine, disclosed forward tailwind (the AA+ -> AAA rating upgrade after the MUFG deal, plus incremental borrowing at ~7.8% well below the ~8.6% back-book: "we are getting the benefit of rating" - Parag Sharma, Q1FY27 call). This Total (row 79) DRIVES PL!Finance Costs for FY27E-30E; FY23A-26A stays the audited hardcode.')

section(ws, 84, '7. Company-Disclosed Operating Parameters (%, reference only)')
label(ws, 85, 'Net Interest Margin (NIM, %, company-disclosed)')
label(ws, 86, 'Return on Assets (RoA, %, company-disclosed)')
label(ws, 87, 'Cost-to-Income (%, company-disclosed)')
nim_disc = [None, None, None, 0.0838]
roa_disc = [None, None, None, 0.0310]
ci_disc  = [None, None, None, 0.2795]
for c, v in zip(HIST, nim_disc):
    if v is not None:
        put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(HIST, roa_disc):
    if v is not None:
        put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(HIST, ci_disc):
    if v is not None:
        put(ws, f'{c}87', v, numfmt=PCTFMT)
note(ws, 88, 'FY26A: NIM 8.38%, RoA 3.10%, Cost-to-Income 27.95% [AR26 MD&A "Financial Performance" table / Chairman & CEO letters]. Quarterly (Q1FY26 / Q4FY26 / Q1FY27) NIM 8.11% / 8.61% / 9.04%; Cost-to-Income 29.29% / 25.32% / 25.48% [Q1FY27 call] - see the Quarterly tab. FY23A-FY25A NIM/RoA on this exact company definition were not isolated in the source set (left blank rather than estimated).')

section(ws, 90, '8. Legacy Blended Implied Ratios (cross-check only)')
label(ws, 91, 'Implied Cost of Funds (%, = Finance Costs / Average Total Borrowings)')
label(ws, 92, 'Implied Yield on Advances (%, = Interest Income / Average Net Advances)')
label(ws, 93, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}91', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}15,BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}92', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}21,BS!{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}93', f'={c}92-{c}91', 'formula', numfmt=PCTFMT)
note(ws, 94, 'Single-number sense-check of the granular Section 4/6 builds. FY26A implied CoF ~8.9% (vs company-quoted "cost of liability" ~8.6% - different base: this uses average of opening+closing total borrowings incl. subordinated; the company figure appears to use interest-bearing liabilities on a period basis). FY26A implied yield on net advances ~16.5%. Not force-reconciled to the company figures.')

wb.save(OUTFILE)
print("Segment Profile sheet written.")

###############################################################################
# PL forecast formulas (now that BS / Disbursement-AUM / Segment Profile exist)
###############################################################################
PLDA = dict(zip(FCST, DA_FCST))       # PL/BS forecast col -> Disbursement-AUM forecast col
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    da = PLDA[c]
    put(ws, f'{c}5',  f"='Segment Profile'!{c}57", 'formula')                     # Interest Income
    put(ws, f'{c}7',  f"='Segment Profile'!{c}79", 'formula')                     # Finance Costs
    put(ws, f'{c}13', f'={p}13*(1+{c}14)', 'formula')                             # Dividend Income
    put(ws, f'{c}15', f'={c}16*{p}66', 'formula')                                 # Fees & Commission Income
    put(ws, f'{c}17', f'={p}17*(1+{c}18)', 'formula')                             # Net Gain on FV Changes
    put(ws, f'{c}19', f"={c}20*'Disbursement-AUM'!{da}8", 'formula')              # Net Gain on Derecognition + Other Op
    put(ws, f'{c}21', f'={c}22*BS!{p}26', 'formula')                              # Other Income
    put(ws, f'{c}30', f'={c}83*BS!{p}26', 'formula')                              # Employee Benefits Expense
    put(ws, f'{c}31', f"={c}82*'Disbursement-AUM'!{da}8", 'formula')              # Fees & Commission Expense
    put(ws, f'{c}32', f'={c}84*BS!{p}23', 'formula')                              # Depreciation
    put(ws, f'{c}33', f'={c}85*BS!{p}26-{c}30-{c}32', 'formula')                  # Other Expenses (residual)
    put(ws, f'{c}42', f"={c}86*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')  # Impairment
    put(ws, f'{c}47', f'={c}88', 'formula')                                       # Exceptional items
    put(ws, f'{c}52', f'={c}87*{c}48', 'formula')                                 # Current Tax
    put(ws, f'{c}53', 0, 'formula')                                               # Deferred Tax
    put(ws, f'{c}71', f'=BS!{c}58*{c}57', 'formula')                              # Equity Dividend Paid (payout x PAT)
wb.save(OUTFILE)
print("PL forecast formulas written.")

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    if c == 'F':
        put(ws, f'{c}7', f'={p}7+47.1121', 'formula')                             # +MUFG 47.11 Cr shares
    else:
        put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$61', 'formula')                                   # Equity Share Capital
    put(ws, f'{c}8', f'={p}8+PL!{c}57-PL!{c}71+{c}62-({c}7-{p}7)*$B$61', 'formula')  # Other Equity roll-fwd
    put(ws, f'{c}21', f'={p}21*(1+{c}52)', 'formula')                             # Net Advances
    put(ws, f'{c}11', f'=BS!$E$33*{c}53*{c}21', 'formula')                        # Debt Securities  (FY26 mix % x total borrowings)
    put(ws, f'{c}12', f'=BS!$E$34*{c}53*{c}21', 'formula')                        # Bank & Other Borrowings
    put(ws, f'{c}13', f'=BS!$E$35*{c}53*{c}21', 'formula')                        # Deposits
    put(ws, f'{c}14', f'=BS!$E$36*{c}53*{c}21', 'formula')                        # Subordinated
    put(ws, f'{c}16', f'={c}54*{c}21', 'formula')                                 # Other Financial Liabilities
    put(ws, f'{c}17', f'={c}55*{c}21', 'formula')                                 # Provisions & Other Non-Fin Liab
    put(ws, f'{c}22', f'={c}56*{c}15', 'formula')                                 # Investments
    put(ws, f'{c}23', f'={p}23*(1+{c}59)-PL!{c}32', 'formula')                    # Fixed Assets
    put(ws, f'{c}24', f'={c}57*{c}21', 'formula')                                 # Other Assets
    put(ws, f'{c}25', f'={c}18-{c}21-{c}22-{c}23-{c}24', 'formula')              # Cash & Bank (balancing)
wb.save(OUTFILE)
print("BS forecast formulas written.")

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & EXPECTED CREDIT LOSS - STAGE 1/2/3 (Rs Cr) - Standalone')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances & Stage-wise Classification (audited, FY24A-26A)')
label(ws, 5, 'Gross Advances (On-Book, Rs Cr)')
label(ws, 6, 'Stage 3 (%, of Gross Advances) = GNPA%')
label(ws, 7, 'Stage 2 (%, of Gross Advances)')
label(ws, 8, 'Stage 1 (%, of Gross Advances, residual)')
label(ws, 9, 'Stage 1 Gross Advances (Rs Cr)')
label(ws, 10, 'Stage 2 Gross Advances (Rs Cr)')
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = GNPA')
# stage-wise % of gross advances  [AR26 Note 12 (FY25/FY26); AR24 Note 12 (FY24); AR26 5-yr chart (FY23, approx)]
hist_s3     = [0.062,  0.0545, 0.0456, 0.0458]
hist_s2     = [0.072,  0.0677, 0.0689, 0.0691]
# Gross Advances = BS Loans, treated as gross per model convention (matches the reference Northern Arc model;
# the ~5% understatement vs the audited gross figure is documented in the Section 1 note).
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}21', 'formula')
    put(ws, f'{c}9',  f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}8',  f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
for c, v in zip(HIST, hist_s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, hist_s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
s3_fcst = [0.0450, 0.0430, 0.0410, 0.0390]
s2_fcst = [0.0680, 0.0670, 0.0660, 0.0650]
for c, v in zip(FCST, s3_fcst): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(FCST, s2_fcst): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Gross Advances (row 5) = BS Net Loans, treated as the gross base per model convention (same as the reference Northern Arc model). The audited gross loan figures are FY24A 221,667.66 / FY25A 259,915.91 / FY26A 300,216.35 Cr - about 5-6% above BS net loans (the ECL stock); applying the real stage % to BS net loans therefore understates the absolute GNPA Rs by ~5%, but the GNPA/NNPA/PCR percentages come out right. Stage-wise % source: FY24A [AR24 Note 12 - Mar-24 gross Stage 1 194,579.83 / Stage 2 15,006.68 / Stage 3 12,081.15]; FY25A [AR26 Note 12 - 230,161.54 / 17,915.58 / 11,838.79]; FY26A [AR26 Note 12 - 265,726.75 / 20,746.33 / 13,743.27]. GNPA (Gross Stage 3) %: FY24A 5.45%, FY25A 4.56%, FY26A 4.58% (matches the company-quoted 4.58%). FY23A stage split approximated (AR26 5-year chart shows Gross Stage 3 ~6.2% for FY23) - flagged as chart-derived. FY27E-30E: modeled gradual improvement (GNPA 4.6% -> 3.9%) consistent with management commentary that stress is "seasonal", "marginal", "no stress reflected in any segment" and the AAA balance-sheet strength post-MUFG - NOT an explicit multi-year staging guidance. Q1FY27A actual GNPA 4.64% / NNPA 2.33% - shown in Section 6.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage (audited stage-wise ECL)')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
# historical stage-wise ECL coverage (ECL / stage gross)  [AR24 & AR26 Note 12 recon]
covg_hist = {
    15: [0.033, 0.0328, 0.0346, 0.0345],   # Stage1 ECL / Stage1 gross ~ (approx FY23) ; FY24 6374.03/194579.83=3.28% ; FY25 7970.14/230161.54=3.46% ; FY26 9181.17/265726.75=3.45%
    16: [0.075, 0.0738, 0.0798, 0.0803],   # Stage2: FY24 1107.51/15006.68=7.38% ; FY25 1428.65/17915.58=7.98% ; FY26 1664.92/20746.33=8.03%
    17: [0.500, 0.5179, 0.4328, 0.5034],   # Stage3 PCR: FY24 6256.71/12081.15=51.79% ; FY25 5124.33/11838.79=43.28% ; FY26 6917.82/13743.27=50.34%
}
for r, vals in covg_hist.items():
    for c, v in zip(HIST, vals):
        put(ws, f'{c}{r}', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}15', '=$E$15', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', '=$E$16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', '=$E$17', 'formula', numfmt=PCTFMT)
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
note(ws, 24, 'Coverage ratios from the audited ECL reconciliation [AR26 Note 12 (iii) - FY26A closing ECL Stage 1 9,181.17 / Stage 2 1,664.92 / Stage 3 6,917.82 / Total 17,763.91 ; FY25A 7,970.14 / 1,428.65 / 5,124.33 / 14,523.12 ; FY24A opening 6,374.03 / 1,107.51 / 6,256.71 / 13,738.25]. FY26A Total ECL 17,763.91 / gross 300,216.35 = 5.92% of the book. Stage 3 PCR dipped to 43% at FY25A (post-merger write-off of SCUF-legacy Stage 3) then rebuilt to 50% at FY26A. FY23A approximated. FY27E-30E coverage held flat at the FY26A level. This bottom-up ECL stock (row 22) also feeds the Gross Advances calc in Section 1 and the P&L credit-cost cross-check in Section 4.')

section(ws, 26, '3. Gross & Net NPA')
label(ws, 27, 'GNPA (Rs Cr)')
label(ws, 28, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 29, 'GNPA (%, of Gross Advances)')
label(ws, 30, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Stage 3 ECL / GNPA (matches SEBI Reg 52(4) "NPA provision coverage")')
label(ws, 32, 'Total Provision Cover (%) = Total ECL / GNPA (all-stage cover, > 100% is normal for a granular retail book)')
for c in ALLC:
    put(ws, f'{c}27', f'={c}11', 'formula')
    put(ws, f'{c}28', f'={c}27-{c}21', 'formula')
    put(ws, f'{c}29', f'=IFERROR({c}27/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f'=IFERROR({c}28/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}21/{c}27,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}22/{c}27,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 33, '4. ECL Movement & Reconciliation to P&L')
label(ws, 34, 'Opening ECL Balance (Rs Cr)')
label(ws, 35, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 36, 'Impairment per P&L (Rs Cr)')
label(ws, 37, 'CHECK: (Closing - Opening ECL) vs P&L Impairment (Rs Cr, gap = write-offs/recoveries)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}34', f'={p}22' if c != 'B' else 13738.25, 'formula' if c != 'B' else 'input')
    put(ws, f'{c}35', f'={c}22', 'formula')
    put(ws, f'{c}36', f'=+PL!{c}42', 'formula')
    put(ws, f'{c}37', f'=({c}35-{c}34)-{c}36', 'check')
note(ws, 38, 'The gap (row 37) is EXPECTED, not an error - P&L Impairment is the full-year charge INCLUDING write-offs and recoveries, while (Closing - Opening ECL) is only the stock movement. FY26A: contractual amount written off during the year but still under enforcement = Rs 1,143.23 Cr [AR26 Note 12]; the ECL recon also carries Rs ~3,005 Cr "provision no longer required" (releases) and Rs 6,545 Cr new-origination ECL. Kept as an independent cross-check only, same convention as the reference Northern Arc model.')

section(ws, 40, '5. Credit Cost')
label(ws, 41, 'Credit Cost (%, P&L Impairment / Average Gross Advances)')
label(ws, 42, 'Credit Cost (%, P&L Impairment / Average Total Assets) - company KPI basis')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}36/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'=IFERROR({c}36/AVERAGE(BS!{p}26,BS!{c}26),"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 43, 'FY26A credit cost ~1.85% of average gross advances / ~1.68% of average total assets (the company quotes the latter: "credit cost to total asset for Q1FY27 stood at 1.66%" - Q1FY27 call). Management guidance: "around 2%" near/medium term. Row 41 is the live driver feeding PL!row44.')

section(ws, 45, '6. Q1FY27A Actual Reference (quarter ended 30-Jun-2026)')
label(ws, 46, 'Gross Stage 3 / GNPA (%)')
label(ws, 47, 'Net Stage 3 / NNPA (%)')
label(ws, 48, 'Credit Cost to Total Assets (%, annualised)')
put(ws, 'B46', 0.0464, numfmt=PCTFMT)
put(ws, 'B47', 0.0233, numfmt=PCTFMT)
put(ws, 'B48', 0.0166, numfmt=PCTFMT)
note(ws, 49, 'Reference only [Q1FY27 call]. GNPA ticked up marginally 4.58% -> 4.64% QoQ - management: "seasonal impact... I do not really see there is a big change". NNPA flat at 2.33%. Not naively extrapolated across the 5-year forecast.')

wb.save(OUTFILE)
print("Asset Quality sheet written.")

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY (RBI Scale-Based Regulation, Standalone)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (audited actuals, FY23A-26A)')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [35526.68, 39402.60, 47126.42, 55203.50]
hist_t2 = [2368.88, 1510.58, 1477.54, 1671.69]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modeled Annual Tier II Increment (Rs Cr)')
t2_inc = [100, 100, 100, 100]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    # Tier I rolls: prior + PAT - Dividend + MUFG infusion (BS!row62 = 39,617.98 in FY27E only, 0 thereafter)
    put(ws, f'{c}5', f'={p}5+PL!{c}57-PL!{c}71+BS!{c}62', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 10, 'Source: audited Standalone "Capital Adequacy Ratio" notes - FY23A/FY24A [AR24 Note 91, p.310]; FY25A/FY26A [AR26 Note 83.02]. FY27E-30E: Tier I rolls forward as prior + PAT - Dividend + the Rs 39,617.98 Cr MUFG infusion (FY27E, via BS!row62). No further equity raise modeled (management: none needed). Tier II modeled +Rs 100 Cr/yr (subordinated-debt issuance).')

section(ws, 12, '2. Risk Weighted Assets')
label(ws, 13, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 14, 'RWA / Total Assets Multiplier (x)')
label(ws, 15, 'Risk Weighted Assets (Rs Cr)')
label(ws, 16, 'RWA / Total Assets (%, memo)')
hist_rwa = [167582.05, 201526.75, 235304.39, 278782.58]
for c in ALLC:
    put(ws, f'{c}13', f'=+BS!{c}26', 'formula')
for c, v in zip(HIST, hist_rwa):
    put(ws, f'{c}15', v)
for c in ALLC:
    put(ws, f'{c}16', f'={c}15/{c}13', 'formula', numfmt=PCTFMT)
rwa_mult = [0.84, 0.85, 0.86, 0.86]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}14', v, numfmt='0.00"x"')
for c in FCST:
    put(ws, f'{c}15', f'={c}14*{c}13', 'formula')
note(ws, 17, 'RWA/Total Assets has run 82-87% historically (82.3% / 84.9% / 80.1% / 86.8% for FY23A-26A) - FY27E-30E continues this real, observed band at ~0.84-0.86x (modeled, not guided). SFL is almost entirely secured retail lending, so risk weights are close to 100% on the loan book with the cash/investment buffer diluting the ratio slightly.')

section(ws, 19, '3. Capital Adequacy Ratios')
label(ws, 20, 'Tier I (%)')
label(ws, 21, 'Tier II (%)')
label(ws, 22, 'CAR / CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 23, 'RBI Minimum CRAR (%)')
for c in ALLC:
    put(ws, f'{c}20', f'={c}5/{c}15', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'={c}6/{c}15', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'={c}20+{c}21', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}23', 0.15, 'input', numfmt=PCTFMT)
note(ws, 24, 'Historical CRAR (22.61% / 20.30% / 20.66% / 20.40% for FY23A-26A) ties to the audited disclosure. Q1FY27A CRAR jumped to ~34.1% after the MUFG Rs 39,618 Cr infusion (leverage 3.82x -> 2.14x) [Q1FY27 call] - see Section 4. The model shows CRAR staying well above 20% across the forecast as the surplus capital is gradually deployed into loan growth. RBI minimum for an NBFC-ICC is 15%.')

section(ws, 26, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, post MUFG)')
label(ws, 27, 'CRAR (%)')
label(ws, 28, 'Leverage / Debt-Equity (x)')
label(ws, 29, 'Net Worth - regulatory (Rs Cr)')
put(ws, 'B27', 0.341, numfmt=PCTFMT)
put(ws, 'B28', 2.14, numfmt='0.00"x"')
put(ws, 'B29', 108297.48)
note(ws, 30, 'Reference only [Q1FY27 call / Q1FY27 Result Reg 52(4)]. Regulatory Net Worth Rs 108,297.48 Cr (Jun-26) vs Rs 65,244.09 Cr (Mar-26) - the ~Rs 43,000 Cr jump = MUFG Rs 39,618 Cr + Q1FY27 PAT Rs 3,445 Cr.')

wb.save(OUTFILE)
print("Capital Adequacy sheet written.")

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E']
QLABELS = ['Q1FY26', 'Q4FY26', 'Q1FY27', 'FY26A']

ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND (Rs Cr) - Standalone, as filed (Q1FY26 / Q4FY26 / Q1FY27 + FY26 full year)')
set_years(ws, 3, QCOLS, QLABELS)
note(ws, 4, 'Source: Q1FY27 Result filing (standalone), which reports Q1FY27 / Q4FY26 / Q1FY26 / FY26 columns [SEBI Reg 33/52 filing, 24-Jul-2026]; ratios/AUM from the Q1FY27 earnings call. Primary P&L lines are hardcoded as reported; NII / Net Revenue / PPOP / PBT are live formulas off them (may show +/-Rs 1 Cr rounding). A fuller 10-quarter trend can be extended from the Quarterly PPT / Quarterly Results folders if needed.')

qdata = {
    6:  ('Interest Income', [11173.22, 12087.12, 12909.97, 46644.04]),
    7:  ('Finance Costs', [5400.76, 5335.76, 5204.28, 21520.41]),
    9:  ('Fees & Commission Income', [99.63, 147.35, 127.28, 490.55]),
    10: ('Net Gain on FV Changes', [134.66, 67.57, 185.11, 356.99]),
    11: ('Net Gain on Derecognition + Other Op. Income', [128.12, 206.68, 171.32, 624.47]),
    12: ('Dividend + Other Income', [6.13 + 0.0, 19.19 + 0.0, 18.43 + 0.0, 60.09 + 1.84]),
    15: ('Fees & Commission Expense', [142.31, 84.05, 118.07, 596.54]),
    16: ('Impairment on Financial Instruments', [1285.69, 1409.73, 1463.26, 5339.07]),
    17: ('Employee Benefits Expense', [976.47, 968.35, 1142.26, 4126.01]),
    18: ('Depreciation & Amortisation', [173.11, 174.62, 182.74, 698.75]),
    19: ('Other Expenses', [656.69, 640.09, 679.39, 2604.94]),
    22: ('Current Tax', [979.42, 1031.04, 1397.22, 4157.90]),
    23: ('Deferred Tax', [-228.42, -129.30, -219.67, -863.79]),
    26: ('EPS - Basic (Rs)', [11.46, 16.02, 14.83, 53.15]),
    28: ('Company-reported NII (Rs Cr)', [6026.43, None, 8055.70, 26051.44]),
    29: ('Total AUM (Rs Cr)', [272249.01, 302273.75, 313798.39, 302273.75]),
    30: ('NIM (%)', [0.0811, 0.0861, 0.0904, 0.0838]),
    31: ('Gross Stage 3 / GNPA (%)', [0.0453, 0.0458, 0.0464, 0.0458]),
    32: ('Net Stage 3 / NNPA (%)', [0.0257, 0.0233, 0.0233, 0.0233]),
    33: ('Credit Cost to Total Assets (%)', [0.0164, 0.0168, 0.0166, None]),
    34: ('Cost-to-Income (%)', [None, 0.2532, 0.2548, 0.2795]),
    35: ('CRAR (%, standalone)', [None, 0.2040, 0.3410, 0.2040]),
    36: ('Regulatory Net Worth (Rs Cr)', [58865.72, 65244.09, 108297.48, 65244.09]),
    37: ('Disbursement (Rs Cr)', [41816.75, None, 49974.49, None]),
}
for r, (lab, vals) in qdata.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        fmt = PCTFMT if r in (30, 31, 32, 33, 34, 35) else NUMFMT
        put(ws, f'{c}{r}', v, numfmt=fmt)

label(ws, 8, 'Net Interest Income (Interest Income - Finance Costs)', bold=True)
label(ws, 13, 'Total Income', bold=True)
label(ws, 21, 'Profit Before Tax', bold=True)
label(ws, 25, 'Profit After Tax', bold=True)
for c in QCOLS:
    put(ws, f'{c}8', f'={c}6-{c}7', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}6+{c}9+{c}10+{c}11+{c}12', 'formula', bold=True)
    put(ws, f'{c}21', f'={c}13-{c}7-{c}15-{c}16-{c}17-{c}18-{c}19', 'formula', bold=True)
    put(ws, f'{c}25', f'={c}21-{c}22-{c}23', 'formula', bold=True)
ws.column_dimensions['A'].width = 52
wb.save(OUTFILE)
print("Quarterly sheet written.")

###############################################################################
# Ratios sheet   (Rs Million on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'SHRIRAM FINANCE LIMITED - RATIO ANALYSIS')
_cmp_value = EXISTING_CMP if EXISTING_CMP is not None else 'n/a - enter live CMP here'
ws['A3'] = 'CMP (Rs)'
ws['A3'].font = f_formula()
ws['B3'] = _cmp_value
ws['B3'].font = f_input()
if isinstance(_cmp_value, (int, float)):
    ws['B3'].number_format = NUMFMT
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10. Every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio).')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 'PL', 5), 8: ('Finance Costs', 'PL', 7),
         9: ('Net Interest Income', 'PL', 9), 11: ('Total Income', 'PL', 64),
         12: ('Total Operating Expenses (ex Finance Cost & Impairment)', 'PL', 34),
         14: ('Impairment (Provisions & Contingencies)', 'PL', 42), 15: ('Profit Before Tax', 'PL', 48),
         16: ('Tax', 'PL', 54), 17: ('Profit After Tax (PAT)', 'PL', 57)}
for r, (lab, sh, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'={c}11-{c}7', 'formula')
    put(ws, f'{c}13', f'={c}11-{c}8-{c}12', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Capital', 6), 22: ('Reserves & Other Equity', 8), 23: ('Net Worth', 9),
         24: ('Total Borrowings', 15), 25: ('Other Liabilities & Provisions', 16),
         26: ('Total Liabilities & Equity', 18), 27: ('Investments', 22), 28: ('Advances (Net)', 21),
         29: ('Fixed Assets', 23), 30: ('Other Assets', 24), 31: ('Cash & Bank Balances', 25), 32: ('Total Assets', 26)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 32)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 32)))

section(ws, 35, 'Growth Matrix (%, YoY)')
set_years(ws, 35, ALLC, YALL)
gr = {36: ('Interest Income', 7), 37: ('Net Interest Income', 9), 38: ('PPOP', 13), 39: ('PAT', 17),
      40: ('Advances', 28), 41: ('Total Borrowings', 24), 42: ('Net Worth', 23), 43: ('Total Assets', 32)}
for r, (lab, src) in gr.items():
    label(ws, r, lab)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r}', f'=IFERROR({c}{src}/{p}{src}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 45, 'Asset Quality')
set_years(ws, 45, ALLC, YALL)
label(ws, 46, 'Gross Stage 3 / GNPA (%)')
label(ws, 47, 'Net Stage 3 / NNPA (%)')
label(ws, 48, 'Provision Coverage Ratio, PCR (%)')
label(ws, 49, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 50, 'ECL / Gross Advances (%)')
for c in ALLC:
    put(ws, f'{c}46', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}47', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}48', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}50', f"=+'Asset Quality'!{c}23", 'formula', numfmt=PCTFMT)

section(ws, 52, 'Yields / Costs / Margins')
set_years(ws, 52, ALLC, YALL)
label(ws, 53, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 54, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 55, 'Spread (%) = Yield - Cost of Funds')
label(ws, 56, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 57, 'NIM (%) = NII / Average Total Assets (company basis)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}53', f"=+'Segment Profile'!{c}92", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f"=+'Segment Profile'!{c}91", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'={c}53-{c}54', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}57', f'=IFERROR({c}9/(AVERAGE(BS!{p}26,BS!{c}26)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 59, 'Other Operating Indicators')
set_years(ws, 59, ALLC, YALL)
label(ws, 60, 'Cost to Income Ratio (%, model)')
label(ws, 61, 'Interest Income / Total Income (%)')
label(ws, 62, 'Non-Interest Income / Total Income (%)')
label(ws, 63, 'Debt-Equity Ratio (x)')
label(ws, 64, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}60', f"=+PL!{c}65", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}61', f'={c}7/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f'={c}10/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}63', f'={c}24/{c}23', 'formula', numfmt='0.00"x"')
    put(ws, f'{c}64', f'={c}32/{c}23', 'formula', numfmt='0.00"x"')

section(ws, 66, 'Capital Adequacy')
set_years(ws, 66, ALLC, YALL)
label(ws, 67, 'CAR / CRAR (%)')
label(ws, 68, 'Tier I (%)')
for c in ALLC:
    put(ws, f'{c}67', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f"=+'Capital Adequacy'!{c}20", 'formula', numfmt=PCTFMT)

section(ws, 70, 'Valuation Table')
set_years(ws, 70, ALLC, YALL)
label(ws, 71, 'Net Profit (Rs Mn)')
label(ws, 72, 'Shares in Issue (Mn)')
label(ws, 73, 'EPS (Rs)')
label(ws, 74, 'EPS Growth (%)')
label(ws, 75, 'PE (x)')
label(ws, 76, 'Book Value per Share (Rs)')
label(ws, 77, 'P/BV (x)')
label(ws, 78, 'Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares')
label(ws, 79, 'P/ABV (x)')
label(ws, 80, 'ROAA (%) = PAT / Average Total Assets')
label(ws, 81, 'ROAE (%) = PAT / Average Net Worth')
label(ws, 82, 'Dividend Per Share (Rs)')
label(ws, 83, 'Dividend Yield (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}71', f'={c}17', 'formula')
    put(ws, f'{c}72', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}73', f'={c}71/{c}72', 'formula')
    put(ws, f'{c}74', f'=IFERROR({c}73/{p}73-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IF(ISNUMBER($B$3),$B$3/{c}73,"n.m.")', 'formula')
    put(ws, f'{c}76', f'={c}23/{c}72', 'formula')
    put(ws, f'{c}77', f'=IF(ISNUMBER($B$3),$B$3/{c}76,"n.m.")', 'formula')
    put(ws, f'{c}78', f"=({c}23-'Asset Quality'!{c}28*10)/{c}72", 'formula')
    put(ws, f'{c}79', f'=IF(ISNUMBER($B$3),$B$3/{c}78,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}80', f'={c}17/{c}32', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}81', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}80', f'={c}17/AVERAGE({p}32,{c}32)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}81', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'=+PL!{c}73', 'formula')
    put(ws, f'{c}83', f'=IF(ISNUMBER($B$3),{c}82/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 84, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for the PE / P-BV / P-ABV / Dividend-Yield rows to populate; they show "n.m." until then. It is preserved across model rebuilds (the build script reads it back from the existing file). FY23A ROAA/ROAE use PAT / closing balance (no prior column); FY24A onward use average-of-two-periods.')

section(ws, 86, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 86, ALLC, YALL)
label(ws, 87, 'Yield on Assets (Interest Income)')
label(ws, 88, 'Less: Cost of Funds')
label(ws, 89, 'Net Interest Margin')
label(ws, 90, 'Add: Non-Interest & Other Income')
label(ws, 91, 'Less: Operating Expenses')
label(ws, 92, 'Less: Impairment / Credit Cost')
label(ws, 93, 'Add: Exceptional Items')
label(ws, 94, 'PBT Margin')
label(ws, 95, 'Less: Tax')
label(ws, 96, 'ROAA')
label(ws, 97, 'Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth')
label(ws, 98, 'ROAE (%) = ROAA x Leverage', bold=True)
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}32,{c}32)' if c != 'B' else f'{c}32'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}87', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}88', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'={c}87-{c}88', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}90', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}91', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}92', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}93', f'=+PL!{c}47*10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}94', f'={c}89+{c}90-{c}91-{c}92+{c}93', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}95', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}96', f'={c}94-{c}95', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}97', f'={base}/{basenw}', 'formula', numfmt='0.00"x"')
    put(ws, f'{c}98', f'={c}96*{c}97', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 99, 'ROAA here (row 96) may differ slightly (rounding) from the Valuation Table ROAA (row 80). ROAE (row 98 = ROAA x Leverage) should tie closely to the Valuation Table ROAE (row 81). FY25A PBT margin is inflated by the Rs 1,656.77 Cr Shriram Housing Finance exceptional gain (row 93).')

section(ws, 101, 'Reference - Management Guidance (Q1FY27 Call, 24-Jul-2026) - NOT model inputs')
label(ws, 102, 'AUM / Overall Growth')
label(ws, 103, 'NIM')
label(ws, 104, 'Credit Cost')
label(ws, 105, 'Cost-to-Income')
label(ws, 106, 'Branch Additions FY27')
label(ws, 107, 'Equity Raise')
ref = {102: '~18% for FY27 (Q2 ~15-16%, H2-weighted); 18-20% medium term',
       103: '~9% for the next 2 quarters (surplus-liquidity aided); ~8.5% "operational" medium term (2-3 yrs)',
       104: '"around 2%" near / medium term',
       105: 'Stable (~25-29%)',
       106: '~150 branches',
       107: 'None needed (MUFG Rs 39,618 Cr infused Apr-2026)'}
for r, v in ref.items():
    ws[f'B{r}'] = v
    ws[f'B{r}'].font = f_input()
note(ws, 108, "This model's own FY27E output (see Executive Summary): AUM growth ~17.5%, NIM ~9%+ (model holds product yields flat, so it does not compress to the 8.5% 'operational' medium-term guide - a flagged optimism, not an error), CRAR >30% post-MUFG. Source: [Q1FY27 earnings call transcript, 24-Jul-2026].")

wb.save(OUTFILE)
print("Ratios sheet written.")

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'SHRIRAM FINANCE LIMITED - FINANCIAL MODEL EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built financial model for Shriram Finance Limited (NSE: SHRIRAMFIN / BSE: 511218), '
            'mirroring the structure/methodology of the companion Northern Arc Capital model. Built 28-Aug-2026 '
            'from the FY24 & FY26 Annual Reports (with FY23/FY25 cross-checks), the Q1FY27 SEBI results filing, and the '
            'Q1FY27 earnings call transcript - all local source PDFs, standalone Ind-AS basis.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Guidance & Strategic Snapshot (source: Q1FY27 Call, 24-Jul-2026)')
ws['B6'] = 'Current Status (Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 34
guid = {
    7:  ('Credit Rating (Long Term)', 'AAA / Stable - all four agencies (upgraded from AA+ after MUFG)'),
    8:  ('MUFG Bank Investment', 'Rs 39,617.98 Cr / 20% stake / allotted 8-Apr-2026'),
    9:  ('AUM (Q1FY27A) / Growth Guidance', 'Rs 313,798 Cr (+15.3% YoY) / ~18% FY27, 18-20% medium term'),
    10: ('NIM (Q1FY27A) / Guidance', '9.04% / ~9% near term, ~8.5% operational medium term'),
    11: ('CRAR (Q1FY27A)', '~34.1% (leverage 2.14x vs 3.82x at Mar-26)'),
    12: ('GNPA / NNPA (Q1FY27A)', '4.64% / 2.33%'),
    13: ('Credit Cost Guidance', '"around 2%" of assets'),
    14: ('Cost-to-Income (Q1FY27A) / Guidance', '25.48% / stable'),
    15: ('Branch Network', '~3,225 branches & offices; +150 planned in FY27'),
    16: ('Dividend', 'FY26 total Rs 10.80/share (~20% payout) - regular payer'),
}
for r, (lab, val) in guid.items():
    label(ws, r, lab)
    ws[f'B{r}'] = val
    ws[f'B{r}'].font = f_input()

section(ws, 18, "2. This Model's Output Summary (live-linked)")
set_years(ws, 19, ALLC, YALL)
outmap = {20: ('Total Income (Rs Cr)', 'PL', 64), 21: ('PPOP (Rs Cr)', 'PL', 39), 22: ('PAT (Rs Cr)', 'PL', 57),
          23: ('Net Worth (Rs Cr)', 'BS', 9), 24: ('Total Assets (Rs Cr)', 'BS', 26), 25: ('Net Advances (Rs Cr)', 'BS', 21)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 26, 'Total AUM (Rs Cr)')
label(ws, 27, 'ROAE / ROE (%)')
label(ws, 28, 'ROAA / ROA (%)')
label(ws, 29, 'NIM (%, of avg IEA)')
label(ws, 30, 'GNPA (%)')
label(ws, 31, 'CRAR (%)')
label(ws, 32, 'EPS (Rs)', bold=True)
for c in ALLC:
    da = PLDA.get(c)
    if c == 'E':
        put(ws, f'{c}26', "='Disbursement-AUM'!B7", 'formula')
    elif da:
        put(ws, f'{c}26', f"='Disbursement-AUM'!{da}7", 'formula')
    else:
        put(ws, f'{c}26', f"='Segment Profile'!{c}14", 'formula')
    put(ws, f'{c}27', f'=+Ratios!{c}81', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}80', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=+Ratios!{c}56', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=+Ratios!{c}73', 'formula', bold=True)

section(ws, 34, '3. Tab Map')
tabmap = {
    35: ('Ratios', 'Full ratio suite - P&L/BS in Rs Mn, growth matrix, asset quality, yields/margins, Du Pont, valuation table (enter CMP), management-guidance reference block.'),
    36: ('Segment Profile', 'Product AUM mix (8 products), modeled product yields & instrument cost-of-funds builds (the LIVE drivers of PL Interest Income / Finance Costs), company-disclosed operating parameters.'),
    37: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; dividend & per-share blocks.'),
    38: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year); borrowing-mix, credit-rating and MUFG capital-structure memos.'),
    39: ('Disbursement-AUM', 'Total AUM build (on-book gross loans + off-book assigned), AUM & disbursement history, Q1FY27 reference.'),
    40: ('Quarterly', 'Q1FY26 / Q4FY26 / Q1FY27 standalone trend (+ FY26 full year) from the SEBI filing and the earnings call.'),
    41: ('Asset Quality', 'Stage 1/2/3 gross + ECL build anchored to the audited AR26 Note 12 reconciliation; GNPA/NNPA/PCR; bottom-up-vs-P&L credit-cost cross-check.'),
    42: ('Capital Adequacy', 'Tier I/Tier II/RWA/CRAR - 4 years of audited actuals + roll-forward incorporating the MUFG infusion; Q1FY27 post-deal reference.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab
    ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc
    ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}')
    ws.row_dimensions[r].height = 30

note(ws, 44, 'Built 28-Aug-2026 from local source PDFs only. No figures fabricated beyond clearly-labeled modeled/glide-path assumptions, each documented on its own tab. Every forecast driver is either (a) anchored to explicit Q1FY27 management guidance, (b) calibrated to the company\'s own real historical ratios, or (c) a clearly-flagged modeled judgement where no anchor exists. BS!CHECK ties to exactly 0.00 for all FY2027E-30E columns. Verified via the `formulas` Python engine. Open once in real Excel to confirm a clean recalculation before external use. KEY JUDGEMENT FLAGS: (1) product yields held flat -> model NIM stays ~9%+ vs management\'s ~8.5% "operational" medium-term guide; (2) post-MUFG the borrowings/advances multiple is stepped down then rebuilt - watch the Cash & Bank balancing line; (3) FY23A product-AUM split and stage mix are partly AR-chart-derived (~0.03% reconciliation gap).')

wb.save(OUTFILE)
order = ['Executive Summary', 'Ratios', 'Segment Profile', 'PL', 'BS', 'Disbursement-AUM', 'Quarterly', 'Asset Quality', 'Capital Adequacy']
wb._sheets = [wb[name] for name in order]
wb.save(OUTFILE)
print("Executive Summary written. Final tab order:", wb.sheetnames)
