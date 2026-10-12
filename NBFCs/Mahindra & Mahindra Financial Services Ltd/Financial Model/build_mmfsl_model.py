# -*- coding: utf-8 -*-
"""
Builds "Mahindra & Mahindra Financial Services - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc Capital,
Manappuram Finance, Sundaram Finance and Muthoot Finance models (9 tabs:
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM,
Quarterly, Asset Quality, Capital Adequacy), adapted to Mahindra & Mahindra
Financial Services Ltd's actual STANDALONE disclosure set - a rural / semi-urban
vehicle-finance NBFC (NBFC - Upper Layer), deposit-taking, AAA-rated, subsidiary
of Mahindra & Mahindra Ltd.

Real data: MMFSL_Financial_Data_Extract.md (this folder). All figures are
native Rs Crore (MMFSL reports in Rs Crore).  FY23A-FY26A audited standalone
Ind-AS + FY27E-FY30E forecast.  Rs Crore on every tab EXCEPT 'Ratios' which is
Rs Million (= Cr x 10).

The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP
typed into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Mahindra & Mahindra Financial Services - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 54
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
note(ws, 2, 'Standalone audited Ind-AS (MMFSL reports natively in Rs Crore). Line SEQUENCE follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT (pre-exceptional) -> Exceptional items -> PBT -> Tax -> PAT). FY23A-FY26A hardcoded audited actuals [AR24 p.253 (FY23/FY24); AR26 p.285 + Q4FY26 Result (FY25/FY26)]; FY27E-FY30E every sub-line individually driven. MMFSL is a SINGLE reportable segment ("financing") under Ind AS 108 - no segment P&L to build (the Segment Profile tab carries the product-mix memo + the blended-yield / instrument cost-of-funds builds). "Other Expenses" here = audited "Other expenses" + "Fees and commission expense" (grouped, matching the company investor-deck P&L). EXCEPTIONAL ITEMS: FY23A Rs (54.51) Cr impairment on the Sri-Lanka subsidiary (MIFL) equity investment; FY26A Rs (117.33) Cr one-time statutory impact of the new Labour Codes (net of tax Rs 87.80 Cr).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs (incl. interest on deposits & lease liabilities)')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees, Charges & Commission Income (incl. insurance commission)')
label(ws, 14, 'Fees / Charges / Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Rental Income (operating-lease fleet)')
label(ws, 16, 'Rental Income Growth (%, YoY) - drives row 15')
label(ws, 17, 'Dividend Income (from subsidiaries - mainly MIBL)')
label(ws, 18, 'Dividend Income Growth (%, YoY) - drives row 17')
label(ws, 19, 'Net Gain on Fair Value Changes + Net Gain on Derecognition')
label(ws, 20, 'Net Gain on FV / Derecognition Growth (%, YoY) - drives row 19')
label(ws, 21, 'Other Income (misc.)')
label(ws, 22, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 21')
label(ws, 23, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 24, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 26, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 27, 'Net Revenue Growth (%, YoY)')

section(ws, 29, '3. Operating Expenses')
label(ws, 30, 'Employee Benefits Expense')
label(ws, 31, 'Other Expenses (incl. Fees & Commission expense; admin, IT, manpower-outsourcing, travel)')
label(ws, 32, 'Depreciation, Amortisation & Impairment')
label(ws, 33, 'Total Operating Expenses', bold=True)
label(ws, 34, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 35, 'Cost to Income Ratio (%) = Total Opex / Net Revenue')
label(ws, 36, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 38, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 39, 'PPOP Growth (%, YoY)')

label(ws, 41, 'Impairment / Provisions on Financial Instruments (Credit Cost, incl. write-offs)')
label(ws, 42, 'Impairment Growth (%, YoY)')
label(ws, 43, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 45, 'Profit Before Tax & Exceptional Items (PBT pre-exceptional)', bold=True)
label(ws, 46, 'PBT (pre-exceptional) Growth (%, YoY)')
label(ws, 47, 'Exceptional Items (FY23A MIFL impairment; FY26A Labour Codes)')
label(ws, 48, 'Profit Before Tax (PBT)', bold=True)
label(ws, 49, 'PBT Growth (%, YoY)')

section(ws, 51, 'Tax')
label(ws, 52, 'Current Tax')
label(ws, 53, 'Deferred Tax')
label(ws, 54, '(Excess) / Short Provision - earlier years')
label(ws, 55, 'Total Tax Expense', bold=True)
label(ws, 56, 'Effective Tax Rate (%)')

label(ws, 58, 'Profit After Tax (PAT)', bold=True)
label(ws, 59, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr, audited) ----
hist_ii   = [10682.57, 13108.76, 15331.41, 17211.69]
hist_fc   = [4576.72, 6426.94, 7898.30, 8392.05]
hist_fee  = [167.96, 174.67, 510.59, 854.39]
hist_rent = [72.68, 115.46, 153.45, 174.86]
hist_div  = [0.0, 0.0, 15.46, 177.32]
hist_fv   = [5.59, 5.25, 8.04, 27.33]     # net FV gain + net gain on derecognition (FY25 6.14+1.90)
hist_oth  = [127.29, 158.28, 55.74, 54.69]
hist_emp  = [1584.27, 1712.63, 1903.13, 2054.17]
hist_oe   = [956.06, 1015.88, 1234.71, 1480.20]   # audited "other expenses" + "fees & commission expense"
hist_dep  = [187.23, 228.71, 273.42, 342.68]
hist_imp  = [999.23, 1822.79, 1617.86, 2441.22]
hist_exc  = [-54.51, 0.0, 0.0, -117.33]
hist_ct   = [486.28, 664.93, 779.45, 923.02]
hist_dt   = [227.47, -69.08, 22.78, -34.89]
hist_pt   = [0.0, 0.0, 0.0, 2.27]
for c, v in zip(HIST, hist_ii):   put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):  put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_rent): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_div):  put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fv):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_oth):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_emp):  put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_oe):   put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_dep):  put(ws, f'{c}32', v)
for c, v in zip(HIST, hist_imp):  put(ws, f'{c}41', v)
for c, v in zip(HIST, hist_exc):  put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_ct):   put(ws, f'{c}52', v)
for c, v in zip(HIST, hist_dt):   put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_pt):   put(ws, f'{c}54', v)

# subtotals / ratios for every column
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}13+{c}15+{c}17+{c}19+{c}21', 'formula', bold=True)
    put(ws, f'{c}26', f'={c}9+{c}23', 'formula', bold=True)
    put(ws, f'{c}33', f'=SUM({c}30:{c}32)', 'formula', bold=True)
    put(ws, f'{c}38', f'={c}26-{c}33', 'formula', bold=True)
    put(ws, f'{c}45', f'={c}38-{c}41', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}45+{c}47', 'formula', bold=True)
    put(ws, f'{c}55', f'={c}52+{c}53+{c}54', 'formula', bold=True)
    put(ws, f'{c}58', f'={c}48-{c}55', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=IFERROR({c}26/{p}26-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}33/{p}33-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'=IFERROR({c}41/{p}41-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}46', f'=IFERROR({c}45/{p}45-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', f'=IFERROR({c}48/{p}48-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}59', f'=IFERROR({c}58/{p}58-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}33/{c}26,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}33/AVERAGE(BS!{p}22,BS!{c}22),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=IFERROR({c}55/{c}48,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied driver rows (C,D,E) - computed OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/{p}19-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/BS!{p}22,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 61, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield and instrument cost-of-funds builds (Sections 2 & 3 there) - the LIVE drivers. FY24A-26A columns on rows 14/16/18/20/22 show the historical IMPLIED rate as a computed OUTPUT (FY23A/col B blank - no FY22A base in this model). NO exceptional items are forecast. Effective tax rate FY26A 24.2% (FY25A 25.5%) - forecast held at 25.0% (~ the 25.17% statutory rate).')

section(ws, 63, 'Memo: Audited Gross Totals')
label(ws, 64, 'Total Revenue from Operations (memo, audited Ind-AS)')
label(ws, 65, 'Total Income (memo, audited Ind-AS)')
hist_trevops = [10928.80, 13404.14, 16018.95, 18445.59]
hist_totinc  = [11056.09, 13562.42, 16074.69, 18500.28]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}64', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}65', v)
for c in FCST:
    put(ws, f'{c}64', f'={c}5+{c}13+{c}15+{c}17+{c}19', 'formula')
    put(ws, f'{c}65', f'={c}64+{c}21', 'formula')
note(ws, 66, 'Rows 64/65 are the audited Ind-AS "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). For FY27E-30E they are rebuilt from the driven sub-lines; nothing downstream keys off row 64 - the Ratios tab uses row 65 (= Interest Income + all Non-Interest & Other Income).')

section(ws, 68, 'Dividend Data (FY2023A-26A audited)')
label(ws, 69, 'Dividend per Share (Rs, on Rs 2 FV)')
label(ws, 70, 'Dividend Rate (%, of face value)')
label(ws, 71, 'Equity Dividend for the Year - declared (Rs Cr) = DPS x period-end shares')
label(ws, 72, 'Payout Ratio (%, of PAT)')
hist_dps = [6.00, 6.30, 6.50, 7.50]
for c, v in zip(HIST, hist_dps): put(ws, f'{c}69', v)
for c in ALLC:
    put(ws, f'{c}70', f'={c}69/2', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f'={c}69*BS!{c}7', 'formula')
    put(ws, f'{c}72', f'=IFERROR({c}71/{c}58,"n/m")', 'formula', numfmt=PCTFMT)
    if c in FCST:
        put(ws, f'{c}69', f'=BS!{c}49*{c}58/BS!{c}7', 'formula')
note(ws, 73, 'Dividend per share on Rs 2 FV: FY23 Rs 6.00 (300%) / FY24 Rs 6.30 (315%) / FY25 Rs 6.50 (325%) / FY26 Rs 7.50 (375%) [AR26 "10-year at a glance" p.83; Q4FY26 PPT p.32]. "Declared for the year" (row 71) = DPS x period-end shares; the cash-flow "dividend paid" differs on timing (prior-year dividend paid in the current year). FY27E-30E modelled at a ~33-35% payout (BS tab row 49).')

section(ws, 75, 'Per-Share Data (linked from BS)')
label(ws, 76, 'Shares Outstanding - period-end (Cr, Rs 2 FV)')
label(ws, 77, 'Weighted-Avg Shares for EPS (Cr) - reported')
label(ws, 78, 'EPS on Weighted-Avg Shares (Rs) - reported basis')
label(ws, 79, 'EPS on Period-End Shares (Rs) - model convention')
hist_wavg = [123.36, 123.44, 127.21, 136.73]   # FY25/FY26 restated for the rights bonus element [AR26 p.335]
for c, v in zip(HIST, hist_wavg): put(ws, f'{c}77', v)
for c in FCST:
    put(ws, f'{c}77', f'=BS!{c}7', 'formula')
for c in ALLC:
    put(ws, f'{c}76', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}78', f'={c}58/{c}77', 'formula')
    put(ws, f'{c}79', f'={c}58/{c}76', 'formula')
note(ws, 80, 'Reported basic EPS FY23A-26A: Rs 16.09 / 14.26 / 18.43 / 20.35 [AR26 p.335 - FY25/FY26 restated for the bonus element of the FY26 rights issue]. Row 78 (PAT / weighted-avg shares) reproduces the reported figure; row 79 (PAT / period-end shares) is the model convention used elsewhere and runs a touch lower in FY26A because the 15.44 Cr rights shares were issued mid-year (9-Jun-2025). FY27E-30E: no further issuance modelled, so the two converge.')

section(ws, 82, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 83, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 84, 'Depreciation / Amortisation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 85, 'Total Opex Envelope = Employee+Other+Dep (%, of PRIOR-period Total Assets)')
label(ws, 86, 'Credit Cost / Impairment (%, of Average Gross Advances)')
label(ws, 87, 'Effective Tax Rate (%, of PBT)')
label(ws, 88, 'Fees / Charges / Commission Income Growth (%, YoY)')
label(ws, 89, 'Rental Income Growth (%, YoY)')
label(ws, 90, 'Dividend Income Growth (%, YoY)')
label(ws, 91, 'Net Gain on FV / Derecognition Growth (%, YoY)')
label(ws, 92, 'Other Income (%, of PRIOR-period Total Assets)')
emp_rate  = [0.0148, 0.0145, 0.0142, 0.0140]
dep_rate  = [0.30, 0.28, 0.27, 0.26]
env_rate  = [0.0280, 0.0274, 0.0270, 0.0266]
cc_rate   = [0.0170, 0.0160, 0.0155, 0.0150]
tax_rate  = [0.2500, 0.2500, 0.2500, 0.2500]
fee_g     = [0.16, 0.14, 0.12, 0.11]
rent_g    = [0.10, 0.10, 0.09, 0.09]
div_g     = [0.05, 0.05, 0.05, 0.05]
fv_g      = [0.10, 0.10, 0.08, 0.08]
oth_r     = [0.0004, 0.0004, 0.0004, 0.0004]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, env_rate): put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}87', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g):    put(ws, f'{c}88', v, numfmt=PCTFMT)
for c, v in zip(FCST, rent_g):   put(ws, f'{c}89', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g):    put(ws, f'{c}90', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):     put(ws, f'{c}91', v, numfmt=PCTFMT)
for c, v in zip(FCST, oth_r):    put(ws, f'{c}92', v, numfmt=PCTFMT)
note(ws, 94, 'All FY27E-30E drivers are MODELLED and calibrated to MMFSL\'s own FY24A-26A history plus Q1FY27 management commentary (07/21/26 earnings call): (1) Employee cost ~1.48% of prior assets easing on operating leverage (headcount fell FY24 26,662 -> FY26 22,637 as the Udaan digital / AI stack scaled; management targets opex growth below loan growth). (2) Opex envelope 2.80% -> 2.66% of prior assets, keeping Cost-to-Income easing from ~38% (FY26A) toward ~35% - "Other Expenses" (row 31) is the residual inside the envelope; management guides opex/avg-assets 2.5-2.7% for the traditional book. (3) Credit Cost 1.55-1.75% of average gross advances - INSIDE management\'s through-cycle guidance of 1.3-1.7% of average TOTAL assets (which is ~1.5-1.9% of average loans); FY26A carried an Rs 852 Cr management overlay (Rs 635 Cr Q3 + Rs 217 Cr Q4). (4) Tax 25.0%. (5) Fee / commission income growing 11-16%/yr (insurance-commission ramp: Rs 175 Cr FY24A -> Rs 854 Cr FY26A) - IRDAI commission rules are a watch item. (6) Dividend income (mainly the MIBL upstream dividend, Rs 177 Cr FY26A) held at +5%/yr.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, summarised to model lines. FY23A-FY26A hardcoded [AR24 p.252 (FY23/FY24); AR26 p.284 + Q4FY26 Result (FY25/FY26)]; each historical column ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 25) = exactly 0.00 every forecast year. MMFSL is a DEPOSIT-TAKING NBFC - public Fixed Deposits (row 12) are shown as a separate funding line from wholesale Borrowings (row 11).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs 2 FV)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Borrowings other than DS + Subordinated Liabilities)')
label(ws, 12, 'Deposits (public Fixed Deposits)')
label(ws, 13, 'Other Liabilities & Provisions')
label(ws, 14, 'Total Liabilities & Equity', bold=True)
hist_esc = [246.72, 246.88, 246.98, 277.91]
hist_sh  = [123.36, 123.44, 123.49, 138.955]
hist_oe  = [16842.19, 17910.61, 19565.25, 24480.79]
hist_bor = [69421.26, 85050.43, 101469.32, 106138.83]
hist_dep = [5524.60, 7174.74, 11404.15, 14196.03]
hist_olp = [4181.78, 4776.55, 2862.48, 2811.71]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oe):  put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_bor): put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}13', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}14', f'={c}9+{c}11+{c}12+{c}13', 'formula', bold=True)

section(ws, 16, 'Assets')
label(ws, 17, 'Loans (Net Advances)')
label(ws, 18, 'Investments')
label(ws, 19, 'Fixed Assets (PP&E + CWIP + Right-of-Use + Intangibles + Intangibles under dev.)')
label(ws, 20, 'Other Assets (Derivative asset + Trade recv + Other fin. + Current-tax asset + Deferred-tax asset + Other non-fin.)')
label(ws, 21, 'Cash & Bank Balances (balancing item)')
label(ws, 22, 'Total Assets', bold=True)
hist_loan = [79454.73, 99195.18, 116214.02, 130160.14]
hist_inv  = [9988.62, 9650.82, 10400.48, 6820.37]
hist_fa   = [695.55, 930.82, 1114.89, 1194.75]
hist_oa   = [3245.59, 2693.28, 2282.92, 2389.53]
hist_cash = [2832.06, 2689.11, 5535.87, 7340.48]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}21', v)
for c in ALLC:
    put(ws, f'{c}22', f'=SUM({c}17:{c}21)', 'formula', bold=True)
label(ws, 23, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 24, 'Total Debt (Rs Cr) = Borrowings + Deposits')
label(ws, 25, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}23', f'={c}17+{c}18', 'formula')
    put(ws, f'{c}24', f'={c}11+{c}12', 'formula')
    put(ws, f'{c}25', f'={c}22-{c}14', 'check', numfmt=NUMFMT0)
note(ws, 26, 'Summary lines aggregate the audited sub-items: Borrowings (row 11) = Debt securities (NCDs) + Borrowings other than debt securities (bank term loans + ECB/offshore + CP + securitisation-associated liability) + Subordinated liabilities; Deposits (row 12) = public Fixed Deposits (MMFSL is a Systemically Important Deposit-Accepting NBFC); Other Liabilities & Provisions = derivative liability + trade/other payables + other financial liabilities + current-tax & other non-financial liabilities + provisions. Fixed Assets = PP&E + capital WIP + right-of-use assets + intangibles + intangibles-under-development. Other Assets = derivative asset + trade receivables + other financial assets + current-tax asset + deferred-tax asset + other non-financial assets. Each FY23A-26A column ties to reported Total Assets to the rupee. FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 28, 'Memo: Funding Mix by Instrument (%, of principal borrowings + deposits) - FY26A (Mar-26)')
label(ws, 29, 'NCDs (Listed + Retail) %')
label(ws, 30, 'Bank / FI Loans %')
label(ws, 31, 'Fixed Deposits %')
label(ws, 32, 'Securitisation / Assignment %')
label(ws, 33, 'Commercial Paper / ICD / TREPS %')
label(ws, 34, 'Offshore / ECB Borrowings %')
put(ws, 'E29', 0.209, numfmt=PCTFMT); put(ws, 'E30', 0.472, numfmt=PCTFMT)
put(ws, 'E31', 0.114, numfmt=PCTFMT); put(ws, 'E32', 0.109, numfmt=PCTFMT)
put(ws, 'E33', 0.053, numfmt=PCTFMT); put(ws, 'E34', 0.044, numfmt=PCTFMT)
note(ws, 35, 'Mar-26 funding by instrument, principal / FV basis ~Rs 1,17,902 Cr [Q4FY26 PPT p.36 "Broad Based Liability Mix"]: NCDs (Listed Rs 21,391 Cr + Retail Rs 3,230 Cr), Bank / FI Loans Rs 55,640 Cr, Fixed Deposits Rs 13,407 Cr, Securitisation / Assignment Rs 12,818 Cr, CP / ICD / TREPS Rs 6,275 Cr, Offshore Borrowings Rs 5,141 Cr. ~40% of the book is floating-rate. Held near the FY26A mix for FY27E-30E on the Segment Profile tab (the live Finance-Cost driver). Deposit share is scheduled to rise gently (BS row 47 forecast).')

section(ws, 37, 'Memo: Credit Ratings (Q4FY26)')
label(ws, 38, 'Long-Term (NCD / Bank Facility / Subordinated Debt / Fixed Deposit)')
label(ws, 39, 'Short-Term (Bank Facility / Commercial Paper)')
ws['E38'] = 'CRISIL AAA/Stable ; India Ratings IND AAA/Stable ; CARE AAA/Stable ; Brickwork BWR AAA/Stable'
ws['E39'] = 'CRISIL A1+ ; India Ratings IND A1+'
for r in (38, 39): ws[f'E{r}'].font = f_input()
note(ws, 40, 'Long-term "AAA"/Stable from all four agencies (CRISIL, India Ratings, CARE, Brickwork) - unchanged through the cycle. The AAA and the M&M parentage (52.49% held by Mahindra & Mahindra Ltd) are the core of MMFSL\'s funding-cost advantage. The FY26 rights issue (Rs 2,996 Cr, 1:8 at Rs 194) plus RBI\'s rate cuts drove cost of funds down ~40 bp in FY26.')

section(ws, 42, 'Memo: Market Reference')
label(ws, 43, 'CMP (Rs)')
label(ws, 44, 'BSE / NSE Scrip Code')
put(ws, 'E43', 'n/a - not in filings (enter in Ratios!B3)', numfmt='General'); ws['E43'].font = f_input()
ws['E44'] = 'BSE 532720 / NSE M&MFIN'; ws['E44'].font = f_input()
note(ws, 45, 'No CMP is carried in any source filing (a Q4FY26 deck slide references market cap ~Rs 413 bn as at 23-Apr-2026). The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV, dividend yield.')

section(ws, 47, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 48, 'Net Advances Growth Rate (%, YoY)')
label(ws, 49, 'Dividend Payout Ratio (%)')
label(ws, 50, 'Total Debt (Borrowings + Deposits) / Net Advances Multiple (x)')
label(ws, 51, 'Deposit Share of Total Debt (%)')
label(ws, 52, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 53, 'Investments (% of Total Debt)')
label(ws, 54, 'Other Assets (% of Net Advances)')
label(ws, 55, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 57, 'Face Value (Rs)')
put(ws, 'B57', 2)
loan_g   = [0.14, 0.15, 0.15, 0.15]
div_pay  = [0.35, 0.34, 0.33, 0.33]
debt_mlt = [0.93, 0.94, 0.95, 0.96]
dep_sh   = [0.125, 0.130, 0.135, 0.140]
olp_pct  = [0.022, 0.022, 0.022, 0.022]
inv_pct  = [0.060, 0.058, 0.056, 0.055]
oa_pct   = [0.018, 0.018, 0.017, 0.017]
fa_g     = [0.12, 0.12, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_pay):  put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, debt_mlt): put(ws, f'{c}50', v, numfmt=XRAT)
for c, v in zip(FCST, dep_sh):   put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}55', v, numfmt=PCTFMT)
note(ws, 59, 'Net Advances growth: FY26A actual +12.0% (BS Loans 1,16,214 -> 1,30,160; Business-Asset AUM +12.1% to Rs 1,34,096 Cr). Management guides a franchise AUM CAGR of 16-18% over FY26-FY31 (core mobility ~12%, new non-wheels businesses - SME / mortgages / personal loans - 30%+). Modelled 14% (FY27E, in line with the Q1FY27 run-rate of ~13%) rising to 17% as the non-wheels mix scales. Total-Debt / Net-Advances multiple: FY26A 0.92x, lifted to ~0.95-1.01x as leverage normalises toward management\'s ~6x Debt/Equity comfort (FY26A D/E 4.86x, Q1FY27A 5.00x; management: "no capital raise needed for 6-8 quarters"). Deposit share of total debt rises 11.8% -> 14% (public-deposit franchise being grown). Investments ~6% of total debt (liquidity book). Other Liabilities / Other Assets anchored to the FY26A ratio of Net Advances. Fixed Assets +10-12%/yr capex net of depreciation. Cash & Bank is the balancing plug (FY26A ~5% of assets) and stays comfortably positive (~4-6%) across the forecast.')

# forecast BS formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$57', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}58-PL!{c}71', 'formula')
    put(ws, f'{c}17', f'={p}17*(1+{c}48)', 'formula')
    put(ws, f'{c}24', f'={c}50*{c}17', 'formula')
    put(ws, f'{c}12', f'={c}51*{c}24', 'formula')
    put(ws, f'{c}11', f'={c}24-{c}12', 'formula')
    put(ws, f'{c}13', f'={c}52*{c}17', 'formula')
    put(ws, f'{c}18', f'={c}53*{c}24', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}55)-PL!{c}32', 'formula')
    put(ws, f'{c}20', f'={c}54*{c}17', 'formula')
    put(ws, f'{c}21', f'={c}14-{c}17-{c}18-{c}19-{c}20', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'LENDING-BOOK YIELD & FUNDING PROFILE (MMFSL reports ONE segment - "financing" - under Ind AS 108; asset-class detail is company MIS)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Business-Asset (AUM) Composition by Product (company MIS / investor deck)')
label(ws, 5, 'Passenger Vehicles %')
label(ws, 6, 'Commercial Vehicles & Construction Equipment %')
label(ws, 7, 'Pre-Owned Vehicles %')
label(ws, 8, 'Tractors %')
label(ws, 9, 'SME %')
label(ws, 10, '3-Wheelers %')
label(ws, 11, 'Others (Trade Advances / Personal & Consumer Loans / Finance Lease / Implements) %')
seg = {
 5:  [None, 0.393, 0.406, 0.413],
 6:  [None, 0.229, 0.223, 0.200],
 7:  [None, 0.131, 0.128, 0.125],
 8:  [None, 0.114, 0.107, 0.122],
 9:  [None, 0.047, 0.051, 0.060],
 10: [None, 0.038, 0.038, 0.032],
 11: [None, 0.047, 0.047, 0.048],
}
for r, vals in seg.items():
    for c, v in zip(HIST, vals):
        if v is not None: put(ws, f'{c}{r}', v, numfmt=PCTFMT)
for c in FCST:
    for r in range(5, 12):
        put(ws, f'{c}{r}', f'=$E{r}', 'formula', numfmt=PCTFMT)
label(ws, 12, 'Business-Asset AUM (Rs Cr, period-end, memo)')
for c in ALLC:
    put(ws, f'{c}12', f"=+'Disbursement-AUM'!{ {'B':'?','C':'?','D':'?','E':'B','F':'C','G':'D','H':'E','I':'F'}[c] }7" if c in ['E']+FCST else f'=+BS!{c}17+\'Asset Quality\'!{c}22', 'formula', numfmt=NUMFMT0)
note(ws, 14, 'Product mix as a % of standalone Business Assets [Q4FY26 PPT p.21 "Breakdown of Business Assets"; Q1FY27 PPT p.21]: FY24A / FY25A / FY26A shown; FY23A not disclosed on this basis. Passenger vehicles are the largest block (~41%), then CV & CE (~20%, shrinking - MMFSL has recalibrated SCV/LCV growth as fleet operators migrated to banks), pre-owned (~12-13%), tractors (~12%, the FY26 growth driver +49% disbursement), SME (~6%, growing fast). "Contribution of M&M assets in Business Assets" ~46% (FY26A). Held at the FY26A mix for the forecast. AUM (row 12) links to the Disbursement-AUM tab for FY26A onward; earlier years = BS Net Advances + total ECL.')

section(ws, 16, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 17, 'Average Net Advances (Rs Cr)')
label(ws, 18, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 19, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 20, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 21, 'Memo: Model / Audited ratio (%)')
yld = [0.1468, 0.1423, 0.1397, 0.1390, 0.1385, 0.1380, 0.1375]   # C..I
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}18', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}17', f'=AVERAGE(BS!{p}17,BS!{c}17)', 'formula')
    put(ws, f'{c}19', f'={c}18*{c}17', 'formula', bold=True)
    put(ws, f'{c}20', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}21', f'=IFERROR({c}19/{c}20,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 23, 'The blended yield on AVERAGE net advances is calibrated so that yield x average book reproduces audited Interest Income: FY24A build 100.0%, FY25A 100.0%, FY26A 100.0% (row 21 shows the tie). The implied yields - ~14.7% (FY24A) / ~14.2% (FY25A) / ~14.0% (FY26A) - are gently compressing as the mix shifts toward lower-yield PV / prime-mortgage business and competition intensifies (management: "some yield compression"). The company reports "Loan Income / Average Assets" of ~11.6-11.7% (on TOTAL assets, a wider base). This Model Interest Income (row 19) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode. FY23A/col B blank - no FY22A average base. FY27E-30E held at ~13.9% -> ~13.75%.')

section(ws, 25, '3. Funding by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 26, 'NCDs (Listed + Retail) - average balance (Rs Cr)')
label(ws, 27, 'Bank / FI Loans - average balance')
label(ws, 28, 'Fixed Deposits - average balance')
label(ws, 29, 'Securitisation / Assignment - average balance')
label(ws, 30, 'Commercial Paper / ICD / TREPS - average balance')
label(ws, 31, 'Offshore / ECB Borrowings - average balance')
label(ws, 32, 'Total Average Debt (check)', bold=True)
label(ws, 34, 'Cost of Funds - NCDs (%)')
label(ws, 35, 'Cost of Funds - Bank / FI Loans (%)')
label(ws, 36, 'Cost of Funds - Fixed Deposits (%)')
label(ws, 37, 'Cost of Funds - Securitisation / Assignment (%)')
label(ws, 38, 'Cost of Funds - Commercial Paper / ICD / TREPS (%)')
label(ws, 39, 'Cost of Funds - Offshore / ECB (%, all-in incl. hedge)')
label(ws, 40, 'Blended Cost of Funds (%, memo, weighted by mix)')
label(ws, 42, 'Interest Expense - NCDs (Rs Cr)')
label(ws, 43, 'Interest Expense - Bank / FI Loans (Rs Cr)')
label(ws, 44, 'Interest Expense - Fixed Deposits (Rs Cr)')
label(ws, 45, 'Interest Expense - Securitisation / Assignment (Rs Cr)')
label(ws, 46, 'Interest Expense - Commercial Paper / ICD / TREPS (Rs Cr)')
label(ws, 47, 'Interest Expense - Offshore / ECB (Rs Cr)')
label(ws, 48, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 49, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 50, 'Memo: Model / Audited ratio (%)')
label(ws, 52, '4. Instrument Mix (%, of Total Debt)')
label(ws, 53, 'NCDs (Listed + Retail) %')
label(ws, 54, 'Bank / FI Loans %')
label(ws, 55, 'Fixed Deposits %')
label(ws, 56, 'Securitisation / Assignment %')
label(ws, 57, 'Commercial Paper / ICD / TREPS %')
label(ws, 58, 'Offshore / ECB Borrowings %')
mix_ncd = [0.242, 0.239, 0.226, 0.209]
mix_bk  = [0.470, 0.472, 0.476, 0.472]
mix_fd  = [0.078, 0.090, 0.098, 0.114]
mix_sec = [0.070, 0.075, 0.079, 0.109]
mix_cp  = [0.085, 0.070, 0.058, 0.053]
mix_ecb = [0.055, 0.054, 0.063, 0.044]
for c, v in zip(HIST, mix_ncd): put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_bk):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_fd):  put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_sec): put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_cp):  put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_ecb): put(ws, f'{c}58', v, numfmt=PCTFMT)
for c in FCST:
    for r in range(53, 59):
        put(ws, f'{c}{r}', f'=$E{r}', 'formula', numfmt=PCTFMT)
cof_ncd = [0.0805, 0.0800, 0.0745, 0.0745, 0.0750, 0.0755, 0.0755]
cof_bk  = [0.0760, 0.0760, 0.0705, 0.0705, 0.0710, 0.0715, 0.0720]
cof_fd  = [0.0775, 0.0770, 0.0720, 0.0720, 0.0725, 0.0730, 0.0735]
cof_sec = [0.0820, 0.0815, 0.0765, 0.0765, 0.0765, 0.0770, 0.0775]
cof_cp  = [0.0700, 0.0690, 0.0660, 0.0660, 0.0665, 0.0675, 0.0680]
cof_ecb = [0.0735, 0.0730, 0.0700, 0.0700, 0.0700, 0.0700, 0.0700]
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ncd): put(ws, f'{c}34', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_bk):  put(ws, f'{c}35', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_fd):  put(ws, f'{c}36', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_sec): put(ws, f'{c}37', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_cp):  put(ws, f'{c}38', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ecb): put(ws, f'{c}39', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}26', f'={c}53*AVERAGE(BS!{p}24,BS!{c}24)', 'formula')
    put(ws, f'{c}27', f'={c}54*AVERAGE(BS!{p}24,BS!{c}24)', 'formula')
    put(ws, f'{c}28', f'={c}55*AVERAGE(BS!{p}24,BS!{c}24)', 'formula')
    put(ws, f'{c}29', f'={c}56*AVERAGE(BS!{p}24,BS!{c}24)', 'formula')
    put(ws, f'{c}30', f'={c}57*AVERAGE(BS!{p}24,BS!{c}24)', 'formula')
    put(ws, f'{c}31', f'={c}58*AVERAGE(BS!{p}24,BS!{c}24)', 'formula')
    put(ws, f'{c}32', f'=SUM({c}26:{c}31)', 'formula', bold=True)
    put(ws, f'{c}40', f'={c}34*{c}53+{c}35*{c}54+{c}36*{c}55+{c}37*{c}56+{c}38*{c}57+{c}39*{c}58', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'={c}34*{c}26', 'formula')
    put(ws, f'{c}43', f'={c}35*{c}27', 'formula')
    put(ws, f'{c}44', f'={c}36*{c}28', 'formula')
    put(ws, f'{c}45', f'={c}37*{c}29', 'formula')
    put(ws, f'{c}46', f'={c}38*{c}30', 'formula')
    put(ws, f'{c}47', f'={c}39*{c}31', 'formula')
    put(ws, f'{c}48', f'=SUM({c}42:{c}47)', 'formula', bold=True)
    put(ws, f'{c}49', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}50', f'=IFERROR({c}48/{c}49,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 60, 'MMFSL discloses interest expense in total, not a per-instrument RATE. Rates (rows 34-39) are MODELLED - calibrated so rate x AVERAGE(prior,current) instrument balance reproduces audited Finance Costs: FY24A / FY25A / FY26A builds all tie to ~99-101% (row 50). Ordering for an AAA-rated NBFC: Commercial Paper / ICD / TREPS cheapest (~7.0%), Offshore ~7.5% all-in (hedged), Fixed Deposits ~7.6-7.9%, Bank / FI loans ~7.9% (MCLR/repo-linked), NCDs ~8.0-8.3%, Securitisation / assignment priciest (~8.3-8.7%). Instrument mix (rows 53-58) is the audited funding split [Q4FY26 PPT p.36; Q1FY27 PPT p.32]. FY23A/col B blank - no FY22A average base. FY27E-30E: rates broadly flat to modestly lower (RBI rate cuts largely passed through in FY26; management sees cost of funds "stable, maybe +5-10 bp on incremental borrowings"); blended CoF ~7.9% -> ~7.9%. This Total (row 48) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode. (Finance costs also carry ~Rs 30 Cr/yr of lease-liability interest, folded into this build.)')

section(ws, 62, '5. Company-Disclosed Spread & RoA Tree (%, of Average Total Assets - reference)')
label(ws, 63, 'Total Income / Average Assets (%)')
label(ws, 64, '  - Loan Income (%)')
label(ws, 65, '  - Fee, Investment & Other Income (%)')
label(ws, 66, 'Interest Cost / Average Assets (%)')
label(ws, 67, 'Gross Spread / NIM (%)')
label(ws, 68, 'Overheads / Average Assets (%)')
label(ws, 69, 'Credit Losses & Provisions / Average Assets (%)')
label(ws, 70, 'Net Spread before Tax (%)')
label(ws, 71, 'Net Spread after Tax / RoA (%)')
co = {
 63: [None, 0.128, 0.128, 0.131],
 64: [None, 0.118, 0.117, 0.116],
 65: [None, 0.010, 0.011, 0.014],
 66: [None, 0.065, 0.063, 0.059],
 67: [None, 0.063, 0.065, 0.071],
 68: [None, 0.028, 0.027, 0.027],
 69: [None, 0.020, 0.013, 0.017],
 70: [None, 0.023, 0.025, 0.026],
 71: [None, 0.017, 0.019, 0.020],
}
for r, vals in co.items():
    for c, v in zip(HIST, vals):
        if v is not None: put(ws, f'{c}{r}', v, numfmt=PCTFMT)
note(ws, 73, 'Source: Q4FY26 PPT p.12 "Spread & RoA Tree" + Q1FY27 PPT p.11 (yearly). FY23A not disclosed on this exact basis. "Gross Spread / NIM" (incl. fee & other income) rose from 6.5% (FY25A) to 7.1% (FY26A) - management targets a medium-term NIM above 7.0-7.1%. RoA (net spread after tax) 1.7% FY24A -> 1.9% FY25A -> 2.0% FY26A; management guides a climb to 2.2% then a cross-cycle 2.5%. Q1FY27A RoA was 2.4%. This model\'s Du Pont ROAA (Ratios tab) is on the same average-total-assets base and reconciles.')

section(ws, 75, '6. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 76, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 77, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Debt)')
label(ws, 78, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}76', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}17,BS!{c}17),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}77', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}24,BS!{c}24),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}78', f'={c}76-{c}77', 'formula', numfmt=PCTFMT)

section(ws, 80, '7. Subsidiary Snapshot (memo - consolidated group, FY26A; Rs Cr unless stated)')
label(ws, 81, 'Mahindra Rural Housing Finance Ltd (MRHFL, 98.43%) - affordable rural / urban housing')
label(ws, 82, 'Mahindra Insurance Brokers Ltd (MIBL, 100%) - insurance broking')
label(ws, 83, 'Mahindra Ideal Finance PLC (MIFL, 58.2%) - Sri Lanka gold / vehicle loans')
label(ws, 84, 'Mahindra Manulife Investment Mgmt + Trustee (MMIMPL/MMTPL, 49%/51%) - AMC JV')
subs = {81: 'Net loan book Rs 8,320 Cr (+21% YoY) ; PAT Rs 58 Cr (vs Rs -228 Cr FY25) ; GS3 2.39% (vs 8.65%) - sharp turnaround. Board evaluating a MERGER into MMFSL standalone (proposal to both boards by Q2FY27).',
        82: 'Net premium Rs 4,590 Cr (+14%) ; Total income Rs 1,497 Cr ; PAT Rs 114 Cr (+28%). Wholly-owned since 22-Sep-2023. Upstreams the ~Rs 177 Cr dividend income in the MMFSL P&L.',
        83: 'Loan book ~LKR 26,946 Mn (~Rs 806 Cr, +89%) ; PAT ~LKR 478 Mn (~Rs 14 Cr) ; GS3 1.7%. The FY23A exceptional item was a Rs 54.51 Cr impairment on this stake (Sri Lanka crisis) - since recovered.',
        84: 'Average AUM Rs 31,828 Cr (+19%) ; PAT Rs 4 Cr (vs Rs -10 Cr FY25) - JV with Manulife (49%). Mahindra Finance USA LLC (49%, wholesale JV with De Lage Landen) also in the group.'}
for r, v in subs.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 34
note(ws, 86, 'MMFSL standalone = ~93% of consolidated loan book (Rs 1,30,160 Cr vs Rs 1,39,264 Cr FY26A) and ~97% of consolidated PAT (Rs 2,782 Cr vs Rs 2,861 Cr). The consolidated group is a MEMO only (Disbursement-AUM tab, Ratios tab). MRHFL (housing) is the material subsidiary; its FY25 loss (Rs -228 Cr, GS3 8.65%) has fully reversed. Sources: [Q4FY26 PPT p.18, p.45-48; Q1FY27 PPT p.34-37].')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}19", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}48", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}88)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}89)', 'formula')
    put(ws, f'{c}17', f'={p}17*(1+{c}90)', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}91)', 'formula')
    put(ws, f'{c}21', f'={c}92*BS!{p}22', 'formula')
    put(ws, f'{c}30', f'={c}83*BS!{p}22', 'formula')
    put(ws, f'{c}32', f'={c}84*BS!{p}19', 'formula')
    put(ws, f'{c}31', f'={c}85*BS!{p}22-{c}30-{c}32', 'formula')
    put(ws, f'{c}41', f"={c}86*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}52', f'={c}87*{c}48', 'formula')
    put(ws, f'{c}53', 0, 'formula')
    put(ws, f'{c}54', 0, 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & EXPECTED CREDIT LOSS - STANDALONE IND-AS STAGE 1/2/3 (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances & Stage-wise Classification')
label(ws, 5, 'Gross Advances (model base = BS Loans; treated as gross)')
label(ws, 6, 'Stage 3 (%, of Gross Advances)')
label(ws, 7, 'Stage 2 (%, of Gross Advances)')
label(ws, 8, 'Stage 1 (%, residual)')
label(ws, 9, 'Stage 1 Gross Advances (Rs Cr)')
label(ws, 10, 'Stage 2 Gross Advances (Rs Cr)')
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = GNPA (Ind-AS)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}17', 'formula')
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.0462, 0.0349, 0.0378, 0.0349, 0.0340, 0.0330, 0.0320, 0.0315]
s2 = [0.0608, 0.0516, 0.0559, 0.0488, 0.0470, 0.0460, 0.0450, 0.0445]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Stage % anchored to the audited Note-49 stage-wise gross carrying amounts for Retail Loans (incl. Finance Lease) + SME Loans (incl. Bills of exchange), FY23A-FY26A [AR24 Note 49 p.324-327; AR26 Note 49.2 p.373-375]: combined gross Stage 3 Rs 3,705 / 3,484 / 4,406 / 4,572 Cr; combined gross Stage 2 Rs 4,873 / 5,141 / 6,509 / 6,387 Cr; combined total gross Rs 80,202 / 99,718 / 1,16,476 / 1,30,933 Cr. Model base (row 5) = BS Net Advances (per reference-model convention) so the absolute Rs figures run ~1-3% below the audited gross carrying amount; GNPA/NNPA/PCR PERCENTAGES come out right. Company-reported Gross Stage 3 % (on Business Assets): FY23A ~4.5% / FY24A 3.40% / FY25A 3.69% / FY26A 3.41%; Net Stage 3 %: FY24A 1.28% / FY25A ~1.8% / FY26A 1.44% (see Section 3). FY27E-30E: modelled gradual improvement (Stage 3 3.49% -> 3.15%) as the seasonal volatility management has been targeting reduces and the non-wheels mix (lower GS3) grows - management guides GS2+GS3 to stay below 10%.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.0077, 0.0065, 0.0055, 0.0061]
cov2 = [0.1068, 0.1146, 0.0925, 0.0804]
cov3 = [0.5932, 0.6309, 0.5119, 0.5860]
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
note(ws, 24, 'Coverage ratios from the audited Note-49 ECL allowance by stage (Retail + SME combined) [AR24 p.325-327; AR26 p.373-375]: combined total ECL Rs 3,268 / 3,382 / 3,434 / 3,923 Cr FY23A-26A; Stage 3 coverage (PCR) 59.3% / 63.1% / 51.2% / 58.6% (company-quoted "Provision Coverage Ratio - Stage 3" 63.2% Mar-24, 51.2% Mar-25, 58.6% Mar-26 - ties). PCR DROPPED in FY25A (higher Stage-3 inflow, lower fresh coverage) then was rebuilt in FY26A via ~Rs 852 Cr of management overlays (Rs 635 Cr Q3FY26 + Rs 217 Cr Q4FY26). Stage 2 coverage ~8-11%. Held flat at the FY26A level for FY27E-30E (modelled). Applied to the model base (BS Net Advances) the bottom-up Total ECL reproduces the audited figure to within ~1-3%. (The IRACP vs Ind-AS memo in the deck shows Ind-AS provisioning Rs ~1,570 Cr ABOVE the RBI IRACP requirement at Mar-26.)')

section(ws, 26, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 27, 'GNPA (Rs Cr)')
label(ws, 28, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 29, 'GNPA (%, of Gross Advances)')
label(ws, 30, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Total ECL / GNPA')
label(ws, 32, 'PCR incl. Stage 1 & 2 (%) = Total ECL / GNPA')
for c in ALLC:
    put(ws, f'{c}27', f'={c}11', 'formula')
    put(ws, f'{c}28', f'={c}27-{c}21', 'formula')
    put(ws, f'{c}29', f'=IFERROR({c}27/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f'=IFERROR({c}28/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}21/{c}27,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}22/{c}27,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 34, '4. ECL Provision Movement & Reconciliation to PL')
label(ws, 35, 'Opening ECL Balance (Rs Cr)')
label(ws, 36, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 37, 'Impairment per PL (Rs Cr)')
label(ws, 38, 'CHECK: Bottom-Up ECL Movement vs PL Impairment (gap = write-offs net of recoveries / overlays)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}35', 4428.82 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}36', f'={c}22', 'formula')
    put(ws, f'{c}37', f'=+PL!{c}41', 'formula')
    put(ws, f'{c}38', f'=({c}36-{c}35)-{c}37', 'check', numfmt=NUMFMT0)
note(ws, 39, 'The gap (row 38) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge INCLUDING write-offs (FY26A "End Losses" Rs 1,959 Cr; FY25A Rs 1,559 Cr; FY24A Rs 1,715 Cr), while (Closing - Opening ECL) is only the loan-ECL stock movement. The P&L "Credit Charge" split [Q4FY26 PPT p.34]: FY26A write-offs Rs 1,959 Cr + P&L provision Rs 482 Cr = Rs 2,441 Cr; FY25A Rs 1,559 + Rs 59 = Rs 1,618 Cr. FY23A opening ECL Rs 4,428.82 Cr is the audited FY22-end Retail+SME allowance [AR24 Note 49]. Kept as an independent cross-check only - same convention as the reference models.')

section(ws, 41, '5. Credit Cost')
label(ws, 42, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}42', f'=IFERROR({c}37/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)
label(ws, 43, 'Credit Cost (%, PL Impairment / Average Total Assets) - company basis')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}43', f'=IFERROR({c}37/AVERAGE(BS!{p}22,BS!{c}22),"n/a")', 'formula', numfmt=PCTFMT)
# row 41 on PL keys off 'Asset Quality'!{c}41 - keep that populated as the % of avg gross advances
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}37/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 45, '6. Memo: Write-offs, Overlays & Q1FY27 Reference')
label(ws, 46, 'Bad Debts Written Off / End Losses (Rs Cr)')
label(ws, 47, 'Write-off (%, of Gross Advances)')
label(ws, 48, 'Management Overlay created in the year (Rs Cr)')
label(ws, 49, 'Gross Stage 3 (%, company-reported, Business-Asset basis)')
label(ws, 50, 'Net Stage 3 (%, company-reported)')
label(ws, 51, 'Provision Coverage Ratio / PCR (%, company-reported)')
wo = [1401.69, 1715.0, 1558.91, 1959.17]
for c, v in zip(HIST, wo): put(ws, f'{c}46', v)
for c in ALLC:
    put(ws, f'{c}47', f'=IFERROR({c}46/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
put(ws, 'E48', 852.0, numfmt=NUMFMT0)
co_gs3 = [0.045, 0.0340, 0.0369, 0.0341]
co_ns3 = [None, 0.0128, 0.0180, 0.0144]
co_pcr = [0.595, 0.632, 0.512, 0.586]
for c, v in zip(HIST, co_gs3): put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_ns3):
    if v is not None: put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_pcr): put(ws, f'{c}51', v, numfmt=PCTFMT)
note(ws, 52, 'Company-reported asset quality on the Business-Asset (AUM) basis [Q4FY26 PPT p.24-27, p.33; Q1FY27 PPT p.9, p.27]. FY26A: GS3 3.41% / NS3 1.44% / PCR 58.6%. Q1FY27A: GS3 3.45% / NS3 1.50% / PCR 58.1% / credit cost 1.5% of avg total assets. FY26 carried Rs 852 Cr of management overlays (Rs 635 Cr Q3 + Rs 217 Cr Q4) plus an updated ECL model. Write-offs run ~1.3-1.5% of gross advances - the dominant part of the credit charge (P&L provision movement is small). Not naively extrapolated across the forecast - the model holds a ~1.55-1.75% credit cost (of avg gross advances) inside management\'s 1.3-1.7%-of-avg-total-assets through-cycle guidance.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC - Upper Layer)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (real audited actuals, FY23A-26A)')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [15307.93, 16308.04, 17835.12, 21317.98]
hist_t2 = [2045.12, 2462.39, 3602.40, 2789.50]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Retained-Earnings Flow-Through to Tier I (%, of PAT - Dividend)')
label(ws, 10, 'Modelled Annual Tier II Increment / (Run-off) (Rs Cr)')
t1_flow = [0.90, 0.90, 0.90, 0.90]
t2_inc  = [-150, -50, 50, 100]
for c, v in zip(FCST, t1_flow): put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(FCST, t2_inc):  put(ws, f'{c}10', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+{c}9*(PL!{c}58-PL!{c}71)', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}10', 'formula')
note(ws, 12, 'Source: audited Standalone Note "Capital Management / Regulatory capital" [AR24 Note 39 p.307; AR26 Note 38 + 40 p.350-351]. Tier I FY23A-26A Rs 15,308 / 16,308 / 17,835 / 21,318 Cr; Tier II Rs 2,045 / 2,462 / 3,602 / 2,790 Cr. FY26A Tier I was lifted by the Rs 2,996 Cr rights issue (net Rs 2,988 Cr); Tier II FELL 29% in FY26 on regulatory amortisation of ageing subordinated debt. From FY26 RBI also requires deducting the average dividend of the last 3 years from Tier I. FY27E-30E: Tier I rolls forward as prior + ~88-90% of (PAT - Dividend) - the haircut reflects that growth in intangibles and in the >10%-of-owned-fund investment in subsidiaries is deducted from Tier I (no further equity raise modelled - management: "no capital raise needed for 6-8 quarters"); Tier II modelled with continued sub-debt run-off then a small refill.')

section(ws, 14, '2. Risk Weighted Assets')
label(ws, 15, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 16, 'RWA / Total Assets Multiplier (x)')
label(ws, 17, 'Risk Weighted Assets (Rs Cr)')
label(ws, 18, 'RWA / Total Assets (%, memo)')
hist_rwa = [77061.91, 99531.86, 116967.79, 127996.07]
for c in ALLC:
    put(ws, f'{c}15', f'=+BS!{c}22', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}17', v)
for c in ALLC:
    put(ws, f'{c}18', f'={c}17/{c}15', 'formula', numfmt=PCTFMT)
rwa_mult = [0.87, 0.87, 0.87, 0.87]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}16', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula')
note(ws, 19, 'RWA / Total Assets: FY23A 80.1% -> FY24A 86.4% -> FY25A 86.3% -> FY26A 86.5%. The step-up into FY24 reflects the shift from a cash-heavy COVID balance sheet back to a fully-invested retail loan book (retail vehicle loans are largely 100%-risk-weighted; the ~13% non-RWA slice is cash, G-secs and deferred tax). FY27E-30E continues the observed ~0.87x (a low-uncertainty extrapolation of a directly-observed ratio).')

section(ws, 21, '3. Capital Adequacy Ratios')
label(ws, 22, 'Tier I (%)')
label(ws, 23, 'Tier II (%)')
label(ws, 24, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 25, 'RBI Minimum CRAR (%)')
label(ws, 26, 'Debt / Equity (x) = Total Debt / Net Worth')
for c in ALLC:
    put(ws, f'{c}22', f'={c}5/{c}17', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}6/{c}17', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}22+{c}23', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=BS!{c}24/BS!{c}9', 'formula', numfmt=XRAT)
note(ws, 27, 'Historical CRAR (22.52% / 18.86% / 18.33% / 18.84% FY23A-26A) and Tier I (19.87% / 16.39% / 15.25% / 16.66%) tie exactly to the audited disclosure. CRAR fell FY23->FY25 as the loan book re-levered post-COVID, troughed FY25 (Tier I 15.25%, just above the working floor), then the FY26 rights issue lifted it back to 18.84%. FY27E-30E: with no further equity raise and the Total-Debt/Net-Advances multiple rising toward management\'s ~6x D/E comfort, CRAR drifts down toward ~16.5-17% and Tier I toward ~15-15.5% by FY30E - still above the RBI 15% NBFC-UL minimum but the binding constraint on growth beyond the forecast. Q1FY27A: CRAR 18.5%, Tier I 16.5%, D/E 5.00x [Q1FY27 PPT p.31].')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'Tier I (%)')
label(ws, 32, 'Debt / Equity (x)')
label(ws, 33, 'Net Worth (Rs Cr)')
put(ws, 'B30', 0.185, numfmt=PCTFMT); put(ws, 'B31', 0.165, numfmt=PCTFMT)
put(ws, 'B32', 5.00, numfmt=XRAT); put(ws, 'B33', 25675.0)
note(ws, 34, 'Reference only [Q1FY27 PPT p.31 "Summary and Key Ratios"]. D/E 5.00x (Mar-26 4.86x); management is comfortable levering to "6+" to lift ROE, and does not expect to need fresh equity for 6-8 quarters.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'BUSINESS-ASSET (AUM) BUILD & DISBURSEMENTS (Rs Cr)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Business-Asset (AUM) Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (ECL add-back + off-book assignment / securitisation retained) (Rs Cr)')
label(ws, 7, 'Business-Asset AUM (Rs Cr)', bold=True)
label(ws, 8, 'Average AUM (Rs Cr)')
label(ws, 9, 'AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap = Total ECL (linked from Asset Quality)')
put(ws, 'B5', 130160.14)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
put(ws, 'B10', "=+'Asset Quality'!E22", 'formula')
put(ws, 'B6', '=B10', 'formula')
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}17', 'formula')
    put(ws, f'{c}10', f"=+'Asset Quality'!{BSMAP[c]}22", 'formula')
    put(ws, f'{c}6', f'={c}10', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5 (FY26A): On-Book Net Advances Rs 1,30,160 Cr (BS Loans). "Business Assets" as the company reports them = Stage 1 + Stage 2 + Stage 3 gross carrying (i.e. loans plus the ECL add-back) - the small gap to BS Loans is essentially the total ECL provision stock (row 10, linked from Asset Quality). FY26A: Rs 1,30,160 + Rs ~3,923 = Rs ~1,34,083 vs the company-reported Rs 1,34,096 Cr [Q4FY26 PPT p.33]. FY25A Rs 1,19,673 Cr, FY24A Rs 1,02,597 Cr. FY27E-30E: on-book from the BS build; the gap = the modelled ECL stock. This row 7 feeds Segment Profile row 12.')

section(ws, 13, '2. Disbursements (Rs Cr)')
label(ws, 14, 'Gross Disbursements')
label(ws, 15, 'Disbursement Growth (%, YoY)')
label(ws, 16, 'Disbursement / Average AUM (%, memo)')
put(ws, 'B14', 61118.0)
dis_g = [0.10, 0.15, 0.16, 0.16]
for c, v in zip(DA_FCST, dis_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}14', f'={p}14*(1+{c}15)', 'formula')
put(ws, 'B8', '=B7', 'formula')
for c in DA_ALL:
    put(ws, f'{c}16', f'=IFERROR({c}14/{c}8,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 17, 'FY26A gross disbursements Rs 61,118 Cr (+5.6% YoY; FY25A Rs 57,900 Cr, FY24A Rs 56,208 Cr) [Q4FY26 PPT p.23]. Q1FY27A Rs 15,564 Cr (+22% YoY) - core business +20%, new growth engines (SME + PL) +46%. Product mix FY26A: PV 40% / pre-owned 17% / CV&CE 17% / tractor 14% / SME 5% / 3-W 3% / others 3%. FY27E-30E disbursements grown ~10-16%/yr broadly in line with AUM. Collection efficiency FY26A 96%.')

section(ws, 19, '3. Memo: Annual History (Rs Cr)')
ws['B20'] = 'FY23A'; ws['C20'] = 'FY24A'; ws['D20'] = 'FY25A'; ws['E20'] = 'FY26A'; ws['F20'] = 'Q1FY27A'
for cc in ['B20', 'C20', 'D20', 'E20', 'F20']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 21, 'Business-Asset AUM (Rs Cr)')
label(ws, 22, 'On-Book Net Advances / BS Loans (Rs Cr)')
label(ws, 23, 'Gross Disbursements (Rs Cr)')
label(ws, 24, 'Consolidated Loan Book - group (Rs Cr, net)')
label(ws, 25, 'No. of Branches / Offices')
label(ws, 26, 'No. of Employees')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [82770, 102597, 119673, 134096, 137449]): put(ws, f'{cc}21', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [79455, 99195, 116214, 130160, 133419]): put(ws, f'{cc}22', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [None, 56208, 57900, 61118, 15564]):
    if v is not None: put(ws, f'{cc}23', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [None, 106344, 123514, 139264, None]):
    if v is not None: put(ws, f'{cc}24', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [1386, 1370, 1365, 1348, None]):
    if v is not None: put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [26329, 26662, 25261, 22637, 22662]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
note(ws, 27, 'AUM CAGR FY23A-26A ~17%. FY23A AUM Rs ~82,770 Cr is BS Loans + an estimated ECL add-back (the company did not publish an FY23 Business-Asset figure on the FY26 basis). Headcount FELL from 26,662 (FY24A) to 22,637 (FY26A) even as AUM grew ~30% - the Udaan digital / AI operating leverage story. Consolidated loan book Rs 1,39,264 Cr FY26A (MMFSL standalone ~93% of it). Sources: [AR26 "10-year at a glance" p.83; Q4FY26 PPT p.23, p.30, p.42; Q1FY27 PPT].')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 30, 'Business-Asset AUM (Rs Cr)')
label(ws, 31, 'BS Loans (net, Rs Cr)')
label(ws, 32, 'Consolidated Total Lending AUM - group (Rs Cr)')
label(ws, 33, 'Gross Disbursements (Rs Cr)')
put(ws, 'B30', 137449, numfmt=NUMFMT0); put(ws, 'B31', 133419, numfmt=NUMFMT0)
put(ws, 'B32', 146623, numfmt=NUMFMT0); put(ws, 'B33', 15564, numfmt=NUMFMT0)
note(ws, 34, 'Q1FY27 standalone Business-Asset AUM Rs 1,37,449 Cr (+13% YoY); consolidated total lending AUM Rs 1,46,623 Cr (MMFSL + MRHFL). Disbursements Rs 15,564 Cr (+22% YoY). Management AUM-CAGR guidance: 16-18% for the franchise over FY26-FY31 [Q1FY27 PPT p.5-6, p.9, p.22; Q1FY27 Call]. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'FY26A']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor presentations (standalone P&L pages) + Result Annexures. P&L lines as-reported by the company (its deck groups fee/rental/dividend into "NII (incl. other income)" and fees-&-commission expense into "Other expenses"). FY26A = audited full year.')

qd = {
 6:  ('Revenue from Operations', [4419, 4473, 4754, 4800, 4972, 18446]),
 7:  ('Finance Cost', [2152, 2066, 2103, 2071, 2208, 8392]),
 8:  ('NII (incl. other income) = Total Income', [2285, 2423, 2661, 2739, 2766, 10108]),
 9:  ('Total Operating Expenses', [932, 924, 1003, 1018, 1010, 3877]),
 10: ('Pre-Provisioning Operating Profit', [1353, 1499, 1658, 1722, 1756, 6231]),
 11: ('Provisions & Write-offs (Credit Cost)', [660, 751, 470, 560, 570, 2441]),
 12: ('Profit Before Tax & Exceptional Items', [693, 748, 1188, 1161, 1186, 3790]),
 13: ('Exceptional Items', [0, 0, -117, 0, 0, -117]),
 14: ('Profit Before Tax', [693, 748, 1070, 1161, 1186, 3673]),
 15: ('Profit After Tax', [530, 569, 810, 873, 899, 2782]),
 16: ('EPS (Rs, not annualised)', [4.07, None, None, None, 6.47, 20.35]),
 17: ('Business-Asset AUM (period-end)', [122008, None, 128965, 134096, 137449, 134096]),
 18: ('BS Loans (net, period-end)', [None, None, None, 130160, 133419, 130160]),
 19: ('Gross Stage 3 (%)', [0.038, None, 0.038, 0.0341, 0.0345, 0.0341]),
 20: ('Net Stage 3 (%)', [None, None, None, 0.0144, 0.0150, 0.0144]),
 21: ('Provision Coverage Ratio - Stage 3 (%)', [0.514, None, 0.530, 0.586, 0.581, 0.586]),
 22: ('Credit Cost (%, of avg total assets, annualised)', [0.019, None, 0.015, 0.015, 0.015, 0.017]),
 23: ('CRAR (%)', [0.206, None, None, 0.188, 0.185, 0.188]),
 24: ('Tier I (%)', [0.179, None, None, 0.167, 0.165, 0.167]),
 25: ('Debt / Equity (x)', [4.75, None, None, 4.86, 5.00, 4.86]),
 26: ('RoA (%, annualised, avg total assets)', [0.016, None, None, 0.024, 0.024, 0.020]),
 27: ('RoNW (%, annualised, avg net worth)', [0.098, None, None, None, 0.143, 0.125]),
 28: ('Net Worth (period-end)', [None, None, None, 24759, 25675, 24759]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (19, 20, 21, 22, 23, 24, 26, 27):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 25:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        elif r in (17, 18, 28):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
        else:
            put(ws, f'{c}{r}', v)
ws.column_dimensions['A'].width = 46
note(ws, 30, 'The FY26 quarterly shape: PAT climbed every quarter (Rs 530 -> 569 -> 810 -> 873 Cr) as NIM expanded (~6.5% -> 7.5%), credit cost normalised and the labour-code exceptional (Rs 117 Cr) was absorbed in Q3. Q1FY27 PAT Rs 899 Cr (+70% YoY) at a 2.4% RoA. Q1 is seasonally the weakest quarter for asset quality (rural cash-flow timing) - GS3 3.45% Jun-26 vs 3.41% Mar-26 is well contained. Q2FY26 splits are the H1 - Q1 differences where the quarter was not stated directly.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 285
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Total Income', 65), 12: ('Total Operating Expenses (ex Finance Cost & Impairment)', 33),
         14: ('Impairment (Provisions & Contingencies)', 41), 15: ('Profit Before Tax', 48),
         16: ('Tax', 55), 17: ('Profit After Tax (PAT)', 58)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}23*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}38*10', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Capital', 6), 22: ('Reserves & Other Equity', 8), 23: ('Net Worth', 9),
         24: ('Borrowings (wholesale)', 11), 25: ('Deposits (public FD)', 12), 26: ('Other Liabilities & Provisions', 13),
         27: ('Total Liabilities & Equity', 14), 28: ('Investments', 18), 29: ('Advances (Net)', 17),
         30: ('Fixed Assets', 19), 31: ('Other Assets', 20), 32: ('Cash & Bank Balances', 21), 33: ('Total Assets', 22)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 27, 33)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 27, 33)))

section(ws, 36, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 36, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 30, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 30}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 50, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 50, ALLC, YALL)
for r in [21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33]:
    put(ws, f'A{r + 30}', ws[f'A{r}'].value); ws[f'A{r + 30}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 30}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 65, 'Asset Quality')
set_years(ws, 65, ALLC, YALL)
label(ws, 66, 'Gross Stage 3 / GNPA (%)')
label(ws, 67, 'Net Stage 3 / NNPA (%)')
label(ws, 68, 'Provision Coverage Ratio, PCR - Stage 3 (%)')
label(ws, 69, 'Credit Provisions incl. write-offs (Rs Mn)')
label(ws, 70, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 71, 'Credit Cost (%, of avg Total Assets)')
label(ws, 72, 'Bad-Debt Write-off (%, of Gross Advances)')
for c in ALLC:
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f"=+'Asset Quality'!{c}37*10", 'formula')
    put(ws, f'{c}70', f"=+'Asset Quality'!{c}42", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f"=+'Asset Quality'!{c}43", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}72', f"=+'Asset Quality'!{c}47", 'formula', numfmt=PCTFMT)

section(ws, 74, 'Yields / Costs / Margins')
set_years(ws, 74, ALLC, YALL)
label(ws, 75, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 76, 'Cost of Funds (%, = Finance Costs / Avg Total Debt)')
label(ws, 77, 'Spread (%) = Yield - Cost of Funds')
label(ws, 78, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 79, 'NIM incl. Other Income (%) = Net Revenue / Average Total Assets (company basis)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}75', f"=+'Segment Profile'!{c}76", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f"=+'Segment Profile'!{c}77", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}77', f'={c}75-{c}76', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}78', f'=IFERROR(PL!{c}9/(AVERAGE(BS!{p}23,BS!{c}23)),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}79', f'=IFERROR(PL!{c}26/(AVERAGE(BS!{p}22,BS!{c}22)),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 81, 'Other Operating Indicators')
set_years(ws, 81, ALLC, YALL)
label(ws, 82, 'Cost to Income Ratio (%, model = Total Opex / Net Revenue)')
label(ws, 83, 'Interest Income / Total Income (%)')
label(ws, 84, 'Non-Interest & Other Income / Total Income (%)')
label(ws, 85, 'Debt-Equity Ratio (x) = Total Debt / Net Worth')
label(ws, 86, 'Leverage (x) = Total Assets / Net Worth')
label(ws, 87, 'Deposits / Total Debt (%)')
for c in ALLC:
    put(ws, f'{c}82', f"=+PL!{c}35", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}83', f'={c}7/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}84', f'={c}10/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}85', f'=(({c}24+{c}25)/{c}23)', 'formula', numfmt=XRAT)
    put(ws, f'{c}86', f'={c}33/{c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}87', f'={c}25/({c}24+{c}25)', 'formula', numfmt=PCTFMT)

section(ws, 89, 'Capital Adequacy')
set_years(ws, 89, ALLC, YALL)
label(ws, 90, 'CRAR (%)')
label(ws, 91, 'Tier I (%)')
label(ws, 92, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}90', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}91', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}92', f'={c}33/{c}23', 'formula', numfmt=XRAT)

section(ws, 95, 'Valuation Table')
set_years(ws, 95, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 96), ('Shares in Issue (Mn)', 97), ('EPS (Rs, weighted-avg basis)', 98),
               ('EPS Growth (%)', 99), ('PE (x)', 100), ('Book Value per Share (Rs)', 101), ('P/BV (x)', 102),
               ('Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares', 103), ('P/ABV (x)', 104),
               ('ROAA (%) = PAT / Average Total Assets', 105), ('ROAE (%) = PAT / Average Net Worth', 106),
               ('Dividend Per Share (Rs)', 107), ('Dividend Yield (%)', 108)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}96', f'={c}17', 'formula')
    put(ws, f'{c}97', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}98', f'=+PL!{c}78', 'formula')
    put(ws, f'{c}99', f'=IFERROR({c}98/{p}98-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}100', f'=IF(ISNUMBER($B$3),$B$3/{c}98,"n.m.")', 'formula')
    put(ws, f'{c}101', f'={c}23/({c}21/2)', 'formula')
    put(ws, f'{c}102', f'=IF(ISNUMBER($B$3),$B$3/{c}101,"n.m.")', 'formula')
    put(ws, f'{c}103', f"=({c}23-'Asset Quality'!{c}28*10)/({c}21/2)", 'formula')
    put(ws, f'{c}104', f'=IF(ISNUMBER($B$3),$B$3/{c}103,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}105', f'={c}17/{c}33', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}106', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}105', f'={c}17/AVERAGE({p}33,{c}33)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}106', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'=+PL!{c}69', 'formula')
    put(ws, f'{c}108', f'=IF(ISNUMBER($B$3),{c}107/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 109, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield to populate. Shares in issue (row 97) are period-end (Equity Capital / Rs 2 FV); EPS (row 98) is on the reported weighted-average count (PL row 78) so it ties to the filed basic EPS FY23A-26A (16.09 / 14.26 / 18.43 / 20.35). Book value per share is on period-end shares. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods.')

section(ws, 111, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 111, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 112), ('Less: Cost of Funds (Finance Costs)', 113),
               ('Net Interest Margin', 114), ('Add: Non-Interest & Other Income', 115),
               ('Less: Operating Expenses', 116), ('Less: Impairment / Credit Cost', 117),
               ('Less: Exceptional Items', 118), ('PBT Margin', 119), ('Less: Tax', 120),
               ('ROAA', 121), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 122),
               ('ROAE (%) = ROAA x Leverage', 123)]:
    label(ws, r, lab, bold=(r == 123))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}33,{c}33)' if c != 'B' else f'{c}33'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}112', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'={c}112-{c}113', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}118', f'=-PL!{c}47*10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}119', f'={c}114+{c}115-{c}116-{c}117-{c}118', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}120', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}121', f'={c}119-{c}120', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}122', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}123', f'={c}121*{c}122', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 125, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. This model\'s ROAA (row 121) reconciles to the company-reported RoA (Segment Profile Section 5: 1.7% FY24A / 1.9% FY25A / 2.0% FY26A) - the company computes RoA on average NET total assets (total assets less ECL) so its figure sits a touch above this one. ROAE (row 123) ties to the Valuation-Table ROAE (row 106). Exceptional items (row 118) are shown as a separate Du Pont line - FY23A (MIFL impairment) and FY26A (Labour Codes) each ~10-12 bp of average assets.')

section(ws, 127, 'Reference - Management Commentary & Guidance (Q1FY27 Earnings Call, 21-Jul-2026)')
label(ws, 128, 'AUM / Growth')
label(ws, 129, 'Margins / NIM')
label(ws, 130, 'Cost of Funds')
label(ws, 131, 'Credit Cost / Asset Quality')
label(ws, 132, 'Opex')
label(ws, 133, 'Profitability (ROA / ROE)')
label(ws, 134, 'Capital')
label(ws, 135, 'Structure')
ref = {128: 'Franchise AUM CAGR guidance 16-18% over FY26-FY31: core mobility (wheels) ~12%, new non-wheels businesses (SME / mortgages / personal loans) 30%+. Q1FY27 AUM +13% YoY; wheels +11-12%, non-wheels +28-30% (79% clip off a small base).',
       129: 'NIM (incl. fee & other income) saw "stress in FY24 and FY25"; now moving up on product mix, pricing, fee income and lower cost of funds (helped by the FY26 rights issue). Medium-term NIM target "anything above 7% or 7.1%". FY26A 7.1%, Q1FY27A 7.3%.',
       130: 'Cost of funds fell ~40 bp in FY26 on RBI rate cuts + the rights issue; +10 bp QoQ in Q1FY27 on elevated borrowing rates. "No steep hike expected - only incremental borrowings are affected." Carrying an enhanced ~Rs 5,500 Cr liquidity buffer (a denominator drag on loan income).',
       131: 'Through-cycle credit cost guidance 1.3-1.7% (of avg total assets); current ~1.5%, within range. FY26 built ~Rs 852 Cr of management overlays. GS2+GS3 target <10% (FY26A 8.2%, Q1FY27A 8.3%). Lower forward flows from GS3; AI-augmented collections (12+ vernacular bots).',
       132: 'Opex / average assets targeted at 2.5-2.7% for the traditional book; opex growth to lag loan growth. "We will not compromise on credit costs to cut opex." Headcount broadly flat 2-3 yrs; productivity from the Udaan phygital / digital stack.',
       133: 'ROA: FY24 message was "sub-2% ROA does not do the franchise justice" - path to 2.0, then 2.2, cross-cycle 2.5%. Q1FY27A 2.4%. No fiscal-year ROA guidance given. F31 milestones: RoA 2.2-2.5%, PPC 3.2-3.5, GS2+GS3 <10%.',
       134: 'Tier I 16.5% (Q1FY27); D/E 5:1, comfortable levering to "6+" to lift ROE. "No capital raise needed from shareholders for the next 6-8 quarters." FY26 rights issue Rs 2,996 Cr already done (1:8 at Rs 194).',
       135: 'Proposal to MERGE the housing subsidiary (MRHFL) into the standalone entity being put to both boards by Q2FY27 - update next quarter. Co-lending live in PV with one bank (not yet material). IRDAI insurance-commission rules a watch item on fee income.'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 32
note(ws, 137, 'MMFSL holds quarterly earnings calls. It gives directional guidance (AUM CAGR, NIM zone, credit-cost range, ROA path) rather than point profit numbers. The FY27E-30E drivers in this model are calibrated to MMFSL\'s own FY24A-26A history and this commentary; each is flagged as a modelled judgement on its own tab. This model\'s own FY27E output (see Executive Summary): AUM growth ~14%, blended yield ~13.9%, NIM (incl. other income) ~7.1%, RoA ~2.1-2.2% rising toward ~2.4% by FY30E, ROE ~13% rising toward ~15%, CRAR easing from ~18.8% toward ~17% as leverage builds - a continuation of the FY26 recovery, not the FY26 rights-issue step-change.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'MAHINDRA & MAHINDRA FINANCIAL SERVICES LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Mahindra & Mahindra Financial Services Limited '
            '(NSE: M&MFIN / BSE: 532720), mirroring the structure and methodology of the companion Northern Arc Capital, '
            'Manappuram Finance, Sundaram Finance and Muthoot Finance models. Built 06-Sep-2026 from the FY2024 & FY2026 '
            'Annual Reports (standalone Ind-AS), the Q1FY26-Q1FY27 quarterly results + investor presentations, and the '
            'Q1FY27 earnings-call transcript - all local source PDFs. See MMFSL_Financial_Data_Extract.md for full sourcing. '
            'All figures are native Rs Crore (Ratios tab: Rs Million). Standalone = the vehicle-finance NBFC; consolidated is a memo only.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q4FY26 / Q1FY27 PPT + Q1FY27 Call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 38
guid = {
 7:  ('Business', 'Rural / semi-urban vehicle-finance NBFC (NBFC - Upper Layer), 52.49%-owned by Mahindra & Mahindra Ltd. 1,348 offices, 27 states / 7 UTs, ~22,637 staff, 12M+ customer contracts since inception. Single reportable segment ("financing").'),
 8:  ('Credit Rating', '"AAA"/Stable long-term from all four agencies (CRISIL, India Ratings, CARE, Brickwork); "A1+" short-term. AAA + M&M parentage = the funding-cost anchor.'),
 9:  ('Loan Book / AUM', 'BS Loans (net) Rs 1,30,160 Cr FY26A (+12%); Business-Asset AUM Rs 1,34,096 Cr (+12.1%). Consolidated group loan book Rs 1,39,264 Cr. Product mix: PV 41% / CV&CE 20% / pre-owned 13% / tractor 12% / SME 6%.'),
 10: ('Q1FY27 momentum', 'AUM Rs 1,37,449 Cr (+13% YoY); disbursements Rs 15,564 Cr (+22%); PAT Rs 899 Cr (+70% YoY) at a 2.4% RoA. Consolidated PAT Rs 927 Cr (+75%).'),
 11: ('Asset Quality', 'Gross Stage 3 3.41% / Net 1.44% Mar-26 (PCR 58.6% on Stage 3; 86% incl. Stage 1&2). Down from ~4.5% GS3 in FY23. FY26 built Rs 852 Cr of management overlays. GS2+GS3 8.2% - lowest in 8 years.'),
 12: ('Profitability (FY26A)', 'PAT Rs 2,782 Cr (+19%); RoA 2.0% (FY25A 1.9%); RoNW 12.5%; NIM (incl. other income) 7.1% (FY25A 6.5%); Cost-to-Income 38.4% (FY25A 41.7%). FY26 carried a Rs 117 Cr one-time Labour-Codes exceptional.'),
 13: ('Capital', 'CRAR 18.84% Mar-26 (Tier I 16.66%) vs 15% minimum; D/E 4.86x. FY26 rights issue Rs 2,996 Cr (1:8 at Rs 194, June-2025) rebuilt the buffer after Tier I troughed at 15.25% FY25A.'),
 14: ('Dividend', 'Rs 7.50/share FY26A (375% of Rs 2 face value); ~37% payout. Consistent payer (Rs 6.00 -> Rs 7.50 over FY23A-26A).'),
 15: ('Group / Structure', 'Subsidiaries (memo): MRHFL housing (98.43%, turned profitable FY26, MERGER into standalone proposed by Q2FY27), MIBL insurance broking (100%), MIFL Sri Lanka (58.2%), Mahindra Manulife AMC JV (49%). Modelled standalone only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 65), 20: ('PPOP (Rs Cr)', 'PL', 38), 21: ('PAT (Rs Cr)', 'PL', 58),
          22: ('Net Worth (Rs Cr)', 'BS', 9), 23: ('Total Assets (Rs Cr)', 'BS', 22), 24: ('Net Advances (Rs Cr)', 'BS', 17)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Business-Asset AUM (Rs Cr)')
label(ws, 26, 'ROAE / RoNW (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NIM incl. Other Income (%, of avg total assets)')
label(ws, 29, 'Gross Stage 3 (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'Debt / Equity (x)')
label(ws, 32, 'EPS (Rs, weighted-avg basis)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [82770, 102597, 119673]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}26', f'=+Ratios!{c}106', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}105', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}79', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f"=+'Capital Adequacy'!{c}26", 'formula', numfmt=XRAT)
    put(ws, f'{c}32', f'=+Ratios!{c}98', 'formula', bold=True)

section(ws, 34, '3. Tab Map')
tabmap = {
 35: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, management-commentary block.'),
 36: ('Segment Profile', 'Product-mix memo (single Ind AS 108 segment), blended-yield build and instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E; company Spread & RoA tree; subsidiary snapshot memo.'),
 37: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; exceptional-items line; dividend & per-share blocks (weighted-avg vs period-end EPS).'),
 38: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year); Deposits shown separately from wholesale Borrowings; funding-mix / credit-rating memos.'),
 39: ('Disbursement-AUM', 'Business-Asset (AUM) build (on-book + ECL add-back), disbursements, annual history, Q1FY27 reference.'),
 40: ('Quarterly', 'Q1FY26-Q1FY27 (+ FY26 full year) company-disclosed quarterly trend.'),
 41: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build (Retail + SME) anchored to the audited Note-49 disclosure; GNPA/NNPA/PCR; write-off & overlay memo; bottom-up-vs-PL cross-check.'),
 42: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR / D-E roll-forward - anchored to 4 years of real audited disclosures; FY26 rights-issue effect; forecast leverage build.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years; historical EPS / PAT / CRAR / Cost-to-Income / GS3 / PCR tie to the filings). Every FY27E-FY30E driver is either (a) calibrated to MMFSL\'s own FY24A-26A ratio history or (b) a clearly-flagged modelled judgement (MMFSL gives directional, not point-profit, guidance). KEY JUDGEMENT FLAGS: (1) NIM recovery - management targets a medium-term NIM (incl. other income) above 7.0-7.1% (FY26A 7.1%); the model holds it ~7.1% with a gently compressing loan yield offset by lower cost of funds and rising fee income. (2) Credit cost - modelled ~1.55-1.75% of average gross advances, inside management\'s through-cycle 1.3-1.7%-of-average-total-assets guidance; FY26A carried Rs 852 Cr of overlays. (3) Capital - no further equity raise is modelled, so CRAR drifts from 18.8% (FY26A) toward ~17% by FY30E as the Total-Debt/Net-Advances multiple rises toward management\'s ~6x D/E comfort; a capital raise beyond the forecast window is the growth enabler. (4) RoA path - management guides 2.0% -> 2.2% -> cross-cycle 2.5%; the model reaches ~2.2% FY27E rising toward ~2.4% FY30E. (5) The MRHFL housing merger (proposed by Q2FY27) would materially change the standalone entity - NOT modelled. (6) Consolidated is memo-only. Open once in real Excel to confirm a clean recalculation before external use.')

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
