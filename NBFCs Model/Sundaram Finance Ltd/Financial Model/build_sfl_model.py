# -*- coding: utf-8 -*-
"""
Builds "Sundaram Finance - Financial Model.xlsx"
Mirrors the structure / mechanics of the companion Northern Arc Capital and
Manappuram Finance models (9 tabs: Executive Summary, Ratios, Segment Profile,
PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy), adapted
to Sundaram Finance Ltd's actual STANDALONE disclosure set.
Real data: SFL_Financial_Data_Extract.md (this folder).
FY23A-FY26A audited (standalone Ind-AS) + FY27E-FY30E forecast. Rs Crore on
every tab EXCEPT 'Ratios' (Rs Million = Cr x 10).
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP
typed into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Sundaram Finance - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 50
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
note(ws, 2, 'Standalone audited Ind-AS. Line SEQUENCE follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT -> Tax -> PAT). FY23A-FY26A hardcoded audited actuals [AR24 p.135; AR26 p.142-143]; FY27E-FY30E every sub-line individually driven. "Lease Rental Income (Net)" is a genuine finance-lease return but is grouped with Non-Interest Income here so NII (row 9) is a clean Interest Income - Finance Cost figure; the Company\'s own broader "NII" (Rs 3,376 Cr FY26A) is shown as a memo (row 64).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Lease Rental Income (Net)')
label(ws, 14, 'Lease Rental Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Fees and Commission Income')
label(ws, 16, 'Fees & Commission Income Growth (%, YoY) - drives row 15')
label(ws, 17, 'Dividend Income (from group / strategic equity holdings)')
label(ws, 18, 'Dividend Income Growth (%, YoY) - drives row 17')
label(ws, 19, 'Net Gain on Fair Value Changes')
label(ws, 20, 'Net Gain on FV Changes Growth (%, YoY) - drives row 19')
label(ws, 21, 'Net Gain on Derecognition (assignment / securitisation)')
label(ws, 22, 'Net Gain on Derecognition Growth (%, YoY) - drives row 21')
label(ws, 23, 'Other Income (Income from other Services + Recovery of Bad Debts + Other Income)')
label(ws, 24, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 23')
label(ws, 25, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 26, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 28, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 29, 'Net Revenue Growth (%, YoY)')

section(ws, 31, '3. Operating Expenses')
label(ws, 32, 'Employee Benefits Expense')
label(ws, 33, 'Administrative & Other Expenses')
label(ws, 34, 'Depreciation & Amortisation')
label(ws, 35, 'Total Operating Expenses', bold=True)
label(ws, 36, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 37, 'Cost to Income Ratio (%) = Total Opex / Net Revenue')
label(ws, 38, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 40, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 41, 'PPOP Growth (%, YoY)')

label(ws, 43, 'Impairment / Provisions on Financial Instruments (Credit Cost)')
label(ws, 44, 'Impairment Growth (%, YoY)')
label(ws, 45, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 47, 'Profit Before Exceptional Items and Tax', bold=True)
label(ws, 48, 'Exceptional Item (net; + gain / - charge)')
label(ws, 49, 'Profit Before Tax (PBT)', bold=True)
label(ws, 50, 'PBT Growth (%, YoY)')

section(ws, 52, 'Tax')
label(ws, 53, 'Current Tax')
label(ws, 54, 'Deferred Tax')
label(ws, 55, 'Total Tax Expense', bold=True)
label(ws, 56, 'Effective Tax Rate (%)')

label(ws, 58, 'Profit After Tax (PAT)', bold=True)
label(ws, 59, 'yoy PAT growth (%)')

# ---- historical actuals ----
hist_ii  = [3472.07, 4524.57, 5648.15, 6597.98]
hist_fc  = [1780.26, 2575.79, 3253.95, 3668.01]
hist_lr  = [92.06, 142.60, 205.80, 233.45]
hist_fee = [239.38, 278.91, 336.88, 365.66]
hist_div = [134.67, 346.41, 168.08, 292.61]
hist_fv  = [59.17, 117.71, 103.39, 116.72]
hist_der = [0.0, 0.0, 0.0, 3.21]
hist_oth = [112.56, 84.18, 133.77, 124.85]   # Income from other services + Recovery of bad debts + Other income
hist_emp = [447.04, 548.53, 643.04, 723.12]
hist_adm = [234.86, 267.83, 227.77, 253.10]
hist_dep = [93.54, 131.75, 168.12, 189.18]
hist_imp = [134.25, 273.81, 241.51, 457.67]
hist_exc = [0.0, 133.85, 0.0, -74.75]
hist_ct  = [319.43, 401.77, 470.87, 564.19]
hist_dt  = [12.22, -25.26, 48.16, -29.71]
hist_coNII = [None, None, 2793.0, 3376.0]
for c, v in zip(HIST, hist_ii): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_lr): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fee): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_div): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fv): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_oth): put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}32', v)
for c, v in zip(HIST, hist_adm): put(ws, f'{c}33', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}34', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}43', v)
for c, v in zip(HIST, hist_exc): put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_ct): put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_dt): put(ws, f'{c}54', v)
for c, v in zip(HIST, hist_coNII):
    if v is not None: put(ws, f'{c}64', v)

# subtotals / ratios for every column
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}25', f'={c}13+{c}15+{c}17+{c}19+{c}21+{c}23', 'formula', bold=True)
    put(ws, f'{c}28', f'={c}9+{c}25', 'formula', bold=True)
    put(ws, f'{c}35', f'=SUM({c}32:{c}34)', 'formula', bold=True)
    put(ws, f'{c}40', f'={c}28-{c}35', 'formula', bold=True)
    put(ws, f'{c}47', f'={c}40-{c}43', 'formula', bold=True)
    put(ws, f'{c}49', f'={c}47+{c}48', 'formula', bold=True)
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
    put(ws, f'{c}45', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=IFERROR({c}55/{c}49,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied driver rows (C,D,E) - computed OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/{p}19-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/{p}21-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 60, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield and instrument-cost-of-funds builds (Sections 2 & 3 there) - the LIVE drivers. FY24A-26A columns on rows 14/16/18/20/22/24 show the historical IMPLIED rate as a computed OUTPUT (FY23A/col B blank - no FY22A base in this model). Row 48 Exceptional Item: FY24A +Rs 133.85 Cr pre-tax gain on sale of Sundaram Finance Holdings shares; FY26A -Rs 74.75 Cr new Labour Codes impact; FY27E-30E nil. Effective tax rate FY26A 22.6% (large tax-exempt dividend income + a deferred-tax credit) - forecast normalised to 24% (still below the 25.17% statutory rate because dividend income stays material).')

section(ws, 62, 'Memo: Audited Gross Totals & Company-Defined NII')
label(ws, 63, 'Total Revenue from Operations (memo, audited Ind-AS)')
label(ws, 65, 'Total Income (memo, audited Ind-AS)')
label(ws, 64, 'Company-reported Net Interest Income (investor-presentation definition, memo)')
hist_trevops = [4046.17, 5479.94, 6520.44, 7682.96]
hist_totinc  = [4109.91, 5494.38, 6596.07, 7734.48]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}63', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}65', v)
for c in FCST:
    put(ws, f'{c}63', f'={c}5+{c}13+{c}15+{c}17+{c}19+{c}21+{c}23', 'formula')
    put(ws, f'{c}65', f'={c}63', 'formula')
note(ws, 66, 'Rows 63/65 are the audited Ind-AS "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). This model groups "Income from other Services" + "Recovery of Bad Debts" (operating) together with the non-operating "Other Income" line into a single PL row 23, so the operating-vs-other split is not separately projected; for FY27E-30E rows 63 and 65 therefore collapse to the same figure (the full revenue base). Nothing downstream keys off row 63; the Ratios tab uses row 65. Row 64 is SFL\'s own broader "Net Interest Income" (Performance-Highlights definition): FY25A Rs 2,793 Cr, FY26A Rs 3,376 Cr [Q4FY26 PPT]; +21% in FY26, +19% YoY in Q1FY27. Not forced to tie to row 9.')

section(ws, 68, 'Dividend Data (FY2023A-26A audited)')
label(ws, 69, 'Equity Dividend for the Year (Rs Cr)')
label(ws, 70, 'Payout Ratio (%, of PAT)')
label(ws, 71, 'Dividend Per Share (Rs)')
hist_divp = [299.98, 333.30, 388.86, 444.42]
for c, v in zip(HIST, hist_divp): put(ws, f'{c}69', v)
for c in ALLC:
    put(ws, f'{c}70', f'=IFERROR({c}69/{c}58,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f'=IFERROR({c}69/BS!{c}7,"n/m")', 'formula')
    if c in FCST:
        put(ws, f'{c}69', f'=BS!{c}53*{c}58', 'formula')
note(ws, 72, 'SFL is a consistent dividend payer (Rs 20 -> Rs 40/share over FY22A-26A; 400% of face value FY26A). Payout ratio FY26A 24.2%. FY27E-30E modelled at a 25% payout (BS tab row 53). Cash-flow "dividend paid" differs slightly from the declared amount for the year due to interim/final timing.')

section(ws, 74, 'Per-Share Data (linked from BS)')
label(ws, 75, 'Shares Outstanding (Cr)')
label(ws, 76, 'EPS (Rs)')
for c in ALLC:
    put(ws, f'{c}75', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}76', f'={c}58/{c}75', 'formula')

section(ws, 78, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 79, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 80, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 81, 'Total Opex Envelope = Employee+Admin+Dep (%, of PRIOR-period Total Assets)')
label(ws, 82, 'Credit Cost / Impairment (%, of Average Gross Advances)')
label(ws, 83, 'Effective Tax Rate (%, of PBT)')
label(ws, 84, 'Lease Rental Income Growth (%, YoY)')
label(ws, 85, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 86, 'Dividend Income Growth (%, YoY)')
label(ws, 87, 'Net Gain on FV Changes Growth (%, YoY)')
label(ws, 88, 'Net Gain on Derecognition Growth (%, YoY)')
label(ws, 89, 'Other Income Rate (%, of PRIOR-period Total Assets)')
emp_rate  = [0.0122, 0.0120, 0.0118, 0.0116]
dep_rate  = [0.24, 0.23, 0.22, 0.22]
env_rate  = [0.0195, 0.0190, 0.0186, 0.0182]
cc_rate   = [0.0075, 0.0070, 0.0068, 0.0065]
tax_rate  = [0.24, 0.24, 0.24, 0.24]
lr_g      = [0.09, 0.09, 0.08, 0.08]
fee_g     = [0.10, 0.10, 0.09, 0.09]
div_g     = [0.02, 0.03, 0.03, 0.03]
fv_g      = [0.00, 0.03, 0.03, 0.03]
der_g     = [0.10, 0.10, 0.10, 0.10]
oth_r     = [0.0020, 0.0020, 0.0020, 0.0020]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, env_rate): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, lr_g):  put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g): put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g): put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):  put(ws, f'{c}87', v, numfmt=PCTFMT)
for c, v in zip(FCST, der_g): put(ws, f'{c}88', v, numfmt=PCTFMT)
for c, v in zip(FCST, oth_r): put(ws, f'{c}89', v, numfmt=PCTFMT)
note(ws, 91, 'All FY27E-30E drivers are MODELLED (SFL gives no numeric guidance) and calibrated to SFL\'s own FY24A-26A history: Employee cost ~1.22% of prior assets easing on operating leverage (staff 7,400 Jun-25 -> 8,000 Jun-26); Depreciation ~24% of prior Fixed Assets (ROU + intangible amortisation heavy); Opex envelope 1.95% -> 1.82% of prior assets keeps Cost-to-Income ~28-30% (FY26A 28.71%); "Administrative & Other Expenses" (row 33) is the residual inside the envelope. Credit Cost 0.75% -> 0.65% of average gross advances - normalising DOWN from the elevated FY26A 0.85% (FY26 carried an ECL-model refinement charge + collections stress that eased in Q4FY26; FY24A was 0.71%, FY25A 0.52%). Tax rate held at 24%.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, summarised to model lines. FY23A-FY26A hardcoded [AR24 p.134; AR26 p.142]; each historical column ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 23) = exactly 0.00 every forecast year.')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs 10 FV)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Bank & Other + Deposits + Subordinated)')
label(ws, 12, 'Other Liabilities & Provisions')
label(ws, 13, 'Total Liabilities & Equity', bold=True)
hist_esc = [111.10, 111.10, 111.10, 111.10]
hist_sh  = [11.1104, 11.1104, 11.1104, 11.1104]
hist_oe  = [7626.30, 9360.59, 11028.00, 12604.29]
hist_bor = [32754.94, 40876.89, 47320.11, 54590.38]
hist_olp = [566.36, 639.23, 755.59, 918.84]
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
label(ws, 18, 'Fixed Assets (Investment Property + PP&E + ROU + Intangibles + Held-for-sale)')
label(ws, 19, 'Other Assets (Derivatives + Receivables + Other fin. + Tax assets + Other non-fin.)')
label(ws, 20, 'Cash & Bank Balances (balancing item)')
label(ws, 21, 'Total Assets', bold=True)
hist_loan = [33755.20, 42076.81, 49373.96, 56529.51]
hist_inv  = [5062.82, 6382.92, 6862.59, 9408.27]
hist_fa   = [513.11, 658.21, 750.55, 784.19]
hist_oa   = [657.32, 451.48, 253.17, 204.52]
hist_cash = [1070.25, 1418.39, 1974.53, 1298.12]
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
note(ws, 24, 'Summary lines aggregate the audited sub-items: Borrowings = Debt securities + Borrowings other than debt securities + Deposits + Subordinated liabilities; Other Liabilities & Provisions = payables + other financial liabilities + provisions + other non-financial liabilities + current & deferred tax liabilities + derivative liability; Fixed Assets = Investment Property + PP&E + Right-of-use assets + Intangibles (incl. under development) + Assets held for sale; Other Assets = derivative asset + trade/other receivables + other financial assets + current/deferred tax assets + other non-financial assets. Each FY23A-26A column ties to reported Total Assets to the rupee. FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 26, 'Memo: Borrowing Mix by Instrument (%, of Total Borrowings) - FY26A audited')
label(ws, 27, 'Debt Securities %')
label(ws, 28, 'Bank & Other Borrowings %')
label(ws, 29, 'Deposits %')
label(ws, 30, 'Subordinated Liabilities %')
put(ws, 'E27', 0.3772, numfmt=PCTFMT); put(ws, 'E28', 0.4577, numfmt=PCTFMT)
put(ws, 'E29', 0.1185, numfmt=PCTFMT); put(ws, 'E30', 0.0466, numfmt=PCTFMT)
note(ws, 31, 'Mar-26 audited split of Rs 54,590 Cr total borrowings: Debt securities Rs 20,591.65 Cr, Bank & other borrowings Rs 24,986.62 Cr, Deposits Rs 6,470.11 Cr (public deposit programme; principal outstanding Rs 6,216.24 Cr), Subordinated liabilities Rs 2,542.00 Cr. FY26 fresh term funding: NCDs + long-term bank loans Rs 14,840 Cr, CP issued Rs 7,900 Cr (year-end o/s Rs 3,750 Cr), securitisation/assignment Rs 4,450 Cr [AR26 MD&A p.14]. Held flat at the FY26A mix for FY27E-30E on the Segment Profile tab (the live Finance-Cost driver).')

section(ws, 33, 'Memo: Credit Ratings (unchanged for years; ICRA / CRISIL)')
label(ws, 34, 'Long-Term (Deposits / NCDs / Sub-debt / LT Bank Loans)')
label(ws, 35, 'Short-Term (Commercial Paper / ST Bank Loans)')
label(ws, 36, 'Fixed Deposits')
ws['E34'] = 'AAA / Stable (both ICRA & CRISIL)'; ws['E35'] = 'A1+ (both ICRA & CRISIL)'; ws['E36'] = 'AAA (Highest Credit Quality)'
for r in (34, 35, 36): ws[f'E{r}'].font = f_input()
note(ws, 37, 'Long-term "AAA"/Stable and short-term "A1+" held from both ICRA and CRISIL; migration of ratings during FY26 = NIL [AR26 Note 44.08 p.227; MD&A p.14]. The "AAA" rating is central to SFL\'s below-peer cost of borrowings.')

section(ws, 39, 'Memo: Market Reference')
label(ws, 40, 'CMP (Rs)')
label(ws, 41, 'BSE / NSE Scrip Code')
put(ws, 'E40', 'n/a - not disclosed in filings', numfmt='General'); ws['E40'].font = f_input()
ws['E41'] = 'BSE 590071 / NSE SUNDARMFIN'; ws['E41'].font = f_input()
note(ws, 42, 'No CMP is carried in any source filing (as expected). The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote there for P/E, P/BV, P/ABV, dividend yield. Market cap memo (Q1FY27 PPT): ~Rs 50,824 Cr Mar-26, ~Rs 48,614 Cr Jun-26.')

section(ws, 44, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 45, 'Net Advances Growth Rate (%, YoY)')
label(ws, 46, 'Borrowings / Net Advances Multiple (x)')
label(ws, 47, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 48, 'Investments (% of Total Borrowings)')
label(ws, 49, 'Other Assets (% of Net Advances)')
label(ws, 50, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 53, 'Dividend Payout Ratio (%)')
label(ws, 55, 'Face Value (Rs)')
put(ws, 'B55', 10)
loan_g   = [0.15, 0.15, 0.14, 0.13]
bor_mult = [0.97, 0.97, 0.96, 0.96]
olp_pct  = [0.016, 0.016, 0.016, 0.016]
inv_pct  = [0.16, 0.16, 0.16, 0.16]
oa_pct   = [0.004, 0.004, 0.004, 0.004]
fa_g     = [0.09, 0.09, 0.09, 0.09]
div_pay  = [0.25, 0.25, 0.25, 0.25]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}45', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}46', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_pay):  put(ws, f'{c}53', v, numfmt=PCTFMT)
note(ws, 57, 'Net Advances growth: FY26A actual +14.5% (49,374 -> 56,530); AUM 3-yr CAGR ~15% (FY23A-26A); auto-sector demand flagged "favourable" for FY27 with record H1 volumes. Modelled 15% easing to 13% (no company guidance). Borrowings / Net Advances multiple: FY26A actual 0.97x - held ~0.96-0.97x, keeping Debt/Equity roughly stable near the FY26A 4.3x. Investments held at ~16% of borrowings (FY26A 17.2% - SFL carries a large liquidity + strategic-equity investment book). Other Liabilities and Other Assets anchored to their FY26A ratio of Net Advances. Fixed Assets: +9%/yr capex net of depreciation. Cash & Bank is the balancing plug (FY26A 1.9% of assets) and stays positive and ~2-3% of assets across the forecast.')

# forecast BS formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$55', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}58-PL!{c}69', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}45)', 'formula')
    put(ws, f'{c}11', f'={c}46*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}47*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}48*{c}11', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}50)-PL!{c}34', 'formula')
    put(ws, f'{c}19', f'={c}49*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (SFL reports ONE segment - Asset Financing - under Ind AS 108; asset-class detail is non-GAAP MIS)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Loan Book by Asset Class (%, of on-book portfolio) - company MIS')
label(ws, 5, 'Commercial Vehicles %')
label(ws, 6, 'Cars %')
label(ws, 7, 'Construction Equipment %')
label(ws, 8, 'Tractors & Farm Equipment %')
label(ws, 9, 'Others (incl. Commercial Lending, used vehicles) %')
put(ws, 'D5', 0.4612, numfmt=PCTFMT); put(ws, 'E5', 0.4532, numfmt=PCTFMT)
put(ws, 'D6', 0.2614, numfmt=PCTFMT); put(ws, 'E6', 0.2657, numfmt=PCTFMT)
put(ws, 'D7', 0.1103, numfmt=PCTFMT); put(ws, 'E7', 0.1102, numfmt=PCTFMT)
put(ws, 'D8', 0.0727, numfmt=PCTFMT); put(ws, 'E8', 0.0726, numfmt=PCTFMT)
put(ws, 'D9', 0.0944, numfmt=PCTFMT); put(ws, 'E9', 0.0983, numfmt=PCTFMT)
note(ws, 11, 'Concentration by asset class, FY25A / FY26A [AR26 Note 38.1 p.196]. SFL does not disclose Rs AUM by asset class historically (only these % mixes and, from Q1FY27, disbursement/AUM pie-charts) and reports a SINGLE reportable segment ("Asset Financing") under Ind AS 108 - so there is no segment-level P&L to build. The forecast therefore drives Interest Income off a single blended yield (Section 2) and Finance Costs off an instrument-level cost-of-funds build (Section 3), calibrated to reproduce the audited actuals - the same method the reference Northern Arc / Manappuram models use where segment yields are not disclosed.')

section(ws, 13, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 14, 'Average Net Advances (Rs Cr)')
label(ws, 15, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 16, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 17, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 18, 'Memo: Model / Audited ratio (%)')
yld = [0.1193, 0.1235, 0.1246, 0.1250, 0.1255, 0.1260, 0.1260]   # C..I
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}15', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}14', f'=AVERAGE(BS!{p}16,BS!{c}16)', 'formula')
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}18', f'=IFERROR({c}16/{c}17,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 20, 'SFL discloses no product-level yield. The blended yield on AVERAGE net advances is calibrated so that yield x average book reproduces audited Interest Income: FY24A build 100.0%, FY25A 100.0%, FY26A 100.0% (row 18 shows the tie - the implied yields are 11.93% / 12.35% / 12.46%, a genuine, useful series showing the ~50bp rise FY24A->FY26A from "better pricing of risk and improving asset mix" per the MD&A). Note the total Interest Income line also carries interest on the investment book and on bank deposits (~Rs 350 Cr and ~Rs 100 Cr in FY26A respectively) - folded into this single blended yield rather than modelled separately, since the loan book is ~86% of interest-earning assets. FY23A/col B blank - no FY22A average base in this model. FY27E-30E held at ~12.5-12.6% (modelled, gentle rise on mix + risk-based pricing; no guidance). This Model Interest Income (row 16) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 22, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 23, 'Debt Securities - average balance (Rs Cr)')
label(ws, 24, 'Bank & Other Borrowings - average balance')
label(ws, 25, 'Deposits - average balance')
label(ws, 26, 'Subordinated Liabilities - average balance')
label(ws, 27, 'Total Average Borrowings (check)', bold=True)
label(ws, 29, 'Cost of Funds - Debt Securities (%)')
label(ws, 30, 'Cost of Funds - Bank & Other Borrowings (%)')
label(ws, 31, 'Cost of Funds - Deposits (%)')
label(ws, 32, 'Cost of Funds - Subordinated Liabilities (%)')
label(ws, 33, 'Blended Cost of Funds (%, memo, weighted by mix)')
label(ws, 35, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 36, 'Interest Expense - Bank & Other Borrowings (Rs Cr)')
label(ws, 37, 'Interest Expense - Deposits (Rs Cr)')
label(ws, 38, 'Interest Expense - Subordinated Liabilities (Rs Cr)')
label(ws, 39, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 40, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 41, 'Memo: Model / Audited ratio (%)')
# instrument mix % (B..I): historical actuals, forecast held at FY26A
mix_ds  = [0.4189, 0.3262, 0.3433, 0.3772]
mix_bk  = [0.3660, 0.4734, 0.4677, 0.4577]
mix_dp  = [0.1467, 0.1406, 0.1344, 0.1185]
mix_sub = [0.0684, 0.0599, 0.0546, 0.0466]
for c, v in zip(HIST, mix_ds):  put(ws, f'{c}46', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_bk):  put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_dp):  put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_sub): put(ws, f'{c}49', v, numfmt=PCTFMT)
label(ws, 45, '4. Instrument Mix (%, of Total Borrowings)')
label(ws, 46, 'Debt Securities %')
label(ws, 47, 'Bank & Other Borrowings %')
label(ws, 48, 'Deposits %')
label(ws, 49, 'Subordinated Liabilities %')
for c in FCST:
    put(ws, f'{c}46', '=$E$46', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}47', '=$E$47', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}48', '=$E$48', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', '=$E$49', 'formula', numfmt=PCTFMT)
# cost of funds by instrument: C,D,E calibrated actuals; F..I input
cof_ds  = [0.0689, 0.0722, 0.0754, 0.0740, 0.0730, 0.0730, 0.0720]
cof_bk  = [0.0687, 0.0730, 0.0671, 0.0690, 0.0680, 0.0680, 0.0670]
cof_dp  = [0.0715, 0.0758, 0.0763, 0.0750, 0.0740, 0.0740, 0.0730]
cof_sub = [0.0815, 0.0846, 0.0801, 0.0800, 0.0790, 0.0790, 0.0780]
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ds):  put(ws, f'{c}29', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_bk):  put(ws, f'{c}30', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_dp):  put(ws, f'{c}31', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_sub): put(ws, f'{c}32', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}23', f'={c}46*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}24', f'={c}47*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}25', f'={c}48*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}26', f'={c}49*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}27', f'=SUM({c}23:{c}26)', 'formula', bold=True)
    put(ws, f'{c}33', f'={c}29*{c}46+{c}30*{c}47+{c}31*{c}48+{c}32*{c}49', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'={c}29*{c}23', 'formula')
    put(ws, f'{c}36', f'={c}30*{c}24', 'formula')
    put(ws, f'{c}37', f'={c}31*{c}25', 'formula')
    put(ws, f'{c}38', f'={c}32*{c}26', 'formula')
    put(ws, f'{c}39', f'=SUM({c}35:{c}38)', 'formula', bold=True)
    put(ws, f'{c}40', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}41', f'=IFERROR({c}39/{c}40,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 43, 'SFL discloses interest expense BY INSTRUMENT (Note 31: Deposits / Term loans / Debt securities / Subordinated / Other) but not a per-instrument RATE. Rates (rows 29-32) are MODELLED - calibrated so rate x AVERAGE(prior,current) instrument balance reproduces audited Finance Costs: FY24A build vs actual ~100%, FY25A ~100%, FY26A ~100% (row 41 shows the tie). Ordering is the standard NBFC hierarchy - Bank & Other borrowings cheapest (~6.7-7.3%), Debt securities mid (~6.9-7.5%), Deposits ~7.2-7.6%, Subordinated (Tier II) priciest (~8.0-8.5%). "Other interest expense" (lease-liability interest etc., ~Rs 15 Cr) is folded into the Bank & Other line. FY23A/col B blank - no FY22A average base. FY27E-30E: rates glided ~10bp lower reflecting the repo-rate-cut cycle noted in the MD&A and SFL\'s "AAA" funding advantage; blended CoF ~7.15% -> ~7.0%. This Total (row 39) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 51, '5. Company-Disclosed Operating Parameters (%, reference only)')
label(ws, 52, 'Net Interest Income (company-reported, Rs Cr)')
label(ws, 53, 'Cost-to-Income Ratio (%, company-reported)')
label(ws, 54, 'Return on Assets (%, company-reported)')
label(ws, 55, 'Return on Equity / Return on Net Worth (%, company-reported)')
label(ws, 56, 'Core Return on Equity (%, excl. investments in group cos)')
coNII = [None, None, 2793.0, 3376.0]
coCI  = [None, None, 0.3080, 0.2871]
coROA = [None, None, 0.0285, 0.0303]
coROE = [None, 0.175, 0.163, 0.175]
coCRE = [None, 0.182, 0.190, 0.184]
for c, v in zip(HIST, coNII):
    if v is not None: put(ws, f'{c}52', v)
for c, v in zip(HIST, coCI):
    if v is not None: put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(HIST, coROA):
    if v is not None: put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(HIST, coROE):
    if v is not None: put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(HIST, coCRE):
    if v is not None: put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 58, 'Source: AR26 MD&A p.12 + quarterly PPTs. FY23A-FY24A on this exact company definition were not all isolated in the source set (left blank rather than estimated). "Core RoE" excludes the carrying value of, and income from, investments in subsidiaries / group companies - SFL\'s preferred profitability metric given the large strategic-equity book (dividend income Rs 168-346 Cr/yr).')

section(ws, 60, '6. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 61, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 62, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 63, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}61', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}16,BS!{c}16),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}11,BS!{c}11),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}63', f'={c}61-{c}62', 'formula', numfmt=PCTFMT)

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}16", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}39", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}84)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}85)', 'formula')
    put(ws, f'{c}17', f'={p}17*(1+{c}86)', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}87)', 'formula')
    put(ws, f'{c}21', f'={p}21*(1+{c}88)', 'formula')
    put(ws, f'{c}23', f'={c}89*BS!{p}21', 'formula')
    put(ws, f'{c}32', f'={c}79*BS!{p}21', 'formula')
    put(ws, f'{c}34', f'={c}80*BS!{p}18', 'formula')
    put(ws, f'{c}33', f'={c}81*BS!{p}21-{c}32-{c}34', 'formula')
    put(ws, f'{c}43', f"={c}82*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}48', 0, 'formula')
    put(ws, f'{c}53', f'={c}83*{c}49', 'formula')
    put(ws, f'{c}54', 0, 'formula')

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
s3 = [0.0167, 0.0127, 0.0147, 0.0150, 0.0145, 0.0140, 0.0135, 0.0130]
s2 = [0.0356, 0.0332, 0.0397, 0.0361, 0.0350, 0.0350, 0.0350, 0.0350]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Stage % anchored to the audited Note-38.1 stage-wise gross carrying amounts, FY23A-FY26A [AR24 p.186; AR26 p.195]: Stage 3 gross Rs 576.51 / 545.69 / 742.42 / 865.01 Cr; Stage 2 gross Rs 1,228.53 / 1,425.74 / 2,000.70 / 2,079.84 Cr; totals Rs 34,471 / 42,881 / 50,346 / 57,650 Cr. Model base (row 5) = BS Net Advances (per reference-model convention), so absolute Rs figures run ~1-2% below the audited gross carrying amount (which also includes operating-lease receivables); GNPA/NNPA/PCR PERCENTAGES come out right. Company-reported Gross Stage 3 %: FY23A 1.66% / FY24A 1.26% / FY25A 1.44% / FY26A 1.44%; Net Stage 3 %: 0.86% / 0.63% / 0.75% / 0.69% (see Section 7). FY27E-30E: modelled gradual improvement (Stage 3 1.50% -> 1.30%) as the FY26 collections stress (fragile State-Government finances) normalises - Q4FY26 already showed a sharp improvement to 1.44% from 1.91% in Sep-25.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.0035, 0.00245, 0.00196, 0.00201]
cov2 = [0.0537, 0.0489, 0.0397, 0.0490]
cov3 = [0.4856, 0.5019, 0.4859, 0.5268]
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
note(ws, 24, 'Coverage ratios from the audited Note-38.1 ECL allowance by stage [AR24 p.187; AR26 p.196]: total ECL Rs 459.96 / 443.83 / 533.59 / 667.54 Cr FY23A-26A; Stage 3 coverage (PCR) 48.6% / 50.2% / 48.6% / 52.7% (company-quoted "provision cover" 49% Mar-25, 53% Mar-26 - ties). Held flat at the FY26A level for FY27E-30E (modelled). Applied to the model base (BS Net Advances) the bottom-up Total ECL reproduces the audited figure to within ~1-2% - the small gap is the operating-lease receivables and EIR adjustments that sit in the audited gross carrying amount but not in BS Net Advances.')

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
label(ws, 37, 'CHECK: Bottom-Up ECL Movement vs PL Impairment (gap = write-offs / recoveries / standard-asset & AIF provisions)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}34', 459.96 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}35', f'={c}22', 'formula')
    put(ws, f'{c}36', f'=+PL!{c}43', 'formula')
    put(ws, f'{c}37', f'=({c}35-{c}34)-{c}36', 'check', numfmt=NUMFMT0)
note(ws, 38, 'The gap (row 37) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge including write-offs, recoveries, standard-asset provisions and the AIF-provision movement, while (Closing - Opening ECL) is only the loan-ECL stock movement. FY26 write-off was Rs 322.04 Cr; the P&L Impairment line also carried Rs 32.91 Cr of standard-asset provisions and a small AIF top-up [AR26 Note 44.09 p.228]. FY23A opening ECL is the audited FY22-end figure (Rs 459.96 Cr). Kept as an independent cross-check only - same convention as the reference models.')

section(ws, 40, '5. Credit Cost')
label(ws, 41, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}36/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 43, '6. Memo: RBI IRACP Asset Quality (different, wider basis than Ind-AS Stage 3)')
label(ws, 44, 'RBI IRACP Gross NPA (%)')
label(ws, 45, 'RBI IRACP Net NPA (%)')
label(ws, 46, 'RBI IRACP Gross NPA (Rs Cr)')
put(ws, 'D44', 0.0217, numfmt=PCTFMT); put(ws, 'E44', 0.0214, numfmt=PCTFMT)
put(ws, 'D45', 0.0138, numfmt=PCTFMT); put(ws, 'E45', 0.0127, numfmt=PCTFMT)
put(ws, 'D46', 1093.98); put(ws, 'E46', 1232.60)
note(ws, 47, 'RBI IRACP basis [AR26 Note 44.14/44.18 p.229-232]: classifies the WHOLE borrower as NPA on a 90-dpd trigger (vs contract-level Ind-AS Stage 3), so IRACP GNPA (~2.1%) runs above Ind-AS Stage 3 (~1.5%). FY26 IRACP GNPA movement: opening 1,093.98, additions 948.59, reductions 809.97, closing 1,232.60; net NPA 725.27. The model\'s formal NPA line uses the Ind-AS Stage 3 build above (audited note); IRACP is shown here as the RBI-comparable memo.')

section(ws, 49, '7. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 50, 'Gross Stage 3 (%)')
label(ws, 51, 'Net Stage 3 (%)')
label(ws, 52, 'Stage 3 Provision Cover / PCR (%)')
put(ws, 'B50', 0.0171, numfmt=PCTFMT); put(ws, 'B51', 0.0088, numfmt=PCTFMT); put(ws, 'B52', 0.49)
note(ws, 53, 'Reference only [Q1FY27 PPT p.27]. Gross Stage 3 rose seasonally to 1.71% in Jun-26 from the 1.44% Mar-26 year-end (Q1 is always the weak collections quarter for CV finance) but was well below the 1.91% of Jun-25; current-demand collections ran at 92% in Q1FY27. RBI-IRACP GNPA/NNPA at Jun-26 were 2.28% / 1.35% (vs 2.66% / 1.71% Jun-25). Not naively extrapolated across the forecast.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC-D)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (real audited actuals, FY23A-26A)')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [5871.58, 6983.98, 8240.36, 9554.84]
hist_t2 = [1679.21, 1549.97, 1456.87, 1051.32]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment / (Run-off) (Rs Cr)')
t2_inc = [-50, -50, 0, 0]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}58-PL!{c}69', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Source: audited Standalone Note "Capital to Risk Assets Ratio (CRAR)" [AR24 p.183; AR26 p.222]. Tier I FY23A-26A Rs 5,872 / 6,984 / 8,240 / 9,555 Cr; Tier II Rs 1,679 / 1,550 / 1,457 / 1,051 Cr (declining as older subordinated debt amortises out of Tier-II eligibility - only Rs 1,405 Cr of the Rs 2,542 Cr sub-debt counted as Tier II at Mar-26). FY27E-30E: Tier I rolls forward as prior + PAT - Dividend (no equity raise - share capital has been constant at Rs 111.10 Cr since FY13); Tier II modelled with a further small run-off then flat.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [33158.04, 41628.46, 47502.71, 55962.61]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}21', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.82, 0.82, 0.82, 0.82]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'RWA / Total Assets has been remarkably stable - 80.8% / 81.6% / 80.2% / 82.0% FY23A-26A - so FY27E-30E simply continues that observed ~0.82x (a low-uncertainty extrapolation of a directly-observed ratio, not a back-solved estimate). SFL\'s book is almost entirely 100%-risk-weighted retail vehicle & equipment loans.')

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
note(ws, 25, 'Historical CRAR (22.77% / 20.50% / 20.42% / 18.95% FY23A-26A) ties exactly to the audited disclosure. The steady decline is RWA compounding at ~19%/yr against Tier-I that grows only via retained profit (SFL pays out ~25% and has raised no fresh equity). Model CRAR holds ~19% across the forecast - comfortably above the RBI 15% NBFC minimum but the thinnest cushion of the four TVS/Chennai-cluster NBFCs; a capital raise or a payout cut becomes a live question if growth runs above ~15% for several years. Q1FY27A CRAR = 18.49% [Q1FY27 Result].')

section(ws, 27, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 28, 'CRAR (%)')
label(ws, 29, 'Debt / Equity (x)')
label(ws, 30, 'Net Worth (Rs Cr)')
put(ws, 'B28', 0.1849, numfmt=PCTFMT); put(ws, 'B29', 4.17, numfmt=XRAT); put(ws, 'B30', 13595.64)
note(ws, 31, 'Reference only [Q1FY27 Result Annexure]. Debt/Equity 4.17x (Mar-26 4.30x); the model holds leverage near this level via the Borrowings/Net-Advances multiple on the BS tab.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'RECEIVABLES UNDER MANAGEMENT / AUM BUILD (Rs Cr)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. On-Book & Off-Book Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'Assigned / Securitised / Managed Off-Book Pool (Rs Cr, incl. gross-up to managed basis)')
label(ws, 7, 'Receivables Under Management (RUM)', bold=True)
label(ws, 8, 'Average RUM (Rs Cr)')
label(ws, 9, 'RUM Growth (%, YoY)')
label(ws, 10, 'Off-Book Pool Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 56529.51)
put(ws, 'B6', 13607.49)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
offbook_g = [0.14, 0.14, 0.13, 0.13]
for c, v in zip(DA_FCST, offbook_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}16', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 56,529.51 Cr (BS Loans); the "Off-Book Pool" of Rs 13,607 Cr is the plug to SFL\'s disclosed Receivables Under Management of Rs 70,137 Cr [AR26 "Financial Highlights" p.127] - it lumps together the genuinely assigned / securitised off-balance-sheet receivables (~Rs 12,500 Cr; FY26 securitisation & assignment raised Rs 4,450 Cr) plus the small difference between "gross managed" and "net on-book" bases. RUM is a company MIS metric, DELIBERATELY not reconciled line-for-line to the audited balance sheet (same convention as the Northern Arc / Manappuram models). FY27E-30E: on-book from the BS build; off-book grown at a modelled ~13-14%/yr tracking securitisation activity.')

section(ws, 13, '2. AUM (SFL Performance-Highlights metric) - memo')
label(ws, 14, 'AUM (period-end, Rs Cr)')
label(ws, 15, 'AUM Growth (%, YoY)')
put(ws, 'B14', 59908)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}14', f'={p}14*(1+{c}9)', 'formula')
    put(ws, f'{c}15', f'={c}14/{p}14-1', 'formula', numfmt=PCTFMT)
note(ws, 16, 'SFL quotes a narrower "AUM" (Rs 59,908 Cr Mar-26) in its quarterly decks alongside the broader "Receivables Under Management" (Rs 70,137 Cr Mar-26) in the Annual Report - the ~Rs 10,000 Cr difference is the managed/serviced pool. AUM here is modelled to grow at the same rate as RUM (row 9). Both are memo series; the P&L / BS are driven off BS Net Advances.')

section(ws, 18, '3. Memo: Annual History (Rs Cr)')
ws['B19'] = 'FY22A'; ws['C19'] = 'FY23A'; ws['D19'] = 'FY24A'; ws['E19'] = 'FY25A'; ws['F19'] = 'FY26A'
for cc in ['B19', 'C19', 'D19', 'E19', 'F19']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 20, 'Disbursements (Rs Cr)')
label(ws, 21, 'Receivables Under Management (RUM, Rs Cr)')
label(ws, 22, 'AUM (Performance-Highlights metric, Rs Cr)')
label(ws, 23, 'On-Book Gross Carrying Amount (Stage 1+2+3, Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [13275, 20966, 26163, 28405, 32321]): put(ws, f'{cc}20', v)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [33774, 39950, 51385, 60290, 70137]): put(ws, f'{cc}21', v)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [29532, 34552, 43987, 51476, 59908]): put(ws, f'{cc}22', v)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [29121, 34471, 42881, 50346, 57650]): put(ws, f'{cc}23', v)
note(ws, 24, 'Disbursement growth: FY23 +57.9%, FY24 +24.8%, FY25 +8.6%, FY26 +13.8%. AUM growth: FY23 +17.0%, FY24 +27.3%, FY25 +17.0%, FY26 +16.4%. Sources: [AR26 Financial Highlights p.127; AR24 & AR26 MD&A; Q1FY27 PPT p.22-23].')

section(ws, 26, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 27, 'Disbursements - Q1FY27 (Rs Cr)')
label(ws, 28, 'Receivables Under Management (Rs Cr)')
label(ws, 29, 'AUM (Rs Cr)')
put(ws, 'B27', 8947); put(ws, 'B28', 72935); put(ws, 'B29', 62275)
note(ws, 30, 'Q1FY27 disbursements Rs 8,947 Cr, +22.4% YoY (a sharp turn from the flat-to-declining Q1FY26 auto-sector environment); AUM Rs 62,275 Cr, +16.9% YoY [Q1FY27 PPT p.16, p.22]. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'FY26A']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 "Performance Highlights" investor decks + Q1FY27 Result Annexure. All lines hardcoded as-reported (SFL discloses quarterly headline metrics, not a full quarterly P&L in the decks). Quarterly PAT for Q2/Q3 FY26 is derived from the cumulative disclosures (H1FY26 Rs 823 Cr, 9MFY26 Rs 1,226 Cr; Q1FY26 Rs 429 Cr and Q4FY26 Rs 608 Cr stated directly). Q2/Q3 ratio cells marked with "~" are the H1 / 9M cumulative figures the deck showed against that quarter.')

qd = {
 6:  ('Disbursements', [7310, 8113, 8847, 8051, 8947, 32321]),
 7:  ('AUM (period-end)', [53278, 55419, 58236, 59908, 62275, 59908]),
 8:  ('Net Interest Income', [781, 822, 872, 901, 925, 3376]),
 9:  ('Profit After Tax', [429, 394, 403, 608, 522, 1834]),
 10: ('EPS (Rs, not annualised)', [38.59, None, None, 54.76, 46.95, 165.09]),
 11: ('Gross Stage 3 (%)', [0.0191, 0.0203, 0.0191, 0.0144, 0.0171, 0.0144]),
 12: ('Net Stage 3 (%)', [0.0108, 0.0113, 0.0106, 0.0069, 0.0088, 0.0069]),
 13: ('Stage 3 Provision Cover (%)', [0.44, 0.45, 0.45, 0.53, 0.49, 0.53]),
 14: ('RBI IRACP Gross NPA (%)', [0.0266, 0.0280, 0.0269, 0.0214, 0.0228, 0.0214]),
 15: ('RBI IRACP Net NPA (%)', [0.0171, 0.0179, 0.0173, 0.0127, 0.0135, 0.0127]),
 16: ('Cost-to-Income (%)', [0.2984, 0.2960, 0.2872, 0.2871, 0.3070, 0.2871]),
 17: ('Return on Assets (%, annualised)', [0.0291, 0.0272, 0.0267, 0.0360, 0.0306, 0.0303]),
 18: ('Return on Equity (%, annualised)', [0.167, 0.159, 0.155, 0.210, 0.177, 0.175]),
 19: ('Net Worth (period-end)', [12413, None, None, 12715, 13596, 12715]),
 20: ('CRAR (%)', [0.2001, None, None, 0.1895, 0.1849, 0.1895]),
 21: ('Debt / Equity (x)', [3.93, None, None, 4.30, 4.17, 4.30]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (11, 12, 13, 14, 15, 16, 17, 18, 20):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 21:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        else:
            put(ws, f'{c}{r}', v)
ws.column_dimensions['A'].width = 42

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'SUNDARAM FINANCE LIMITED - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 5000
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Total Income', 65), 12: ('Total Operating Expenses (ex Finance Cost & Impairment)', 35),
         14: ('Impairment (Provisions & Contingencies)', 43), 15: ('Profit Before Tax', 49),
         16: ('Tax', 55), 17: ('Profit After Tax (PAT)', 58)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}25*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}40*10', 'formula')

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
label(ws, 69, 'RBI IRACP Gross NPA (%)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}36*10", 'formula')
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f"=+'Asset Quality'!{c}44", 'formula', numfmt=PCTFMT)

section(ws, 71, 'Yields / Costs / Margins')
set_years(ws, 71, ALLC, YALL)
label(ws, 72, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 73, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 74, 'Spread (%) = Yield - Cost of Funds')
label(ws, 75, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 76, 'NIM (%) = NII / Average Total Assets')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f"=+'Segment Profile'!{c}61", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}62", 'formula', numfmt=PCTFMT)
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
    put(ws, f'{c}79', f"=+PL!{c}37", 'formula', numfmt=PCTFMT)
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
    put(ws, f'{c}103', f'=+PL!{c}71', 'formula')
    put(ws, f'{c}104', f'=IF(ISNUMBER($B$3),{c}103/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 105, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield to populate. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods. Note FY24A PAT / EPS is boosted by the Rs 120 Cr post-tax exceptional gain on the Sundaram Finance Holdings share sale (see PL row 48).')

section(ws, 107, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 107, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 108), ('Less: Cost of Funds (Finance Costs)', 109),
               ('Net Interest Margin', 110), ('Add: Non-Interest & Other Income', 111),
               ('Less: Operating Expenses', 112), ('Less: Impairment / Credit Cost', 113),
               ('Add / (Less): Exceptional Item', 114), ('PBT Margin', 115), ('Less: Tax', 116),
               ('ROAA', 117), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 118),
               ('ROAE (%) = ROAA x Leverage', 119)]:
    label(ws, r, lab, bold=(r == 119))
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
    put(ws, f'{c}114', f'=+PL!{c}48*10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={c}110+{c}111-{c}112-{c}113+{c}114', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={c}115-{c}116', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}118', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}119', f'={c}117*{c}118', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 120, 'ROAA here (row 117) may differ slightly (rounding) from the Valuation Table ROAA (row 101). ROAE (row 119 = ROAA x Leverage) ties closely to the Valuation Table ROAE (row 102). All Du Pont lines are on average total assets. NOTE: this model\'s computed ROAE (~15-17%) runs BELOW SFL\'s company-reported "Return on Net Worth" (~16-18%) and well below its "Core RoE" (~18-19%, Segment Profile Section 5). Two reasons: (i) SFL\'s reported net worth carries large FVOCI equity-revaluation reserves (OCI added Rs 597 Cr FY24A, Rs 451 Cr FY25A, Rs 148 Cr FY26A from marking its strategic-equity book) that inflate the denominator without earning a P&L return - the Company\'s "Core RoE" strips the strategic investments out of both numerator and denominator; (ii) the ROAA here is on AVERAGE TOTAL ASSETS (which include the ~Rs 9,400 Cr investment book), a wider base than the receivables base the Company appears to use. Both the model figure and the two company figures are shown - flagged as distinct definitions rather than forced to tie.')

section(ws, 122, 'Reference - Management Commentary (SFL gives NO numeric forward guidance)')
label(ws, 123, 'AUM / Growth')
label(ws, 124, 'Margins')
label(ws, 125, 'Asset Quality')
label(ws, 126, 'Cost / Efficiency')
label(ws, 127, 'Capital')
ref = {123: 'No numeric target. FY26A AUM +16.4%; auto-sector demand "favourable" for FY27 (record H1 volumes)',
       124: '"Better pricing of risk and improving asset mix" + disciplined cost of borrowings anchored to the "AAA" rating; "prudent focus on asset-class and customer-segment mix to optimise margin"',
       125: '"Industry-best"; FY26 stress from fragile State-Government finances eased in Q4FY26; GS3 1.44% Mar-26',
       126: 'Cost-to-income to stay "best-in-class" (28.71% FY26A); "prudent management of operating expenditure continues to remain an area of focus"',
       127: 'CRAR 18.95% Mar-26 vs 15% minimum; no equity raise; ~25% payout'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 30
note(ws, 129, 'Sundaram Finance does not hold earnings calls or publish transcripts, and gives no numeric forward guidance - consistent with its deliberately low-key, conservative disclosure style. The FY27E-30E drivers in this model are therefore calibrated to SFL\'s own FY24A-26A history and the qualitative MD&A / PPT commentary above; each is flagged as a modelled judgement call on its own tab. This model\'s own FY27E output (see Executive Summary): AUM growth ~15%, NIM broadly stable, ROA ~2.9-3.0%, ROE ~16-17%, CRAR ~19% - a continuation of the FY26A trajectory rather than a step-change.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'SUNDARAM FINANCE LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Sundaram Finance Limited (NSE: SUNDARMFIN / BSE: 590071), '
            'mirroring the structure and methodology of the companion Northern Arc Capital and Manappuram Finance models. Built '
            '04-Sep-2026 from the FY2022 / FY2023 / FY2024 / FY2026 Annual Reports (standalone Ind-AS) and the Q1FY26-Q1FY27 '
            'quarterly results + investor presentations - all local source PDFs. See SFL_Financial_Data_Extract.md for full sourcing. '
            'NOTE: the file "Sundaram Finance Ltd AR 2025.pdf" in the source folder is actually the Sundaram Home Finance annual '
            'report; FY25 figures are taken from the audited FY25 comparative columns of AR26.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 MD&A + Q1FY27 PPT)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 34
guid = {
 7:  ('Business', 'Retail asset-finance NBFC-D - Commercial Vehicles (45%), Cars (27%), Construction Equipment (11%), Tractors (7%), Others (10%)'),
 8:  ('Credit Rating', '"AAA" / Stable (ICRA & CRISIL), long-term; "A1+" short-term - unchanged for years'),
 9:  ('Receivables Under Management', 'Rs 70,137 Cr FY26A (+16.3%); AUM Rs 59,908 Cr; disbursements Rs 32,321 Cr (+13.8%)'),
 10: ('Q1FY27 momentum', 'Disbursements Rs 8,947 Cr (+22.4% YoY); AUM Rs 62,275 Cr (+16.9%); PAT Rs 522 Cr (+22%)'),
 11: ('Asset Quality', 'Gross Stage 3 1.44% / Net 0.69% Mar-26 (PCR 53%); RBI-IRACP GNPA 2.14%. "Industry-best"'),
 12: ('Profitability', 'PAT Rs 1,834 Cr FY26A (+19%); RoA 3.03%; RoE 17.5%; Core RoE 18.4%; Cost-to-Income 28.71%'),
 13: ('Capital', 'CRAR 18.95% Mar-26 (Tier I 17.07%) vs 15% minimum; Debt/Equity 4.3x; no equity raise since FY13'),
 14: ('Dividend', 'Rs 40/share FY26A (400% of face value); ~24% payout; consistent payer'),
 15: ('Group', 'Consolidated (memo) also holds Sundaram Home Finance, Sundaram AMC and Royal Sundaram GI (JV) - modelled standalone only'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 65), 20: ('PPOP (Rs Cr)', 'PL', 40), 21: ('PAT (Rs Cr)', 'PL', 58),
          22: ('Net Worth (Rs Cr)', 'BS', 9), 23: ('Total Assets (Rs Cr)', 'BS', 21), 24: ('Net Advances (Rs Cr)', 'BS', 16)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Receivables Under Management (Rs Cr)')
label(ws, 26, 'ROAE / ROE (%)')
label(ws, 27, 'ROAA / ROA (%)')
label(ws, 28, 'NIM (%, of avg IEA)')
label(ws, 29, 'Gross Stage 3 (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, DA_FCST))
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
 35: ('Segment Profile', 'Asset-class mix, blended-yield build and instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E.'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; dividend & per-share blocks.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + borrowing-mix / credit-rating / deposit memos.'),
 38: ('Disbursement-AUM', 'RUM / AUM build (on-book + off-book managed pool), disbursement & AUM history, Q1FY27 reference.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 (+ FY26 full year) company-disclosed quarterly trend.'),
 40: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build anchored to the audited Note-38.1 disclosure; GNPA/NNPA/PCR; RBI-IRACP memo; bottom-up-vs-PL cross-check.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - anchored to 4 years of real audited CRAR disclosures.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 43, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years). Every FY27E-FY30E driver is either (a) calibrated to SFL\'s own FY24A-26A ratio history or (b) a clearly-flagged modelled judgement - SFL publishes no earnings-call transcript and no numeric guidance. KEY JUDGEMENT FLAGS: (1) FY26A Impairment (Rs 458 Cr, credit cost 0.85%) was elevated by an ECL-model refinement + a collections-stress year that eased in Q4FY26 - the forecast normalises credit cost to ~0.65-0.75%. (2) Segment yields / instrument costs of funds are modelled (SFL discloses neither) and calibrated to reproduce audited Interest Income / Finance Costs to ~100%. (3) CRAR is the thinnest of the TVS/Chennai NBFC cluster (~19% and drifting down) - a payout cut or capital raise is a live question if growth sustains above ~15%. (4) Consolidated is memo-only - the consolidation basis changed materially between FY24 and FY26 (Royal Sundaram GI: subsidiary-with-NCI -> equity-method JV). Open once in real Excel to confirm a clean recalculation before external use.')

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
