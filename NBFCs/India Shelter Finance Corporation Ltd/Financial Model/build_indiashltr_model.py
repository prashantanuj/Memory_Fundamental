# -*- coding: utf-8 -*-
"""
Builds "India Shelter Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam and PNB Housing Finance models
(9 tabs: Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM,
Quarterly, Asset Quality, Capital Adequacy), adapted to India Shelter Finance
Corporation Ltd's actual STANDALONE disclosure set - an affordable NBFC-HFC
(RBI-regulated; RBI HFC Directions 2025), single line of business, NO Ind AS 108
operating segments ("housing finance is the sole reportable segment").

Real data: INDIASHLTR_Financial_Data_Extract.md (this folder), sourced from the
FY2022-FY2026 Annual Reports (standalone Ind-AS statements + RBI/NHB disclosure notes),
the Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings-call transcript - all local
source PDFs.

India Shelter reports natively in Rs LACS; every hardcode below is restated to
Rs Crore (= Lacs / 100). All tabs are Rs Crore EXCEPT 'Ratios' which is Rs Million
(= Cr x 10). STANDALONE is the sole modelling basis (the one subsidiary, India Shelter
Capital Finance Ltd, never commenced business and is in voluntary liquidation from
16-Dec-2025 - consolidated ~ standalone, memo only).

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven).
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed
into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "India Shelter Finance - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 60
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
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lacs to Rs Crore (India Shelter reports in Lacs). '
            'FY25A/FY26A from AR2026 p209; FY23A/FY24A from AR2024 p92. Every revenue/expense LINE ITEM is a '
            'hardcoded audited figure; PPOP, PBT and PAT are ALSO hardcoded to the reported subtotals (rows 33/40/49) '
            'and cross-checked against the computed value (memo rows 34/41/50) - the tie is exact bar <=0.01 Cr of '
            '2-dp rounding. FY27E-FY30E computes every subtotal live. Note the company\'s investor-deck P&L runs on a '
            'CONSOLIDATED basis and regroups fee expense - it shows FY26 PAT Rs 503.1 Cr vs the standalone Rs 505.06 Cr '
            'modelled here; the tiny subsidiary is in voluntary liquidation (memo only).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (on financial assets at amortised cost)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fee & Commission Income')
label(ws, 14, 'Fee & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (FVTPL investments)')
label(ws, 16, 'Net Gain on Derecognition of Financial Instruments (Direct Assignment upfront)')
label(ws, 17, 'Direct Assignment Income Growth (%, YoY) - drives row 16')
label(ws, 18, 'Other Income')
label(ws, 19, 'Other Income (%, of PRIOR-period Total Assets) - drives row 18')
label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefits Expense')
label(ws, 28, 'Depreciation & Amortisation')
label(ws, 29, 'Other Expenses')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'Memo: PPOP as presented in company MD&A / investor deck (fee-expense regrouped)')
label(ws, 36, 'PPOP Growth (%, YoY)')

label(ws, 38, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 39, 'Impairment Growth (%, YoY)')
label(ws, 40, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 42, 'Profit Before Tax (PBT = PPOP - Impairment)', bold=True)
label(ws, 43, 'Memo: Profit Before Tax as reported (audited)')
label(ws, 44, 'PBT Growth (%, YoY)')

section(ws, 46, 'Tax')
label(ws, 47, 'Current Tax')
label(ws, 48, 'Deferred Tax charge/(credit)')
label(ws, 49, 'Total Tax Expense', bold=True)
label(ws, 50, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 52, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 53, 'Memo: Profit After Tax as reported (audited)')
label(ws, 54, 'PAT Growth (%, YoY)')

section(ws, 56, 'Memo: Other Comprehensive Income')
label(ws, 57, 'Other Comprehensive Income (net of tax)')
label(ws, 58, 'Total Comprehensive Income', bold=True)

section(ws, 60, 'Dividend')
label(ws, 61, 'Dividend Per Share (Rs, FV Rs 5)')
label(ws, 62, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 63, 'Payout Ratio (%, of PAT)')

section(ws, 65, 'Per-Share Data (linked from BS)')
label(ws, 66, 'Period-end Shares Outstanding (Cr, FV Rs 5)')
label(ws, 67, 'EPS (Rs) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 68, 'EPS as reported - basic (Rs)')
label(ws, 69, 'Memo: EPS = PAT / period-end shares (all years; cf. weighted-avg reported)')

# ---- historical actuals (Rs Cr, audited standalone) ----
hist_ii   = [502.33, 701.58, 942.29, 1230.56]
hist_fc   = [209.87, 288.52, 354.88, 444.80]
hist_fee  = [31.58, 37.79, 114.54, 147.32]
hist_fvtpl= [6.09, 10.10, 9.62, 5.69]
hist_da   = [43.91, 79.15, 98.06, 146.42]
hist_oi   = [21.71, 31.76, 10.30, 0.19]
hist_emp  = [134.56, 179.43, 229.08, 297.79]
hist_dep  = [8.20, 9.91, 11.60, 12.38]
hist_oe   = [37.46, 45.13, 64.73, 79.90]
hist_ppop = [216.00, 338.42, 515.60, 693.61]
hist_imp  = [14.07, 19.18, 26.43, 40.32]
hist_pbt  = [201.47, 318.21, 488.09, 654.99]
hist_ct   = [46.34, 69.68, 114.62, 145.30]
hist_dt   = [0.15, 1.66, -3.58, 4.63]
hist_pat  = [154.98, 246.87, 377.05, 505.06]
hist_oci  = [-0.62, -5.05, 1.15, 2.73]
hist_dps  = [0.0, 0.0, 5.00, 10.00]   # DPS declared FOR the year: FY25 maiden Rs 5 (100% of FV); FY26 final Rs 10 (200% of FV, 22% payout) [AR2026 Directors' Report p85]
hist_eps_rep = [17.72, 26.24, 35.10, 46.63]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_da):    put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop):  put(ws, f'{c}35', v)   # memo: company deck-presented PPOP
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_pbt):   put(ws, f'{c}43', v)   # memo: reported PBT
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_pat):   put(ws, f'{c}53', v)   # memo: reported PAT
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}57', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}61', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}68', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}13+{c}15+{c}16+{c}18', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}27+{c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}40', f"=IFERROR({c}38/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}49', f'={c}47+{c}48', 'formula', bold=True)
    put(ws, f'{c}50', f'=IFERROR({c}49/{c}42,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', f'={c}42-{c}49', 'formula', bold=True)
    put(ws, f'{c}58', f'={c}52+{c}57', 'formula', bold=True)
    put(ws, f'{c}62', f'={c}61*BS!{c}10', 'formula')
    put(ws, f'{c}63', f'=IFERROR({c}62/{c}52,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}69', f'={c}52/{c}66', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}30/{p}30-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'=IFERROR({c}52/{p}52-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/{p}16-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'=IFERROR({c}18/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

# headline EPS (row 67): reported basic for history, computed on period-end shares for the forecast
for c in HIST:
    put(ws, f'{c}67', f'=+{c}68', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}67', f'={c}52/{c}66', 'formula', bold=True)

note(ws, 70, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven '
             'by the Segment Profile tab\'s blended-yield build and instrument cost-of-funds build (Sections 2 & 3 there) - '
             'calibrated so model = audited to ~99-101% for FY23A-FY26A. Fee income and Direct-Assignment income grow off '
             'assumption rows below. FVTPL gain held flat off the FY26A base (small, volatile). Other income ~0.10% of prior '
             'assets (negligible - FY26A was Rs 0.19 Cr). Opex is driven off a target Cost-to-NTI ratio. Credit cost (row 38) '
             'is driven off Asset Quality at the guided 40-50 bps. Effective tax ~23-24% (below the 25.17% statutory rate on '
             'the s.36(1)(viii) special-reserve deduction under the NHB Act).')

section(ws, 72, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 73, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 74, 'Direct Assignment Income Growth (%, YoY)')
label(ws, 75, 'Net Gain on FVTPL - Growth (%, YoY)')
label(ws, 76, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 77, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 78, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 79, 'Effective Tax Rate (%, of PBT)')
label(ws, 80, 'Dividend Per Share (Rs)')
fee_g    = [0.16, 0.15, 0.14, 0.13]
da_g     = [0.14, 0.13, 0.12, 0.12]
fv_g     = [0.05, 0.05, 0.05, 0.05]
oi_r     = [0.0010, 0.0010, 0.0010, 0.0010]
cti_tgt  = [0.3550, 0.3450, 0.3350, 0.3250]
cc_rate  = [0.0050, 0.0048, 0.0045, 0.0045]
tax_rate = [0.2300, 0.2350, 0.2400, 0.2400]
dps_fcst = [10.00, 12.00, 14.00, 16.00]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(FCST, da_g):     put(ws, f'{c}74', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):     put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}80', v, numfmt=NUMFMT)
note(ws, 82, 'FY27E-30E drivers calibrated to India Shelter\'s FY23A-26A ratio history and the explicit Q1FY27 earnings-call '
             'FY27 guidance: loan/AUM growth 25-30%, spreads >6% maintained, credit cost 40-50 bps, ~40-45 branch adds. '
             'Fee income growth 16%->13% (tracks disbursement growth off the reclassified FY25 base). Direct-Assignment income '
             '14%->12% (DA kept <=18% of Gross AUM per guidance; a volatile P&L line - FY26A grew 49%). Cost-to-Income target '
             'improves 35.5%->32.5% (FY26A 36.1%) on branch-vintage operating leverage (AUM/branch Rs 37 Cr vs Rs 19 Cr FY21) '
             'and the AI/digital-collections drive. Credit cost 45-50 bps (guidance midpoint; self-employed book, seasonal '
             '30+DPD). Tax 23.0%->24.0% (FY26A 22.9%). DPS Rs 10->16 (FY25 maiden Rs 5 / 100% of FV; FY26 Rs 10 / 200% of FV / '
             '22% payout) - payout held ~18-22% of PAT, still capital-retentive with CRAR at 56%.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lacs to Rs Crore. FY25A/FY26A from AR2026 p208; FY23A/FY24A from '
            'AR2024 p92; FY22A opening (for FY23A averages) from AR2023 p125. Every historical column ties EXACTLY to reported '
            'Total Assets and reconciles line-for-line to the AR2026 MD&A "Balance Sheet" summary (p190). FY27E-FY30E: Cash & '
            'Bank Balances (row 24) is the deliberate balancing item - CHECK (row 28) = exactly 0.00 every forecast year. '
            'India Shelter is NON-deposit-taking and has NEVER issued subordinated or perpetual debt - funding is Debt '
            'Securities (NCDs) + Borrowings-other (bank term loans + NHB/SIDBI refinance + ECB + securitisation + co-lending).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital (FV Rs 5)')
label(ws, 7, 'Other Equity (Reserves & Surplus)')
label(ws, 8, 'Net Worth (accounting)', bold=True)
label(ws, 10, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 11, 'Debt Securities (Non-Convertible Debentures)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + NHB/SIDBI refinance + ECB + securitisation + co-lending)')
label(ws, 13, 'Total Borrowings', bold=True)
label(ws, 14, 'Other Liabilities & Provisions (trade payables + other fin. liab. + provisions + tax + non-fin. + derivative liab.)')
label(ws, 15, 'Total Liabilities & Equity', bold=True)
hist_esc = [43.76, 53.53, 53.95, 54.38]
hist_oe_ = [1196.40, 2244.05, 2652.87, 3143.75]
hist_ds  = [176.53, 30.01, 49.91, 180.61]
hist_bo  = [2812.33, 3385.09, 4919.15, 6065.43]
hist_olp = [66.10, 80.41, 69.70, 170.81]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}14', v)
for c in ALLC:
    put(ws, f'{c}8', f'={c}6+{c}7', 'formula', bold=True)
    put(ws, f'{c}10', f'={c}6/$B$54', 'formula')
    put(ws, f'{c}13', f'={c}11+{c}12', 'formula', bold=True)
    put(ws, f'{c}15', f'={c}8+{c}13+{c}14', 'formula', bold=True)

section(ws, 17, 'Assets')
label(ws, 18, 'Loans (Net Advances, net of ECL)')
label(ws, 19, 'Investments')
label(ws, 20, 'Fixed Assets (PPE + Intangibles)')
label(ws, 21, 'Other Assets (bank bal. other, derivatives, receivables, other fin., tax, AHS, other non-fin.)')
label(ws, 22, 'Cash & Bank Balances (Cash & cash equivalents + bank balances; balancing item)')
label(ws, 23, 'Total Assets', bold=True)
hist_loan = [3609.14, 5062.40, 6859.49, 8568.55]
hist_inv  = [58.93, 169.80, 327.27, 395.21]
hist_fa   = [24.31, 29.81, 29.37, 29.17]
hist_oa   = [107.91, 166.47, 200.37, 317.15]
hist_cash = [494.83, 364.61, 329.07, 304.90]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}22', v)
for c in ALLC:
    put(ws, f'{c}23', f'=SUM({c}18:{c}22)', 'formula', bold=True)

label(ws, 25, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 26, 'Memo: reported Total Assets (audited) - historical tie')
label(ws, 28, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
rep_ta = [4295.13, 5793.08, 7745.57, 9614.98]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}26', v, 'formula')
for c in ALLC:
    put(ws, f'{c}25', f'={c}18+{c}19', 'formula')
    put(ws, f'{c}28', f'={c}23-{c}15', 'check', numfmt=NUMFMT0)
note(ws, 29, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Other Assets" (row 21) '
             'bundles Bank-balances-other-than-cash-&-cash-equivalents together with derivative assets (Rs 59.0 Cr FY26A, a '
             'cross-currency-swap MTM on the fully-hedged USD ECB), receivables, other financial assets, current/deferred tax '
             'assets, assets-held-for-sale and other non-financial assets. FY27E-30E: Cash & Bank (Cash & cash equivalents + '
             'bank balances) is the balancing plug; CHECK = 0.00 every year.')

section(ws, 31, 'Memo: Borrowing Mix (%, of Total Borrowings) - Q1FY27 (Jun-26) [Q1FY27 PPT p27]')
label(ws, 32, 'Bank Term Loans %')
label(ws, 33, 'Direct Assignment %')
label(ws, 34, 'NHB Refinance %')
label(ws, 35, 'SIDBI Refinance %')
label(ws, 36, 'Co-lending %')
label(ws, 37, 'Pass-Through Certificates %')
label(ws, 38, 'ECB % / NCD %')
put(ws, 'E32', 0.42, numfmt=PCTFMT); put(ws, 'E33', 0.22, numfmt=PCTFMT)
put(ws, 'E34', 0.16, numfmt=PCTFMT); put(ws, 'E35', 0.05, numfmt=PCTFMT)
put(ws, 'E36', 0.06, numfmt=PCTFMT); put(ws, 'E37', 0.04, numfmt=PCTFMT)
ws['E38'] = 'ECB 3% / NCD 2%'; ws['E38'].font = f_input()
note(ws, 39, 'Borrowing mix at Jun-26 [Q1FY27 PPT p27]: Bank Term Loans 42% : Direct Assignment 22% : NHB Refinance 16% : '
             'SIDBI 5% : Co-lending 6% : PTC 4% : ECB 3% : NCD 2%. Average borrowing tenure > 8 years (co-terminus with loan '
             'behavioural tenure). NHB share +230 bps YoY. > 30 lender relationships. ECB is a $30 mn line from US DFC, fully '
             'hedged via cross-currency swap (3.5% USD coupon -> 7.15% INR). The instrument cost-of-funds build (Segment '
             'Profile Section 3) works off the two-bucket Debt-Securities / Borrowings-other split on rows 11-12.')

section(ws, 41, 'Memo: Market Reference')
label(ws, 42, 'BSE / NSE Scrip Code')
label(ws, 43, 'FV per share (Rs)')
label(ws, 44, 'Promoter / Major Shareholders')
label(ws, 45, 'Regulator')
ws['E42'] = 'BSE 544044 / NSE INDIASHLTR'; ws['E42'].font = f_input()
ws['E43'] = 'Rs 5'; ws['E43'].font = f_input()
ws['E44'] = 'WestBridge Capital 46.1% + Nexus Venture Partners 10.5% (Jul-2026)'; ws['E44'].font = f_input()
ws['E45'] = 'Reserve Bank of India (NBFC-HFC; RBI HFC Directions, 2025)'; ws['E45'].font = f_input()
note(ws, 47, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter '
             'a live quote for P/E, P/BV, P/ABV and dividend yield. IPO Dec-2023: 2,43,40,768 shares at Rs 493 (Rs 488 premium) '
             '= Rs 1,200 Cr, of which a fresh issue of ~Rs 800 Cr (1,62,27,180 shares) - the balance an OFS by WestBridge / '
             'Nexus / Aravali. A sub-division of the FV Rs 10 share to FV Rs 5 was done in FY24 pre-IPO (equity-capital amount '
             'unchanged, share count doubled - AR2024 restates FY23 EPS from Rs 35.43 to Rs 17.72). No further equity raise; '
             'none needed (CRAR 56.4% FY26A). MD & CEO: Rupinder Singh (ex-ICICI/Indiabulls); Chairman: Sudhin Choksey '
             '(ex-MD Gruh Finance).')

section(ws, 49, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 50, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 51, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 52, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 53, 'Investments (% of Total Borrowings)')
label(ws, 54, 'Face Value (Rs)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Growth Rate (% p.a., net capex less depreciation)')
put(ws, 'B54', 5)
loan_g   = [0.27, 0.26, 0.24, 0.22]
bor_mult = [0.76, 0.80, 0.84, 0.88]
olp_pct  = [0.020, 0.020, 0.019, 0.019]
inv_pct  = [0.055, 0.055, 0.050, 0.050]
oa_pct   = [0.035, 0.034, 0.033, 0.032]
fa_g     = [0.08, 0.08, 0.07, 0.07]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}51', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 58, 'Net Advances growth 27%->22% (FY26A actual +24.9%; management FY27 guidance 25-30% AUM growth, tapering off a '
             'larger base). Borrowings/Net Advances multiple 0.76x->0.88x - the balance sheet DELIBERATELY re-levers over the '
             'forecast (FY26A 0.73x; CRAR 56.4% leaves ~4x the 15% RBI minimum, so the equity-heavy post-IPO structure is worked '
             'down toward peer leverage). Other Liabilities ~2.0% of Net Advances (FY26A 2.0%). Investments ~5.0-5.5% of '
             'borrowings (FY26A 6.3%; SLR/LCR liquidity book). Other Assets ~3.2-3.5% of Net Advances (FY26A 3.7%). Fixed Assets '
             '+7-8%/yr (branch-network capex; 307 branches FY26A, +40-45 guided for FY27). Cash & Bank is the balancing plug and '
             'stays positive (~3-5% of assets). Equity share capital & share count held flat (no equity raise modelled).')

for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}6', f'={p}6', 'formula')
    put(ws, f'{c}7', f'={p}7+PL!{c}52-PL!{c}62', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}50)', 'formula')
    put(ws, f'{c}13', f'={c}51*{c}18', 'formula')
    put(ws, f'{c}11', f'={c}13*($E$11/$E$13)', 'formula')
    put(ws, f'{c}12', f'={c}13-{c}11', 'formula')
    put(ws, f'{c}14', f'={c}52*{c}18', 'formula')
    put(ws, f'{c}19', f'={c}53*{c}13', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}56)', 'formula')
    put(ws, f'{c}21', f'={c}55*{c}18', 'formula')
    put(ws, f'{c}22', f'={c}15-{c}18-{c}19-{c}20-{c}21', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (India Shelter reports NO Ind AS 108 segments - housing finance is the sole business)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product Mix (%, MD&A / investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Home Loans - % of Gross AUM')
label(ws, 6, 'Loan Against Property (LAP) - % of Gross AUM')
label(ws, 7, 'Self-Employed borrowers - % of AUM')
label(ws, 8, 'Average Ticket Size (Rs Lacs, on disbursement)')
label(ws, 9, 'Sanctioned LTV (%, on Gross AUM)')
hl_pct  = [0.575, 0.575, 0.57, 0.57]
lap_pct = [0.425, 0.425, 0.43, 0.43]
se_pct  = [0.71, 0.72, 0.74, 0.78]
ats     = [9.0, 10.0, 10.0, 10.0]
ltv     = [0.53, 0.53, 0.52, 0.52]
for c, v in zip(HIST, hl_pct):  put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, lap_pct): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, se_pct):  put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, ats):     put(ws, f'{c}8', v, numfmt=NUMFMT)
for c, v in zip(HIST, ltv):     put(ws, f'{c}9', v, numfmt=PCTFMT)
note(ws, 11, 'India Shelter discloses NO Ind AS 108 segment P&L - housing finance is the sole reportable segment. Product mix '
             'is investor-deck portfolio detail (on-AUM basis, Q1FY27 PPT p20): Home Loans ~57% : LAP ~43%, broadly stable '
             'across the period; ~78% of the book is self-employed / informal-income borrowers underwritten on cash-flow / '
             'surrogate-income models; average ticket size ~Rs 10 Lacs; sanctioned LTV ~52%. ~70% of FY26 disbursements were '
             'to EWS/LIG customers; 99% of FY26 borrowers were women (joint applicants). Because there is no segment P&L, the '
             'forecast (below) uses a single blended yield + two-instrument cost-of-funds build - the same method the PNB '
             'Housing and Sundaram Finance models use for a single-segment lender.')

section(ws, 13, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 14, 'Average Net Advances (Rs Cr)')
label(ws, 15, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 16, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 17, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 18, 'Memo: Model / Audited ratio (%)')
prevloan_fy22 = 2622.52
yld = [16.122, 16.181, 15.808, 15.953, 15.70, 15.50, 15.30, 15.10]
for c, v in zip(ALLC, yld):
    put(ws, f'{c}15', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}14', f'=AVERAGE({prevloan_fy22},BS!{c}18)', 'formula')
    else:
        put(ws, f'{c}14', f'=AVERAGE(BS!{p}18,BS!{c}18)', 'formula')
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}18', f'=IFERROR({c}16/{c}17,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 20, 'India Shelter discloses a company-wide "portfolio yield" (14.8% FY26A, end-of-period, excluding amortised upfront '
             '[Q1FY27 PPT p18]) but no product-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS '
             'Loans) so that yield x average book reproduces the audited Interest Income line (row 17) to ~100% by construction '
             'for FY23A-FY26A (row 18) - implied yields 16.12% / 16.18% / 15.81% / 15.95%. This runs ~110-130 bps above the '
             'company\'s "portfolio yield" metric because the model works off the net-of-EIR carrying book and the company '
             'figure excludes amortised upfront income. FY27E-30E held ~15.7%->15.1%: gentle compression as the lower-yielding '
             'Home Loan mix edges up and the repo-cut cycle passes partly to borrowers, but spreads are guided to stay > 6%. '
             'This Model Interest Income (row 16) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 22, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 23, 'Debt Securities (NCDs) - period-end balance (Rs Cr)')
label(ws, 24, 'Borrowings other than Debt Securities - period-end balance (Rs Cr)')
label(ws, 25, 'Total Borrowings (check, = BS row 13)', bold=True)
label(ws, 27, 'Cost of Funds - Debt Securities (%)')
label(ws, 28, 'Cost of Funds - Borrowings other than Debt Securities (%, blended bank + NHB/SIDBI + ECB + securitisation)')
label(ws, 29, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 31, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 32, 'Interest Expense - Borrowings other than Debt Securities (Rs Cr)')
label(ws, 33, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 34, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 35, 'Memo: Model / Audited ratio (%)')
prevds_fy22, prevbo_fy22 = 186.60, 1883.41
for c in ALLC:
    put(ws, f'{c}23', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}24', f'=+BS!{c}12', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'={c}23+{c}24', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [8.60, 8.80, 9.00, 9.10, 9.00, 8.90, 8.80, 8.70]
cof_bo = [8.274, 9.018, 8.460, 7.908, 7.88, 7.78, 7.68, 7.58]
for c, v in zip(ALLC, cof_ds): put(ws, f'{c}27', v / 100.0, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo): put(ws, f'{c}28', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    ds_prev = f'{prevds_fy22}' if c == 'B' else f'{p}23'
    bo_prev = f'{prevbo_fy22}' if c == 'B' else f'{p}24'
    tot_prev = f'{prevds_fy22 + prevbo_fy22}' if c == 'B' else f'{p}25'
    put(ws, f'{c}29', f'=IFERROR({c}33/AVERAGE({tot_prev},{c}25),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'={c}27*AVERAGE({ds_prev},{c}23)', 'formula')
    put(ws, f'{c}32', f'={c}28*AVERAGE({bo_prev},{c}24)', 'formula')
    put(ws, f'{c}33', f'={c}31+{c}32', 'formula', bold=True)
    put(ws, f'{c}34', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}35', f'=IFERROR({c}33/{c}34,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 37, 'India Shelter discloses a blended "cost of borrowing" (8.2% FY26A end-of-period [Q1FY27 PPT p18]) and a marginal '
             'cost of 7.9%, but no per-instrument rate. Debt Securities (NCDs) are only ~1-6% of borrowings, so the Borrowings-'
             'other rate (row 28) effectively IS the blended rate; it is calibrated so rate x AVERAGE(prior,current) balance '
             'reproduces the audited Finance Costs line (row 34) to ~99-101% for FY23A-FY26A (row 35) - implied blended cost '
             '8.30% / 9.01% / 8.47% / 7.93% (the FY24A spike is average-balance drag from a year of fast borrowing growth). '
             'FY27E-30E: rates glide ~10 bps lower per year as the NHB/SIDBI-refinance mix keeps rising (16% + 5% of borrowings '
             'at Jun-26, NHB +230 bps YoY) and the repo-cut cycle feeds through; blended CoF eases ~7.9% -> ~7.6%. This Total '
             '(row 33) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 39, '4. Company-Disclosed Operating Parameters (%, reference only) [AR MD&A "Key Ratios" ; PPT ROE-tree]')
label(ws, 40, 'Portfolio Yield (company basis, end-of-period, excl. amortised upfront)')
label(ws, 41, 'Cost of Borrowing (company basis, end-of-period)')
label(ws, 42, 'Spread (company basis)')
label(ws, 43, 'NIM to Average Total Assets (company basis)')
label(ws, 44, 'Net Total Income to Average Total Assets (company basis)')
label(ws, 45, 'Operating Expenses to Average Total Assets (company basis)')
label(ws, 46, 'Operating Expenses to Gross AUM (company basis)')
label(ws, 47, 'Cost to Income (company basis)')
label(ws, 48, 'Return on Assets (PAT / avg total assets, company basis)')
label(ws, 49, 'Return on Equity (PAT / avg net worth, company basis)')
co_yld = [0.147, 0.149, 0.149, 0.148]
co_cob = [0.087, 0.088, 0.087, 0.082]
co_spr = [0.060, 0.061, 0.062, 0.066]
co_nim = [None, None, 0.121, 0.125]
co_nti = [None, None, 0.107, 0.108]
co_opta = [0.047, 0.047, 0.045, 0.045]
co_opaum = [0.049, 0.045, 0.042, 0.040]
co_cti = [0.457, 0.411, 0.373, 0.361]
co_roa = [0.041, 0.049, 0.056, 0.058]
co_roe = [0.134, 0.140, 0.151, 0.170]
for r, arr in zip(range(40, 50), [co_yld, co_cob, co_spr, co_nim, co_nti, co_opta, co_opaum, co_cti, co_roa, co_roe]):
    for cc, v in zip(HIST, arr):
        if v is not None:
            put(ws, f'{cc}{r}', v, numfmt=PCTFMT)
note(ws, 51, 'Source: AR2023 p159 / AR2024 p82 / AR2026 p188 "Key Ratios" tables + Q1FY27 PPT p34 ROE-tree. India Shelter '
             'quotes yield / cost / spread end-of-period and excluding amortised upfront income/expense, so they run below '
             'this tab\'s calibrated blended yield/CoF (Sections 2-3), which are back-solved to reproduce the P&L exactly. '
             'Spread WIDENED FY23A->FY26A (6.0% -> 6.6%) as the cost of borrowing fell faster (8.7% -> 8.2%) than the yield '
             '(14.7% -> 14.8%) - the opposite of the PNB Housing pattern, and management guides to > 6% spread being '
             'sustained. Cost-to-Income has FALLEN steadily (45.7% -> 36.1%) as branch vintage builds operating leverage. '
             'Company NIM/ATA of 12.1-12.5% is on a much smaller average-asset base than a bank-style NII/IEA and is not '
             'comparable to the ~6% spread metric.')

section(ws, 53, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 54, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 55, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 56, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    la = f'{prevloan_fy22}' if c == 'B' else f'BS!{p}18'
    bo = f'{prevds_fy22 + prevbo_fy22}' if c == 'B' else f'BS!{p}13'
    put(ws, f'{c}54', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}18),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}13),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'={c}54-{c}55', 'formula', numfmt=PCTFMT)

section(ws, 58, '6. Subsidiary Snapshot (memo - consolidated ~ standalone)')
label(ws, 59, 'India Shelter Capital Finance Ltd (wholly-owned)')
ws['B59'] = ('Incorporated 2022 (CIN U65990HR2022PLC102253); NEVER commenced business; under voluntary '
             'liquidation (IBC) w.e.f. 16-Dec-2025. FY26 stub PAT Rs 0.56 Cr. Consolidated statements are '
             'effectively identical to standalone - modelled standalone only.')
ws['B59'].font = f_input()
ws.column_dimensions['B'].width = 40
note(ws, 61, 'Unlike most companion models where "consolidated" bundles real operating subsidiaries, India Shelter\'s single '
             'subsidiary is a dormant shell in liquidation. The AR2026 consolidated P&L differs from standalone only by '
             'immaterial elimination entries (consol FY26 interest income Rs 1,228.96 Cr vs standalone Rs 1,230.56 Cr). '
             'Standalone is the sole modelling basis; no consolidated memo column is carried.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}16", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}33", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}73)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}75)', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}74)', 'formula')
    put(ws, f'{c}18', f'={c}76*BS!{p}23', 'formula')
    put(ws, f'{c}30', f'={c}77*{c}23', 'formula', bold=True)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}38', f"={c}78*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}47', f'={c}79*{c}42', 'formula')
    put(ws, f'{c}48', 0, 'formula')
    put(ws, f'{c}52', f'={c}42-{c}49', 'formula', bold=True)
    put(ws, f'{c}61', f'={c}80', 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances, GNPA & NNPA (company-disclosed basis)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances)')
label(ws, 7, 'Net Stage 3 / NNPA (%, of Net Advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net Stage 3 / (Gross Advances - Stage-3 ECL)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}18', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [0.011, 0.010, 0.010, 0.0125, 0.0140, 0.0130, 0.0120, 0.0115]
pcr  = [0.250, 0.249, 0.246, 0.254, 0.260, 0.265, 0.270, 0.275]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.008, 0.007, 0.0075, 0.0095]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA are India Shelter\'s headline disclosure basis (90-dpd Stage 3 = RBI NPA). Company-reported Gross '
             'Stage 3 %: FY22A 2.1% -> FY23A 1.1% -> FY24A 1.0% -> FY25A 1.0% -> FY26A 1.2% [Q1FY27 PPT p35]. NNPA (Net '
             'Stage 3 / Net Advances) FY25A 0.75% / FY26A 0.95% [AR2026 RBI Note 44.25]. PCR (Stage-3 ECL / Stage-3 gross) '
             'runs a structurally LOW ~25-26% - every Stage 3 loan is fully secured by residential mortgage (sanctioned LTV '
             '52%), so ECL only covers the post-realisation shortfall; net Stage 3 sits ABOVE gross-adjusted because coverage '
             'is thin (do not "fix" this - it mirrors the Muthoot / gold-loan collateral logic for a mortgage book). '
             'Model base (row 5) = BS Net Advances (house convention), so absolute Rs figures run a few % below the true '
             'Ind-AS gross carrying amount, but the GNPA/NNPA/PCR PERCENTAGES tie to the disclosed ratios. FY27E-30E: '
             'GNPA rises to 1.40% FY27E (30+DPD stepped up to 5.2% in Q1FY27; management expects Stage 3 to peak ~1.5% at '
             'end-Q2FY27) then eases to ~1.15% by FY30E as the self-employed vintage seasons; PCR built 26% -> 27.5%.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}40', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances) has run ~40-55 bps (FY23A ~42 bps -> FY26A ~52 bps; '
             'company "credit cost / avg total assets" 0.4-0.5%). Write-offs Rs 8.28 Cr FY25A / Rs 12.29 Cr FY26A. The '
             'FY27E-30E forecast holds 45-50 bps - the explicit Q1FY27 guidance range of 40-50 bps - reflecting the '
             'seasonal 30+DPD build in the self-employed book and management\'s "watchful of the operating environment" '
             'commentary, tapering to 45 bps as newer branch vintages season.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR2026 Note 7.8 p228 - three-year on-book series)')
label(ws, 23, 'Stage 1 (0-30 dpd) - Gross Carrying')
label(ws, 24, 'Stage 1 - ECL Provision')
label(ws, 25, 'Stage 2 (SICR / 30+ dpd) - Gross Carrying')
label(ws, 26, 'Stage 2 - ECL Provision')
label(ws, 27, 'Stage 3 (NPA / 90+ dpd) - Gross Carrying')
label(ws, 28, 'Stage 3 - ECL Provision')
label(ws, 29, 'Total on-book - Gross Carrying')
label(ws, 30, 'Total on-book - ECL Provision')
label(ws, 31, 'PCR - Stage 1 (%)')
label(ws, 32, 'PCR - Stage 2 (%)')
label(ws, 33, 'PCR - Stage 3 (%)')
label(ws, 34, 'Total ECL / Gross Carrying (%)')
stg_cols = ['C', 'D', 'E']   # FY24A FY25A FY26A
s1g = [5022.65, 6775.27, 8400.95]
s1p = [27.08, 40.14, 43.67]
s2g = [113.95, 188.92, 294.33]
s2p = [4.55, 7.05, 15.44]
s3g = [50.13, 69.40, 109.77]
s3p = [12.46, 17.10, 27.90]
tg  = [5186.74, 7033.59, 8805.05]
tp  = [44.09, 64.29, 87.00]
for c, v in zip(stg_cols, s1g): put(ws, f'{c}23', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s1p): put(ws, f'{c}24', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s2g): put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, s2p): put(ws, f'{c}26', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s3g): put(ws, f'{c}27', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, s3p): put(ws, f'{c}28', v, numfmt=NUMFMT)
for c, v in zip(stg_cols, tg):  put(ws, f'{c}29', v, numfmt=NUMFMT0)
for c, v in zip(stg_cols, tp):  put(ws, f'{c}30', v, numfmt=NUMFMT)
for c in stg_cols:
    put(ws, f'{c}31', f'=IFERROR({c}24/{c}23,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}26/{c}25,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}28/{c}27,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}30/{c}29,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 36, 'Full three-year Ind-AS 109 stage table from AR2026 Note 7.8 p228 (on-book gross carrying, excludes the separate '
             'loan-commitment / undisbursed pool). Stage 2 has been building (Rs 113.95 -> 188.92 -> 294.33 Cr; 2.2% -> 2.7% '
             '-> 3.3% of the book) and Stage 3 PCR is a thin 24.9% / 24.6% / 25.4% - both consistent with a fully-mortgage-'
             'secured affordable book. Total ECL cover 0.85% -> 0.91% -> 0.99% of gross. Reference detail - the forecast '
             'stage build is driven off the GNPA%/PCR rows 6/9 above, not rolled forward from this table.')

section(ws, 38, '4. Movement of Gross & Net NPA (Rs Cr; AR2026 RBI Note 44.25 p271)')
label(ws, 39, 'Gross NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 40, 'Net NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 41, 'NPA provision - opening / additions / write-off-write-back / closing (FY26A)')
ws['B39'] = '69.40  /  91.07  /  50.71  /  109.77'; ws['B39'].font = f_input()
ws['B40'] = '52.30  /  67.98  /  38.41  /  81.87';  ws['B40'].font = f_input()
ws['B41'] = '17.10  /  23.09  /  12.29  /  27.90';  ws['B41'].font = f_input()
ws.column_dimensions['B'].width = 40
note(ws, 43, 'RBI Note 44.25 movement (Rs Cr, restated from Lacs). FY26A gross-NPA additions Rs 91.07 Cr against reductions '
             'Rs 50.71 Cr (incl. Rs 12.29 Cr write-off) took the closing gross NPA to Rs 109.77 Cr. Net-NPA-to-net-advances '
             '0.95% (FY25A 0.75%). No restructured advances; no RBI/NHB asset-quality divergence has been disclosed for any '
             'year (contrast PNB Housing).')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI HFC Directions)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [1236.67, 2294.25, 2699.49, 3195.26]
hist_t2 = [7.3, 12.8, 36.1, 15.9]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [3, 3, 3, 3]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}52-PL!{c}62', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'India Shelter discloses only the CRAR / Tier I % / Tier II % (AR2026 Note 44.02) - NO absolute Tier I / Tier II '
             '/ RWA figure is given for any year - so the entire capital base here is DERIVED (flagged). Method: Tier I Capital '
             '= regulatory net worth (accounting net worth less intangibles and net DTA); RWA = Tier I / (disclosed Tier I %); '
             'Tier II = (RWA x disclosed CRAR %) - Tier I. This self-consistently reproduces the reported CRAR (row 25). '
             'India Shelter has NEVER issued subordinated or perpetual debt - "Tier II" is purely the eligible portion of '
             'standard-asset (Stage 1+2) ECL, hence tiny (0.28% of RWA FY26A). FY27E-30E: Tier I rolls prior + PAT - Dividend '
             '(payout only ~14%, so Tier I compounds fast); Tier II a token Rs 3 Cr/yr.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [2360, 3254, 4515, 5698]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}23', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.60, 0.62, 0.64, 0.66]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'Derived RWA (see row 11 note): FY23A ~2,360 / FY24A ~3,254 / FY25A ~4,515 / FY26A ~5,698 Cr. Implied RWA / Total '
             'Assets ~0.55x (FY23A) rising to ~0.59x (FY26A) - low because affordable-housing risk weights are as low as 35% '
             '(loans <=Rs 75 L with LTV <=80%) and the book still carries a large equity-funded cash/investment cushion. '
             'FY27E-30E holds ~0.60-0.66x, drifting up as the balance sheet re-levers.')

section(ws, 20, '3. Capital Adequacy Ratios')
label(ws, 21, 'Tier I (%)')
label(ws, 22, 'Tier II (%)')
label(ws, 23, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 24, 'RBI Minimum CRAR (%)')
label(ws, 25, 'CRAR - as reported (audited disclosure)')
for c in ALLC:
    put(ws, f'{c}21', f'={c}5/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'={c}6/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}21+{c}22', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}24', 0.15, 'input', numfmt=PCTFMT)
rep_crar = [0.5272, 0.7090, 0.6059, 0.5636]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (52.72 / 70.90 / 60.59 / 56.36% FY23A-26A - row 25) is the audited disclosure; the modelled '
             'roll-forward (row 23) reproduces it by construction off the derived Tier I / Tier II / RWA build. The FY23A->FY24A '
             'jump (52.7% -> 70.9%) is the Dec-2023 IPO fresh issue (~Rs 800 Cr); the drift down since (70.9% -> 56.4%) is RWA '
             'compounding on ~25-30% loan growth against a payout of only ~18-22%. Model CRAR keeps drifting toward ~37% by FY30E '
             'as the balance sheet re-levers (borrowings/advances 0.73x -> 0.88x) - still ~2x the RBI 15% HFC minimum, so NO '
             'capital raise is required or modelled through FY30E.')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT p3/p34]')
label(ws, 29, 'CRAR - standalone (%)')
label(ws, 30, 'Net Worth - standalone (Rs Cr)')
label(ws, 31, 'Leverage (Total Assets / Net Worth, x)')
label(ws, 32, 'Total Liquidity (cash + undrawn sanctions, Rs Cr)')
put(ws, 'B29', 0.591, numfmt=PCTFMT); put(ws, 'B30', 3353.0, numfmt=NUMFMT0)
put(ws, 'B31', 3.0, numfmt=XRAT); put(ws, 'B32', 2423.0, numfmt=NUMFMT0)
note(ws, 33, 'Reference only [Q1FY27 PPT]. CRAR ticked UP sequentially (56.4% Mar-26 -> 59.1% Jun-26) on retained Q1 profit '
             'against a quieter quarter of book growth (the disbursement-recognition change). Liquidity buffer Rs 2,423 Cr '
             '(cash Rs 858 Cr + undrawn sanctions Rs 1,565 Cr); ALM positive across all buckets; avg borrowing tenure > 8 yrs.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'STANDALONE AUM BUILD (Rs Cr) + FRANCHISE METRICS')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Gross AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (off-book assigned/securitised pool + co-lending partners\' share + gross-vs-net) (Rs Cr)')
label(ws, 7, 'Gross AUM (incl. off-book & co-lending partner share)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 8568.55)
put(ws, 'B6', 2475.45)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.18, 0.16, 0.14, 0.12]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}18', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 8,568.55 Cr (BS Loans); the Rs 2,475 Cr "gap" reconciles to India '
             'Shelter\'s disclosed Gross AUM of Rs 11,044 Cr [Q1FY27 PPT p35]. This gap has GROWN steadily (Rs 751 Cr FY23A -> '
             'Rs 2,475 Cr FY26A; ~22% of Gross AUM FY26A) as Direct Assignment (Rs 1,022 Cr consideration FY26A), '
             'securitisation and co-lending (partner keeps 80%) have scaled - a genuine funding + capital-light strategy, and '
             'management guides DA to stay <= 18% of Gross AUM. FY27E-30E: on-book from the BS build; the gap modelled to keep '
             'growing 18% -> 12% (broadly with the book). This row 7 feeds the Executive Summary AUM line.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed) [Q1FY27 PPT p35]')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
label(ws, 18, 'Active Live Accounts (nos.)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb    = [3834, 4754, 5895, 7192, 8630]
disb_g  = [None, 0.24, 0.24, 0.22, 0.20]
branch  = [307, 350, 395, 440, 485]
emp     = [4800, 5450, 6150, 6900, 7650]
accts   = [138371, 172000, 213000, 260000, 313000]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, accts):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'FY26A actuals [Q1FY27 PPT p35]: disbursements Rs 3,834 Cr (+14.3% YoY - the reported number was held back by the '
             'Q4/Q1 cheque-realisation recognition change; "at clearance" it was much higher), 307 branches (15 states), '
             '4,800 employees, 138,371 live accounts, Gross AUM/branch Rs 36 Cr (vs Rs 19 Cr FY21 - the operating-leverage '
             'runway management repeatedly flags). FY27E-30E: disbursements +24% FY27E tapering to +20% (supports the '
             '25-30% AUM guidance); branch adds +43/45 per year (40-45 FY27 guidance, sustained); AUM/branch keeps climbing '
             'as the 193 branches already >3 yrs old (Rs 47 Cr AUM/branch) pull up the blended figure.')

section(ws, 23, '3. Memo: Annual History (Rs Cr) [Data Extract Section 3]')
ws['B24'] = 'FY22A'; ws['C24'] = 'FY23A'; ws['D24'] = 'FY24A'; ws['E24'] = 'FY25A'; ws['F24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24', 'E24', 'F24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'Disbursements (Rs Cr)')
label(ws, 26, 'Gross AUM (Rs Cr)')
label(ws, 27, 'Branches (nos.)')
label(ws, 28, 'PAT - standalone (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [1295, 1964, 2646, 3355, 3834]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [3073, 4360, 6227, 8535, 11044]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [130, 183, 223, 266, 307]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [128.4, 154.98, 246.87, 377.05, 505.06]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
note(ws, 30, 'Gross AUM 4-yr CAGR (FY22A-26A) ~38% (Rs 3,073 -> 11,044 Cr); growth has stayed in a tight 29-43% band through '
             'the IPO. PAT CAGR ~41% (Rs 128 -> 505 Cr), driven by book growth + steady spread + falling cost-to-income + '
             'a still-modest credit cost. AR2024 MD&A originally reported FY24 AUM as Rs 6,084 Cr; the Rs 6,227 Cr shown here '
             'is the later "Gross AUM incl. co-lending partners\' share" basis used in all subsequent decks.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - INDIA SHELTER (Rs Cr) - company investor-deck presentation basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor PPTs, "Profit & Loss Statement - Quarterly" pages [Data Extract Section 8]. The '
            'company P&L grouping here (consolidated basis through FY26; "Interest Income" = interest on loans + liquid-'
            'investment income) differs from the audited standalone P&L on the PL tab - it is carried as-disclosed for trend '
            'visibility. Q3FY26 carried a one-time new-labour-code opex charge (~Rs 4.5 Cr): reported PAT Rs 124.1 Cr, ex-'
            'impact Rs 127.6 Cr.')

qd = {
 6:  ('Interest Income (incl. liquid-investment income)', [287.7, 299.4, 311.9, 335.7, 357.1]),
 7:  ('Net Gain on Direct Assignments', [35.6, 34.6, 41.7, 34.4, 36.2]),
 8:  ('Non-Interest Income', [38.0, 35.2, 36.2, 38.2, 39.2]),
 9:  ('Total Income', [361.3, 369.2, 389.8, 408.3, 432.4]),
 10: ('Finance Cost', [106.2, 109.4, 113.3, 115.0, 120.9]),
 11: ('Net Total Income', [255.1, 259.9, 276.5, 293.3, 311.5]),
 12: ('Operating Expenses', [89.7, 92.3, 103.9, 105.4, 112.9]),
 13: ('Pre-Provisioning Operating Profit', [165.5, 167.6, 172.6, 187.9, 198.6]),
 14: ('Credit Cost', [10.2, 9.5, 12.7, 7.9, 13.4]),
 15: ('Profit Before Tax', [155.2, 158.1, 159.9, 180.0, 185.2]),
 16: ('Tax Expense', [35.8, 36.0, 35.9, 42.4, 42.2]),
 17: ('Profit After Tax', [119.4, 122.0, 124.1, 137.6, 143.0]),
 18: ('Gross Stage 3 / GNPA (%)', [0.012, 0.012, 0.015, 0.012, 0.015]),
 19: ('Net Stage 3 / NNPA (%)', [0.009, 0.009, None, 0.009, 0.012]),
 20: ('PCR - Stage 3 (%)', [0.25, 0.25, 0.25, 0.25, 0.26]),
 21: ('30+ DPD (%)', [0.045, 0.047, 0.050, 0.040, 0.052]),
 22: ('CRAR (%)', [0.584, None, None, 0.564, 0.591]),
 23: ('ROE (%, annualised)', [0.172, None, 0.176, 0.176, 0.175]),
 24: ('ROA (%, annualised)', [0.060, None, 0.059, 0.059, 0.058]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (18, 19, 20, 21, 22, 23, 24):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 48
note(ws, 26, 'The quarterly shape: PAT has compounded every quarter (Rs 119.4 -> 143.0 Cr Q1FY26 -> Q1FY27, +20% YoY) on '
             'steady ~30% NTI growth. Asset quality is the watch item - Gross Stage 3 stepped to 1.5% in Q3FY26 and again in '
             'Q1FY27, 30+ DPD to 5.2%, on self-employed seasonality; management expects a peak ~1.5% at end-Q2FY27 and '
             'improvement from Q3FY27. CRAR bottomed at 56.4% (Mar-26) then rose to 59.1% (Jun-26) on retained profit against '
             'a quiet growth quarter. Spread held 6.6% and cost of funds fell to 8.2% through the year.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'INDIA SHELTER FINANCE - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 870
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in '
            'Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically '
            'across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 30),
         14: ('Impairment (Net)', 38), 15: ('Profit Before Tax', 42),
         16: ('Tax', 49), 17: ('Profit After Tax (PAT)', 52)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income (incl. Direct-Assignment upfront)')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}20*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}34*10', 'formula')

section(ws, 19, 'Balance Sheet (Rs Mn)')
set_years(ws, 19, ALLC, YALL)
bsmap = {20: ('Equity Capital', 6), 21: ('Reserves & Other Equity', 7), 22: ('Net Worth', 8),
         23: ('Total Borrowings', 13), 24: ('Other Liabilities & Provisions', 14),
         25: ('Total Liabilities & Equity', 15),
         26: ('Investments', 19), 27: ('Advances (Net)', 18), 28: ('Fixed Assets', 20),
         29: ('Other Assets', 21), 30: ('Cash & Bank Balances', 22), 31: ('Total Assets', 23)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (22, 25, 31)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (22, 25, 31)))

section(ws, 33, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 33, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 27, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 46, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 46, ALLC, YALL)
for r in [22, 23, 27, 31]:
    put(ws, f'A{r + 25}', ws[f'A{r}'].value); ws[f'A{r + 25}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 25}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 58, 'Asset Quality')
set_years(ws, 58, ALLC, YALL)
label(ws, 59, 'Gross Stage 3 / GNPA (%)')
label(ws, 60, 'Net Stage 3 / NNPA (%)')
label(ws, 61, 'Provision Coverage Ratio, PCR (%)')
label(ws, 62, 'Stage-3 ECL Provision (Rs Mn)')
label(ws, 63, 'Credit Cost (%, of avg Gross Advances)')
for c in ALLC:
    put(ws, f'{c}59', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f"=+'Asset Quality'!{c}7", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}61', f"=+'Asset Quality'!{c}9", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f"=+'Asset Quality'!{c}10*10", 'formula')
    put(ws, f'{c}63', f"=+'Asset Quality'!{c}17", 'formula', numfmt=PCTFMT)

section(ws, 65, 'Yields / Costs / Margins')
set_years(ws, 65, ALLC, YALL)
label(ws, 66, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 67, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 68, 'Spread (%) = Yield - Cost of Funds')
label(ws, 69, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 70, 'NTI / Average Total Assets (%) - cf. company-quoted NIM (on a smaller base)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}54", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}55", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}69', f'=IFERROR({c}9/(BS!{c}25*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}17/(BS!{c}31),"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}25,BS!{c}25)*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}17/(AVERAGE(BS!{p}31,BS!{c}31)),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 74, 'Interest Income / Total Income (%)')
label(ws, 75, 'Direct-Assignment Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+PL!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR(PL!{c}16*10/{c}11,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'={c}23/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}77', f'={c}31/{c}22', 'formula', numfmt=XRAT)

section(ws, 79, 'Capital Adequacy')
set_years(ws, 79, ALLC, YALL)
label(ws, 80, 'CRAR (%)')
label(ws, 81, 'Tier I (%)')
label(ws, 82, 'RWA / Total Assets (x)')
for c in ALLC:
    put(ws, f'{c}80', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=XRAT)

section(ws, 84, 'Valuation Table')
set_years(ws, 84, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 5)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (Rs)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (Rs)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}67', 'formula')
    put(ws, f'{c}88', f'=IFERROR({c}87/{p}87-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'=IF(ISNUMBER($B$3),$B$3/{c}87,"n.m.")', 'formula')
    put(ws, f'{c}90', f'={c}22/{c}86', 'formula')
    put(ws, f'{c}91', f'=IF(ISNUMBER($B$3),$B$3/{c}90,"n.m.")', 'formula')
    put(ws, f'{c}92', f"=({c}22-'Asset Quality'!{c}11*10)/{c}86", 'formula')
    put(ws, f'{c}93', f'=IF(ISNUMBER($B$3),$B$3/{c}92,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}94', f'={c}17/{c}31', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}95', f'={c}17/{c}22', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}94', f'={c}17/AVERAGE({p}31,{c}31)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}95', f'={c}17/AVERAGE({p}22,{c}22)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}96', f'=+PL!{c}61', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (not a filed source). Enter a live quote for PE / P-BV / P-ABV / '
             'Dividend-Yield. Book Value per Share ties to the AR MD&A "Key Ratios" (Rs 142.7 / 215.3 / 251.1 / 294.1 '
             'FY23A-26A). EPS ties as-reported (Rs 17.72* / 26.24 / 35.10 / 46.63; *FY23A restated for the FY24 FV Rs 10 -> '
             'Rs 5 sub-division). ROAE ties reasonably to the company-reported ROE (13.4% -> 17.0% FY23A-26A).')

section(ws, 101, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 101, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 102), ('Less: Cost of Funds (Finance Costs)', 103),
               ('Net Interest Margin', 104), ('Add: Non-Interest & Other Income', 105),
               ('Less: Operating Expenses', 106), ('Less: Impairment / Credit Cost', 107),
               ('PBT Margin', 108), ('Less: Tax', 109),
               ('ROAA', 110), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 111),
               ('ROAE (%) = ROAA x Leverage', 112)]:
    label(ws, r, lab, bold=(r == 112))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}31,{c}31)' if c != 'B' else f'{c}31'
    basenw = f'AVERAGE({p}22,{c}22)' if c != 'B' else f'{c}22'
    put(ws, f'{c}102', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}104', f'={c}102-{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}105', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}106', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}108', f'={c}104+{c}105-{c}106-{c}107', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}108-{c}109', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}112', f'={c}110*{c}111', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA of ~4-5% and ROAE of ~13-17% (FY23A-26A) are exceptionally '
              'high for a lender - the product of a ~6% spread on a ~15% gross yield, a falling cost-to-income, a low credit '
              'cost AND an equity-heavy (low-leverage ~3x) post-IPO balance sheet. As the balance sheet re-levers over the '
              'forecast (leverage 3x -> ~5x) ROAE rises toward ~19-20% even as ROAA eases slightly. FY23A (col B) uses '
              'closing balances only (no FY22A average base on this tab).')

section(ws, 116, 'Reference - FY27 Guidance & Strategy (Q1FY27 earnings call, 07-Aug-2026)')
label(ws, 117, 'Loan / AUM Growth')
label(ws, 118, 'Spread')
label(ws, 119, 'Credit Cost')
label(ws, 120, 'Distribution')
label(ws, 121, 'Asset Quality')
label(ws, 122, 'Capital')
ref = {
 117: 'FY27 guidance ~25-30% AUM growth ("if we deliver >20% disbursement growth we easily maintain 25-30% AUM growth"). '
      'FY26A Gross AUM +29.4% to Rs 11,044 Cr; Q1FY27 +24% YoY (held back by the cheque-realisation recognition change). '
      'July-26 disbursement ~Rs 400 Cr on the new basis.',
 118: 'Maintain spreads > 6% in the medium term (FY26A 6.6%; incremental spread > portfolio spread). Portfolio yield 14.8%, '
      'cost of borrowing 8.2% (marginal 7.9%) at Jun-26. NHB share 16% (+230 bps YoY), avg borrowing tenure > 8 yrs.',
 119: 'FY27 guidance ~40-50 bps (FY26A ~52 bps; company "credit cost / avg total assets" 0.5%). PCR - Stage 3 stable ~26%.',
 120: '~40-45 branch additions in FY27 (307 -> ~350), mostly landing Q2-Q3. AI being institutionalised across Business, '
      'Credit, Collections, Ops, Compliance & Marketing; 94% digital collections, 99% e-signing.',
 121: 'Gross Stage 3 1.5% at Q1FY27 (up 30 bps on self-employed seasonality); 30+ DPD 5.2%. Management expects Stage 3 to '
      'stabilise ~1.5% at end-Q2FY27 and improvement from Q3FY27 onwards.',
 122: 'CRAR 59.1% at Q1FY27 (56.4% FY26A) vs 15% RBI minimum - no equity raise contemplated. Leverage ~3.0x, being worked '
      'toward peer levels over time. Liquidity buffer Rs 2,423 Cr; ALM positive across all buckets.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 46
note(ws, 124, 'The FY27E-30E drivers in this model are calibrated to this Q1FY27 call guidance plus India Shelter\'s FY23A-26A '
              'ratio history. Model FY27E output (see Executive Summary): Loans growth 27%, blended yield ~15.7%, implied spread '
              '~7.7% (model basis) / >6% (company end-of-period basis), credit cost ~50 bps, Cost/Income ~35.5%, RoA ~5.6%, '
              'ROE ~17.6%, EPS ~Rs 56; CRAR eases to ~51% (FY27E) and ~37% (FY30E) as the balance sheet re-levers.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'INDIA SHELTER FINANCE CORPORATION LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for India Shelter Finance Corporation Ltd '
            '(NSE: INDIASHLTR / BSE: 544044; promoters WestBridge Capital 46.1% + Nexus Venture Partners 10.5%), mirroring '
            'the structure and methodology of the companion Northern Arc, Manappuram, Sundaram Finance, Muthoot Finance, '
            'Bajaj Finance, Cholamandalam and PNB Housing Finance models. Built from the FY2022-FY2026 Annual Reports '
            '(standalone Ind-AS + RBI/NHB disclosure notes), the Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings-call '
            'transcript - all local source PDFs. See INDIASHLTR_Financial_Data_Extract.md for full sourcing. India Shelter '
            'reports natively in Rs LACS; every tab here is Rs Crore (Ratios tab: Rs Million) after a /100 restatement. '
            'STANDALONE is the sole basis - the one subsidiary is a dormant shell in voluntary liquidation. FY27E-30E '
            'drivers are calibrated to the explicit Q1FY27 FY27 guidance + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 PPT / call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 46
guid = {
 7:  ('Business', 'Affordable NBFC-Housing Finance Company (RBI-regulated). 307 branches across 15 states, Tier II/III focus. '
      'Book ~57% Home Loans / ~43% LAP; ~78% self-employed / informal-income borrowers; average ticket size ~Rs 10 Lacs; '
      'sanctioned LTV ~52%. ~99% in-house sourcing; 94% digital collections. Founded 2010; IPO Dec-2023.'),
 8:  ('Credit Rating', 'AA- (Stable) - CARE / ICRA / India Ratings (India Ratings upgraded to AA- in 2024; a multi-year '
      'ratings-upgrade path from BBB- in 2013).'),
 9:  ('AUM', 'Gross AUM Rs 11,044 Cr FY26A (+29.4% YoY; incl. co-lending partners\' share); on-book net advances Rs 8,569 Cr. '
      'FY22A-26A AUM CAGR ~38%. Management guides FY27 AUM growth 25-30%.'),
 10: ('Q1FY27 momentum', 'Standalone-basis PAT Rs 143 Cr (+20% YoY); Gross AUM Rs 11,284 Cr (+24% YoY, held back by a one-time '
      'switch to booking disbursements on cheque realisation - no P&L impact); CRAR up to 59.1%; ROE 17.5%; spread 6.6%. '
      'Gross Stage 3 up to 1.5% / 30+ DPD 5.2% on self-employed seasonality.'),
 11: ('Asset Quality', 'Gross Stage 3 1.2% / Net Stage 3 0.9% Mar-26 (1.0%/0.75% Mar-25; peak 2.1% FY22A). PCR - Stage 3 ~25% '
      '(low by design - 100% mortgage-secured, LTV 52%). Credit cost ~52 bps FY26A. No restructured book; no RBI/NHB '
      'divergence disclosed.'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 505 Cr (+33.9% YoY); company NIM/ATA 12.5%; RoA 5.8%; ROE 17.0%; '
      'Cost-to-Income 36.1% (has fallen every year from 45.7% FY23A on branch-vintage operating leverage). Spread 6.6% (widening).'),
 13: ('Capital', 'Standalone CRAR 56.4% Mar-26 (Tier I 56.1%) vs 15% RBI minimum - down from the post-IPO peak of 70.9% (FY24A) '
      'as RWA compounds on 25-30% growth against a ~14% payout. NO subordinated / perpetual debt ever. No equity raise '
      'contemplated - CRAR still ~37% at FY30E on this model even after the re-levering.'),
 14: ('Dividend', 'Maiden dividend Rs 5.00 / share FOR FY25 (100% of FV, ~14% payout); FY26 final dividend Rs 10.00 / share '
      '(200% of FV, 22% payout ratio) - AR2026 Directors\' Report. Nil FY23A-24A. A deliberate low-payout, capital-retention '
      'stance despite the very high CRAR.'),
 15: ('Group', 'One wholly-owned subsidiary, India Shelter Capital Finance Ltd - never commenced business, under voluntary '
      'liquidation (IBC) from 16-Dec-2025. Consolidated ~ standalone. Modelled standalone only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 23), 20: ('PPOP (Rs Cr)', 'PL', 34),
          21: ('PAT (Rs Cr)', 'PL', 52),
          22: ('Net Worth (Rs Cr)', 'BS', 8), 23: ('Total Assets (Rs Cr)', 'BS', 23),
          24: ('Net Advances (Rs Cr)', 'BS', 18)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Gross AUM (Rs Cr)')
label(ws, 26, 'ROAE / ROE (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NTI / Average Total Assets (%)')
label(ws, 29, 'Gross Stage 3 / GNPA (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [4360, 6227, 8535]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}26', f'=+Ratios!{c}95', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}94', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}70', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}87', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), '
      'Du Pont, FY27 guidance reference block.'),
 35: ('Segment Profile', 'India Shelter discloses NO Ind AS 108 segments - product mix (HL/LAP, self-employed) memo, blended-yield '
      'build and two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E), '
      'company operating-parameter table.'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited (every line + subtotals hardcoded, computed-vs-reported memo rows) + '
      'FY27E-30E forecast; dividend & per-share blocks.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + borrowing-mix / '
      'IPO / market-reference memos. Ties line-for-line to the AR2026 MD&A summary.'),
 38: ('Disbursement-AUM', 'Gross AUM build (on-book + off-book/co-lending gap), franchise & volume metrics, annual history.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 India Shelter quarterly trend, company investor-deck presentation basis (consolidated through FY26).'),
 40: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; full FY24A-26A Ind-AS Stage 1/2/3 table; NPA movement memo.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - ALL absolute figures are DERIVED (only percentages are '
      'disclosed) via a Tier-I-approx-regulatory-net-worth method that reproduces the disclosed CRAR% - flagged throughout.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every P&L line AND '
             'subtotal, restated from Rs Lacs); every BS column ties to reported Total Assets to the rupee and to the AR2026 '
             'MD&A summary; BS CHECK = 0.00 for all forecast years. Every FY27E-FY30E driver is calibrated to the explicit '
             'Q1FY27 FY27 guidance (25-30% AUM growth, >6% spread, 40-50 bps credit cost, 40-45 branch adds) and India '
             'Shelter\'s own FY23A-26A ratio history. KEY JUDGEMENT FLAGS: (1) Capital Adequacy Tier I / Tier II / RWA are '
             'DERIVED for EVERY year - India Shelter discloses only the CRAR / Tier I % / Tier II %, never an absolute Rs figure '
             '- via Tier I approx regulatory net worth; the build self-consistently reproduces the reported CRAR but the '
             'absolute capital/RWA levels are estimates. (2) The balance sheet is DELIBERATELY re-levered in the forecast '
             '(borrowings/advances 0.73x -> 0.88x, leverage ~3x -> ~5x) - this is a modelling judgement; if management keeps '
             'the equity-heavy post-IPO structure, forecast ROE would be ~200-300 bps lower and CRAR higher. (3) The Direct-'
             'Assignment upfront gain (row 16 on PL) is a volatile, policy-sensitive line (+49% FY26A) modelled at a smoothed '
             '12-14% growth - a real swing factor for PAT. (4) Asset quality is on a rising trend (Gross Stage 3 1.0% -> 1.2% '
             'FY26A, 1.5% Q1FY27; 30+ DPD to 5.2%) in a self-employed book through a soft patch for the segment - the forecast '
             'assumes management\'s "peak Q2FY27, improve from Q3FY27" plays out; a worse outcome hits FY27E-28E credit cost. '
             '(5) The investor-deck P&L is CONSOLIDATED and regroups fee expense - it will not foot exactly to this model\'s '
             'standalone PL tab (FY26 PAT Rs 503.1 Cr deck vs Rs 505.06 Cr standalone). (6) Dividends: FY25 maiden Rs 5.00/sh, '
             'FY26 final Rs 10.00/sh (22% payout); FY27E-30E DPS Rs 10 -> 16 holds payout ~18-22% - a judgement, not guided. '
             'Open once in real Excel to confirm a clean recalculation before external use.')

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
