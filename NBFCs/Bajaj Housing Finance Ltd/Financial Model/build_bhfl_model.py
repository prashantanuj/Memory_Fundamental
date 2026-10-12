# -*- coding: utf-8 -*-
"""
Builds "Bajaj Housing Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Bajaj
Finance, Aadhar Housing Finance, India Shelter and PNB Housing models (9 tabs:
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly,
Asset Quality, Capital Adequacy), adapted to Bajaj Housing Finance Ltd's actual
STANDALONE disclosure set.

BHFL = the listed housing-finance subsidiary of Bajaj Finance Ltd (BFL holds
86.70% at Mar-2026). RBI-registered HFC, classified NBFC-Upper Layer, NON-deposit
taking. Single Ind AS 108 operating segment ("financing"), single geographical
segment (domestic). BHFL has NO subsidiaries of its own, so STANDALONE IS THE
WHOLE ENTITY - there is no consolidated BHFL.

Real data: BHFL_Financial_Data_Extract.md (this folder), sourced from the
FY2022-FY2026 Annual Reports (standalone Ind-AS statements + RBI/NHB notes), the
Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings call - all local source PDFs.

BHFL reports natively in Rs CRORE (no restatement). All tabs are Rs Crore EXCEPT
'Ratios' which is Rs Million (= Cr x 10).

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven);
FY22A opening balances also hardcoded for the FY23A averages.  The script rebuilds
the ENTIRE workbook from scratch on every run; a live CMP typed into Ratios!B3 is
read back and carried forward automatically.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md for full sourcing):
 * FV Rs 10, NO split / NO bonus ever.  Period-end shares = Equity share capital / 10.
 * DIVIDEND = NIL for every year FY22A-FY26A ("Board has not recommended any
   dividend for FY2026" - AR2026 p128).  Modelled DPS = 0 throughout.
 * Exceptional item: FY26A Rs 13.14 Cr New-Labour-Codes gratuity past-service cost
   (Ind AS 19), below a PBT-before-exceptional subtotal.  Forecast = 0.
 * "NTI" = Total Income - Finance Costs.  Opex INCLUDES the Fees & Commission
   Expense line.  PPOP = NTI - Opex ; PBT-bx = PPOP - Impairment.
 * NON-deposit-taking: funding is Debt Securities (NCD + CP) + Borrowings-other
   (bank term loans + NHB refinance + WCDL/CC + securitisation).  NO retail
   deposits, NO subordinated / Tier-II debt, NO ECB, NO perpetual debt.  The
   "Deposits" BS line is inter-corporate deposits only (Rs 47 Cr FY26A).
 * Capital Adequacy: EVERY figure (Tier I / Tier II / RWA, Rs Cr) is DISCLOSED for
   FY23A-FY26A (AR2026 note 48 p245; AR2024 note 45 p165) - nothing derived.
 * Single Ind AS 108 segment -> Segment Profile tab is a blended-yield build + a
   two-instrument (Debt Securities / Borrowings-other) cost-of-funds build,
   calibrated to ~100% of the audited P&L for FY23A-FY26A.
 * FY27E-30E drivers calibrated to the explicit Q1FY27 FY27 management assessment:
   AUM growth 21-23%, NIM moderation 20-25 bps, opex/NTI 19-20%, GNPA 30-35 bps,
   credit cost 10-15 bps, PCR 50-60%, RoA 2.1-2.3%, leverage 5.8-6.3x, RoE 12-13%.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Bajaj Housing Finance - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 64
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
note(ws, 2, 'Standalone audited Ind-AS (BHFL reports in Rs Crore - no restatement). FY25A/FY26A from AR2026 p192-193; '
            'FY23A/FY24A from AR2024 p119-120; FY22A (for averages) from AR2023 p80-81. Every revenue/expense LINE ITEM '
            'is a hardcoded audited figure; NTI, PPOP, PBT-before-exceptional, PBT, tax and PAT are computed and '
            'cross-checked against the reported / investor-deck subtotals (memo rows). "NTI" (Net Total Income) = Total '
            'Income - Finance Costs (company definition). BHFL\'s "Operating Expenses" INCLUDE the Fees & Commission '
            'Expense line. PPOP = NTI - Opex; PBT-bx = PPOP - Impairment. FY25A/FY26A model NTI/PPOP tie to the deck to '
            '<1 Cr; FY23A/FY24A run ~0.4-0.6% above the deck (AR2024 is on the OLD presentation basis - recoveries on '
            'written-off loans were reclassified from Other Operating Income to Impairment "across all periods" in AR2026, '
            'Rs 13.46 Cr FY26 / Rs 21.63 Cr FY25) - flagged on the memo rows.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (on loans + investments + deposits, EIR basis)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fee & Commission Income (distribution + service/admin + foreclosure)')
label(ws, 14, 'Fee & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (FVTPL / FVOCI treasury)')
label(ws, 16, 'Sale of Services (assigned-portfolio servicing fee)')
label(ws, 17, 'Sale of Services Growth (%, YoY) - drives row 16')
label(ws, 18, 'Income on Derecognised (Assigned) Loans (upfront on direct assignment)')
label(ws, 19, 'Income on Derecognised Loans Growth (%, YoY) - drives row 18')
label(ws, 20, 'Other Operating Income + Other Income')
label(ws, 21, 'Other Operating + Other Income (%, of PRIOR-period Total Assets) - drives row 20')
label(ws, 22, 'Total Non-Interest & Other Income', bold=True)
label(ws, 23, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 25, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 26, 'Net Total Income Growth (%, YoY)')

section(ws, 27, '3. Operating Expenses (incl. Fees & Commission Expense - BHFL convention)')
label(ws, 28, 'Employee Benefits Expense')
label(ws, 29, 'Depreciation & Amortisation')
label(ws, 30, 'Other Expenses')
label(ws, 31, 'Fees & Commission Expense (loan-portfolio-mgmt / credit-guarantee)')
label(ws, 32, 'Total Operating Expenditure', bold=True)
label(ws, 33, 'Operating Expenditure Growth (%, YoY)')
label(ws, 34, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 36, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 37, 'Memo: PPOP as presented in company deck / 9-yr snapshot')
label(ws, 38, 'PPOP Growth (%, YoY)')

label(ws, 40, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 41, 'Impairment Growth (%, YoY)')
label(ws, 42, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 44, 'Profit Before Tax & Exceptional Item (PBT-bx = PPOP - Impairment)', bold=True)
label(ws, 45, 'PBT-before-exceptional Growth (%, YoY)')

section(ws, 46, 'Exceptional Items')
label(ws, 47, 'Exceptional Item (expense) - FY26A New Labour Codes gratuity past-service cost')
label(ws, 48, 'Profit Before Tax (PBT = PBT-bx - Exceptional Item)', bold=True)
label(ws, 49, 'Memo: Profit Before Tax as reported (audited)')
label(ws, 50, 'PBT Growth (%, YoY)')

section(ws, 51, 'Tax')
label(ws, 52, 'Current Tax')
label(ws, 53, 'Deferred Tax charge / (credit)')
label(ws, 54, 'Tax adjustment of earlier years')
label(ws, 55, 'Total Tax Expense', bold=True)
label(ws, 56, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 58, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 59, 'Memo: Profit After Tax as reported (audited)')
label(ws, 60, 'PAT Growth (%, YoY)')

section(ws, 61, 'Memo: Other Comprehensive Income')
label(ws, 62, 'Other Comprehensive Income (net of tax)')
label(ws, 63, 'Total Comprehensive Income', bold=True)

section(ws, 65, 'Dividend')
label(ws, 66, 'Dividend Per Share (Rs, FV Rs 10)')
label(ws, 67, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 68, 'Payout Ratio (%, of PAT)')

section(ws, 70, 'Per-Share Data (linked from BS)')
label(ws, 71, 'Period-end Shares Outstanding (Cr, FV Rs 10)')
label(ws, 72, 'EPS (Rs) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 73, 'EPS as reported - basic (Rs)')
label(ws, 74, 'Memo: EPS = PAT / period-end shares (all years)')

# ---- historical actuals (Rs Cr, audited standalone; FY23A-FY26A) ----
hist_ii    = [5269.24, 7202.36, 8986.15, 10511.61]
hist_fc    = [3211.32, 4692.61, 5979.26, 6759.39]
hist_fee   = [86.22, 138.23, 201.18, 297.11]
hist_fv    = [112.04, 133.20, 164.26, 86.33]
hist_ssvc  = [50.29, 52.48, 32.84, 20.57]
hist_der   = [134.80, 53.08, 143.73, 195.35]
hist_ooi   = [12.85, 38.36, 26.17, 39.32]      # other operating income + other income
hist_emp   = [435.14, 465.63, 483.63, 559.21]
hist_dep   = [33.40, 39.60, 41.15, 47.33]
hist_oe    = [147.99, 185.96, 209.68, 247.43]
hist_fce   = [14.03, 11.71, 11.93, 13.09]      # fees & commission expense (part of Opex)
hist_ppop_deck = [2444.0, 2909.0, 3575.0, 4391.0]
hist_imp   = [123.50, 60.88, 58.45, 190.68]
hist_excp  = [0.00, 0.00, 0.00, 13.14]
hist_ct    = [399.80, 509.00, 619.53, 767.95]
hist_dt    = [42.46, -78.90, 13.16, -8.27]
hist_tadj  = [0.00, 0.00, -25.36, 0.00]
hist_pbt_rep = [1700.06, 2161.32, 2770.23, 3320.02]
hist_pat   = [1257.80, 1731.22, 2162.90, 2560.34]
hist_oci   = [4.15, -0.91, 11.09, -19.22]
hist_dps   = [0.0, 0.0, 0.0, 0.0]
hist_eps_rep = [1.88, 2.58, 2.67, 3.07]
for c, v in zip(HIST, hist_ii):   put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):  put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fv):   put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_ssvc): put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_der):  put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_ooi):  put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_emp):  put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_dep):  put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_oe):   put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_fce):  put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_ppop_deck): put(ws, f'{c}37', v, 'formula')
for c, v in zip(HIST, hist_imp):  put(ws, f'{c}40', v)
for c, v in zip(HIST, hist_excp): put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}49', v, 'formula')
for c, v in zip(HIST, hist_ct):   put(ws, f'{c}52', v)
for c, v in zip(HIST, hist_dt):   put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_tadj): put(ws, f'{c}54', v)
for c, v in zip(HIST, hist_pat):  put(ws, f'{c}59', v, 'formula')
for c, v in zip(HIST, hist_oci):  put(ws, f'{c}62', v)
for c, v in zip(HIST, hist_dps):  put(ws, f'{c}66', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}73', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}22', f'={c}13+{c}15+{c}16+{c}18+{c}20', 'formula', bold=True)
    put(ws, f'{c}25', f'={c}9+{c}22', 'formula', bold=True)
    put(ws, f'{c}32', f'={c}28+{c}29+{c}30+{c}31', 'formula', bold=True)
    put(ws, f'{c}34', f'=IFERROR({c}32/{c}25,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'={c}25-{c}32', 'formula', bold=True)
    put(ws, f'{c}42', f"=IFERROR({c}40/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'={c}36-{c}40', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}44-{c}47', 'formula', bold=True)
    put(ws, f'{c}55', f'={c}52+{c}53+{c}54', 'formula', bold=True)
    put(ws, f'{c}56', f'=IFERROR({c}55/{c}48,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}58', f'={c}48-{c}55', 'formula', bold=True)
    put(ws, f'{c}63', f'={c}58+{c}62', 'formula', bold=True)
    put(ws, f'{c}67', f'={c}66*BS!{c}10', 'formula')
    put(ws, f'{c}68', f'=IFERROR({c}67/{c}58,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}74', f'={c}58/{c}71', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'=IFERROR({c}22/{p}22-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=IFERROR({c}25/{p}25-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}32/{p}32-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR({c}36/{p}36-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f'=IFERROR({c}40/{p}40-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f'=IFERROR({c}44/{p}44-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}50', f'=IFERROR({c}48/{p}48-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f'=IFERROR({c}58/{p}58-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/{p}16-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'=IFERROR({c}18/{p}18-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}72', f'=+{c}73', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}72', f'={c}58/{c}71', 'formula', bold=True)

note(ws, 75, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) come from '
             'the Segment Profile blended-yield build and two-instrument cost-of-funds build (Sections 2 & 3 there), '
             'calibrated so model = audited to 100.0% for FY23A-FY26A. Fee income, Sale-of-services and Income-on-'
             'derecognised-loans grow off the assumption rows below. Net gain on FV changes held near-flat in absolute '
             '(small, volatile treasury line). Other operating + other income ~0.03% of prior assets (negligible). Opex '
             'is driven off a target Cost-to-NTI ratio (employee / depreciation / fees-&-commission-expense grow at fixed '
             'rates, Other Expenses is the residual to the target). Credit cost (row 40) is driven off Asset Quality at '
             'the guided-normalised rate. Exceptional item = 0 in the forecast. Effective tax ~22.9-23.0% (below the '
             '25.168% statutory rate on the s.36(1)(viii) NHB special-reserve deduction). DIVIDEND = 0 every year - BHFL '
             'has never declared one.')

section(ws, 77, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 78, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 79, 'Income on Derecognised (Assigned) Loans Growth (%, YoY)')
label(ws, 80, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 81, 'Sale of Services Growth (%, YoY)')
label(ws, 82, 'Other Operating + Other Income (%, of PRIOR-period Total Assets)')
label(ws, 83, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 84, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 85, 'Effective Tax Rate (%, of PBT)')
label(ws, 86, 'Dividend Per Share (Rs)')
fee_g    = [0.20, 0.16, 0.14, 0.12]
der_g    = [0.12, 0.10, 0.10, 0.10]
fv_abs   = [90.0, 95.0, 100.0, 105.0]
ssvc_g   = [0.05, 0.05, 0.05, 0.05]
oi_r     = [0.0003, 0.0003, 0.0003, 0.0003]
cti_tgt  = [0.1960, 0.1940, 0.1920, 0.1910]
cc_rate  = [0.0016, 0.0016, 0.0017, 0.0018]
tax_rate = [0.2290, 0.2300, 0.2300, 0.2300]
dps_fcst = [0.00, 0.00, 0.00, 0.00]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, der_g):    put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}80', v, numfmt=NUMFMT)
for c, v in zip(FCST, ssvc_g):   put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}86', v, numfmt=NUMFMT)
note(ws, 88, 'FY27E-30E drivers calibrated to BHFL\'s FY23A-26A ratio history and the explicit Q1FY27 FY27 management '
             'assessment (PPT p42-43): AUM growth 21-23%, NIM moderation 20-25 bps, opex/NTI 19-20%, GNPA 30-35 bps, '
             'credit cost 10-15 bps, PCR 50-60%, RoA 2.1-2.3%, leverage 5.8-6.3x, RoE 12-13%. Fee-income growth 20%->12% '
             '(FY26A +47.7% off a big distribution / insurance cross-sell build). Income on derecognised loans 12%->10% '
             '(volatile line; capped by the HFC Principal Business Criteria that limits how much can be assigned off-'
             'book). Sale of services +5% (a shrinking assigned-portfolio servicing fee). Cost-to-NTI 19.8%->19.2% '
             '(FY26A 19.7%; guidance 19-20%). Credit cost 16-18 bps (a touch above the 10-15 bps guidance as the book '
             'seasons and the Sambhav near-prime mix grows). Tax ~23% (FY26A 22.9%). DPS Rs 0 - BHFL has NEVER paid a '
             'dividend; a nil payout is the single biggest reason net worth / Tier I / CRAR compound at the full '
             'retained-earnings rate in the forecast (and, mirror-image, why RoE stays stuck ~12-13% despite ~2.3% RoA).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS (Rs Crore). FY25A/FY26A from AR2026 p190-191; FY23A/FY24A from AR2024 p117-118; '
            'FY22A opening (for FY23A averages) from AR2023 p78-79. Every historical column ties EXACTLY to reported '
            'Total Assets. FY27E-FY30E: Cash & Cash Equivalents (row 24) is the deliberate balancing item - CHECK '
            '(row 30) = exactly 0.00 every forecast year. BHFL is NON-deposit-taking (the "Deposits" line is inter-'
            'corporate deposits only, Rs 47 Cr FY26A) and carries NO subordinated / Tier-II debt, NO ECB and NO '
            'perpetual debt - funding is Debt Securities (NCD ~44% + CP ~5% of borrowings) + Borrowings-other (bank '
            'term loans ~41% + NHB refinance ~10% + WCDL/CC + securitisation).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (NCD + Commercial Paper)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + NHB refinance + WCDL/CC + securitisation)')
label(ws, 13, 'Deposits (inter-corporate deposits only - BHFL is NON-deposit-taking)')
label(ws, 14, 'Subordinated Liabilities (BHFL has NONE - kept for structural parity)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (payables + derivative liab + other fin. liab + provisions + tax + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [6712.16, 6712.16, 8328.15, 8328.66]
hist_oe_ = [3791.03, 5521.34, 11618.65, 14194.13]
hist_ds  = [19914.92, 26645.33, 39765.70, 51014.71]
hist_bo  = [33654.70, 42299.73, 42268.61, 52642.08]
hist_dep_bs = [175.77, 184.26, 37.61, 47.20]
hist_sub = [0.0, 0.0, 0.0, 0.0]
hist_olp = [405.56, 464.27, 790.03, 920.27]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_dep_bs): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$52', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments (Govt securities + SDL + T-bill + MF; SLR/LCR liquidity book)')
label(ws, 22, 'Fixed Assets (PP&E + intangibles + intangibles under development)')
label(ws, 23, 'Other Assets (bank bal. other, derivative MTM, receivables, other fin., tax, other non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [62113.89, 79300.75, 99512.86, 123745.05]
hist_inv  = [2000.91, 1938.57, 2533.32, 2502.21]
hist_fa   = [113.30, 123.73, 141.09, 154.22]
hist_oa   = [332.16, 400.18, 559.85, 583.77]
hist_cash = [93.88, 63.86, 61.63, 161.80]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}24', v)
for c in ALLC:
    put(ws, f'{c}25', f'=SUM({c}20:{c}24)', 'formula', bold=True)

label(ws, 27, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 28, 'Memo: reported Total Assets (audited) - historical tie')
label(ws, 30, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
rep_ta = [64654.14, 81827.09, 102808.75, 127147.05]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY22A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Fixed Assets" '
             '(row 22) = PP&E + other intangibles + intangibles under development. "Other Assets" (row 23) bundles bank-'
             'balances-other-than-cash, the derivative MTM asset (nil FY26A; the Rs 3,500 Cr notional INR interest-rate '
             'swap hedging fixed-rate NCDs was a Rs 61.58 Cr LIABILITY at Mar-26, in row 16), receivables, other '
             'financial assets (incl. interest-only-strip receivable Rs 350 Cr FY26A), current-tax assets, deferred-tax '
             'assets and other non-financial assets. FY25A "Other Liabilities" was elevated on a Rs 318.87 Cr "payable to '
             'assignment partners" (Rs 166.91 Cr FY26A). FY27E-30E: Cash & Cash Equivalents is the balancing plug; '
             'CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Borrowing Mix (%, period-end) - Jun-26 / Mar-24 / Mar-22 [Q1FY27 PPT p27]')
label(ws, 34, 'Bank Borrowings %')
label(ws, 35, 'NCD %')
label(ws, 36, 'Commercial Paper %')
label(ws, 37, 'NHB Refinance %')
label(ws, 38, 'Inter-Corporate Deposits %')
put(ws, 'E34', 0.383, numfmt=PCTFMT); put(ws, 'E35', 0.465, numfmt=PCTFMT)
put(ws, 'E36', 0.053, numfmt=PCTFMT); put(ws, 'E37', 0.098, numfmt=PCTFMT); put(ws, 'E38', 0.001, numfmt=PCTFMT)
put(ws, 'C34', 0.513, numfmt=PCTFMT); put(ws, 'C35', 0.347, numfmt=PCTFMT)
put(ws, 'C36', 0.038, numfmt=PCTFMT); put(ws, 'C37', 0.099, numfmt=PCTFMT); put(ws, 'C38', 0.003, numfmt=PCTFMT)
put(ws, 'B34', 0.590, numfmt=PCTFMT); put(ws, 'B35', 0.301, numfmt=PCTFMT)
put(ws, 'B36', 0.096, numfmt=PCTFMT); put(ws, 'B37', 0.000, numfmt=PCTFMT); put(ws, 'B38', 0.012, numfmt=PCTFMT)
note(ws, 39, 'Borrowing mix at Jun-26 [Q1FY27 PPT p27]: Bank Borrowings 38.3% : NCD 46.5% : CP 5.3% : NHB 9.8% : ICD ~0% '
             '(vs Mar-24: Banks 51.3 / NCD 34.7 / CP 3.8 / NHB 9.9; vs Mar-22: Banks 59.0 / NCD 30.1 / CP 9.6 / NHB 0.0). '
             'NCD share has risen steadily, bank share fallen; NHB refinance ramped from zero pre-FY24 to ~10% (fresh '
             'draws Rs 3,789 Cr FY26A at ~5.25-8.45%). 18 bank relationships. The instrument cost-of-funds build (Segment '
             'Profile Section 3) works off the two-bucket Debt-Securities / Borrowings-other split on BS rows 11-14. '
             'Highest possible domestic ratings: CRISIL AAA/Stable & IND AAA/Stable (long-term), CRISIL A1+ & IND A1+ '
             '(short-term).')

section(ws, 41, 'Memo: Market Reference')
label(ws, 42, 'BSE / NSE Scrip Code')
label(ws, 43, 'FV per share (Rs)')
label(ws, 44, 'Promoter / Holding Company')
label(ws, 45, 'Regulator')
label(ws, 46, 'Credit Rating')
ws['E42'] = 'BSE 544252 / NSE BAJAJHFL'; ws['E42'].font = f_input()
ws['E43'] = 'Rs 10'; ws['E43'].font = f_input()
ws['E44'] = 'Bajaj Finance Ltd - 86.70% (Mar-2026; was 88.75% post-IPO). BFL is a subsidiary of Bajaj Finserv Ltd.'; ws['E44'].font = f_input()
ws['E45'] = 'Reserve Bank of India (HFC; RBI Scale-Based Regulation - NBFC-Upper Layer); NHB-registered since Sep-2015'; ws['E45'].font = f_input()
ws['E46'] = 'CRISIL AAA/Stable & India Ratings IND AAA/Stable (LT); CRISIL A1+ & IND A1+ (ST)'; ws['E46'].font = f_input()
note(ws, 47, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); '
             'enter a live quote for P/E, P/BV, P/ABV and dividend yield. IPO 16-Sep-2024: fresh issue 50,85,71,428 '
             'shares at Rs 70 (Rs 3,560 Cr; Rs 508.57 Cr to capital + Rs 3,051.43 Cr to securities premium) + a '
             'Rs 42,85,71,428-share OFS by BFL; preceded by a Rs 2,000 Cr rights issue to BFL on 3-Apr-2024. FV Rs 10 '
             'throughout - NO split, NO bonus. NO dividend ever declared. Managing Director: Atul Jain; Chairman: Sanjiv '
             'Bajaj; Vice-Chairman: Rajeev Jain; CFO: Gaurav Kalani.')

section(ws, 49, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 50, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 51, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Investments (% of Total Borrowings)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Growth Rate (% p.a.)')
put(ws, 'B52', 10)
loan_g   = [0.22, 0.20, 0.19, 0.18]
bor_mult = [0.855, 0.865, 0.875, 0.885]
olp_pct  = [0.0070, 0.0068, 0.0066, 0.0065]
inv_pct  = [0.024, 0.024, 0.024, 0.024]
oa_pct   = [0.0047, 0.0046, 0.0045, 0.0045]
fa_g     = [0.08, 0.08, 0.07, 0.07]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}51', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 58, 'Net Advances growth 22%->18% (FY26A on-book +24.3%; AUM guidance 21-23%, tapering off a larger base). '
             'Borrowings / Net Advances multiple 0.855x->0.885x (FY26A 0.838x; a re-lever back toward the pre-IPO ~0.87x '
             'and consistent with the 5.8-6.3x leverage guidance, D/E rising ~5.1x->6.1x) - Debt Securities held at the '
             'FY26A ~49% share of total borrowings, '
             'Borrowings-other the residual, Deposits & Subordinated held flat (Rs 47 Cr / Rs 0). Other Liabilities '
             '~0.65-0.70% of Net Advances (FY26A 0.74% - normalising from an assignment-payable spike). Investments '
             '~2.4% of borrowings (FY26A 2.41% - SLR / LCR book). Other Assets ~0.45-0.47% of Net Advances (FY26A '
             '0.47%). Fixed Assets +7-8%/yr (branch + IT capex, lease ROU). Cash & Cash Equivalents is the balancing '
             'plug. Equity share capital & share count held flat - NO equity raise modelled (CRAR 21.6% at Q1FY27, well '
             'above the 15% RBI minimum). To stress a capital raise, add to row 5 / row 6.')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (BHFL reports ONE Ind AS 108 segment - "financing")')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Borrower Mix (%, investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Home Loans - % of Gross AUM')
label(ws, 6, 'Loan Against Property (LAP) - % of Gross AUM')
label(ws, 7, 'Lease Rental Discounting (LRD) - % of Gross AUM')
label(ws, 8, 'Developer Finance - % of Gross AUM')
label(ws, 9, 'Others (non-collateralised) - % of Gross AUM')
label(ws, 10, 'Home Loans - avg ticket size (Rs Lakh, at origination)')
hl_pct  = [0.585, 0.565, 0.558, 0.541]
lap_pct = [0.205, 0.215, 0.221, 0.231]
lrd_pct = [0.110, 0.113, 0.115, 0.114]
df_pct  = [0.090, 0.098, 0.100, 0.103]
oth_pct = [0.010, 0.009, 0.006, 0.011]
hl_ats  = [46.0, 47.0, 48.0, 48.9]
for c, v in zip(HIST, hl_pct):  put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, lap_pct): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, lrd_pct): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, df_pct):  put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(HIST, oth_pct): put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(HIST, hl_ats):  put(ws, f'{c}10', v, numfmt=NUMFMT)
note(ws, 12, 'BHFL discloses NO Ind AS 108 segment P&L - "financing" is the sole reportable segment, single geographical '
             'segment domestic (AR2026 note 38). Product mix is investor-deck portfolio detail [Q1FY27 PPT p31]: Home '
             'Loans ~54% : LAP ~23% : LRD ~11% : Developer Finance ~10% : Others ~1% (Mar-26). LRD (lease-rental '
             'discounting to commercial landlords / REITs) carries near-zero NPA; Developer Finance is milestone-linked '
             'construction finance. Home-loan ATS ~Rs 49 lakh at origination, ~83% salaried, ~78% CIBIL>750. The Sambhav '
             'SBU (near-prime / affordable, launched FY26) targets 20% of home-loan originations medium-term at 9-13% '
             'yields. Because there is no segment P&L, the forecast uses a single blended yield + two-instrument cost-of-'
             'funds build.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
prevloan_fy22 = 46482.07
yld = [9.7043, 10.1862, 10.0508, 9.4165, 9.15, 9.00, 8.90, 8.85]
for c, v in zip(ALLC, yld):
    put(ws, f'{c}16', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}15', f'=AVERAGE({prevloan_fy22},BS!{c}20)', 'formula')
    else:
        put(ws, f'{c}15', f'=AVERAGE(BS!{p}20,BS!{c}20)', 'formula')
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula', bold=True)
    put(ws, f'{c}18', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}18,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 21, 'BHFL quotes a company "portfolio yield" (period-end / exit IRR): 9.8% Q1FY25 -> 9.7% Q4FY25 -> 8.9% Q1FY27 '
             '[Q1FY27 PPT p25]. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so that yield x '
             'average book reproduces the audited Interest Income line (row 18) to 100.0% by construction for FY23A-FY26A '
             '(row 19) - implied yields 9.70% / 10.19% / 10.05% / 9.42%. This runs above the company\'s exit-yield metric '
             'because the model works off the average-of-opening-and-closing book. FY27E-30E held 9.15% -> 8.85%: gentle '
             'compression per the guided 20-25 bps FY27 NIM moderation, then broadly stable (bank competition on prime '
             'home loans, partly offset by the up-yield Sambhav mix). This Model Interest Income (row 17) DRIVES PL!row5 '
             'for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities (NCD + CP) - period-end balance (Rs Cr)')
label(ws, 25, 'Borrowings-other (+ deposits + subordinated) - period-end balance (Rs Cr)')
label(ws, 26, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 28, 'Cost of Funds - Debt Securities (NCD + CP) (%)')
label(ws, 29, 'Cost of Funds - Borrowings-other (%, blended bank + NHB + WCDL + securitisation)')
label(ws, 30, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 32, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 33, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 34, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 35, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 36, 'Memo: Model / Audited ratio (%)')
prevds_fy22, prevbo_fy22 = 16489.15, 25003.17   # FY22 debt securities ; FY22 (borrowings-other + deposits)
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'={c}24+{c}25', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [7.10, 7.55, 7.78, 7.75, 7.55, 7.45, 7.40, 7.35]
cof_bo = [6.5236, 7.6919, 8.0104, 6.8259, 6.85, 6.80, 6.78, 6.75]
for c, v in zip(ALLC, cof_ds): put(ws, f'{c}28', v / 100.0, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo): put(ws, f'{c}29', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    ds_prev = f'{prevds_fy22}' if c == 'B' else f'{p}24'
    bo_prev = f'{prevbo_fy22}' if c == 'B' else f'{p}25'
    tot_prev = f'{prevds_fy22 + prevbo_fy22}' if c == 'B' else f'{p}26'
    put(ws, f'{c}30', f'=IFERROR({c}34/AVERAGE({tot_prev},{c}26),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'={c}28*AVERAGE({ds_prev},{c}24)', 'formula')
    put(ws, f'{c}33', f'={c}29*AVERAGE({bo_prev},{c}25)', 'formula')
    put(ws, f'{c}34', f'={c}32+{c}33', 'formula', bold=True)
    put(ws, f'{c}35', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}36', f'=IFERROR({c}34/{c}35,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 38, 'BHFL discloses a blended "cost of funds" (7.2% Q1FY27 exit, vs 7.7% Q1FY26 [Q1FY27 PPT p6]) and, in the '
             'notes, the FY25A/FY26A finance-cost split by instrument (on debt securities 3,582.74 / 2,582.28 Cr; on '
             'borrowings-other 3,169.20 / 3,385.85 Cr). The Debt-Securities rate here is set at a plausible ~7.1-7.8% and '
             'the Borrowings-other rate (row 29) is BACK-SOLVED so that rate x AVERAGE(prior,current) balance reproduces '
             'the audited Finance Costs line (row 35) to 100.0% for FY23A-FY26A (row 36) - implied blended cost 6.74% / '
             '7.64% / 7.91% / 7.28% (matches the company exit metric). The sharp FY25A->FY26A borrowings-other CoF drop '
             '(~8.0% -> ~6.8%) is real: the ~Rs 10.3k Cr NHB-refinance book (drawn at ~5.25-8.45%) ramped and repo cuts '
             'fed through while the bank book barely grew. FY27E-30E: rates glide ~10-20 bps lower per year; blended CoF '
             'eases ~7.3% -> ~7.1%. This Total (row 34) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited '
             'hardcode.')

section(ws, 40, '4. Company-Disclosed Operating Parameters (%, reference only) [Q1FY27 PPT / 9-yr snapshot]')
label(ws, 41, 'Portfolio Yield (company basis, period-end / exit)')
label(ws, 42, 'Cost of Funds (company basis, period-end / exit)')
label(ws, 43, 'Gross Spread (company basis) = Yield - CoF')
label(ws, 44, 'Net Interest Margin (NIM, company basis = (Total Income - Finance Cost) / avg loan assets)')
label(ws, 45, 'Opex to NTI (company deck basis)')
label(ws, 46, 'Credit Cost (bps, "loan loss to avg loan assets")')
label(ws, 47, 'Return on Average Assets (company basis)')
label(ws, 48, 'Return on Average Equity (company basis)')
label(ws, 49, 'Leverage (Total Assets / Equity, x)')
co_yld = [0.097, 0.098, 0.097, 0.089]
co_cob = [0.067, 0.076, 0.079, 0.073]
co_spr = [0.030, 0.022, 0.018, 0.017]
co_nim = [None, None, 0.039, 0.038]
co_cti = [0.258, 0.242, 0.209, 0.197]
co_ccb = [21.0, 6.0, 7.0, 17.0]
co_roa = [0.023, 0.024, 0.024, 0.023]
co_roe = [0.146, 0.152, 0.134, 0.121]
co_lev = [6.16, 6.69, 5.15, 5.65]
for cc, v in zip(HIST, co_yld): put(ws, f'{cc}41', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cob): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_spr): put(ws, f'{cc}43', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_nim):
    if v is not None: put(ws, f'{cc}44', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cti): put(ws, f'{cc}45', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_ccb): put(ws, f'{cc}46', v, numfmt='#,##0.0')
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}47', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}48', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_lev): put(ws, f'{cc}49', v, numfmt=XRAT)
note(ws, 51, 'Source: Q1FY27 PPT key-trends charts (p25) + 9-yr snapshot (p11). BHFL quotes yield / CoF PERIOD-END '
             '(exit), so they differ from this tab\'s calibrated blended figures (Sections 2-3), which are back-solved to '
             'reproduce the P&L exactly. Gross spread has compressed hard (~3.0% FY23A -> ~1.7% FY26A) as prime-home-loan '
             'competition from CASA-funded banks bit; NIM (company def) ~3.8-3.9%. Opex/NTI has FALLEN every year (25.8% '
             '-> 19.7% FY23A-26A) on operating leverage - the key offset to spread compression. RoA steady ~2.3-2.4% but '
             'RoE fell 14.6% -> 12.1% FY23A-26A as the IPO + rights equity DE-levered the balance sheet (leverage 6.7x '
             'FY24A -> 5.2x FY25A -> 5.7x FY26A).')

section(ws, 53, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 54, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 55, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 56, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    la = f'{prevloan_fy22}' if c == 'B' else f'BS!{p}20'
    bo = f'{prevds_fy22 + prevbo_fy22}' if c == 'B' else f'BS!{p}15'
    put(ws, f'{c}54', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}20),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'={c}54-{c}55', 'formula', numfmt=PCTFMT)
note(ws, 58, 'Single-number cross-check on the instrument-level builds above. Implied average-book yield ~9.4-10.2%, '
             'implied average cost of funds ~6.7-7.9%, implied spread ~2.3-2.9% (wider than the company\'s ~1.7-3.0% '
             'exit gross spread because these are on average, not period-end, balances). BHFL has no subsidiary and no '
             'consolidated entity - standalone IS the whole company; there is no memo consolidated column.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}34", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}78)', 'formula')
    put(ws, f'{c}15', f'={c}80', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}81)', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}79)', 'formula')
    put(ws, f'{c}20', f'={c}82*BS!{p}25', 'formula')
    put(ws, f'{c}28', f'={p}28*1.14', 'formula')
    put(ws, f'{c}29', f'={p}29*1.10', 'formula')
    put(ws, f'{c}31', f'={p}31*1.12', 'formula')
    put(ws, f'{c}32', f'={c}83*{c}25', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}32-{c}28-{c}29-{c}31', 'formula')
    put(ws, f'{c}37', f'={c}36', 'formula')
    put(ws, f'{c}40', f"={c}84*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}49', f'={c}48', 'formula')
    put(ws, f'{c}52', f'={c}85*{c}48', 'formula')
    put(ws, f'{c}53', 0, 'formula')
    put(ws, f'{c}54', 0, 'formula')
    put(ws, f'{c}59', f'={c}58', 'formula')
    put(ws, f'{c}62', 0, 'formula')
    put(ws, f'{c}66', f'={c}86', 'formula')

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}58-PL!{c}67', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}50)', 'formula')
    put(ws, f'{c}15', f'={c}51*{c}20', 'formula')
    put(ws, f'{c}11', f'={c}15*($E$11/$E$15)', 'formula')
    put(ws, f'{c}13', f'={p}13', 'formula')
    put(ws, f'{c}14', f'={p}14', 'formula')
    put(ws, f'{c}12', f'={c}15-{c}11-{c}13-{c}14', 'formula')
    put(ws, f'{c}16', f'={c}53*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}54*{c}15', 'formula')
    put(ws, f'{c}22', f'={p}22*(1+{c}56)', 'formula')
    put(ws, f'{c}23', f'={c}55*{c}20', 'formula')
    put(ws, f'{c}24', f'={c}17-{c}20-{c}21-{c}22-{c}23', 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances, GNPA & NNPA (Ind-AS Stage 3 = company GNPA basis)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances)')
label(ws, 7, 'Net Stage 3 / NNPA (%, of Net Advances)')
label(ws, 8, 'Gross Stage 3 / GNPA (Rs Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / Gross Stage 3')
label(ws, 10, 'Stage-3 ECL Provision (Rs Cr) = PCR x Gross Stage 3')
label(ws, 11, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net Stage 3 / (Gross Advances - Stage-3 ECL)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}20', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [0.0022, 0.0027, 0.0029, 0.0027, 0.0033, 0.0033, 0.0032, 0.0032]
pcr  = [0.636, 0.637, 0.6025, 0.5978, 0.580, 0.580, 0.580, 0.580]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0008, 0.0010, 0.0011, 0.0011]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA are BHFL\'s headline disclosure basis (Ind-AS Stage 3 = RBI 90-dpd NPA; no IRACP-vs-Ind-AS '
             'divergence disclosed). Company GNPA %: FY23A 0.22% -> FY24A 0.27% -> FY25A 0.29% -> FY26A 0.27% '
             '[Q1FY27 PPT p11]; NNPA 0.08 / 0.10 / 0.11 / 0.11%. PCR (Stage-3 ECL / Stage-3 gross) 63.6 / 63.7 / 60.3 / '
             '59.8% - BHFL carries this deliberately (the book is ~100% mortgage-secured, LTV-backed) so PCR only covers '
             'the post-realisation shortfall; do NOT "fix" it up to a bank-like 70%+, and do NOT use total-ECL/GNPA '
             '(~220% here because BHFL carries heavy Stage-1 standard-asset provisions). LRD (~11% of AUM) has near-zero '
             'NPA. FY27E-30E: GNPA held ~0.32-0.33% (guidance 30-35 bps; Q1FY27 was 0.29%) and PCR built at 58% '
             '(guidance 50-60%). One of the lowest GNPAs among large HFCs.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}42', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances): FY23A ~23 bps -> FY24A ~9 bps -> FY25A ~7 bps -> '
             'FY26A ~17 bps (the company "loan loss to avg loan assets" 9-yr-snapshot line reads 0.21 / 0.06 / 0.07 / '
             '0.17%). FY26A impairment Rs 190.68 Cr includes bad debts written off Rs 23.68 Cr (net of Rs 13.46 Cr '
             'recoveries). Q1FY27 was an unusually low Rs 16 Cr (5 bps annualised). The FY27E-30E forecast holds 16-18 '
             'bps - a touch above the 10-15 bps management guidance, on the view the book is still young and the Sambhav '
             'near-prime mix is growing.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR2026 p210-211 & AR2024 p137-138 - gross carrying, net of EIR)')
label(ws, 23, 'Stage 1 (0-30 dpd) - Gross Carrying')
label(ws, 24, 'Stage 1 - ECL Provision')
label(ws, 25, 'Stage 2 (31-90 dpd / SICR) - Gross Carrying')
label(ws, 26, 'Stage 2 - ECL Provision')
label(ws, 27, 'Stage 3 (90+ dpd / NPA) - Gross Carrying')
label(ws, 28, 'Stage 3 - ECL Provision')
label(ws, 29, 'Total on-book - Gross Carrying')
label(ws, 30, 'Total on-book - ECL Provision')
label(ws, 31, 'PCR - Stage 1 (%)')
label(ws, 32, 'PCR - Stage 2 (%)')
label(ws, 33, 'PCR - Stage 3 (%)')
label(ws, 34, 'Total ECL / Gross Carrying (%)')
stg_cols = ['B', 'C', 'D', 'E']   # FY23A FY24A FY25A FY26A
s1g = [62142.02, 79319.31, 99483.07, 123691.78]
s1p = [359.66, 319.15, 333.60, 400.75]
s2g = [359.91, 290.00, 320.65, 453.10]
s2p = [78.37, 67.58, 71.34, 131.89]
s3g = [137.33, 215.61, 287.00, 330.17]
s3p = [87.34, 137.44, 172.92, 197.36]
tg  = [62639.26, 79824.92, 100090.72, 124475.05]
tp  = [525.37, 524.17, 577.86, 730.00]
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
note(ws, 36, 'Four-year Ind-AS 109 stage table (gross carrying, net of EIR). Stage 2 stepped UP FY26A (Rs 320.65 -> '
             '453.10 Cr; 0.32% -> 0.36% of book) and Stage-2 coverage jumped to 29.1% (from 22.3%). Stage 3 PCR eased to '
             '59.8% (from ~64% FY23A/FY24A). Total ECL cover 0.84% -> 0.66% -> 0.58% -> 0.59% of gross - low because the '
             'book is mortgage-secured and heavily Stage 1. Write-offs in year: Rs 52.71 / 45.79 / 22.21 / 37.14 Cr '
             'FY23A-26A. Reference detail - the forecast stage build is driven off the GNPA%/PCR rows 6/9 above, not '
             'rolled from this table. FY22A opening (beginning of FY23A): Stage 1 46,199.61 / Stage 2 603.69 / Stage 3 '
             '146.36 / total gross 46,949.66; total ECL 467.59.')

section(ws, 38, '4. Movement of Stage 3 / Write-offs (Rs Cr; AR2026 p211, AR2024 p137-138)')
label(ws, 39, 'Stage 3 gross - opening / closing (FY26A)')
label(ws, 40, 'Amounts written off during the year - FY23A / FY24A / FY25A / FY26A')
label(ws, 41, 'Net Stage 3 (Rs Cr) - FY23A / FY24A / FY25A / FY26A')
ws['B39'] = '287.00  ->  330.17'; ws['B39'].font = f_input()
ws['B40'] = '52.71  /  45.79  /  22.21  /  37.14'; ws['B40'].font = f_input()
ws['B41'] = '49.99  /  78.17  /  114.08  /  132.81'; ws['B41'].font = f_input()
ws.column_dimensions['B'].width = 44
note(ws, 43, 'FY26A Stage-3 movement [AR2026 p211]: opening Rs 287.00 Cr + net transfers-in + new exposures - Rs 37.14 Cr '
             'written off = closing Rs 330.17 Cr. Net Stage 3 (gross S3 less S3 ECL) Rs 132.81 Cr FY26A = 0.11% of net '
             'advances. No restructured / COVID-resolution pool of any size; no gold / share / large unsecured-retail '
             'book (unsecured "Other loans" Rs 1,729 Cr FY26A = ~1.4% of loans, GNPA ~1.1%). No RBI/NHB asset-'
             'classification divergence disclosed.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC-UL) - ALL FIGURES DISCLOSED')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [10184.74, 11857.24, 19456.12, 21994.67]
hist_t2 = [359.66, 348.45, 367.09, 444.93]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [20, 20, 20, 20]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}58-PL!{c}67', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'BHFL discloses the FULL Rs-Cr capital-adequacy build for every year (AR2026 note 48 p245; AR2024 note 45 '
             'p165) - NOTHING is derived here (contrast the Bajaj Finance / PNB Housing / India Shelter models). Tier I '
             'Rs 10,185 / 11,857 / 19,456 / 21,995 Cr FY23A-26A; the FY25A step-up is the Rs 2,000 Cr rights issue '
             '(3-Apr-2024) + Rs 3,560 Cr IPO fresh issue (16-Sep-2024). Tier II is a thin standard-asset-ECL residual '
             '(Rs 348-445 Cr) - no sub-debt / perpetual debt ever. FY27E-30E: Tier I rolls prior + PAT - Dividend '
             '(dividend = 0, so Tier I compounds at the full retained-earnings rate); Tier II a token Rs 20 Cr/yr.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [45901.75, 57351.83, 70188.39, 99906.32]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.80, 0.80, 0.81, 0.81]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'Disclosed RWA (Rs Cr): FY23A 45,902 / FY24A 57,352 / FY25A 70,188 / FY26A 99,906. Implied RWA / Total '
             'Assets 0.710x (FY23A) -> 0.701x (FY24A) -> 0.683x (FY25A) -> 0.786x (FY26A). The FY26A jump reflects the '
             '1-Apr-2025 reclassification of Rs 54,129 Cr of home loans from FVOCI to Amortised Cost plus a mix shift '
             'toward LAP / Developer Finance / LRD (higher risk weights than small individual home loans). FY27E-30E '
             'held ~0.80-0.81x.')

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
rep_crar = [0.2297, 0.2128, 0.2824, 0.2246]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (22.97 / 21.28 / 28.24 / 22.46% FY23A-26A - row 25) is the audited disclosure; the modelled '
             'roll-forward (row 23) reproduces it EXACTLY off the disclosed Tier I / Tier II / RWA. The FY25A spike to '
             '28.24% is the rights + IPO equity (Rs 5,560 Cr); FY26A fell back to 22.46% as RWA +42% (loan '
             'reclassification + mix) outpaced retained earnings with NO fresh capital. Q1FY27 21.59% (Tier I 21.17%). '
             'Model CRAR drifts toward ~20% by FY27E and ~17-18% by FY30E as the book compounds ~18-22% against ~13% '
             'equity growth (nil dividend) and no raise - still above the RBI 15% minimum, so NO capital raise is '
             'modelled through FY30E (it would bind soon after). This is '
             'the flip side of the RoE story: BHFL could gear up materially before capital binds.')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT p29]')
label(ws, 29, 'Total CRAR (%)')
label(ws, 30, 'Tier I CRAR (%)')
label(ws, 31, 'Net Worth - standalone (Rs Cr)')
label(ws, 32, 'Leverage (Total Assets / Equity, x)')
label(ws, 33, 'Debt / Equity (x)')
put(ws, 'B29', 0.2159, numfmt=PCTFMT); put(ws, 'B30', 0.2117, numfmt=PCTFMT)
put(ws, 'B31', 23234.0, numfmt=NUMFMT0); put(ws, 'B32', 5.8, numfmt=XRAT)
put(ws, 'B33', 4.8, numfmt=XRAT)
note(ws, 34, 'Reference only [Q1FY27 PPT p29]. Total CRAR 21.59% (Tier I 21.17%) vs 22.46% Mar-26 - eased on RWA growth. '
             'Net worth Rs 23,234 Cr. Leverage 5.8x / D-E 4.8x (FY27 guidance 5.8-6.3x). Liquidity buffer Rs 2,516 Cr, '
             'LCR 158%. No equity raise contemplated.')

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
label(ws, 6, 'AUM-vs-BS gap (off-book assigned / co-lent pool) (Rs Cr)')
label(ws, 7, 'Gross AUM (incl. off-book pool)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 123745.05)
put(ws, 'B6', 16960.95)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.14, 0.13, 0.12, 0.11]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 1,23,745 Cr (BS Loans); the Rs 16,961 Cr "gap" reconciles to BHFL\'s '
             'disclosed Gross AUM of Rs 1,40,706 Cr [Q1FY27 PPT p11] - the direct-assignment / co-lending off-book pool '
             '(~12% of AUM; BHFL keeps this limited to stay within the HFC Principal Business Criteria - 60.88% of assets '
             'in housing finance at Mar-26 vs the 60% minimum). FY27E-30E: on-book from the BS build; the gap modelled '
             'to grow 11-14%. This row 7 feeds the Executive Summary AUM line and the 21-23% AUM-growth guidance check.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr) - FY23A-FY25A APPROXIMATE (see note)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Locations (nos.)')
label(ws, 18, 'Full-time Employees (nos.)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb    = [59800, 68000, 77000, 87000, 98000]
disb_g  = [None, 0.137, 0.132, 0.130, 0.126]
branch  = [224, 250, 285, 320, 355]
locn    = [182, 200, 225, 250, 275]
emp     = [2025, 2350, 2700, 3050, 3400]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, locn):   put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'Q1FY27 actuals [Q1FY27 PPT p3-5]: disbursements Rs 19,509 Cr in the quarter (+33% YoY), 224 branches / 182 '
             'locations across 20 States/UTs, ~2,025 full-time employees. Annual disbursement history FY23A-FY25A is an '
             'APPROXIMATE memo (the investor deck does not print an annual disbursement series; product-mix charts start '
             'FY23) - flagged. FY26A ~Rs 59,800 Cr (estimate). FY27E-30E: disbursements +12.6-13.7%/yr, supporting the '
             '~21-23% AUM build; branch adds ~25-35/yr (BHFL runs a hub-based, digitally-sourced low-branch model - AUM '
             'per branch Rs ~600+ Cr).')

section(ws, 23, '3. Memo: Annual History (Rs Cr) [Q1FY27 PPT 9-yr snapshot p11]')
ws['B24'] = 'FY22A'; ws['C24'] = 'FY23A'; ws['D24'] = 'FY24A'; ws['E24'] = 'FY25A'; ws['F24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24', 'E24', 'F24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'Gross AUM (Rs Cr)')
label(ws, 26, 'Interest Income (Rs Cr)')
label(ws, 27, 'Net Total Income (Rs Cr)')
label(ws, 28, 'PAT (Rs Cr)')
label(ws, 29, 'RoE (%)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [53322, 69228, 91370, 114684, 140706]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [3482, 5269, 7202, 8986, 10512]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [1611, 2444, 2909, 3575, 4391]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [710, 1258, 1731, 2163, 2560]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [0.111, 0.146, 0.152, 0.134, 0.121]): put(ws, f'{cc}29', v, numfmt=PCTFMT)
note(ws, 31, 'Gross AUM 4-yr CAGR (FY22A-26A) ~27.5% (Rs 53,322 -> 1,40,706 Cr); PAT CAGR ~38% (Rs 710 -> 2,560 Cr). But '
             'RoE FELL 14.6% -> 12.1% over FY23A-26A - the IPO + rights equity DE-levered the balance sheet faster than '
             'earnings compounded. RoA held ~2.3-2.4% throughout. This is the central tension in the forecast: strong '
             'book & PAT growth, structurally capped ~12-13% RoE unless leverage rises toward the internal 8x threshold '
             'or capital is returned.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - BAJAJ HOUSING FINANCE (Rs Cr) - company investor-deck presentation basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor PPTs, "Quarterly Financial Snapshot" pages [Data Extract Section 7] - '
            'Q1FY27 PPT p23 (Q1FY26 & Q1FY27), Q2FY26 PPT p19, Q3FY26 PPT p20, Q4FY26 PPT p20. The deck P&L grouping '
            'here nets some regroupings vs the audited statutory P&L on the PL tab - carried as-disclosed for trend '
            'visibility. Q3FY26 carried the Rs 13.14 Cr Labour-Code exceptional (past-service cost): reported PAT '
            'Rs 665 Cr, PBT-before-exceptional Rs 878 Cr.')

qd = {
 6:  ('Assets under Management (period-end)', [120420, 126749, 133412, 140706, 149624]),
 7:  ('Loan Assets (period-end)', [105954, 113059, 117305, 123745, 131162]),
 8:  ('Interest Income', [2493, 2614, 2697, 2707, 2856]),
 9:  ('Interest Expense', [1606, 1658, 1734, 1762, 1888]),
 10: ('Net Interest Income', [887, 956, 963, 945, 968]),
 11: ('Fees & Commission Income', [58, 69, 79, 94, 105]),
 12: ('Net Gain on Fair Value Changes', [38, 28, 13, 7, 23]),
 13: ('Sale of Services + Income on Derecognised Loans', [18, 25, 90, 83, 68]),
 14: ('Other Income', [8, 19, 8, 12, 11]),
 15: ('Net Total Income (NTI)', [1009, 1097, 1153, 1141, 1175]),
 16: ('Operating Expenses', [214, 214, 219, 220, 230]),
 17: ('Pre-Provisioning Operating Profit', [795, 883, 934, 921, 945]),
 18: ('Loan Losses & Provisions', [38, 50, 56, 55, 16]),
 19: ('Profit Before Exceptional & Tax', [757, 833, 878, 866, 929]),
 20: ('Exceptional Item', [None, None, 13, None, None]),
 21: ('Profit Before Tax', [757, 833, 865, 866, 929]),
 22: ('Profit After Tax', [583, 643, 665, 669, 715]),
 23: ('EPS - Basic (Rs)', [0.70, 0.77, 0.80, 0.80, 0.86]),
 24: ('Opex to NTI (%)', [0.212, 0.196, 0.190, 0.192, 0.196]),
 25: ('Credit Cost (%, annualised)', [0.0015, 0.0018, 0.0019, 0.0019, 0.0005]),
 26: ('GNPA (%)', [0.0030, 0.0026, 0.0027, 0.0027, 0.0029]),
 27: ('NNPA (%)', [0.0013, 0.0012, 0.0011, 0.0011, 0.0012]),
 28: ('Stage-3 PCR (%)', [0.5625, 0.5564, 0.5876, 0.5978, 0.5853]),
 29: ('RoA (%, annualised)', [0.023, 0.023, 0.023, 0.023, 0.023]),
 30: ('RoE (%, annualised)', [0.116, 0.122, 0.123, 0.122, 0.125]),
 31: ('CRAR (%, Tier I + II)', [None, None, 0.2269, 0.2246, 0.2159]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (24, 25, 26, 27, 28, 29, 30, 31):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 50
note(ws, 33, 'The quarterly shape: PAT compounded Rs 583 -> 715 Cr (Q1FY26 -> Q1FY27, +23% YoY) on ~9-16% NII growth and '
             'falling opex/NTI (21.2% -> 19.6%). Gross spread kept compressing (NIM 3.9% -> 3.7%). Asset quality '
             'resilient - GNPA 0.27-0.30%, Stage-2 ~0.32-0.37%, PCR ~56-60%. Q1FY27 loan losses were an unusually low '
             'Rs 16 Cr (5 bps) - management guides FY27 credit cost 10-15 bps. RoE ticked up to 12.5% (Q1FY27) but '
             'remains structurally capped ~12-13% at ~5.8x leverage.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'BAJAJ HOUSING FINANCE - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 120
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is '
            'in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every '
            'ratio). CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved '
            'automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 25), 12: ('Total Operating Expenditure', 32),
         14: ('Impairment (Net)', 40), 15: ('Profit Before Tax', 48),
         16: ('Tax', 55), 17: ('Profit After Tax (PAT)', 58)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}22*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}36*10', 'formula')

section(ws, 19, 'Balance Sheet (Rs Mn)')
set_years(ws, 19, ALLC, YALL)
bsmap = {20: ('Equity Capital', 5), 21: ('Reserves & Other Equity', 6), 22: ('Net Worth', 7),
         23: ('Total Borrowings', 15), 24: ('Other Liabilities & Provisions', 16),
         25: ('Total Liabilities & Equity', 17),
         26: ('Investments', 21), 27: ('Advances (Net)', 20), 28: ('Fixed Assets', 22),
         29: ('Other Assets', 23), 30: ('Cash & Cash Equivalents', 24), 31: ('Total Assets', 25)}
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
label(ws, 70, 'NTI / Average Total Assets (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}54", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}55", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}69', f'=IFERROR({c}9/(BS!{c}27*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(BS!{c}25),"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(AVERAGE(BS!{p}25,BS!{c}25)),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 74, 'Interest Income / Total Income (%)')
label(ws, 75, 'Non-Interest Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+PL!{c}34", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR({c}10/{c}11,"n/a")', 'formula', numfmt=PCTFMT)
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
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 10)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (Rs)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (Rs)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}72', 'formula')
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
    put(ws, f'{c}96', f'=+PL!{c}66', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (not a filed source). Enter a live quote for PE / P-BV / P-ABV / '
             'Dividend-Yield. EPS ties as-reported (Rs 1.88 / 2.58 / 2.67 / 3.07 FY23A-26A - FV Rs 10, no split). Book '
             'Value per Share FY26A = Rs 27.0 (net worth Rs 22,522.79 Cr / 832.87 Cr shares). ROAE ties to the company-'
             'reported RoE (14.6% -> 12.1% FY23A-26A). Dividend yield is 0% every year - BHFL has never paid a dividend.')

section(ws, 101, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 101, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 102), ('Less: Cost of Funds (Finance Costs)', 103),
               ('Net Interest Margin', 104), ('Add: Non-Interest & Other Income', 105),
               ('Less: Operating Expenses', 106), ('Less: Impairment / Credit Cost', 107),
               ('PBT Margin (pre-exceptional basis)', 108), ('Less: Tax', 109),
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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA ~2.1-2.4% (FY23A-26A) is modest for a lender - a thin '
              '~1.7-3.0% gross spread on a ~9-10% gross yield, offset by a very low ~7-20 bps credit cost and a low '
              'opex/NTI (~20%). The story is LEVERAGE: BHFL runs at only ~5.2-6.7x total-assets/equity (bank-like would '
              'be ~8-11x), so ROAA of ~2.3% x leverage ~5.6x = ROAE ~12-13%. As the book gently re-levers over the '
              'forecast (leverage ~5.7x -> ~6.5x) ROAE edges toward ~13-14% while ROAA holds ~2.2-2.3%. FY23A (col B) '
              'uses closing balances only (no FY22A average base on this tab). PBT margin here is on the PBT-BEFORE-'
              'exceptional basis.')

section(ws, 116, 'Reference - FY27 Management Assessment (Q1FY27 earnings call / PPT p42-43, 29-Jul-2026)')
label(ws, 117, 'AUM Growth')
label(ws, 118, 'NIM Moderation')
label(ws, 119, 'Opex to NTI')
label(ws, 120, 'GNPA / Credit Cost / PCR')
label(ws, 121, 'RoA / RoE / Leverage')
label(ws, 122, 'Capital / Dividend')
ref = {
 117: 'FY27 assessment 21-23% (FY26A actual 23%). Home-loan industry grew only 9.4% in FY26 (vs 11-12% expected); '
      'competitive intensity from CASA-funded banks "largely unchanged"; portfolio attrition moderating in Q1FY27. '
      'Q1FY27 AUM Rs 1,49,624 Cr (+24% YoY); disbursements Rs 19,509 Cr (+33% YoY).',
 118: 'NIM moderation 20-25 bps for FY27 (FY26A actual 7 bps; assessed 15-20). Stable-rate regime limits upward '
      'repricing; leaning on Sambhav near-prime up-yield mix + scale. Q1FY27 exit portfolio yield 8.9%, CoF 7.2%, '
      'gross spread 1.7%.',
 119: 'FY27 assessment 19-20% (FY26A actual 19.7%). Opex/NTI has fallen every year from 25.8% FY23A on operating '
      'leverage - the key structural offset to spread compression. Q1FY27 19.6%.',
 120: 'GNPA 30-35 bps (FY26A 27 bps; Q1FY27 29 bps). Credit cost 10-15 bps (FY26A 17 bps; Q1FY27 an unusually low '
      '5 bps). PCR 50-60% (FY26A 59.8%). No RBI/NHB divergence; no gold / large unsecured book.',
 121: 'RoA 2.1-2.3% (FY26A 2.3%). RoE 12-13% (FY26A 12.1%; Q1FY27 12.5%). Leverage 5.8-6.3x (FY26A 5.6x; Q1FY27 5.8x, '
      'D/E 4.8x). RoE is structurally capped near RoA x leverage - it only lifts materially if BHFL gears toward its '
      'internal 8x threshold or returns capital.',
 122: 'CRAR 21.59% at Q1FY27 (Tier I 21.17%) vs 15% RBI minimum - NO equity raise contemplated. NIL dividend (Board '
      'did not recommend one for FY26). Highest domestic ratings CRISIL AAA/Stable & IND AAA/Stable. Liquidity buffer '
      'Rs 2,516 Cr, LCR 158%.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 124, 'The FY27E-30E drivers are calibrated to this Q1FY27 assessment plus BHFL\'s FY23A-26A ratio history. Model '
              'FY27E output (see Executive Summary): Loans growth 22%, blended yield ~9.15%, implied spread ~2.0% '
              '(model basis), credit cost ~16 bps, opex/NTI ~19.6%, RoA ~2.0%, RoE ~12.1%, EPS ~Rs 3.5; CRAR eases to '
              '~20% (FY27E) toward ~17-18% (FY30E). KEY JUDGEMENT FLAGS: (1) DIVIDEND = 0 every forecast year - if a payout '
              'were initiated, net worth / Tier I / CRAR compound more slowly but RoE improves. (2) The balance sheet is '
              'GENTLY re-levered (borrowings/advances 0.838x -> 0.87x); if BHFL leans into the 5.8-6.3x leverage '
              'guidance harder, RoE lifts toward ~14% and CRAR falls faster. (3) Spread compression is the swing risk - '
              'the model holds blended yield ~8.85% and CoF easing; a sharper bank-competition squeeze hits NII '
              'directly. (4) Income on derecognised (assigned) loans is a volatile line, capped by the HFC Principal '
              'Business Criteria. (5) Annual disbursement history FY23A-FY25A is an estimate (not deck-disclosed).')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'BAJAJ HOUSING FINANCE LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Bajaj Housing Finance Ltd '
            '(NSE: BAJAJHFL / BSE: 544252; 86.70% held by Bajaj Finance Ltd), mirroring the structure and methodology '
            'of the companion Northern Arc, Manappuram, Bajaj Finance, Aadhar Housing, India Shelter and PNB Housing '
            'models. Built from the FY2022-FY2026 Annual Reports (standalone Ind-AS + RBI/NHB disclosure notes), the '
            'Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings call - all local source PDFs. See '
            'BHFL_Financial_Data_Extract.md for full sourcing. BHFL reports in Rs Crore (Ratios tab: Rs Million). '
            'STANDALONE IS THE WHOLE ENTITY - BHFL has no subsidiaries (it is itself a listed subsidiary of BFL), so '
            'there is no consolidated BHFL. FY27E-30E drivers are calibrated to the explicit Q1FY27 FY27 management '
            'assessment + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 PPT / call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 52
guid = {
 7:  ('Business', 'One of India\'s largest housing finance companies - a full-suite mortgage lender (Home Loans ~54%, '
      'LAP ~23%, Lease Rental Discounting ~11%, Developer Finance ~10%, Others ~1% of AUM). NON-deposit-taking HFC, '
      'RBI-classified NBFC-Upper Layer. NHB-registered since Sep-2015; commenced lending Jul-2017. 20 States/UTs, 224 '
      'branches, 182 locations, ~2,025 employees (Jun-26). Hub-based, digitally-sourced, low-branch model. Sambhav SBU '
      '(near-prime / affordable) launched FY26.'),
 8:  ('Ownership', 'Listed 16-Sep-2024 (IPO Rs 3,560 Cr fresh + OFS by BFL). Bajaj Finance Ltd holds 86.70% (Mar-26; '
      'was 88.75% post-IPO). BFL is a subsidiary of Bajaj Finserv Ltd. BHFL has NO subsidiaries of its own.'),
 9:  ('Credit Rating', 'CRISIL AAA/Stable & India Ratings IND AAA/Stable (long-term); CRISIL A1+ & IND A1+ (short-term) '
      '- the highest possible domestic ratings.'),
 10: ('AUM', 'Gross AUM Rs 1,40,706 Cr FY26A (+23% YoY); on-book net advances Rs 1,23,745 Cr; off-book assigned pool '
      '~Rs 16,961 Cr (~12%). FY22A-26A AUM CAGR ~27.5%. Q1FY27 AUM Rs 1,49,624 Cr (+24% YoY). FY27 guidance 21-23%.'),
 11: ('Q1FY27 momentum', 'PAT Rs 715 Cr (+23% YoY); AUM Rs 1,49,624 Cr (+24% YoY); disbursement Rs 19,509 Cr (+33% YoY '
      '- highest ever); opex/NTI 19.6%; RoA 2.3%; RoE 12.5%; gross spread 1.7%. GNPA 0.29%, NNPA 0.12%; credit cost '
      '5 bps (unusually low). CRAR 21.59%.'),
 12: ('Asset Quality', 'GNPA 0.27% FY26A (0.29% FY25A; 0.22% FY23A) - one of the lowest among large HFCs; NNPA 0.11%. '
      'PCR (Stage 3) ~59.8% (low by design - ~100% mortgage-secured, LTV-backed; LRD ~11% of AUM has near-zero NPA). '
      'Credit cost ~17 bps FY26A. No RBI/NHB divergence; no gold / large unsecured book.'),
 13: ('Profitability (FY26A)', 'PAT Rs 2,560.34 Cr (+18% YoY); NTI Rs 4,391 Cr (+23%); PPOP Rs 3,524 Cr (+25%); '
      'opex/NTI 19.7% (down from 25.8% FY23A on operating leverage); RoA 2.3%; RoE 12.1%. Gross spread has compressed '
      'to ~1.7% (from ~3.0% FY23A) as CASA-funded banks compete hard on prime home loans - operating leverage is the '
      'offset. FY26A exceptional Rs 13.14 Cr (New Labour Codes gratuity charge).'),
 14: ('Capital', 'CRAR 22.46% Mar-26 (Tier I 22.01%) vs 15% RBI minimum - down from the post-IPO 28.24% (FY25A) as RWA '
      '+42% (FVOCI->amortised-cost loan reclassification + mix shift) outpaced retained earnings with no fresh capital. '
      'Q1FY27 21.59%. NO equity raise contemplated. Leverage only ~5.6x (D/E 4.8x) - well below the internal 8x '
      'threshold.'),
 15: ('Dividend', 'NIL - BHFL has NEVER declared or paid a dividend (FY22A-26A). "Board has not recommended any '
      'dividend for FY2026" (AR2026 p128). 20% of profit goes to the NHB s.29C statutory reserve; the rest is retained. '
      'Modelled DPS = 0 throughout FY27E-30E.'),
 16: ('The RoE question', 'RoA is a healthy ~2.3% but RoE is stuck ~12-13% because BHFL gears the balance sheet slowly '
      '(~5.6x) and pays no dividend. RoE only lifts materially if leverage rises toward the internal 8x threshold or '
      'capital is returned - the mirror image of parent Bajaj Finance\'s 19-21% RoE corridor. FY27 guidance RoE 12-13%.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 18, "2. This Model's Output Summary (live-linked)")
set_years(ws, 19, ALLC, YALL)
outmap = {20: ('Net Total Income (Rs Cr)', 'PL', 25), 21: ('PPOP (Rs Cr)', 'PL', 36),
          22: ('PAT (Rs Cr)', 'PL', 58),
          23: ('Net Worth (Rs Cr)', 'BS', 7), 24: ('Total Assets (Rs Cr)', 'BS', 25),
          25: ('Net Advances (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 26, 'Gross AUM (Rs Cr)')
label(ws, 27, 'ROAE / RoE (%)')
label(ws, 28, 'ROAA / RoA (%, on avg total assets)')
label(ws, 29, 'Gross Stage 3 / GNPA (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [69228, 91370, 114684]):
    put(ws, f'{c}26', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}26', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}26', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}27', f'=+Ratios!{c}95', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}94', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}6", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}87', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table '
      '(enter CMP), Du Pont, FY27 management-assessment reference block.'),
 35: ('Segment Profile', 'BHFL discloses ONE Ind AS 108 segment ("financing") - product mix memo, blended-yield build '
      'and two-instrument (Debt Securities / Borrowings-other) cost-of-funds build (the LIVE drivers behind PL Interest '
      'Income / Finance Costs for FY27E-30E), company operating-parameter table.'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited (every line hardcoded; computed-vs-deck memo rows) + '
      'FY27E-30E forecast. Exceptional-item row (FY26A Labour Codes). Dividend block = 0 every year. Per-share block.'),
 37: ('BS', 'Standalone balance sheet with Cash & Cash Equivalents as the balancing item (CHECK = 0.00 every forecast '
      'year) + borrowing-mix / IPO / market-reference memos. Ties line-for-line to reported Total Assets FY22A-26A.'),
 38: ('Disbursement-AUM', 'Gross AUM build (on-book + off-book assigned pool), franchise & volume metrics, annual '
      'history. Feeds the 21-23%-AUM-growth guidance check.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 BHFL quarterly trend, company investor-deck presentation basis.'),
 40: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; full FY23A-26A Ind-AS Stage 1/2/3 table; Stage-3 / write-off '
      'movement memo.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - EVERY historical figure is DISCLOSED (Rs Cr), '
      'nothing derived. Model reproduces the reported CRAR exactly; forecast Tier I = prior + PAT (dividend = 0).'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every P&L '
             'line; FY22A opening also hardcoded); every BS column ties to reported Total Assets to the rupee; BS CHECK '
             '= 0.00 for all forecast years. Every FY27E-FY30E driver is calibrated to the explicit Q1FY27 FY27 '
             'management assessment (AUM +21-23%, NIM -20-25 bps, opex/NTI 19-20%, GNPA 30-35 bps, credit cost 10-15 '
             'bps, PCR 50-60%, RoA 2.1-2.3%, leverage 5.8-6.3x, RoE 12-13%) and BHFL\'s own FY23A-26A ratio history. '
             'KEY JUDGEMENT FLAGS: (1) DIVIDEND = 0 every forecast year - BHFL has never paid one; a payout would slow '
             'Tier I / CRAR compounding but lift RoE. (2) The balance sheet is re-levered back toward pre-IPO gearing '
             '(borrowings/advances 0.838x -> 0.885x, D/E ~4.6x -> ~6.1x) - within the 5.8-6.3x leverage guidance; RoE '
             'still only holds ~12.1-12.4% (RoA eases with spread compression + a cash-heavier book, offsetting the '
             'leverage lift). (3) GROSS-SPREAD COMPRESSION from CASA-funded bank competition on prime home loans is '
             'the core risk - model holds blended yield ~8.85%, CoF easing; operating leverage (opex/NTI ~19%) is the '
             'offset. (4) Capital adequacy is fully DISCLOSED (not derived) - the model reproduces reported CRAR by '
             'construction; forecast CRAR drifts to ~17-18% by FY30E with no raise (would bind soon after). (5) The '
             '1-Apr-2025 FVOCI->amortised-'
             'cost loan reclassification (Rs 54,129 Cr) lifted RWA/assets to 0.786x FY26A (from ~0.68-0.71x) - held '
             '~0.80-0.81x in the forecast. (6) Annual disbursement history FY23A-FY25A is an estimate (not deck-'
             'disclosed). Open once in real Excel to confirm a clean recalculation before external use.')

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
