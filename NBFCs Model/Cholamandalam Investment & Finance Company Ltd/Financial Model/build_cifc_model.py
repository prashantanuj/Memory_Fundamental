# -*- coding: utf-8 -*-
"""
Builds "Cholamandalam Investment and Finance - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc Capital, Manappuram
Finance, Sundaram Finance, Muthoot Finance and Bajaj Finance models (9 tabs:
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly,
Asset Quality, Capital Adequacy), adapted to Cholamandalam Investment & Finance
Company Ltd's actual STANDALONE disclosure set (a diversified retail asset-finance
NBFC - Upper Layer; Murugappa group; four Ind AS 108 operating segments -
Vehicle Finance / Loan Against Property / Home Loans / Other Loans).

Real data: CIFC_Financial_Data_Extract.md (this folder), sourced from the FY2024 &
FY2026 Annual Reports (standalone Ind-AS) and the Q1FY26-Q1FY27 investor
presentations - all local source PDFs. NOTE the "Cholamandalam Financial Holdings
Earnings Call" PDF in the parent folder is the *Chola MS general-insurance* call,
NOT the CIFC NBFC call, so there is no usable management guidance - FY27E-FY30E
drivers are calibrated to CIFC's own FY24A-26A ratio history + AR26 MD&A commentary
(same posture as the Sundaram Finance model).

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven).
Rs Crore on every tab EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
Cholamandalam reports natively in Rs Crore (no restatement needed).
STANDALONE is the modelling basis; CONSOLIDATED (which adds only Cholamandalam
Securities + Cholamandalam Leasing, < 0.3% of PAT) is a MEMO only.
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed
into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Cholamandalam Investment and Finance - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 56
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
note(ws, 2, 'Standalone audited Ind-AS (Cholamandalam reports natively in Rs Crore). Line sequence follows the Company\'s own operating flow: Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Total Income (NTI = Total Income - Finance Costs, the Company\'s "Net Income" line) -> Operating Expenses -> PPOP -> Impairment -> PBT -> Tax -> PAT. FY23A-FY26A hardcoded audited actuals [AR24 p149 ; AR26 p167]. FY27E-FY30E every sub-line individually driven. Four Ind AS 108 operating segments (Vehicle Finance / Loan Against Property / Home Loans / Other Loans) - segment P&L is on the Segment Profile tab. PRESENTATION NOTE: the "Net gain on derecognition of financial instruments" (assignment) line is disclosed only from FY25A (nil in the FY23A/FY24A P&L).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Net Gain on Derecognition of Fin. Instruments (assignment income; FY25A+)')
label(ws, 14, 'Assignment Income Rate (%, of PRIOR-period Net Advances) - drives row 13')
label(ws, 15, 'Fee & Commission Income')
label(ws, 16, 'Fee & Commission Income Growth (%, YoY) - drives row 15')
label(ws, 17, 'Net Gain on Fair Value Change on Financial Instruments')
label(ws, 18, 'Net Gain on FV Change Growth (%, YoY) - drives row 17')
label(ws, 19, 'Sale of Services')
label(ws, 20, 'Other Income')
label(ws, 21, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 20')
label(ws, 22, 'Total Non-Interest & Other Income', bold=True)
label(ws, 23, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 25, 'Net Total Income (NTI = NII + Non-Interest & Other Income = Total Income - Finance Costs)', bold=True)
label(ws, 26, 'Net Total Income Growth (%, YoY)')

section(ws, 28, '3. Operating Expenses')
label(ws, 29, 'Employee Benefits Expense')
label(ws, 30, 'Depreciation & Amortisation Expense')
label(ws, 31, 'Other Expenses')
label(ws, 32, 'Total Operating Expenses', bold=True)
label(ws, 33, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 34, 'Cost to Net Total Income (%) = Total Opex / NTI')
label(ws, 35, 'Opex to Average Assets (%) = Total Opex / Average Total Assets')

label(ws, 37, 'Pre-Provisioning Operating Profit (PPOP = NTI - Total Opex)', bold=True)
label(ws, 38, 'PPOP Growth (%, YoY)')

label(ws, 40, 'Impairment of Financial Instruments (Net) - Loan Losses & Provisions')
label(ws, 41, 'Impairment Growth (%, YoY)')
label(ws, 42, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 44, 'Profit Before Tax (PBT)', bold=True)
label(ws, 45, 'PBT Growth (%, YoY)')

section(ws, 47, 'Tax')
label(ws, 48, 'Current Tax')
label(ws, 49, 'Tax - Adjustment relating to earlier years')
label(ws, 50, 'Deferred Tax (credit)/charge')
label(ws, 51, 'Total Tax Expense', bold=True)
label(ws, 52, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 54, 'Profit After Tax (PAT)', bold=True)
label(ws, 55, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr, audited standalone) ----
hist_ii   = [12082.18, 17613.68, 23719.96, 28372.63]
hist_fc   = [5748.75, 9230.61, 12484.85, 14374.20]
hist_asgn = [0.0, 0.0, 159.04, 439.11]
hist_fee  = [524.37, 1046.58, 1666.45, 2053.48]
hist_fv   = [69.40, 160.55, 196.57, 111.38]
hist_sos  = [81.09, 24.41, 3.55, 5.14]
hist_oi   = [220.94, 371.06, 309.19, 463.10]
hist_emp  = [1265.68, 2330.55, 3280.51, 4152.80]
hist_dep  = [118.88, 195.77, 242.12, 281.32]
hist_oex  = [1395.30, 1555.45, 1816.15, 2140.03]
hist_imp  = [849.68, 1321.80, 2494.26, 3535.83]
hist_ct   = [881.72, 1198.28, 1713.10, 2049.43]
hist_te   = [0.21, -13.51, 10.22, -38.75]
hist_dt   = [51.56, -25.43, -244.98, -269.61]
for c, v in zip(HIST, hist_ii):   put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_asgn): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fee):  put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_fv):   put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_sos):  put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_oi):   put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_emp):  put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_dep):  put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_oex):  put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_imp):  put(ws, f'{c}40', v)
for c, v in zip(HIST, hist_ct):   put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_te):   put(ws, f'{c}49', v)
for c, v in zip(HIST, hist_dt):   put(ws, f'{c}50', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}22', f'={c}13+{c}15+{c}17+{c}19+{c}20', 'formula', bold=True)
    put(ws, f'{c}25', f'={c}9+{c}22', 'formula', bold=True)
    put(ws, f'{c}32', f'=SUM({c}29:{c}31)', 'formula', bold=True)
    put(ws, f'{c}37', f'={c}25-{c}32', 'formula', bold=True)
    put(ws, f'{c}44', f'={c}37-{c}40', 'formula', bold=True)
    put(ws, f'{c}51', f'={c}48+{c}49+{c}50', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}44-{c}51', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'=IFERROR({c}22/{p}22-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=IFERROR({c}25/{p}25-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}32/{p}32-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR({c}37/{p}37-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f'=IFERROR({c}40/{p}40-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f'=IFERROR({c}44/{p}44-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}54/{p}54-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}32/{c}25,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}32/AVERAGE(BS!{p}23,BS!{c}23),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', f'=IFERROR({c}51/{c}44,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/BS!{p}18,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/BS!{p}23,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 57, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield build and instrument cost-of-funds build (Sections 2 & 3 there) - the LIVE drivers, each calibrated so model = audited to ~100% for FY24A-FY26A. Rows 14/16/18/21 on cols C-E show the historical IMPLIED rate as a computed OUTPUT (col B / FY23A blank - no FY22A base). Assignment income (row 13): nil FY23A/FY24A (line not disclosed), Rs 159 Cr FY25A, Rs 439 Cr FY26A - modelled forward at ~0.20% of prior net advances. Effective tax ~25.0% (statutory). Deferred-tax forecast 0.')

section(ws, 59, 'Memo: Audited Gross Totals')
label(ws, 60, 'Total Revenue from Operations (memo, audited Ind-AS)')
label(ws, 61, 'Total Income (memo, audited Ind-AS) = Total Revenue from Ops + Other Income')
hist_trevops = [12757.04, 18845.22, 25745.57, 30981.74]
hist_totinc  = [12977.98, 19216.28, 26054.76, 31444.84]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}60', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}61', v)
for c in FCST:
    put(ws, f'{c}60', f'={c}5+{c}13+{c}15+{c}17+{c}19', 'formula')
    put(ws, f'{c}61', f'={c}60+{c}20', 'formula')
note(ws, 62, 'Rows 60/61 are the audited Ind-AS "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). Model NTI (row 25) = row 61 - Finance Costs (row 7) by construction; ties to the Company\'s disclosed "Net Income" (AR26 p94: 13,570 FY25A / 17,071 FY26A) and drives the Ratios tab.')

section(ws, 64, 'Dividend Data (FY2023A-26A audited)')
label(ws, 65, 'Dividend Per Share (Rs, on Rs 2 FV; "100%" = Rs 2.00)')
label(ws, 66, 'Equity Dividend for the Year (Rs Cr, approx = DPS x wtd-avg shares)')
label(ws, 67, 'Payout Ratio (%, of PAT)')
hist_dps = [2.00, 2.00, 2.00, 2.00]
for c, v in zip(HIST, hist_dps): put(ws, f'{c}65', v)
for c in ALLC:
    put(ws, f'{c}66', f'={c}65*BS!{c}10', 'formula')
    put(ws, f'{c}67', f'=IFERROR({c}66/{c}54,"n/m")', 'formula', numfmt=PCTFMT)
    if c in FCST:
        put(ws, f'{c}65', 2.00)
note(ws, 68, 'Cholamandalam has declared a dividend of "100% of face value" (Rs 2.00 per Rs 2 share) every year since FY2013 [AR26 p62-63 ; Q1FY27 PPT p11]. FY26: 65% interim (Rs 1.30, Feb-26) + 35% final (Rs 0.70). Cash "Dividend - Equity" Rs 168.14 Cr FY25A / Rs 169.60 Cr FY26A. Payout ~3% of PAT - a deliberate capital-retention policy for a high-growth compounder. FY27E-30E held at Rs 2.00/sh (payout falls further as EPS compounds).')

section(ws, 70, 'Per-Share Data (linked from BS)')
label(ws, 71, 'Weighted-avg Shares Outstanding (Cr, FV Rs 2)')
label(ws, 72, 'EPS (Rs)')
for c in ALLC:
    put(ws, f'{c}71', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}72', f'={c}54/{c}71', 'formula')

section(ws, 74, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 75, 'Assignment Income (%, of PRIOR-period Net Advances)')
label(ws, 76, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 77, 'Net Gain on FV Change Growth (%, YoY)')
label(ws, 78, 'Sale of Services Growth (%, YoY)')
label(ws, 79, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 80, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 81, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 82, 'Target Cost to Net Total Income (%) - solves "Other Expenses" residual')
label(ws, 83, 'Credit Cost / Impairment (%, of Average Gross Advances)')
label(ws, 84, 'Effective Tax Rate (%, of PBT)')
asgn_r   = [0.0020, 0.0020, 0.0020, 0.0020]
fee_g    = [0.18, 0.16, 0.15, 0.14]
fv_g     = [0.05, 0.05, 0.05, 0.05]
sos_g    = [0.05, 0.05, 0.05, 0.05]
oi_r     = [0.0020, 0.0020, 0.0020, 0.0020]
emp_rate = [0.0200, 0.0195, 0.0190, 0.0188]
dep_rate = [0.150, 0.150, 0.145, 0.140]
cti_tgt  = [0.3800, 0.3750, 0.3700, 0.3650]
cc_rate  = [0.0150, 0.0145, 0.0135, 0.0130]
tax_rate = [0.2500, 0.2500, 0.2500, 0.2500]
for c, v in zip(FCST, asgn_r):   put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g):    put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):     put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, sos_g):    put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, emp_rate): put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}84', v, numfmt=PCTFMT)
note(ws, 86, 'FY27E-30E drivers are calibrated to Cholamandalam\'s FY24A-26A history AND the Q1FY27 earnings-call guidance (28-Jul-2026 - see the Ratios "Management Guidance" block). Fee & Commission +14-18% (grows a touch faster than the book on cross-sell / insurance distribution - FY26A +23%). Employee cost ~1.9-2.0% of prior assets easing on operating leverage (FY26A 2.06%). Depreciation ~14-15% of prior Fixed Assets. "Other Expenses" (row 31) is the RESIDUAL that makes Total Opex hit the target Cost-to-Net-Income (row 82): 38.0% -> 36.5%, ~35-50 bps/yr improvement (FY26A 38.5%, down from 40.9% FY24A). Credit Cost 1.50% -> 1.30% of average gross advances: management GUIDED ~1.5% net credit cost for FY27 and delivered 1.5% already in Q1FY27 ("by end of this financial year, it will only improve"; CSEL NCL 6.7% -> 4.7%, VF also improving) - the Rs 200 Cr management overlay is fully intact / not consumed. Tax 25.0%. Blended yield held ~14.2% (management "hoping to hold" NIM at 8.2%; CV/gold mix + the Q1FY27 disbursement-recognition change - now on cheque-honoured date - marginally lift reported yields).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, summarised to model lines. FY23A-FY26A hardcoded [AR24 p148 ; AR26 p166]; each historical column ties EXACTLY to reported Total Assets (and to the AR26 p62 10-year highlights). FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 27) = exactly 0.00 every forecast year. Cholamandalam is NOT deposit-taking - all funding is wholesale ("Borrowings" row 14 = Debt Securities + Borrowings other than debt securities + Subordinated Liabilities).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital (FV Rs 2)')
label(ws, 7, 'Weighted-avg Shares Outstanding (Cr, FV Rs 2)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 10, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS')
label(ws, 11, 'Debt Securities (NCDs + CP + CCDs)')
label(ws, 12, 'Borrowings (Other than Debt Securities) - bank term loans + securitisation + ECB/FCNR + WCDL')
label(ws, 13, 'Subordinated Liabilities (sub-debt + PDI)')
label(ws, 14, 'Total Borrowings', bold=True)
label(ws, 15, 'Other Liabilities & Provisions (derivative liab + payables + other fin. liab. + provisions + non-fin.)')
label(ws, 16, 'Total Liabilities & Equity', bold=True)
hist_esc = [164.48, 168.06, 168.25, 170.48]
hist_sh  = [82.16, 83.08, 84.04, 84.42]        # weighted-avg basic shares (= PAT / EPS-basic); ties EPS as-reported
hist_oe  = [14131.57, 19388.45, 23459.15, 30233.54]
hist_ds  = [19682.41, 24812.76, 30133.99, 40636.05]
hist_bo  = [73186.19, 104511.13, 133791.98, 156528.78]
hist_sub = [4487.46, 5149.69, 11020.14, 13701.73]
hist_olp = [1863.40, 2420.68, 3074.08, 3799.27]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oe):  put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}15', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}10', f'={c}6/$B$54', 'formula')
    put(ws, f'{c}14', f'={c}11+{c}12+{c}13', 'formula', bold=True)
    put(ws, f'{c}16', f'={c}9+{c}14+{c}15', 'formula', bold=True)

section(ws, 18, 'Assets')
label(ws, 19, 'Loans (Net Advances, net of ECL)')
label(ws, 20, 'Investments (Gsec / T-bills / STRIPS liquidity book + strategic equity at cost)')
label(ws, 21, 'Fixed Assets (PP&E + CWIP + Intangibles + Intangibles under dev + Investment Property)')
label(ws, 22, 'Other Assets (derivative asset + receivables + other fin. + current & deferred tax + other non-fin. + held-for-sale)')
label(ws, 23, 'Cash & Bank Balances (balancing item)')
label(ws, 24, 'Total Assets', bold=True)
hist_loan = [104748.32, 144424.29, 181929.90, 217571.16]
hist_inv  = [3620.02, 4100.23, 6390.39, 6638.05]
hist_fa   = [459.07, 1569.59, 1782.85, 1895.45]
hist_oa   = [1726.68, 2036.51, 2143.77, 4353.80]
hist_cash = [2961.42, 4320.15, 9400.68, 14611.39]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}23', v)
for c in ALLC:
    put(ws, f'{c}24', f'=SUM({c}19:{c}23)', 'formula', bold=True)
label(ws, 26, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 27, 'Average Total Assets (Rs Cr)')
label(ws, 28, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}26', f'={c}19+{c}20', 'formula')
    put(ws, f'{c}27', f'=AVERAGE({p}24,{c}24)' if c != 'B' else f'={c}24', 'formula')
    put(ws, f'{c}28', f'={c}24-{c}16', 'check', numfmt=NUMFMT0)
note(ws, 29, 'Summary lines aggregate the audited sub-items. Borrowings (row 14) = Debt Securities (listed NCDs + commercial paper + the Rs 2,000 Cr FY24 CCDs) + Borrowings other than debt securities (bank term loans ~43% of the stack + securitisation ~15% + ECB/FCNR-B ~6%, fully hedged + WCDL/CC/STL ~7%) + Subordinated Liabilities (Tier-II sub-debt + perpetual debt instruments, PDI Rs 2,576 Cr at Mar-26). Total Borrowings ties to the AR26 p62 10-yr highlights (97,356 / 134,474 / 174,946 / 210,867). Other Assets (row 22) FY26A is inflated by the Rs 1,701 Cr derivative-asset MTM (hedge gain on the FX borrowing book; FY25A Rs 203 Cr) - the forecast normalises this ratio. Each FY23A-26A column ties to reported Total Assets to the rupee. FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 31, 'Memo: Borrowing Mix (%, of Total Borrowings) - FY26A (Mar-26) [Q1FY27 PPT p76]')
label(ws, 32, 'Bank Term Loans %')
label(ws, 33, 'Securitisation %')
label(ws, 34, 'Debentures (Private + Public) %')
label(ws, 35, 'Sub-debt / Tier II %')
label(ws, 36, 'ECB / FCNR-B % (fully hedged)')
label(ws, 37, 'CC / WCDL / STL + Commercial Paper + ICD + CCD %')
put(ws, 'E32', 0.42, numfmt=PCTFMT); put(ws, 'E33', 0.15, numfmt=PCTFMT)
put(ws, 'E34', 0.14, numfmt=PCTFMT); put(ws, 'E35', 0.07, numfmt=PCTFMT)
put(ws, 'E36', 0.07, numfmt=PCTFMT); put(ws, 'E37', 0.15, numfmt=PCTFMT)
note(ws, 38, 'Approx. borrowing mix at Mar-26 [Q1FY27 PPT p76 "Diversified Borrowings Profile"]: Bank Term Loans ~42% : Securitisation ~15% : Debentures (private + public) ~14% : CC/WCDL/STL + CP + ICD + CCD ~15% : Sub-debt (Tier II) ~7% : ECB/FCNR-B ~7% (fully hedged at drawdown - the FX hedge MTM sits in BS Other Assets / Other Liabilities). All foreign-currency borrowing is hedged. The instrument cost-of-funds build (Segment Profile Section 3) works off the three-bucket Debt-Securities / Borrowings-other / Subordinated split visible on this tab.')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'BSE / NSE Scrip Code')
label(ws, 42, 'FV per share (Rs)')
label(ws, 43, 'Promoter / Holding Company')
ws['E41'] = 'BSE 511243 / NSE CHOLAFIN'; ws['E41'].font = f_input()
ws['E42'] = 'Rs 2'; ws['E42'].font = f_input()
ws['E43'] = 'Cholamandalam Financial Holdings Ltd (Murugappa group)'; ws['E43'].font = f_input()
note(ws, 44, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV and dividend yield. FY24 equity raise: Rs 4,000 Cr composite QIP in Aug-2023 - Rs 2,000 Cr equity (1.69 Cr shares at Rs 1,180 -> Rs 1,996.61 Cr securities premium) + Rs 2,000 Cr Compulsorily Convertible Debentures (CCDs, sit in Debt Securities until converted) [AR24 p23, p52, p87-88]. CCD conversion progress [Q1FY27 call]: Rs 1,370 Cr converted to equity in FY26 (already in the FY26A share count / Other Equity), Rs 200 Cr in Jul-2026, remaining Rs 430 Cr expected to convert Oct-2026 - so ~Rs 630 Cr shifts from Debt Securities to equity during FY27E. Management called it "very small... not a game changer" on a ~Rs 2.2 lakh Cr borrowing base; it is NOT modelled (it would add ~Rs 630 Cr to FY27E Net Worth / Tier I, ~+20 bps CRAR, and ~0.4 Cr shares). No fresh equity raised since the FY24 QIP.')

section(ws, 46, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 47, 'Net Advances Growth Rate (%, YoY)')
label(ws, 48, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 49, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 50, 'Investments (% of Total Borrowings)')
label(ws, 51, 'Other Assets (% of Net Advances)')
label(ws, 52, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 54, 'Face Value (Rs)')
put(ws, 'B54', 2)
loan_g   = [0.22, 0.20, 0.19, 0.18]
bor_mult = [0.970, 0.970, 0.970, 0.970]
olp_pct  = [0.017, 0.017, 0.017, 0.017]
inv_pct  = [0.031, 0.031, 0.031, 0.031]
oa_pct   = [0.015, 0.015, 0.015, 0.015]
fa_g     = [0.08, 0.08, 0.07, 0.07]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}48', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}52', v, numfmt=PCTFMT)
note(ws, 56, 'Net Advances growth: FY26A actual +19.6% (BS Loans 181,930 -> 217,571; AUM +21.4%). Management GUIDED FY27 AUM growth of 22-23% on the Q1FY27 call ("23% we have already achieved, I think it is doable"; like-for-like disbursement growth ~20% ex the recognition change) - the model runs the on-book book at 22% (FY27E) tapering to 18% (FY30E) as the ~Rs 2.5 lakh Cr base compounds. Borrowings / Net Advances multiple ~0.97x (FY26A 0.969x). Investments ~3.1% of borrowings (Gsec / T-bill / STRIPS SLR + liquidity buffer + ~Rs 522 Cr strategic equity at cost, roughly constant). Other Liabilities anchored to ~1.7% of Net Advances (FY26A 1.75%). Other Assets normalised to ~1.5% of Net Advances (FY26A 2.00%, inflated by the Rs 1,701 Cr derivative MTM; FY25A 1.18%). Fixed Assets +7-8%/yr capex net of depreciation. Cash & Bank is the balancing plug (FY26A ~6.0% of assets) and stays positive (~4-6% of assets) across the forecast. Equity share capital & share count held flat - the remaining ~Rs 630 Cr of the FY24 CCDs converting to equity by Oct-2026 (management: "very small... not a game changer") is a MEMO, not modelled (see row 44 note).')

for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={p}6', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}54-PL!{c}66', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}47)', 'formula')
    put(ws, f'{c}14', f'={c}48*{c}19', 'formula')
    put(ws, f'{c}11', f'={c}14*($E$11/$E$14)', 'formula')
    put(ws, f'{c}12', f'={c}14*($E$12/$E$14)', 'formula')
    put(ws, f'{c}13', f'={c}14-{c}11-{c}12', 'formula')
    put(ws, f'{c}15', f'={c}49*{c}19', 'formula')
    put(ws, f'{c}20', f'={c}50*{c}14', 'formula')
    put(ws, f'{c}21', f'={p}21*(1+{c}52)-PL!{c}30', 'formula')
    put(ws, f'{c}22', f'={c}51*{c}19', 'formula')
    put(ws, f'{c}23', f'={c}16-{c}19-{c}20-{c}21-{c}22', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'SEGMENT P&L, YIELD & FUNDING PROFILE (Cholamandalam reports FOUR Ind AS 108 operating segments)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Segment Assets & Interest Income (audited Ind AS 108 - AR24 p197-198 ; AR26 p218-219)')
seg = [
 (5,  'Vehicle Finance - Segment Assets',        [66722.81, 84455.70, 101247.83, 119557.39]),
 (6,  'Loan Against Property - Segment Assets',   [20473.73, 29036.23, 38927.46, 45808.08]),
 (7,  'Home Loans - Segment Assets',             [8018.01, 13047.52, 18131.26, 22448.37]),
 (8,  'Other Loans (CSEL+SBPL+SME+Gold) - Segment Assets', [9521.30, 17810.46, 23623.35, 29792.68]),
 (9,  'Total Segment Assets', None),
]
for r, lab, vals in seg:
    if vals is None:
        label(ws, r, lab, bold=True)
        for c in HIST:
            put(ws, f'{c}{r}', f'=SUM({c}5:{c}8)', 'formula', numfmt=NUMFMT0, bold=True)
    else:
        label(ws, r, lab)
        for c, v in zip(HIST, vals):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
segii = [
 (11, 'Vehicle Finance - Interest Income',       [8073.59, 10376.09, 12879.22, 15180.05]),
 (12, 'Loan Against Property - Interest Income',  [2073.95, 2901.14, 4136.19, 5143.92]),
 (13, 'Home Loans - Interest Income',            [885.58, 1586.69, 2317.01, 2967.33]),
 (14, 'Other Loans - Interest Income',           [773.25, 2292.70, 3746.74, 4280.44]),
 (15, 'Unallocable - Interest Income',           [275.81, 457.06, 640.80, 800.89]),
 (16, 'Total Interest Income (ties PL row 5)', None),
]
for r, lab, vals in segii:
    if vals is None:
        label(ws, r, lab, bold=True)
        for c in HIST:
            put(ws, f'{c}{r}', f'=SUM({c}11:{c}15)', 'formula', numfmt=NUMFMT0, bold=True)
    else:
        label(ws, r, lab)
        for c, v in zip(HIST, vals):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
label(ws, 18, 'Vehicle Finance - implied yield (II / avg segment assets)')
label(ws, 19, 'Loan Against Property - implied yield')
label(ws, 20, 'Home Loans - implied yield')
label(ws, 21, 'Other Loans - implied yield')
for r, ar, sr in [(18, 11, 5), (19, 12, 6), (20, 13, 7), (21, 14, 8)]:
    for c in ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r}', f'=IFERROR({c}{ar}/AVERAGE({p}{sr},{c}{sr}),"n/a")', 'formula', numfmt=PCTFMT)
label(ws, 23, 'Segment PBT - Vehicle Finance')
label(ws, 24, 'Segment PBT - Loan Against Property')
label(ws, 25, 'Segment PBT - Home Loans')
label(ws, 26, 'Segment PBT - Other Loans')
label(ws, 27, 'Segment PBT - Unallocable')
label(ws, 28, 'Total PBT (ties PL row 44)', bold=True)
segpbt = [[2243.01, 2523.04, 2824.21, 3144.67], [728.79, 923.41, 1396.43, 2158.97],
          [296.02, 469.90, 693.12, 857.36], [48.62, 362.01, 577.77, 518.55],
          [283.25, 303.74, 245.34, 281.11]]
for i, arr in enumerate(segpbt):
    for c, v in zip(HIST, arr):
        put(ws, f'{c}{23+i}', v, numfmt=NUMFMT0)
for c in HIST:
    put(ws, f'{c}28', f'=SUM({c}23:{c}27)', 'formula', numfmt=NUMFMT0, bold=True)
note(ws, 30, 'Cholamandalam discloses a full segment P&L (Vehicle Finance / Loan Against Property / Home Loans / Other Loans + Unallocable). VF is ~55% of the book; LAP the fastest-growing on profitability (segment PBT Rs 729 Cr FY23A -> Rs 2,159 Cr FY26A). "Other Loans" bundles the newer Consumer & Small Enterprise Loans (CSEL, AUM Rs 15,113 Cr), Secured Business & Personal Loan (SBPL), SME (AUM Rs 9,338 Cr) and Gold (AUM Rs 1,804 Cr) [AR26 p28]. Implied segment yields (rows 18-21) are a computed cross-check; the P&L / BS are driven off the blended-yield and cost-of-funds builds below.')

section(ws, 32, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 33, 'Average Net Advances (Rs Cr)')
label(ws, 34, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 35, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 36, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 37, 'Memo: Model / Audited ratio (%)')
yld = [0.1414, 0.1454, 0.1420, 0.1425, 0.1420, 0.1415, 0.1410]   # C..I
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}34', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}33', f'=AVERAGE(BS!{p}19,BS!{c}19)', 'formula')
    put(ws, f'{c}35', f'={c}34*{c}33', 'formula', bold=True)
    put(ws, f'{c}36', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}37', f'=IFERROR({c}35/{c}36,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 39, 'The blended yield on AVERAGE net advances is calibrated so yield x average book reproduces audited Interest Income to ~100% for FY24A-FY26A (row 37 shows the tie). Implied blended yields - 14.1% (FY24A) / 14.5% (FY25A) / 14.2% (FY26A) - reflect the mix: high-yield Vehicle Finance and the newer Gold (~16-17% yield) / CSEL / SBPL books against lower-yield LAP and Home Loans. This single blended yield also carries the non-loan interest on the Gsec / T-bill / STRIPS liquidity book (folded in). FY23A / col B blank - no FY22A average base. FY27E-30E held ~14.2% -> 14.1%: management is "hoping to hold" NIM at the Q1FY27 level of 8.2% ("NIM will improve" on CV & gold mix, though hedged), and the Q1FY27 disbursement-recognition change (mortgage + used-vehicle disbursement now booked on cheque-honoured / bank-debit date, not handover) marginally LIFTS reported yields because the AUM denominator drops the not-yet-earning assets. This Model Interest Income (row 35) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 41, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 42, 'Debt Securities - period-end balance (Rs Cr)')
label(ws, 43, 'Borrowings other than Debt Securities - period-end balance')
label(ws, 44, 'Subordinated Liabilities - period-end balance')
label(ws, 45, 'Total Borrowings (check, = BS row 14)', bold=True)
label(ws, 47, 'Cost of Funds - Debt Securities (%)')
label(ws, 48, 'Cost of Funds - Borrowings other than Debt Securities (%, blended incl. securitisation & hedged ECB)')
label(ws, 49, 'Cost of Funds - Subordinated (%)')
label(ws, 50, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 52, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 53, 'Interest Expense - Borrowings other than Debt Securities (Rs Cr)')
label(ws, 54, 'Interest Expense - Subordinated (Rs Cr)')
label(ws, 55, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 56, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 57, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}42', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}43', f'=+BS!{c}12', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}44', f'=+BS!{c}13', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}45', f'={c}42+{c}43+{c}44', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds  = [None, 0.0850, 0.0830, 0.0785, 0.0790, 0.0780, 0.0772, 0.0768]   # B..I
cof_bo  = [None, 0.0778, 0.0795, 0.0725, 0.0732, 0.0722, 0.0715, 0.0710]
cof_sub = [None, 0.0900, 0.0910, 0.0870, 0.0872, 0.0870, 0.0865, 0.0860]
for c, v in zip(HIST + FCST, cof_ds):
    if v is not None: put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_bo):
    if v is not None: put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_sub):
    if v is not None: put(ws, f'{c}49', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}50', f'=IFERROR({c}55/AVERAGE({p}45,{c}45),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', f'={c}47*AVERAGE({p}42,{c}42)', 'formula')
    put(ws, f'{c}53', f'={c}48*AVERAGE({p}43,{c}43)', 'formula')
    put(ws, f'{c}54', f'={c}49*AVERAGE({p}44,{c}44)', 'formula')
    put(ws, f'{c}55', f'=SUM({c}52:{c}54)', 'formula', bold=True)
    put(ws, f'{c}56', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}57', f'=IFERROR({c}55/{c}56,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 59, 'Cholamandalam discloses interest expense in total, not a per-instrument RATE. Rates (rows 47-49) are MODELLED - calibrated so rate x AVERAGE(prior, current) instrument balance reproduces audited Finance Costs: FY24A-26A model/audited ~99-101% (row 57 shows the tie). FY26A per-instrument implied rates: Debt Securities ~7.9% (NCD coupons + CP); Borrowings-other ~7.4% BLENDED (bank term loans ~8%, pulled down by cheaper securitisation pass-through and the fully-hedged ECB/FCNR-B); Subordinated ~8.8% (Tier-II sub-debt + perpetual debt instrument coupons). Blended CoF ~7.45% (Q4FY26 company-reported quarterly CoF ~6.6-6.7% is on a different, assets base). FY23A / col B left blank (no FY22A average base). FY27E-30E: management GUIDED cost of funds FLAT for FY27 as a % of average assets (Q1FY27 call - baking in a 25-50 bps repo hike; incremental CoF up ~10 bps, H1 low / H2 higher), then a gentle ease FY28-30 as the FY24-25 repo-hike vintages roll off; blended CoF ~7.45% (FY27E) -> ~7.35%. Bank loans are ~50% of borrowings (of which ~25-30% MCLR-linked, at 1-3M MCLR with no premium, the rest benchmarked/fixed). This Total (row 55) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 61, '4. Company-Disclosed Operating Parameters (%, reference only - Q1FY27 PPT p11, p19)')
label(ws, 62, 'Net Income Margin / NIM (standalone, on assets)')
label(ws, 63, 'Cost of Funds (standalone, on assets)')
label(ws, 64, 'Cost to Net Income (standalone)')
label(ws, 65, 'Loan Losses & Provisions (standalone, on assets)')
label(ws, 66, 'Return on Total Assets - PBT (standalone)')
label(ws, 67, 'Return on Equity - PAT (standalone)')
co_nim = [0.077, 0.075, 0.077, 0.080]
co_cof = [0.061, 0.069, 0.071, 0.068]
co_cti = [0.385, 0.409, 0.393, 0.385]
co_llp = [0.009, 0.010, 0.014, 0.016]
co_roa = [0.038, 0.034, 0.033, 0.033]
co_roe = [0.206, 0.206, 0.198, 0.197]
for c, arr in zip(range(62, 68), [co_nim, co_cof, co_cti, co_llp, co_roa, co_roe]):
    for cc, v in zip(HIST, arr):
        put(ws, f'{cc}{c}', v, numfmt=PCTFMT)
note(ws, 69, 'Source: Q1FY27 PPT p11 (15-year snapshot) and p19 (quarterly). Cholamandalam quotes NIM / cost / loss ratios on AVERAGE TOTAL ASSETS, close to this model\'s basis. Company NIM 7.7% (FY23A) -> 8.0% (FY26A) -> 8.2% (Q1FY27); Cost-to-Net-Income 38.5% (FY23A) / 40.9% (FY24A) / 39.3% (FY25A) / 38.5% (FY26A); ROE ~19.7-21.2%; RoTA-PBT ~3.3-3.7%. Q1FY27 CALL GUIDANCE: PBT-ROTA "3.5% is a minimum number we have said" (delivered 3.7% in Q1FY27); net credit cost ~1.5% for FY27 (hit in Q1); AUM growth 22-23%; cost of funds flat for FY27; NIM "hoping to hold" 8.2%. These are the calibration targets for the FY27E-30E driver set.')

section(ws, 71, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 72, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 73, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 74, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}19,BS!{c}19),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}14,BS!{c}14),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'={c}72-{c}73', 'formula', numfmt=PCTFMT)

section(ws, 76, '6. Subsidiary Snapshot (memo - consolidated group is < 0.3% above standalone PAT)')
label(ws, 77, 'Cholamandalam Securities Ltd (100%) - equity broking')
label(ws, 78, 'Cholamandalam Leasing Ltd (100%, formerly Chola Home Finance)')
ws['B77'] = 'Small broking arm; consolidated into CIFC.'; ws['B77'].font = f_input()
ws['B78'] = 'Dormant / small leasing vehicle.'; ws['B78'].font = f_input()
ws.column_dimensions['B'].width = 32
note(ws, 80, 'Consolidated PAT FY26A Rs 5,232.61 Cr vs standalone Rs 5,219.59 Cr (FY25A Rs 4,262.70 vs 4,258.53) [AR26 p94] - the lending business is ~100% inside the standalone entity. The Murugappa group\'s general-insurance arm (Cholamandalam MS General Insurance) and risk-services JV sit under the HOLDING company (Cholamandalam Financial Holdings Ltd), NOT under CIFC. Standalone is the sole modelling basis; consolidated is an Executive-Summary memo only.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}35", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}55", 'formula')
    put(ws, f'{c}13', f'={c}75*BS!{p}19', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}76)', 'formula')
    put(ws, f'{c}17', f'={p}17*(1+{c}77)', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}78)', 'formula')
    put(ws, f'{c}20', f'={c}79*BS!{p}23', 'formula')
    put(ws, f'{c}29', f'={c}80*BS!{p}23', 'formula')
    put(ws, f'{c}30', f'={c}81*BS!{p}21', 'formula')
    put(ws, f'{c}31', f'={c}82*{c}25-{c}29-{c}30', 'formula')
    put(ws, f'{c}40', f"={c}83*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}48', f'={c}84*{c}44', 'formula')
    put(ws, f'{c}49', 0, 'formula')
    put(ws, f'{c}50', 0, 'formula')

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
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = Gross Stage 3 (Ind-AS)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}19', 'formula')
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.0301, 0.0248, 0.0281, 0.0305, 0.0290, 0.0275, 0.0265, 0.0255]
s2 = [0.0368, 0.0219, 0.0253, 0.0247, 0.0245, 0.0240, 0.0235, 0.0230]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Stage % anchored to the audited Note-9.1 stage-wise gross carrying amounts, FY23A-FY26A [AR24 p166-167 ; AR26 p166, p184-185] (Term loans + Bills discounted + Finance lease): Stage 3 gross Rs 3,222 / 3,645 / 5,213 / 6,767 Cr; Stage 2 gross Rs 3,943 / 3,222 / 4,697 / 5,486 Cr; total gross carrying Rs 107,077 / 146,945 / 185,340 / 221,942 Cr. Model base (row 5) = BS Net Advances (per reference-model convention), so absolute Rs figures run ~2% below the audited gross carrying amount; the Gross-Stage-3 / NNPA / PCR PERCENTAGES come out right. NOTE Cholamandalam ALSO reports an RBI / IRACP GNPA (whole-borrower, 90-dpd) which runs ~140 bps HIGHER than Ind-AS Gross Stage 3 - both are shown in Section 6. FY27E-30E: Stage 3 modelled to ease gently 3.05% -> 2.55% as the Vehicle Finance cycle turns and the newer CSEL / SBPL books season (per AR26 MD&A); Stage 2 ~2.3%.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.00445, 0.00386, 0.00361, 0.00347]
cov2 = [0.1020, 0.0889, 0.0888, 0.0809]
cov3 = [0.4600, 0.4645, 0.4527, 0.4729]
for c, v in zip(HIST, cov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
fcov1 = [0.0035, 0.0035, 0.0035, 0.0035]
fcov2 = [0.0850, 0.0850, 0.0850, 0.0850]
fcov3 = [0.4700, 0.4700, 0.4800, 0.4800]
for c, v in zip(FCST, fcov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(FCST, fcov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(FCST, fcov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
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
note(ws, 24, 'Coverage ratios from the audited Note-9.1 ECL allowance by stage [AR24 p167 ; AR26 p185]: total ECL Rs 2,329 / 2,521 / 3,410 / 4,370 Cr FY23A-26A; Stage 3 coverage (PCR) 46.0 / 46.5 / 45.3 / 47.3% (company-quoted "Coverage Ratio - Stage 3" 45.3% Mar-25 -> 47.3% Mar-26 - ties). Stage 2 coverage is structurally high (~8-10%) - a large share of the Stage 2 book is Vehicle Finance with LGDs that reflect collateral recovery timing. FY27E-30E: PCR held ~47-48%; Stage 1 / Stage 2 coverage held at recent levels. Applied to the model base (BS Net Advances) the bottom-up Total ECL reproduces the audited figure to within ~1-2%.')

section(ws, 26, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 27, 'Gross Stage 3 (Rs Cr)')
label(ws, 28, 'Net Stage 3 (Rs Cr) = Gross Stage 3 - Stage 3 ECL')
label(ws, 29, 'Gross Stage 3 (%, of Gross Advances)')
label(ws, 30, 'Net Stage 3 (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Stage 3 ECL / Gross Stage 3')
for c in ALLC:
    put(ws, f'{c}27', f'={c}11', 'formula')
    put(ws, f'{c}28', f'={c}27-{c}21', 'formula')
    put(ws, f'{c}29', f'=IFERROR({c}27/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f'=IFERROR({c}28/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}21/{c}11,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 33, '4. ECL Provision Movement & Reconciliation to PL')
label(ws, 34, 'Opening ECL Balance (Rs Cr)')
label(ws, 35, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 36, 'Impairment per PL (Rs Cr)')
label(ws, 37, 'CHECK: Bottom-Up ECL Movement vs PL Impairment (gap = write-offs net of recoveries)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}34', 2328.68 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}35', f'={c}22', 'formula')
    put(ws, f'{c}36', f'=+PL!{c}40', 'formula')
    put(ws, f'{c}37', f'=({c}35-{c}34)-{c}36', 'check', numfmt=NUMFMT0)
note(ws, 38, 'The gap (row 37) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge, while (Closing - Opening ECL) is only the loan-ECL STOCK movement; the difference is write-offs net of recoveries. Cholamandalam write-offs (incl. loss on disposal of repossessed collateral) ran Rs 838 / 1,120 / 1,602 / 2,567 Cr FY23A-26A (Section 6). FY23A opening ECL is the audited 1-Apr-2022 figure (Rs 2,328.68 Cr) [AR24 p167]. Kept as an independent cross-check only.')

section(ws, 40, '5. Credit Cost')
label(ws, 41, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}36/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 43, '6. Memo: RBI / IRACP GNPA, Write-offs & Management Overlay')
label(ws, 44, 'GNPA - RBI / IRACP basis (%, whole-borrower 90-dpd)')
label(ws, 45, 'NNPA - RBI / IRACP basis (%)')
label(ws, 46, 'Gross Stage 3 - Ind-AS (%, memo, = row 29)')
label(ws, 47, 'Bad Debts Written Off incl. loss on disposal of collateral (Rs Cr)')
label(ws, 48, 'Write-off (%, of Gross Advances)')
label(ws, 49, 'Management Overlay carried in ECL (Rs Cr)')
rbignpa = [0.046, 0.035, 0.040, 0.044]
rbinnpa = [0.031, 0.023, 0.026, 0.029]
for c, v in zip(HIST, rbignpa): put(ws, f'{c}44', v, numfmt=PCTFMT)
for c, v in zip(HIST, rbinnpa): put(ws, f'{c}45', v, numfmt=PCTFMT)
wo = [837.54, 1119.77, 1601.63, 2566.70]
for c, v in zip(HIST, wo): put(ws, f'{c}47', v)
for c in ALLC:
    put(ws, f'{c}46', f'={c}29', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}48', f'=IFERROR({c}47/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
put(ws, 'E49', 200.0, numfmt=NUMFMT0)
note(ws, 50, 'Cholamandalam reports BOTH an Ind-AS Gross Stage 3 (rows 27-29, ~2.5-3.0%) AND an RBI / IRACP GNPA (row 44, ~3.5-4.6%) - the RBI basis classifies the whole borrower at 90+ dpd, so it runs ~140 bps higher [Q1FY27 PPT p11 15-yr snapshot ; AR26 p30]. FY22A GNPA-RBI was 6.8% (Covid + new RBI NPA norms) and has since improved. Write-offs (row 47) include loss on disposal of repossessed vehicles (Rs 567 Cr FY23A / Rs 517 Cr FY24A) - the real loss engine for a vehicle-finance NBFC. Management overlay Rs 200 Cr created Q4FY26 and RETAINED (0.09% of FY26 average assets) [AR26 p94 ; Q4FY26 PPT p19] - the Q1FY27 call confirmed it is "fully intact... not been consumed", with a view to be taken at FY27 year-end (a release would be upside to FY27 PAT, not modelled). FY27E-30E RBI GNPA not separately modelled - it tracks Ind-AS Stage 3 with a ~140 bps add-on.')

section(ws, 52, '7. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT p8, p21]')
label(ws, 53, 'Gross Stage 3 - Ind-AS (%)')
label(ws, 54, 'Net Stage 3 - Ind-AS (%)')
label(ws, 55, 'Provision Coverage Ratio - Stage 3 (%)')
label(ws, 56, 'GNPA - RBI / IRACP (%)')
label(ws, 57, 'NNPA - RBI / IRACP (%)')
put(ws, 'B53', 0.0329, numfmt=PCTFMT); put(ws, 'B54', 0.0178, numfmt=PCTFMT)
put(ws, 'B55', 0.4573, numfmt=PCTFMT); put(ws, 'B56', 0.0450, numfmt=PCTFMT)
put(ws, 'B57', 0.0295, numfmt=PCTFMT)
note(ws, 58, 'Reference only [Q1FY27 PPT p8, p21 ; Q1FY27 call]. Ind-AS Gross Stage 3 3.29% (Mar-26 3.05%), Net Stage 3 1.78%, PCR 45.7%; RBI GNPA 4.50% (Q1FY26 4.29%), RBI NNPA 2.95%. The Q4->Q1 rise was smaller than a year earlier (Stage 3 +13 bps YoY vs +45 bps last year; Stage 2 -33 bps YoY; VF Stage 3 3.84% Mar-26 -> 4.05% Jun-26, +20 bps vs +45 bps last year). Management: seasonal U-shape, "quarter 4 to quarter 1 there is always a slight jump... then improving", confident FY27 asset quality beats FY26. PCR dipped sequentially only because some fully-provided VF cases were written off. Not naively extrapolated across the forecast.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC - Upper Layer)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (audited RBI disclosure - AR24 p240 ; AR26 p257)')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [14337.71, 19071.71, 23439.10, 28988.17]
hist_t2 = [2281.16, 4383.60, 8677.91, 8809.69]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [300, 300, 300, 300]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}54-PL!{c}66', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Tier I / Tier II / RWA are the audited RBI Scale-Based-Regulation disclosure [AR24 p240 xv ; AR26 p257 XVI]: Tier I Rs 14,338 / 19,072 / 23,439 / 28,988 Cr; Tier II Rs 2,281 / 4,384 / 8,678 / 8,810 Cr (Tier II jumped FY25 on Rs 4,760 Cr sub-debt; Rs 2,502 Cr more FY26). PDI (perpetual debt, in Tier I) closing balance Rs 2,576 Cr at Mar-26 = 8.89% of Tier I. FY27E-30E: Tier I rolls forward as prior + PAT - Dividend (no equity raised since the FY24 QIP; payout ~3%); Tier II modelled with a Rs 300 Cr/yr increment (steady sub-debt issuance).')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [96992.70, 126298.79, 162651.93, 196827.32]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}24', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.81, 0.81, 0.81, 0.81]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'Audited RWA (row 16): Rs 96,993 / 126,299 / 162,652 / 196,827 Cr FY23A-26A. Implied RWA / Total Assets ran ~0.85x (FY23A) easing to ~0.80x (FY26A) - below 1.0x because a large share of the book is secured vehicle / property finance carrying sub-100% risk weights, and the Gsec / T-bill liquidity book carries near-zero. FY27E-30E holds ~0.81x.')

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
rep_crar = [0.1713, 0.1857, 0.1975, 0.1921]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (17.13 / 18.57 / 19.75 / 19.21% FY23A-26A - row 25) is the audited disclosure; the modelled roll-forward (row 23) reproduces it by construction off the hardcoded Tier I / Tier II / RWA. The FY23A->FY25A climb is the FY24 QIP (Rs 4,000 Cr) plus heavy Tier-II sub-debt issuance; the small FY26A dip (19.75 -> 19.21%) is RWA compounding ~21%/yr against Tier I that grows only on retained profit (payout ~3%, no equity raise). Model CRAR drifts toward ~18-19% across the forecast - above the RBI 15% NBFC-UL minimum but the THINNEST cushion in the retail-NBFC peer set. Management (Q1FY27 call): CRAR 19.81% / Tier I 14.81% at Jun-26 gives "ample headroom", no capital-raise plans. NOT modelled: ~Rs 630 Cr of the FY24 CCDs (Rs 200 Cr Jul-2026 + Rs 430 Cr expected Oct-2026) convert to equity during FY27 - roughly +Rs 630 Cr to Tier I and ~+20 bps CRAR; management called it "very small... not a game changer".')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026) [Q1FY27 PPT p8]')
label(ws, 29, 'CRAR - standalone (%)')
label(ws, 30, 'Tier I - standalone (%)')
label(ws, 31, 'Leverage - standalone (x, Total Assets / Net Worth approx.)')
put(ws, 'B29', 0.1981, numfmt=PCTFMT); put(ws, 'B30', 0.1481, numfmt=PCTFMT)
put(ws, 'B31', 8.0, numfmt=XRAT)
note(ws, 32, 'Reference only [Q1FY27 PPT p8, p20]. Standalone CRAR 19.81% / Tier I 14.81% at 30-Jun-2026; Total Assets Rs 2,55,648 Cr / Net Worth Rs 32,078 Cr -> leverage ~8.0x.')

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

section(ws, 4, '1. Standalone AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (assignment / securitisation off-book pool + principal-vs-carrying) (Rs Cr)')
label(ws, 7, 'Total AUM (incl. off-book)', bold=True)
label(ws, 8, 'Average Total AUM (Rs Cr)')
label(ws, 9, 'AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 217571.16)
put(ws, 'B6', 25058.84)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.15, 0.15, 0.13, 0.12]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}19', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 217,571 Cr (BS Loans); the Rs 25,059 Cr "gap" reconciles to Cholamandalam\'s disclosed total AUM of Rs 242,630 Cr [AR26 p30] - it is the off-book assigned / securitised pool plus principal-vs-Ind-AS-carrying differences. (Note the Company also quotes a narrower "Business AUM (net of provisions)" of Rs 224,334 Cr.) FY27E-30E: on-book from the BS build; the gap grown ~12-15%/yr. This row 7 feeds the Executive Summary AUM line.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Branch Network (nos.)')
label(ws, 16, 'Customers (million, period-end)')
label(ws, 17, 'AUM - Vehicle Finance (Rs Cr)')
label(ws, 18, 'AUM - Loan Against Property (Rs Cr)')
label(ws, 19, 'AUM - Home Loans (Rs Cr)')
label(ws, 20, 'AUM - CSEL + SBPL + SME + Gold (Rs Cr)')
disb    = [111642, 136000, 160000, 185000, 211000]
branch  = [1761, 2000, 2230, 2450, 2650]
custm   = [47.5, 55.0, 62.0, 69.0, 76.0]
aum_vf  = [119558, 141000, 163000, 187000, 212000]
aum_lap = [52295, 64000, 77000, 91000, 106000]
aum_hl  = [22688, 27800, 33500, 39500, 46000]
aum_oth = [48089, 61000, 75000, 90000, 106000]
for c, v in zip(DA_ALL, disb):    put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, branch):  put(ws, f'{c}15', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, custm):   put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_vf):  put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_lap): put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_hl):  put(ws, f'{c}19', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_oth): put(ws, f'{c}20', v, numfmt=NUMFMT0)
note(ws, 22, 'FY26A actuals [AR26 p28, p30, p62]: disbursements Rs 111,642 Cr (+11%), 1,761 branches across 26 states + 7 UTs, 47.5 mn+ customers. AUM by product Mar-26: Vehicle Finance Rs 119,558 Cr / LAP Rs 52,295 Cr / Home Loans Rs 22,688 Cr / Other (CSEL Rs 15,113 + SME Rs 9,338 + Gold Rs 1,804 + SBPL) Rs 48,089 Cr. FY27E-30E: disbursements ~+22% FY27 (Q1FY27 call growth guidance; Gold targeted to Rs 5,000 Cr / +360 branches; VF +125 resident-locations -> branches) tapering to ~+14%; product AUM tracks the segment growth rates. Volume/reach memos only - the P&L / BS are driven off the balance-sheet build. Q1FY27 product AUM for reference: VF Rs 124,132 Cr (+19%), LAP Rs 54,130 Cr (+23%), HL Rs 23,644 Cr (+22%), CSEL Rs 15,884 Cr (+12%), SME Rs 9,923 Cr (+39%), SBPL Rs 3,730 Cr (+40%), Gold Rs 2,143 Cr.')

section(ws, 24, '3. Memo: Annual History (Rs Cr) [AR26 p30 ; Q1FY27 PPT p11]')
ws['B25'] = 'FY22A'; ws['C25'] = 'FY23A'; ws['D25'] = 'FY24A'; ws['E25'] = 'FY25A'; ws['F25'] = 'FY26A'
for cc in ['B25', 'C25', 'D25', 'E25', 'F25']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 26, 'Disbursements (Rs Cr)')
label(ws, 27, 'AUM - total (Rs Cr)')
label(ws, 28, 'Business AUM - net of provisions (Rs Cr)')
label(ws, 29, 'PAT - standalone (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [35490, 66532, 88725, 100869, 111642]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [82904, 112782, 153718, 199876, 242630]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [76907, 106498, 145572, 184746, 224334]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [2147, 2666, 3423, 4259, 5220]): put(ws, f'{cc}29', v, numfmt=NUMFMT0)
note(ws, 31, 'AUM 3-yr CAGR (FY23A-26A) ~29%; growth decelerated 36% -> 30% -> 21%. Disbursement growth 87% (FY23A) -> 11% (FY26A) as the base compounded and the vehicle-finance cycle softened. PAT CAGR (FY22A-26A) ~25%.')

section(ws, 33, '4. Q1FY27A Reference (quarter ended 30-Jun-2026) [Q1FY27 PPT p8, p19]')
label(ws, 34, 'Disbursements (Rs Cr)')
label(ws, 35, 'AUM - total (Rs Cr)')
label(ws, 36, 'Business AUM (Rs Cr)')
label(ws, 37, 'PAT - standalone (Rs Cr)')
put(ws, 'B34', 29612, numfmt=NUMFMT0); put(ws, 'B35', 254392, numfmt=NUMFMT0)
put(ws, 'B36', 233586, numfmt=NUMFMT0); put(ws, 'B37', 1654, numfmt=NUMFMT0)
note(ws, 38, 'Q1FY27 disbursements Rs 29,612 Cr (+22% YoY), total AUM Rs 254,392 Cr (+23%), Business AUM Rs 233,586 Cr (+22%), standalone PAT Rs 1,654 Cr (+46%), PBT Rs 2,220 Cr (+45%), ROE 21.2%, NIM 8.2%. A strong start with vehicle-finance demand recovering. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'FY26A']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - CHOLAMANDALAM STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor presentations (p19 "Profit and Loss Statement (As per IND AS)" + p20-21 balance sheet / stage-wise). "Net Income" = Total Income - Finance Charges (Company basis). FY26A = audited full year. Q3FY26 Net Credit Losses include a Rs 64 Cr ARC-sale impact in Home Loans (recovery proceeds sit in Other Income). Q4FY26 Net Credit Losses include the Rs 200 Cr management overlay (0.35% of Q4 average assets).')

qd = {
 6:  ('Disbursements', [24325, 24442, 29962, 32913, 29612, 111642]),
 7:  ('Assets Under Management (period-end)', [207663, 214906, 227770, 242630, 254392, 242630]),
 8:  ('Total Income', [7331, 7590, 7985, 8539, 8933, 31445]),
 9:  ('Finance Charges', [3466, 3516, 3643, 3749, 4003, 14374]),
 10: ('Net Income (NTI = Total Income - Finance Charges)', [3865, 4075, 4342, 4789, 4930, 17071]),
 11: ('Operating Expenses', [1453, 1617, 1699, 1805, 1787, 6574]),
 12: ('Net Credit Losses (P&L Impairment)', [882, 897, 910, 846, 922, 3536]),
 13: ('Profit Before Tax', [1530, 1561, 1733, 2137, 2220, 6961]),
 14: ('Tax', [394, 405, 445, 497, 567, 1741]),
 15: ('Profit After Tax', [1136, 1155, 1288, 1641, 1654, 5220]),
 16: ('NIM (%, on assets)', [0.078, 0.079, 0.080, 0.084, 0.082, 0.080]),
 17: ('Cost of Funds (%, on assets)', [0.070, 0.068, 0.067, 0.066, 0.067, 0.068]),
 18: ('Return on Total Assets - PBT (%)', [0.031, 0.030, 0.032, 0.038, 0.037, 0.033]),
 19: ('Return on Total Assets - PAT (%)', [0.023, 0.022, 0.024, 0.029, 0.028, 0.025]),
 20: ('Cost to Net Income (%)', [0.376, 0.397, 0.391, 0.377, 0.363, 0.385]),
 21: ('Gross Stage 3 (Rs Cr)', [6040, 6627, 7013, 6767, 7565, 6767]),
 22: ('ECL Provisions - Stage 3 (Rs Cr)', [2640, 2865, 3018, 3200, 3459, 3200]),
 23: ('Coverage Ratio - Stage 3 (%)', [0.437, 0.432, 0.430, 0.473, 0.457, 0.473]),
 24: ('Gross Stage 3 (%, of Gross Advances)', [None, None, None, 0.0305, 0.0329, 0.0305]),
 25: ('GNPA - RBI / IRACP (%)', [0.0429, None, None, 0.044, 0.0450, 0.044]),
 26: ('CRAR (%, standalone)', [None, None, None, 0.1921, 0.1981, 0.1921]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (16, 17, 18, 19, 20, 23, 24, 25, 26):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
ws.column_dimensions['A'].width = 50
note(ws, 28, 'The quarterly shape shows a clear H2 recovery: PAT rose Rs 1,136 -> 1,155 -> 1,288 -> 1,641 Cr through FY26, NIM widened 7.8% -> 8.4%, cost of funds fell 7.0% -> 6.6% as repo cuts fed through, and RoTA-PBT jumped to 3.8% in Q4. Stage-3 coverage stepped up to 47.3% in Q4 (incl. the Rs 200 Cr overlay). Q1FY27 carried the momentum (PAT +46% YoY, RoTA-PBT 3.7%, NIM 8.2%, net credit cost 1.5% - the full-year guidance hit in Q1). NOTE Q1FY27 disbursements (Rs 29,612 Cr, +22%) are on a MORE CONSERVATIVE basis - from this quarter mortgage (HL/LAP/SBPL) and used-vehicle disbursements are recognised on cheque-honoured / bank-debit date, not cheque-handover; like-for-like growth was ~20% for HL/LAP. The series aligns from Q2FY27.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'CHOLAMANDALAM INVESTMENT & FINANCE - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 1500
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 25), 12: ('Total Operating Expenses', 32),
         14: ('Impairment (Loan Losses & Provisions)', 40), 15: ('Profit Before Tax', 44),
         16: ('Tax', 51), 17: ('Profit After Tax (PAT)', 54)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
label(ws, 18, 'Total Income (memo)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}22*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}37*10', 'formula')
    put(ws, f'{c}18', f'=+PL!{c}61*10', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Capital', 6), 22: ('Reserves & Other Equity', 8), 23: ('Net Worth', 9),
         24: ('Total Borrowings', 14), 25: ('Other Liabilities & Provisions', 15),
         26: ('Total Liabilities & Equity', 16),
         27: ('Investments', 20), 28: ('Advances (Net)', 19), 29: ('Fixed Assets', 21),
         30: ('Other Assets', 22), 31: ('Cash & Bank Balances', 23), 32: ('Total Assets', 24)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 26, 32)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 26, 32)))

section(ws, 34, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 34, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 28, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 28}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 47, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 47, ALLC, YALL)
for r in [23, 24, 28, 32]:
    put(ws, f'A{r + 26}', ws[f'A{r}'].value); ws[f'A{r + 26}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 26}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 60, 'Asset Quality')
set_years(ws, 60, ALLC, YALL)
label(ws, 61, 'Gross Stage 3 - Ind-AS (%)')
label(ws, 62, 'Net Stage 3 - Ind-AS (%)')
label(ws, 63, 'Provision Coverage Ratio, PCR (%)')
label(ws, 64, 'GNPA - RBI / IRACP (%)')
label(ws, 65, 'Total ECL Provision (Rs Mn)')
label(ws, 66, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 67, 'Write-off (%, of Gross Advances)')
for c in ALLC:
    put(ws, f'{c}61', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}62', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}63', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}44", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}22*10", 'formula')
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}48", 'formula', numfmt=PCTFMT)

section(ws, 69, 'Yields / Costs / Margins')
set_years(ws, 69, ALLC, YALL)
label(ws, 70, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 71, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 72, 'Spread (%) = Yield - Cost of Funds')
label(ws, 73, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 74, 'NTI / Average Total Assets (%) - cf. company-quoted NIM (on a smaller avg base)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}70', f"=+'Segment Profile'!{c}72", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f"=+'Segment Profile'!{c}73", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}72', f'={c}70-{c}71', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f'=IFERROR({c}9/(AVERAGE(BS!{p}26,BS!{c}26)*10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}11/(AVERAGE(BS!{p}24,BS!{c}24)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 76, 'Other Operating Indicators')
set_years(ws, 76, ALLC, YALL)
label(ws, 77, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 78, 'Interest Income / Total Income (%)')
label(ws, 79, 'Non-Interest & Other Income / Total Income (%)')
label(ws, 80, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 81, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}77', f"=+PL!{c}34", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}78', f'={c}7/{c}18', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}79', f'={c}10/{c}18', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f'={c}24/{c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}81', f'={c}32/{c}23', 'formula', numfmt=XRAT)

section(ws, 83, 'Capital Adequacy')
set_years(ws, 83, ALLC, YALL)
label(ws, 84, 'CRAR (%)')
label(ws, 85, 'Tier I (%)')
label(ws, 86, 'RWA / Total Assets (x)')
for c in ALLC:
    put(ws, f'{c}84', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}85', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}86', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=XRAT)

section(ws, 89, 'Valuation Table')
set_years(ws, 89, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 90), ('Shares in Issue (Mn, FV Rs 2)', 91), ('EPS (Rs)', 92),
               ('EPS Growth (%)', 93), ('PE (x)', 94), ('Book Value per Share (Rs)', 95), ('P/BV (x)', 96),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 97), ('P/ABV (x)', 98),
               ('ROAA (%) = PAT / Average Total Assets', 99), ('ROAE (%) = PAT / Average Net Worth', 100),
               ('Dividend Per Share (Rs)', 101), ('Dividend Yield (%)', 102)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}90', f'={c}17', 'formula')
    put(ws, f'{c}91', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}92', f'=+PL!{c}72', 'formula')
    put(ws, f'{c}93', f'=IFERROR({c}92/{p}92-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}94', f'=IF(ISNUMBER($B$3),$B$3/{c}92,"n.m.")', 'formula')
    put(ws, f'{c}95', f'={c}23/{c}91', 'formula')
    put(ws, f'{c}96', f'=IF(ISNUMBER($B$3),$B$3/{c}95,"n.m.")', 'formula')
    put(ws, f'{c}97', f"=({c}23-'Asset Quality'!{c}28*10)/{c}91", 'formula')
    put(ws, f'{c}98', f'=IF(ISNUMBER($B$3),$B$3/{c}97,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}99', f'={c}17/{c}32', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}100', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}99', f'={c}17/AVERAGE({p}32,{c}32)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}100', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}101', f'=+PL!{c}65', 'formula')
    put(ws, f'{c}102', f'=IF(ISNUMBER($B$3),{c}101/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 103, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield to populate. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods. Book Value per Share ties to the AR26 p62 10-yr highlights (Rs 174.0 / 232.6 / 281.0 / 356.8 FY23A-26A). EPS ties as-reported (Rs 32.45 / 41.20 / 50.67 / 61.83).')

section(ws, 105, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 105, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 106), ('Less: Cost of Funds (Finance Costs)', 107),
               ('Net Interest Margin', 108), ('Add: Non-Interest & Other Income', 109),
               ('Less: Operating Expenses', 110), ('Less: Impairment / Credit Cost', 111),
               ('PBT Margin', 112), ('Less: Tax', 113),
               ('ROAA', 114), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 115),
               ('ROAE (%) = ROAA x Leverage', 116)]:
    label(ws, r, lab, bold=(r == 116))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}32,{c}32)' if c != 'B' else f'{c}32'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}106', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}108', f'={c}106-{c}107', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'={c}108+{c}109-{c}110-{c}111', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'={c}112-{c}113', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}116', f'={c}114*{c}115', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 118, 'All Du Pont lines are on AVERAGE TOTAL ASSETS = (opening + closing) / 2. ROAE (row 116, ~19-20%) ties well to Cholamandalam\'s company-reported ROE (19.7-20.6%). The asset-based ratios run ~15-40 bps BELOW the company-quoted figures because Cholamandalam averages over a smaller/quarterly base: model NIM (NTI/avg assets) ~7.6% FY26A vs company "Net Income Margin" 8.0%; model RoTA-PBT ~3.1% FY26A vs company 3.3%; model RoTA-PAT ~2.3% vs company 2.5%. FY23A (col B) is further understated - no FY22A opening balance in the model, so the FY23A average uses closing only. Management\'s Q1FY27 guidance (PBT-ROTA 3.5% floor, NIM held 8.2%) is on the COMPANY basis - the model\'s FY27E-30E RoTA-PBT of ~3.2-3.4% (model basis) corresponds to ~3.4-3.6% on the company basis, i.e. at/above the guided floor. Same definitional caveat as the companion Bajaj Finance and Sundaram Finance models.')

section(ws, 120, 'Reference - Management Guidance (Q1FY27 Earnings Call, 28-Jul-2026)')
label(ws, 121, 'Growth')
label(ws, 122, 'Credit Cost')
label(ws, 123, 'Margins / Cost of Funds')
label(ws, 124, 'Profitability')
label(ws, 125, 'Capital')
label(ws, 126, 'Segments')
ref = {
 121: 'AUM growth 22-23% held for FY27 ("23% we have already achieved... doable"; "we can still deliver 22% disbursement growth in Q3 and Q4"). Like-for-like disbursement growth ~20% (HL/LAP), ~21% VF, ~30%+ SBPL/CSEL. From Q1FY27 mortgage + used-vehicle disbursement is booked on cheque-honoured (bank-debit) date, not handover - one-time optical drag in H1FY27, normalises Q2.',
 122: 'Net credit cost ~1.5% for FY27 - ALREADY ACHIEVED in Q1FY27 (down from 1.8% FY26); "by end of this financial year, it will only improve". CSEL NCL 6.7% -> 4.7%; VF also reducing; LAP loan losses ~0.3%; SBPL NCL ~2.3% (steady ~2.5%). Rs 200 Cr management overlay fully INTACT / not consumed - view at FY27 year-end. PD/LGD refresh now done in the December quarter (was March).',
 123: 'Cost of funds FLAT for FY27 as a % of average assets (baking in a 25-50 bps repo hike; incremental CoF up ~10 bps; H1 low / H2 higher). Bank loans ~50% of borrowings (~25-30% MCLR-linked at 1-3M MCLR, no premium). NIM 8.2% in Q1FY27, management "hoping to hold it" ("NIM will improve" on CV & gold mix - hedged).',
 125: 'PBT-ROTA: "3.5% is a minimum number we have said" - delivered 3.7% in Q1FY27; "try to hold it or try to improve it". ROE 21.2% Q1FY27.',
 124: 'CRAR 19.81% / Tier I 14.81% (Jun-26) - "ample headroom", no capital-raise plans. Remaining ~Rs 630 Cr of the FY24 CCDs convert to equity by Oct-2026 ("very small... not a game changer").',
 126: 'Gold: AUM Rs 2,000 Cr+ -> targeting Rs 5,000 Cr by FY27-end; +360 branches; yields ~16-17%; peer-par PBT-ROTA after ~3 yrs. CSEL PBT-ROTA 3.3% (ahead of plan) -> 3.6-3.7%+. SBPL pretax ROA 7.9%. LAP / HL / CSEL / SBPL all targeted above group ROA. VF: +125 resident locations -> branches.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 44
note(ws, 128, 'The FY27E-30E drivers in this model are calibrated to this Q1FY27 call guidance plus Cholamandalam\'s FY24A-26A ratio history; each is a flagged judgement on its own tab. Model FY27E output (see Executive Summary): net-advances growth ~22%, blended yield ~14.2%, credit cost ~1.50%, Cost/Income ~38%, RoTA-PBT ~3.4%, ROE ~19-20%, CRAR drifting to ~18-19%. KEY caveats: (1) the Rs 200 Cr overlay could release at FY27 year-end (upside to PAT, not modelled); (2) H2FY27 carries El Nino / weak-monsoon / geopolitical risk that management itself flags as unpredictable; (3) the ~Rs 630 Cr CCD conversion (+~20 bps CRAR) is a memo, not modelled.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'CHOLAMANDALAM INVESTMENT & FINANCE COMPANY LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Cholamandalam Investment & Finance Company Ltd '
            '(NSE: CHOLAFIN / BSE: 511243; Murugappa group), mirroring the structure and methodology of the companion '
            'Northern Arc Capital, Manappuram Finance, Sundaram Finance, Muthoot Finance and Bajaj Finance models. Built '
            'from the FY2024 & FY2026 Annual Reports (standalone Ind-AS) and the Q1FY26-Q1FY27 quarterly results + '
            'investor presentations - all local source PDFs. See CIFC_Financial_Data_Extract.md for full sourcing. '
            'Cholamandalam reports natively in Rs Crore (Ratios tab: Rs Million). STANDALONE = the lending NBFC; '
            'CONSOLIDATED (which adds only Cholamandalam Securities + Cholamandalam Leasing, < 0.3% of PAT) is a memo only. '
            'FY27E-30E drivers are calibrated to the Q1FY27 earnings-call guidance (28-Jul-2026) + CIFC\'s FY24A-26A ratio '
            'history. (The "Chola Financial Holdings" call PDF also in the folder is a DIFFERENT entity - the Chola MS '
            'general-insurance JV under the holding company - and is not used.)')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q4FY26 / Q1FY27 PPT)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 42
guid = {
 7:  ('Business', 'Diversified retail asset-finance NBFC - Upper Layer (Murugappa group). Four Ind AS 108 segments: Vehicle Finance (~55% of book), Loan Against Property, Home Loans, Other Loans (CSEL / SBPL / SME / Gold). 1,761 branches, 26 states + 7 UTs, 47.5 mn+ customers.'),
 8:  ('Credit Rating', 'Domestic AAA (long-term) / A1+ (short-term) from CRISIL, ICRA, CARE & India Ratings.'),
 9:  ('AUM', 'Total AUM Rs 242,630 Cr FY26A (+21%); Business AUM (net) Rs 224,334 Cr. Q1FY27 total AUM Rs 254,392 Cr (+23%). Growth decelerated 36% (FY23A) -> 30% (FY25A) -> 21% (FY26A).'),
 10: ('Q1FY27 momentum & guidance', 'PAT Rs 1,654 Cr (+46% YoY), PBT Rs 2,220 Cr (+45%), ROE 21.2%, NIM 8.2%, RoTA-PBT 3.7%. Q1FY27 call guidance: AUM growth 22-23%; net credit cost ~1.5% (already hit); cost of funds flat; PBT-ROTA 3.5% floor; NIM held. Rs 200 Cr overlay intact.'),
 11: ('Asset Quality', 'Ind-AS Gross Stage 3 3.05% / Net 1.61% Mar-26 (PCR 47.3%); RBI/IRACP GNPA 4.40% / NNPA 2.90% (whole-borrower basis, ~140 bps higher). Rs 200 Cr management overlay retained. Write-offs ~1.2% of loans (incl. repo-vehicle disposal loss).'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 5,220 Cr (+23%); NIM 8.0%; RoTA-PBT 3.3%; ROE 19.7%; Cost-to-Net-Income 38.5% (improving from 40.9% FY24A). Consolidated PAT Rs 5,233 Cr (barely above standalone).'),
 13: ('Capital', 'Standalone CRAR 19.21% Mar-26 (Tier I 14.73%) / 19.81% Jun-26 vs 15% minimum. Thinnest cushion in the retail-NBFC peer set. Last equity raise Aug-2023 (Rs 4,000 Cr composite QIP). Payout ~3% - capital builds on retained earnings.'),
 14: ('Dividend', 'Rs 2.00/sh FY26A (100% of Rs 2 FV; 65% interim + 35% final) - flat "100%" every year since FY2013. ~3% payout.'),
 15: ('Group', 'Subsidiaries Cholamandalam Securities (broking) + Cholamandalam Leasing - together < 0.3% of PAT. Chola MS general insurance and risk-services JV sit under the HOLDING company (CFHL), not CIFC. Modelled standalone only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 61), 20: ('Net Total Income (Rs Cr)', 'PL', 25),
          21: ('PPOP (Rs Cr)', 'PL', 37), 22: ('PAT (Rs Cr)', 'PL', 54),
          23: ('Net Worth (Rs Cr)', 'BS', 9), 24: ('Total Assets (Rs Cr)', 'BS', 24),
          25: ('Net Advances (Rs Cr)', 'BS', 19)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 26, 'Total AUM (Rs Cr)')
label(ws, 27, 'ROAE / ROE (%)')
label(ws, 28, 'ROAA / RoTA-PAT (%, on avg total assets)')
label(ws, 29, 'NIM (%, NTI / avg total assets)')
label(ws, 30, 'Gross Stage 3 - Ind-AS (%)')
label(ws, 31, 'CRAR (%)')
label(ws, 32, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [112782, 153718, 199876]):
    put(ws, f'{c}26', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}26', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}26', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}27', f'=+Ratios!{c}100', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}99', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=+Ratios!{c}74', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=+Ratios!{c}92', 'formula', bold=True)

section(ws, 34, '3. Tab Map')
tabmap = {
 35: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, guidance-status block.'),
 36: ('Segment Profile', 'Audited four-segment P&L (VF / LAP / HL / Other), blended-yield build and instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E. Company-disclosed operating parameters + subsidiary memo.'),
 37: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; assignment income, dividend & per-share blocks.'),
 38: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + borrowing-mix / QIP memos.'),
 39: ('Disbursement-AUM', 'Standalone AUM build (on-book + off-book gap), franchise & volume metrics, product-AUM split, annual history, Q1FY27 reference.'),
 40: ('Quarterly', 'Q1FY26-Q1FY27 (+ FY26 full year) Cholamandalam standalone quarterly trend, as company-disclosed.'),
 41: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build anchored to the audited Note-9.1 disclosure; Ind-AS Gross Stage 3 vs RBI/IRACP GNPA; write-off & overlay memo; bottom-up-vs-PL cross-check.'),
 42: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - historical figures are the audited RBI disclosure; FY24 QIP + Tier-II sub-debt effect visible.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years; historical CRAR / EPS / BVPS reproduce the audited disclosure). Every FY27E-FY30E driver is calibrated to (a) the Q1FY27 earnings-call guidance (28-Jul-2026) and (b) Cholamandalam\'s own FY24A-26A ratio history - each a flagged judgement on its own tab. KEY JUDGEMENT FLAGS: (1) Q1FY27 CALL GUIDANCE drives the forecast: AUM growth 22-23%, net credit cost ~1.5% for FY27 (delivered in Q1), cost of funds flat, PBT-ROTA 3.5% floor (3.7% in Q1), NIM held ~8.2%. The "Chola Financial Holdings" call PDF also in the folder is a DIFFERENT entity - the Chola MS general-insurance JV - and is not used. (2) Two NPA metrics: the model drives off Ind-AS Gross Stage 3 (~3.0%); Cholamandalam also reports an RBI/IRACP GNPA (~4.4%) that runs ~140 bps higher (whole-borrower 90-dpd) - both shown on Asset Quality. (3) Credit cost: FY26A ~1.74% carried a Rs 200 Cr management overlay (still INTACT / not consumed); the forecast glides 1.50% -> 1.30% per guidance - a release of the overlay at FY27 year-end would be upside, not modelled. (4) CRAR drifts toward ~18-19% by FY30E on ~20% RWA growth vs a ~3% payout - the thinnest cushion among retail-NBFC peers. ~Rs 630 Cr of the FY24 CCDs convert to equity by Oct-2026 (+~20 bps CRAR, +~0.4 Cr shares) - a memo, not modelled ("very small... not a game changer"). Last raise: Aug-2023 Rs 4,000 Cr composite QIP. (5) Assignment income (row 13) is disclosed only from FY25A and is volatile (Rs 159 Cr -> 439 Cr) - modelled forward at a flat ~0.20% of prior net advances. (6) H2FY27 carries El Nino / weak-monsoon / geopolitical risk that management itself flags as unpredictable. (7) Consolidated is memo-only (< 0.3% above standalone PAT). Open once in real Excel to confirm a clean recalculation before external use.')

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
