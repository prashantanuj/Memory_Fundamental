# -*- coding: utf-8 -*-
"""
Builds "PNB Housing Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance and Cholamandalam models (9 tabs: Executive
Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality,
Capital Adequacy), adapted to PNB Housing Finance Ltd's actual STANDALONE disclosure
set (an NBFC-HFC; RBI-regulated; no Ind AS 108 operating segments disclosed - every
quarterly filing states "there are no separate reportable segments").

Real data: PNBHF_Financial_Data_Extract.md (this folder), sourced from the FY2023-
FY2026 Annual Reports (standalone Ind-AS) and the Q1FY26-Q1FY27 quarterly results -
all local source PDFs. NOTE the "Quarterly PPT" folder is EMPTY for this company (no
investor deck), so quarterly/segment colour is sourced from the AR MD&A instead.

FY23A-FY26A audited standalone actuals (hardcoded; FY23A/FY24A Interest Income and
Finance Costs are DERIVED via Average-Cost-of-Borrowing x average borrowings, since
the source set did not isolate the exact gross P&L line for those two years - see
the Data Extract note) + FY27E-FY30E forecast (driven).
Rs Crore on every tab EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
PNB Housing reports natively in Rs Crore. STANDALONE is the modelling basis
(consolidated adds only a captive DSA subsidiary + a CSR trust, <2% of PAT - memo only).
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed
into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "PNB Housing Finance - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 58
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
note(ws, 2, 'Standalone audited Ind-AS (PNBHF reports natively in Rs Crore). FY25A/FY26A Interest Income & Finance Costs are the Company\'s own reported P&L lines [Q4FY26 Result p9]; FY23A/FY24A are DERIVED (Finance Costs = Average Cost of Borrowing x average total borrowings; Interest Income = NII + derived Finance Costs) since the exact gross lines were not isolated for those years in the source set - see PNBHF_Financial_Data_Extract.md Section 2. Operating Profit/PBT/PAT for FY23A-26A are hardcoded to the Company\'s own reported subtotals (AR MD&A "Financial performance" tables) rather than computed, since the underlying Gross-Income/Opex table carries ~0.3-0.5% rounding noise in the source presentation; FY27E-30E computes these subtotals live via formula.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fee & Commission Income (net of fee expense)')
label(ws, 14, 'Fee & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Other Income (incl. dividend income & net fair value gains)')
label(ws, 16, 'Other Income (%, of PRIOR-period Total Assets) - drives row 15')
label(ws, 17, 'Total Non-Interest & Other Income', bold=True)
label(ws, 18, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 20, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 21, 'Net Total Income Growth (%, YoY)')

section(ws, 23, '3. Operating Expenses')
label(ws, 24, 'Operating Expenditure (aggregate; annual Employee/Depn/Other split not isolated in source)')
label(ws, 25, 'Operating Expenditure Growth (%, YoY)')
label(ws, 26, 'Cost to Net Total Income (%) = Opex / NTI')
label(ws, 27, 'Opex to Average Total Assets (%)')

label(ws, 29, 'Impairment on Assets Held for Sale (one-off; FY23A only)')

label(ws, 31, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 32, 'PPOP Growth (%, YoY)')

label(ws, 34, 'Impairment of Financial Instruments & Write-offs (Net; negative = net write-back)')
label(ws, 35, 'Impairment Growth (%, YoY)')
label(ws, 36, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 38, 'Profit Before Tax (PBT)', bold=True)
label(ws, 39, 'PBT Growth (%, YoY)')

section(ws, 41, 'Tax')
label(ws, 42, 'Current Tax')
label(ws, 43, 'Deferred Tax (credit)/charge')
label(ws, 44, 'Total Tax Expense', bold=True)
label(ws, 45, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 47, 'Profit After Tax (PAT)', bold=True)
label(ws, 48, 'PAT Growth (%, YoY)')

section(ws, 50, 'Memo: Other Comprehensive Income')
label(ws, 51, 'Other Comprehensive Income (net of tax)')
label(ws, 52, 'Total Comprehensive Income', bold=True)

section(ws, 54, 'Dividend')
label(ws, 55, 'Dividend Per Share (Rs, FV Rs 10)')
label(ws, 56, 'Equity Dividend for the Year (Rs Cr, approx = DPS x period-end shares)')
label(ws, 57, 'Payout Ratio (%, of PAT)')

section(ws, 59, 'Per-Share Data (linked from BS)')
label(ws, 60, 'Period-end Shares Outstanding (Cr, FV Rs 10)')
label(ws, 61, 'EPS (Rs)')

# ---- historical actuals (Rs Cr, audited standalone) ----
hist_ii   = [6329.15, 6869.87, 7241.23, 8028.57]
hist_fc   = [3983.60, 4353.80, 4552.55, 5001.53]
hist_fee  = [271.74, 260.55, 350.50, 383.24]
hist_oi   = [2.33, 7.01, 26.30, 0.52]
hist_opex = [519.78, 658.61, 798.88, 909.08]
hist_hfs  = [47.65, 0.0, 0.0, 0.0]
hist_ppop = [2052.19, 2125.02, 2327.53, 2584.45]
hist_imp  = [691.28, 171.12, -158.24, -386.15]
hist_pbt  = [1360.91, 1953.90, 2485.77, 2970.60]
hist_ct   = [87.78, 445.89, 569.83, 581.47]
hist_dt   = [227.13, 0.0, -20.20, 97.90]
hist_pat  = [1046.00, 1508.01, 1936.14, 2291.24]
hist_oci  = [77.06, -16.25, -69.66, 146.51]
hist_dps  = [0.0, 0.0, 5.00, 8.00]
for c, v in zip(HIST, hist_ii):   put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):  put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_oi):   put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_opex): put(ws, f'{c}24', v)
for c, v in zip(HIST, hist_hfs):  put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop): put(ws, f'{c}31', v, bold=True)
for c, v in zip(HIST, hist_imp):  put(ws, f'{c}34', v)
for c, v in zip(HIST, hist_pbt):  put(ws, f'{c}38', v, bold=True)
for c, v in zip(HIST, hist_ct):   put(ws, f'{c}42', v)
for c, v in zip(HIST, hist_dt):   put(ws, f'{c}43', v)
for c, v in zip(HIST, hist_pat):  put(ws, f'{c}47', v, bold=True)
for c, v in zip(HIST, hist_oci):  put(ws, f'{c}51', v)
for c, v in zip(HIST, hist_dps):  put(ws, f'{c}55', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}13+{c}15', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}9+{c}17', 'formula', bold=True)
    put(ws, f'{c}26', f'=IFERROR({c}24/{c}20,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=IFERROR({c}24/AVERAGE(BS!{p}24,BS!{c}24),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f"=IFERROR({c}34/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'={c}42+{c}43', 'formula', bold=True)
    put(ws, f'{c}45', f'=IFERROR({c}44/{c}38,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', f'={c}47+{c}51', 'formula', bold=True)
    put(ws, f'{c}56', f'={c}55*BS!{c}10', 'formula')
    put(ws, f'{c}57', f'=IFERROR({c}56/{c}47,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}61', f'={c}47/{c}60', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}24/{p}24-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}31/{p}31-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}48', f'=IFERROR({c}47/{p}47-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/BS!{p}24,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 63, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield build and instrument cost-of-funds build (Sections 2 & 3 there) - calibrated so model = audited to ~99-100% for FY24A-FY26A. Fee income and Other income grow off assumption rows below. Opex is driven off a target Cost-to-NTI ratio. Credit cost (row 34) is driven off Asset Quality; FY26A/FY25A carried a NEGATIVE credit cost (net write-back from recoveries) which is not modelled as sustainable indefinitely - the forecast normalises to a modest positive credit cost as the recovery tailwind from the legacy corporate-NPA pool fades. Effective tax ~23-24% (below the 25.17% statutory rate on recent deferred-tax credits).')

section(ws, 65, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 66, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 67, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 68, 'Target Cost to Net Total Income (%) - drives Operating Expenditure')
label(ws, 69, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 70, 'Effective Tax Rate (%, of PBT)')
label(ws, 71, 'Dividend Per Share (Rs)')
fee_g   = [0.16, 0.15, 0.14, 0.13]
oi_r    = [0.0006, 0.0006, 0.0006, 0.0006]
cti_tgt = [0.2350, 0.2250, 0.2150, 0.2050]
cc_rate = [0.0015, 0.0020, 0.0022, 0.0025]
tax_rate = [0.2350, 0.2400, 0.2450, 0.2500]
dps_fcst = [9.00, 10.50, 12.00, 13.50]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}66', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}67', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}68', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}69', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}70', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}71', v, numfmt=NUMFMT)
note(ws, 73, 'FY27E-30E drivers calibrated to PNBHF\'s FY24A-26A ratio history and the AR26 MD&A Outlook (retail loan book targeted at Rs 1 lakh Cr by FY27; AHFC industry AUM growth moderating to ~20%). Fee income growth 16%->13% (tracks disbursement growth, tapering as base compounds; FY26A grew 9.3%, but Emerging Markets/Affordable cross-sell should lift this). Other income held near-zero (~0.06% of assets - FY26A was unusually low at Rs 0.52 Cr after a one-off FY25A fair-value/dividend item). Cost-to-Income target improves 23.5%->20.5% (FY26A actual 24.80%) as branch-network operating leverage builds (392 branches FY26A, still expanding) and the "digital drive" strategic pillar (STP, GenAI underwriting bots) bears fruit. Credit cost normalises from FY26A\'s -45bps net write-back to a modest +15-25bps as the written-off-pool recovery tailwind fades and the newly-restarted developer-finance book (Rs 401 Cr FY26A, first fresh disbursements since the FY19-21 corporate clean-up) is a qualitative risk to watch, though immaterial in absolute size for now. Tax rate 23.5%->25.0% (recent years ran below the 25.17% statutory rate on deferred-tax credits; forecast normalises toward statutory). DPS Rs 9->13.50 (FY26A Rs 8, ~9% payout - a deliberate low-payout, capital-retention stance given CRAR is drifting down from its post-rights-issue peak).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS. FY25A/FY26A hardcoded from the Company\'s own primary Balance Sheet [Q4FY26 Result p13-14]; FY23A/FY24A from AR2024 Note 45 "Maturity analysis" Total column [AR2024 p286-287] - every historical column ties EXACTLY to reported Total Assets (cross-checked against Note 36.38\'s Ind-AS gross-less-ECL). FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 28) = exactly 0.00 every forecast year. PNB Housing IS deposit-taking (an HFC public-deposit programme, rated AAA by CARE) - "Deposits" (row 13) is a distinct funding instrument, not folded into Borrowings.')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital (FV Rs 10)')
label(ws, 7, 'Other Equity (Reserves & Surplus)')
label(ws, 8, 'Net Worth (accounting)', bold=True)
label(ws, 10, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 11, 'Debt Securities (NCDs + CP)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank term loans + NHB refinance + ECBs)')
label(ws, 13, 'Deposits (public deposit programme, incl. accrued interest)')
label(ws, 14, 'Subordinated Liabilities (Tier II bonds)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (derivative liab. + payables + other fin. liab. + provisions + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [168.86, 259.54, 259.93, 260.55]
hist_oe  = [10783.71, 14672.83, 16573.77, 18965.25]
hist_ds  = [3994.09, 7851.93, 8573.45, 9270.38]
hist_bo  = [31174.70, 28666.95, 35555.02, 43543.17]
hist_dp  = [17213.96, 17758.17, 17641.55, 18055.39]
hist_sub = [1238.35, 739.49, 539.59, 329.66]
hist_olp = [2231.29, 2422.30, 3353.22, 3109.06]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_oe):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_dp):  put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}8', f'={c}6+{c}7', 'formula', bold=True)
    put(ws, f'{c}10', f'={c}6/$B$55', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}8+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments')
label(ws, 22, 'Fixed Assets (PPE + RoU + CWIP + Intangibles + Investment Property)')
label(ws, 23, 'Other Assets (derivative asset + receivables + other fin. + tax assets + other non-fin.)')
label(ws, 24, 'Cash & Bank Balances (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [57908.53, 64204.76, 74767.57, 86557.96]
hist_inv  = [3188.02, 4345.26, 3380.76, 2776.92]
hist_fa   = [149.01, 221.69, 254.99, 279.32]
hist_oa   = [1866.83, 1100.87, 627.87, 680.27]
hist_cash = [3692.57, 2498.63, 3465.34, 3238.99]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}23', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}24', v)
for c in ALLC:
    put(ws, f'{c}25', f'=SUM({c}20:{c}24)', 'formula', bold=True)

label(ws, 27, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 28, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}28', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 29, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Other Liabilities & Provisions" (row 16) includes a derivative-liability line that runs from Rs 50.12 Cr (FY25A, an FX/rate-hedge MTM) down to Rs 4.14 Cr (FY26A). FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 31, 'Memo: Borrowing Mix (%, of Total Borrowings) - FY26A (Mar-26) [AR26 p85]')
label(ws, 32, 'NHB Refinance %')
label(ws, 33, 'Term Loans / Bank Borrowings %')
label(ws, 34, 'ECBs %')
label(ws, 35, 'Deposits %')
label(ws, 36, 'Commercial Paper %')
label(ws, 37, 'NCDs %')
put(ws, 'E32', 0.1436, numfmt=PCTFMT); put(ws, 'E33', 0.3920, numfmt=PCTFMT)
put(ws, 'E34', 0.0760, numfmt=PCTFMT); put(ws, 'E35', 0.2536, numfmt=PCTFMT)
put(ws, 'E36', 0.0290, numfmt=PCTFMT); put(ws, 'E37', 0.1058, numfmt=PCTFMT)
note(ws, 38, 'Borrowing mix at Mar-26 [AR26 p85 "Augmenting our funding mix"]: NHB Refinance 14.36% : Term Loans 39.20% : ECBs 7.60% : Deposits 25.36% : CPs 2.90% : NCDs 10.58%. NHB refinance share has risen steadily (5.7% FY23A -> 14.36% FY26A) as a deliberate cheaper-funding diversification after a 2-year refinance gap. The instrument cost-of-funds build (Segment Profile Section 3) works off the four-bucket Debt-Securities / Borrowings-other / Deposits / Subordinated split visible on this tab (rows 11-14), which map cleanly to the primary Balance Sheet.')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'BSE / NSE Scrip Code')
label(ws, 42, 'FV per share (Rs)')
label(ws, 43, 'Promoter')
label(ws, 44, 'Regulator')
ws['E41'] = 'BSE 540173 / NSE PNBHOUSING'; ws['E41'].font = f_input()
ws['E42'] = 'Rs 10'; ws['E42'].font = f_input()
ws['E43'] = 'Punjab National Bank (28.15% post FY24 rights issue)'; ws['E43'].font = f_input()
ws['E44'] = 'Reserve Bank of India (NBFC-HFC; RBI HFC Directions, 2025)'; ws['E44'].font = f_input()
note(ws, 46, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV and dividend yield (reference: Rs 1,176 on NSE, 4-Sep-2026). FY24 Rights Issue: Rs 2,493.76 Cr raised Apr-2023 (9,06,81,828 new shares at Rs 275/share, incl. Rs 265 premium; oversubscribed ~1.21x); PNB (promoter) subscribed Rs 498.75 Cr, holding steady at 28.15% post-issue [AR2023 p65]. No further equity raise since. Leadership: Girish Kousgi (MD & CEO through the FY22-26 turnaround) -> Ajai Kumar Shukla (MD & CEO as of the Aug-2026 Q1FY27 filing).')

section(ws, 48, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 49, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 50, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 51, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 52, 'Investments (% of Total Borrowings)')
label(ws, 53, 'Other Assets (% of Net Advances)')
label(ws, 54, 'Fixed Assets Growth Rate (% p.a., net capex less depreciation)')
label(ws, 55, 'Face Value (Rs)')
put(ws, 'B55', 10)
loan_g   = [0.16, 0.15, 0.14, 0.13]
bor_mult = [0.820, 0.815, 0.810, 0.805]
olp_pct  = [0.032, 0.030, 0.029, 0.028]
inv_pct  = [0.040, 0.040, 0.040, 0.040]
oa_pct   = [0.0075, 0.0075, 0.0075, 0.0075]
fa_g     = [0.10, 0.09, 0.08, 0.08]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}50', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}54', v, numfmt=PCTFMT)
note(ws, 57, 'Net Advances growth: FY26A actual +15.8% (BS Loans 74,768 -> 86,558); management is targeting a retail loan book of Rs 1 lakh Cr by FY27-end (AR26 Outlook), implying ~15% FY27E growth off the current Rs 86,946 Cr retail base - the model runs total Loans at 16% (FY27E) tapering to 13% (FY30E) as AHFC-industry growth is expected to moderate toward ~20% (AR26 Outlook) and PNBHF\'s own book compounds off a larger base. Borrowings/Net Advances multiple ~0.80-0.82x (FY26A 0.822x). Other Liabilities anchored ~2.8-3.2% of Net Advances (FY26A 3.59%, easing as the FY25A derivative-liability MTM normalises). Investments ~4.0% of borrowings (FY26A 3.90%; SLR/LCR liquidity book). Other Assets ~0.75% of Net Advances (FY26A 0.79%). Fixed Assets +8-10%/yr (branch-network capex; 392 branches FY26A and still expanding under the Affordable/Emerging-Markets push). Cash & Bank is the balancing plug and stays positive (~2-4% of assets) across the forecast. Equity share capital & share count held flat (no further equity raise modelled).')

for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}6', f'={p}6', 'formula')
    put(ws, f'{c}7', f'={p}7+PL!{c}47-PL!{c}56', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}49)', 'formula')
    put(ws, f'{c}15', f'={c}50*{c}20', 'formula')
    put(ws, f'{c}11', f'={c}15*($E$11/$E$15)', 'formula')
    put(ws, f'{c}12', f'={c}15*($E$12/$E$15)', 'formula')
    put(ws, f'{c}13', f'={c}15*($E$13/$E$15)', 'formula')
    put(ws, f'{c}14', f'={c}15-{c}11-{c}12-{c}13', 'formula')
    put(ws, f'{c}16', f'={c}51*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}52*{c}15', 'formula')
    put(ws, f'{c}22', f'={p}22*(1+{c}54)', 'formula')
    put(ws, f'{c}23', f'={c}53*{c}20', 'formula')
    put(ws, f'{c}24', f'={c}17-{c}20-{c}21-{c}22-{c}23', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (PNBHF reports NO Ind AS 108 segments - "no separate reportable segment" per every quarterly filing)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Retail / Corporate & Product-Vertical Mix (%, MD&A-disclosed, non-GAAP MIS)')
label(ws, 5, 'Retail Loan Assets (Rs Cr)')
label(ws, 6, 'Corporate Loan Book (Rs Cr)')
label(ws, 7, 'Retail % of Total Loan Assets')
label(ws, 8, 'Prime Loan Assets (Rs Cr) - FY25A+ only (3-way split effective FY25A)')
label(ws, 9, 'Emerging Markets Loan Assets (Rs Cr) - carved out of Prime from Q4FY24')
label(ws, 10, 'Affordable / Roshni Loan Assets (Rs Cr)')
ret_la = [55471, None, 74802, 86946]
corp_la = [3802, 2052, 963, 401]
ret_pct = [0.94, 0.97, 0.987, 0.9954]
prime_la = [None, None, None, 51953]
em_la    = [None, None, None, 26820]
aff_la   = [None, None, None, 8153]
for c, v in zip(HIST, ret_la):
    if v is not None: put(ws, f'{c}5', v, numfmt=NUMFMT0)
for c, v in zip(HIST, corp_la):  put(ws, f'{c}6', v, numfmt=NUMFMT0)
for c, v in zip(HIST, ret_pct):  put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, prime_la):
    if v is not None: put(ws, f'{c}8', v, numfmt=NUMFMT0)
for c, v in zip(HIST, em_la):
    if v is not None: put(ws, f'{c}9', v, numfmt=NUMFMT0)
for c, v in zip(HIST, aff_la):
    if v is not None: put(ws, f'{c}10', v, numfmt=NUMFMT0)
note(ws, 12, 'PNBHF discloses NO Ind AS 108 segment P&L - every quarterly filing states "there are no separate reportable segments" (housing finance is the sole business). Retail/Corporate loan-book mix is MD&A-disclosed portfolio detail, not segment reporting. IMPORTANT: the retail sub-split changed definition - FY23A/FY24A MD&A discusses only Prime vs Roshni(Affordable); the Company carved a separate "Emerging Markets" vertical out of Prime from Q4FY24, so the FY26A 3-way Prime/Emerging-Markets/Affordable split (Rs 51,953 / 26,820 / 8,153 Cr) is NOT comparable to FY23A-24A figures. Corporate book has been run down from Rs 3,802 Cr (FY23A, 6% of assets) to Rs 401 Cr (FY26A, 0.5%) - largely resolved/exited following the pre-2021 wholesale-book asset-quality crisis; a small developer-finance book was cautiously RESTARTED in FY26A (Rs 401 Cr, incl. Rs 335 Cr fresh disbursement in Q4FY26) - a qualitative watch-item, not separately forecast given its immaterial size. Because there is no segment P&L, the forecast (below) uses a single blended yield + instrument cost-of-funds build - the same method the Sundaram Finance model uses for a single-segment NBFC.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited/Derived Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
yld = [11.25, 10.42, 9.955, 9.60, 9.45, 9.35, 9.30]   # C..I, percent points (converted below)
yld = [v / 100.0 for v in yld]
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}16', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}15', f'=AVERAGE(BS!{p}20,BS!{c}20)', 'formula')
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula', bold=True)
    put(ws, f'{c}18', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}18,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 21, 'PNBHF discloses a company-wide "Average Yield" (on a different, IRR-style basis - 9.77% FY26A) but no product-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so that yield x average book reproduces the model\'s own Interest Income line (row 18) to ~100% by construction for FY24A-FY26A (row 19) - implied yields 11.25% / 10.42% / 9.96%, declining as the book has scaled and de-risked (this runs somewhat above the company\'s own "Average Yield" metric because Interest Income also carries interest on investments/cash, and because the FY23A/FY24A base Interest Income figures are themselves derived - see PL tab note). Col B (FY23A) blank - no FY22A average base. FY27E-30E held ~9.6%->9.3%: gentle further yield compression as the low-risk Prime book keeps growing in absolute terms, partly offset by the higher-yielding Emerging Markets (+21% YoY FY26A) and Affordable (+61% YoY) verticals gaining retail mix share (48% of retail disbursements FY26A). This Model Interest Income (row 17) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited/derived hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities - period-end balance (Rs Cr)')
label(ws, 25, 'Borrowings other than Debt Securities - period-end balance')
label(ws, 26, 'Deposits - period-end balance')
label(ws, 27, 'Subordinated Liabilities - period-end balance')
label(ws, 28, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 30, 'Cost of Funds - Debt Securities (%)')
label(ws, 31, 'Cost of Funds - Borrowings other than Debt Securities (%, blended bank + NHB refinance + ECB)')
label(ws, 32, 'Cost of Funds - Deposits (%)')
label(ws, 33, 'Cost of Funds - Subordinated (%)')
label(ws, 34, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 36, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 37, 'Interest Expense - Borrowings other than Debt Securities (Rs Cr)')
label(ws, 38, 'Interest Expense - Deposits (Rs Cr)')
label(ws, 39, 'Interest Expense - Subordinated (Rs Cr)')
label(ws, 40, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 41, 'Memo: Audited/Derived Finance Costs (PL row 7)')
label(ws, 42, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=+BS!{c}12', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'=+BS!{c}13', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}27', f'=+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}28', f'={c}24+{c}25+{c}26+{c}27', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds  = [None, 8.30, 7.90, 7.90, 7.80, 7.70, 7.65, 7.60]   # B..I
cof_bo  = [None, 7.70, 7.50, 7.30, 7.20, 7.15, 7.10, 7.05]
cof_dp  = [None, 8.20, 7.90, 7.70, 7.60, 7.50, 7.45, 7.40]
cof_sub = [None, 9.30, 9.00, 8.80, 8.70, 8.60, 8.55, 8.50]
for c, v in zip(HIST + FCST, cof_ds):
    if v is not None: put(ws, f'{c}30', v / 100.0, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_bo):
    if v is not None: put(ws, f'{c}31', v / 100.0, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_dp):
    if v is not None: put(ws, f'{c}32', v / 100.0, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_sub):
    if v is not None: put(ws, f'{c}33', v / 100.0, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}34', f'=IFERROR({c}40/AVERAGE({p}28,{c}28),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'={c}30*AVERAGE({p}24,{c}24)', 'formula')
    put(ws, f'{c}37', f'={c}31*AVERAGE({p}25,{c}25)', 'formula')
    put(ws, f'{c}38', f'={c}32*AVERAGE({p}26,{c}26)', 'formula')
    put(ws, f'{c}39', f'={c}33*AVERAGE({p}27,{c}27)', 'formula')
    put(ws, f'{c}40', f'=SUM({c}36:{c}39)', 'formula', bold=True)
    put(ws, f'{c}41', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}42', f'=IFERROR({c}40/{c}41,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 44, 'PNBHF discloses a blended "Average Cost of Borrowing" (7.57% FY26A) but no per-instrument rate. Rates (rows 30-33) are MODELLED - calibrated so rate x AVERAGE(prior,current) instrument balance reproduces the model\'s own Finance Costs line (row 41) to ~99-102% for FY24A-FY26A (row 42). Ordering follows the standard hierarchy: NHB refinance (folded into "Borrowings other") is the cheapest tool, pulling that blended rate below Debt Securities and Deposits; Subordinated (Tier II) is priciest. Col B (FY23A) blank - no FY22A instrument-level balance to average against. FY27E-30E: all four rates glide ~10-20bp lower per year, consistent with the FY26A Average-Cost-of-Borrowing improvement (7.86%->7.57%) as the NHB-refinance mix keeps rising (a deliberate diversification strategy per the AR26 MD&A) and the repo-cut cycle feeds through; blended CoF eases from ~7.6% (FY27E) toward ~7.4% (FY30E). This Total (row 40) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited/derived hardcode.')

section(ws, 46, '4. Company-Disclosed Operating Parameters (%, reference only) [AR23 p60-61 ; AR24 p66 ; AR26 p67]')
label(ws, 47, 'Average Yield (company basis)')
label(ws, 48, 'Average Cost of Borrowing (company basis)')
label(ws, 49, 'Spread (company basis)')
label(ws, 50, 'Net Interest Margin (company basis)')
label(ws, 51, 'Cost-to-Income (company basis)')
label(ws, 52, 'Return on Assets (company basis)')
label(ws, 53, 'Return on Equity (company basis)')
co_yld = [0.1028, 0.1035, 0.1005, 0.0977]
co_cob = [0.0747, 0.0801, 0.0786, 0.0757]
co_spr = [0.0281, 0.0234, 0.0219, 0.0220]
co_nim = [0.0373, 0.0374, 0.0370, 0.0368]
co_cti = [0.1913, 0.2283, 0.2458, 0.2480]
co_roa = [0.0161, 0.0220, 0.0255, 0.0266]
co_roe = [0.0998, 0.1090, 0.1219, 0.1273]
for c, arr in zip(range(47, 54), [co_yld, co_cob, co_spr, co_nim, co_cti, co_roa, co_roe]):
    for cc, v in zip(HIST, arr):
        put(ws, f'{cc}{c}', v, numfmt=PCTFMT)
note(ws, 55, 'Source: AR2023 p60-61 (FY23A), AR2024 p66 (FY24A), AR2026 p67 (FY26A/FY25A) Key Financial Ratios tables. PNBHF quotes yield/cost/spread on a proprietary IRR-style basis (not simple average-balance division), so these run a little below this tab\'s calibrated blended yield/CoF (Sections 2-3), which are back-solved to reproduce the P&L exactly. Spread compressed sharply FY23A->FY25A (2.81% -> 2.19%) as CRAR-driven de-risking pulled down the yield faster than funding costs fell, then stabilised FY26A (2.20%). Cost-to-Income has been RISING (19.1% -> 24.8%) as the Company invests in branch expansion (189 -> 392 branches) and technology - the opposite direction of a scaling cost advantage, worth watching.')

section(ws, 57, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 58, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 59, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 60, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}58', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}20,BS!{c}20),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}59', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}15,BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f'={c}58-{c}59', 'formula', numfmt=PCTFMT)

section(ws, 62, '6. Subsidiary & Trust Snapshot (memo - consolidated group is ~1-2% above standalone PAT)')
label(ws, 63, 'PHFL Home Loans and Services Ltd (100%) - captive DSA / sourcing arm')
label(ws, 64, 'Pehel Foundation - CSR trust (Sec. 8 non-profit, not consolidated for profit-sharing)')
ws['B63'] = 'Small captive loan-sourcing subsidiary; consolidated into PNBHF.'; ws['B63'].font = f_input()
ws['B64'] = 'CSR arm; equity-contribution basis only, no profit consolidation.'; ws['B64'].font = f_input()
ws.column_dimensions['B'].width = 34
note(ws, 66, 'Consolidated PAT FY26A Rs 2,291.24 Cr (Q1FY27 filing shows consolidated NPAT tracking standalone almost exactly per quarter - e.g. Q1FY27 consolidated PAT Rs 557.34 Cr vs standalone Rs 554.50 Cr). The lending business is ~100% inside the standalone entity; the subsidiary is a small DSA-fee-earning sourcing arm. Standalone is the sole modelling basis; consolidated is an Executive-Summary memo only.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}40", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}66)', 'formula')
    put(ws, f'{c}15', f'={c}67*BS!{p}25', 'formula')
    put(ws, f'{c}24', f'={c}68*{c}20', 'formula')
    put(ws, f'{c}29', 0, 'formula')
    put(ws, f'{c}31', f'={c}20-{c}24-{c}29', 'formula', bold=True)
    put(ws, f'{c}34', f"={c}69*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}38', f'={c}31-{c}34', 'formula', bold=True)
    put(ws, f'{c}42', f'={c}70*{c}38', 'formula')
    put(ws, f'{c}43', 0, 'formula')
    put(ws, f'{c}47', f'={c}38-{c}44', 'formula', bold=True)
    put(ws, f'{c}55', f'={c}71', 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances, GNPA & NNPA (company-disclosed basis)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross NPA, GNPA (%, of Gross Advances)')
label(ws, 7, 'Net NPA, NNPA (%, of Gross Advances less provision)')
label(ws, 8, 'Gross NPA (Rs Cr) = GNPA% x Gross Advances')
label(ws, 9, 'Provision Coverage Ratio, PCR (%) = Stage-3 ECL / GNPA')
label(ws, 10, 'Stage-3 / NPA ECL Provision (Rs Cr) = PCR x Gross NPA')
label(ws, 11, 'Net NPA (Rs Cr) = Gross NPA - Stage-3 ECL Provision')
label(ws, 12, 'Implied NNPA % check = Net NPA / (Gross Advances - Stage-3 ECL)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}20', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [0.0383, 0.0150, 0.0108, 0.0093, 0.0088, 0.0083, 0.0078, 0.0073]
pcr  = [0.279, 0.3735, 0.355, 0.3828, 0.3900, 0.4000, 0.4100, 0.4200]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0276, 0.0095, 0.0069, 0.0057]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA/NNPA are the Company\'s own headline disclosure basis (90-dpd, effectively RBI/IRACP-equivalent for an HFC) [Data Extract Section 4]. PCR (row 9) = the Reg. 52(4) "Provision Coverage Ratio" disclosed each quarter (true Stage-3-ECL/GNPA basis) - FY24A 37.35% is the audited Note-36.38 figure; FY23A (~27.9%) and FY25A (~35.5%) are DERIVED from the GNPA-NNPA gap (no audited Stage-3 ECL table was located for those two years); FY26A 38.28% is the audited Mar-26 Reg. 52(4) disclosure. GNPA improved dramatically off the FY22A peak of 8.13% (rights issue + corporate-book wind-down + collection-efficiency programme) to 0.93% (FY26A) - now among the best in the HFC peer set. Model base (row 5) = BS Net Advances (house convention), so absolute Rs figures for GNPA/provisions run a few % below the true Ind-AS gross carrying amount, but the GNPA/NNPA/PCR PERCENTAGES tie to the disclosed ratios. FY27E-30E: GNPA eases further 0.88% -> 0.73% as the retail book (now 99.5%+ of assets) seasons and the residual corporate exposure (Rs 401 Cr, Nil GNPA both FY25A/FY26A) stays clean; PCR builds 39% -> 42% (prudent conservatism as the corporate-legacy provisioning cushion is no longer needed for its original purpose).')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}36', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost turned NEGATIVE FY25A-26A (net write-back: -21bps FY25A, -45bps FY26A) as recoveries from the written-off pool (Rs 336 Cr FY25A, Rs 332 Cr FY26A) and one-time settlements exceeded fresh provisioning [AR26 p68]. This is a favourable but not indefinitely sustainable dynamic - the model normalises to a modest POSITIVE credit cost (+15bps FY27E rising to +25bps FY30E, see PL Assumptions) as the legacy written-off pool available for recovery shrinks.')

section(ws, 22, '3. Memo: FY24A Ind-AS Stage 1/2/3 Detail (one-year snapshot; Note 36.38)')
label(ws, 23, 'Stage 1 (Standard) - Gross Carrying (Rs Cr)')
label(ws, 24, 'Stage 1 - ECL Provision (Rs Cr)')
label(ws, 25, 'Stage 2 (SMA/Standard) - Gross Carrying (Rs Cr)')
label(ws, 26, 'Stage 2 - ECL Provision (Rs Cr)')
label(ws, 27, 'Stage 3 (NPA, core) - Gross Carrying (Rs Cr)')
label(ws, 28, 'Stage 3 - ECL Provision (Rs Cr)')
label(ws, 29, 'Total (incl. off-BS loan commitments memo) - Gross Carrying (Rs Cr)')
label(ws, 30, 'Total - ECL Provision (Rs Cr)')
s1g, s1p = 62523.09, 564.70
s2g, s2p = 1946.56, 317.07
s3g, s3p = 984.68, 367.80
totg, totp = 66079.27, 1252.56
put(ws, 'C23', s1g, numfmt=NUMFMT0); put(ws, 'C24', s1p, numfmt=NUMFMT0)
put(ws, 'C25', s2g, numfmt=NUMFMT0); put(ws, 'C26', s2p, numfmt=NUMFMT0)
put(ws, 'C27', s3g, numfmt=NUMFMT0); put(ws, 'C28', s3p, numfmt=NUMFMT0)
put(ws, 'C29', totg, numfmt=NUMFMT0); put(ws, 'C30', totp, numfmt=NUMFMT0)
note(ws, 32, 'FY24A Ind-AS Stage-wise comparison (IRACP vs Ind-AS 109), Note 36.38 [AR2024 p279] - the only year this exact table was located in the extracted source set. Stage 3 PCR = 367.80/984.68 = 37.35% (ties to Asset Quality row 9 FY24A). GNPA% = 984.68/(66,079.27-624.94 off-BS memo) = 1.50% (ties to MD&A). Reference only - not rolled forward.')

section(ws, 34, '4. Memo: RBI/NHB Divergence Disclosure (FY23A, per AR2026 Note 36.39)')
label(ws, 35, 'Gross NPA as reported by the Company (Rs Cr, FY23A)')
label(ws, 36, 'Gross NPA as assessed by RBI/NHB (Rs Cr, FY23A)')
label(ws, 37, 'Divergence in Gross NPA (Rs Cr)')
label(ws, 38, 'Adjusted (notional) PAT after divergence (Rs Cr, FY23A)')
put(ws, 'B35', 2271.36, numfmt=NUMFMT0); put(ws, 'B36', 3211.53, numfmt=NUMFMT0)
put(ws, 'B37', 940.17, numfmt=NUMFMT0); put(ws, 'B38', 1012.60, numfmt=NUMFMT0)
note(ws, 40, 'Disclosed in AR2026 Note 36.39 (consolidated notes) [AR26 p448] - an RBI/NHB supervisory review found FY23A GNPA of Rs 3,211.53 Cr vs Rs 2,271.36 Cr as reported (divergence Rs 940.17 Cr; notional adjusted PAT Rs 1,012.60 Cr vs reported Rs 1,056.27 Cr - the consolidated PAT figure, close to but not identical to the standalone Rs 1,046.00 Cr used elsewhere in this model). A disclosure item only, not a restatement; not incorporated into the FY23A hardcodes above. Flagged for reference / diligence.')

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
hist_t1 = [9472.7, 13533.7, 16863.13, 19219.13]
hist_t2 = [858.5, 659.7, 592.0, 265.0]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [150, 150, 150, 150]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}47-PL!{c}56', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'FY23A/FY24A Tier I/Tier II are back-solved from the AUDITED RWA (Rs 42,289 Cr / Rs 48,508 Cr) [AR2023 p61, AR2024 p66] x the disclosed Tier I%/Tier II% - exact, cross-checks to reported CRAR. FY25A/FY26A: no explicit RWA Rs Cr figure was located (only percentages disclosed), so Tier I Capital is APPROXIMATED as the regulatory Net Worth (Rs 16,863.13 Cr / Rs 19,219.13 Cr) and Tier II is the derived residual - flagged DERIVED, not audited, for these two years (see Data Extract Section 5). Tier II has shrunk sharply (Rs 858.5 Cr FY23A -> Rs 265 Cr FY26A, i.e. 2.03% -> 0.37% of RWA) as subordinated bonds have matured without material fresh Tier-II issuance - a real capital-structure trend, not a modelling artefact. FY27E-30E: Tier I rolls forward as prior + PAT - Dividend (payout only ~9% of PAT, so Tier I builds steadily); Tier II modelled with a modest Rs 150 Cr/yr increment (partial refresh of the shrinking sub-debt stack).')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [42289, 48508, 59398, 71478]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.79, 0.79, 0.78, 0.78]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'Audited RWA (FY23A/FY24A): Rs 42,289 / 48,508 Cr. FY25A/FY26A DERIVED (see row 11 note): ~Rs 59,398 / 71,478 Cr. Implied RWA/Total Assets ~0.63x (FY23A) rising to ~0.76x (FY26A) as the mortgage book (lower risk-weight than the wound-down corporate/wholesale exposure it replaced, but still risk-weighted meaningfully under RBI HFC norms) becomes a larger share of a smaller relative cash/investment cushion. FY27E-30E holds ~0.78-0.79x.')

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
rep_crar = [0.2443, 0.2926, 0.2938, 0.2726]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (24.43 / 29.26 / 29.38 / 27.26% FY23A-26A - row 25) is the audited disclosure; the modelled roll-forward (row 23) reproduces it by construction off the Tier I / Tier II / RWA build. The FY23A->FY25A climb is the Apr-2023 Rights Issue (Rs 2,494 Cr); the FY26A dip (29.38% -> 27.26%) is RWA compounding ~20%/yr on retail growth against Tier I that grows only on retained profit (payout ~9%) and a shrinking Tier II stack. Model CRAR drifts toward ~21-23% by FY30E - still comfortably above the RBI 15% HFC minimum, but the multi-year direction is DOWN from the post-rights-issue peak, and a further equity raise or fresh Tier-II issuance is a plausible medium-term event not modelled here.')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 Result p15]')
label(ws, 29, 'CRAR - standalone (%)')
label(ws, 30, 'Net Worth - standalone (Rs Cr)')
label(ws, 31, 'Liquidity Coverage Ratio (%)')
label(ws, 32, 'Debt-Equity Ratio (x)')
put(ws, 'B29', 0.2826, numfmt=PCTFMT); put(ws, 'B30', 19797.69, numfmt=NUMFMT0)
put(ws, 'B31', 1.4617, numfmt=PCTFMT); put(ws, 'B32', 3.72, numfmt=XRAT)
note(ws, 33, 'Reference only [Q1FY27 Result p15]. CRAR ticked UP sequentially (27.26% Mar-26 -> 28.26% Jun-26) on retained Q1 profit against a quieter quarter of book growth; LCR 146.17% (comfortably above the regulatory 100% minimum, though down from FY26A\'s average daily 179.48%).')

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
label(ws, 6, 'AUM-vs-BS gap (assigned/securitised off-book pool + gross-vs-net) (Rs Cr)')
label(ws, 7, 'Total AUM (incl. off-book)', bold=True)
label(ws, 8, 'Average Total AUM (Rs Cr)')
label(ws, 9, 'AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 86557.96)
put(ws, 'B6', 4363.04)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [-0.05, -0.03, 0.0, 0.02]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 86,558 Cr (BS Loans); the Rs 4,363 Cr "gap" reconciles to PNBHF\'s disclosed AUM of Rs 90,921 Cr [AR26 p85]. This gap has been SHRINKING (Rs 8,708 Cr FY23A -> Rs 4,363 Cr FY26A, i.e. AUM growing more slowly than on-book advances) as securitisation/assignment activity has been modest relative to on-book retail growth - opposite direction to a securitisation-heavy peer like Cholamandalam. FY27E-30E: on-book from the BS build; the gap modelled to keep shrinking modestly then stabilise/rebuild slightly as the book matures. This row 7 feeds the Executive Summary AUM line.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Branch Network (nos.)')
label(ws, 16, 'Retail Disbursements (Rs Cr)')
label(ws, 17, 'Prime Loan Assets (Rs Cr)')
label(ws, 18, 'Emerging Markets Loan Assets (Rs Cr)')
label(ws, 19, 'Affordable / Roshni Loan Assets (Rs Cr)')
label(ws, 20, 'Corporate / Developer-Finance Loan Book (Rs Cr)')
disb    = [26548, 31500, 37000, 42500, 48000]
branch  = [392, 440, 490, 540, 590]
ret_disb= [26213, 31100, 36500, 42000, 47500]
aum_prime = [51953, 57000, 63000, 69000, 75000]
aum_em    = [26820, 33500, 41500, 50500, 60500]
aum_aff   = [8153, 12500, 18000, 24500, 32000]
aum_corp  = [401, 500, 600, 700, 800]
for c, v in zip(DA_ALL, disb):     put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, branch):   put(ws, f'{c}15', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, ret_disb): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_prime):put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_em):   put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_aff):  put(ws, f'{c}19', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, aum_corp): put(ws, f'{c}20', v, numfmt=NUMFMT0)
note(ws, 22, 'FY26A actuals [AR26 p68, p84-85]: disbursements Rs 26,548 Cr (+21% YoY), 392 branches, retail = 98.74% of disbursements. Retail loan-asset mix (FY26A, the NEW 3-way split effective FY25A): Prime Rs 51,953 Cr (+9% YoY, 59% of retail), Emerging Markets Rs 26,820 Cr (+21% YoY, 31%), Affordable/Roshni Rs 8,153 Cr (+61% YoY, fastest-growing, 9%). Corporate/developer-finance Rs 401 Cr - cautiously RESTARTED in FY26A after the multi-year wind-down. FY27E-30E: disbursements +19% FY27E tapering to +13% FY30E (tracks the Loans growth assumption on BS); branch count +48-50/yr (steady expansion pace); Emerging Markets and Affordable continue to out-grow Prime (per management\'s stated strategic focus), gaining retail mix share over the forecast; developer finance grows off its tiny FY26A base but stays a rounding error in the total book (a qualitative risk to monitor, not a return driver).')

section(ws, 24, '3. Memo: Annual History (Rs Cr) [Data Extract Sections 3, 6]')
ws['B25'] = 'FY23A'; ws['C25'] = 'FY24A'; ws['D25'] = 'FY25A'; ws['E25'] = 'FY26A'
for cc in ['B25', 'C25', 'D25', 'E25']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 26, 'Disbursements (Rs Cr)')
label(ws, 27, 'AUM - total (Rs Cr)')
label(ws, 28, 'Total Loan Assets (Rs Cr)')
label(ws, 29, 'PAT - standalone (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E'], [14965, 17583, 21972, 26548]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E'], [66617, 71243, 80397, 90921]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E'], [59273, 65358, 75765, 87347]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E'], [1046, 1508, 1936, 2291]): put(ws, f'{cc}29', v, numfmt=NUMFMT0)
note(ws, 31, 'AUM 3-yr CAGR (FY23A-26A) ~11%; growth ACCELERATING (8% FY24A -> 13% FY25A -> 13% FY26A on AUM; disbursement growth 17% -> 25% -> 21%) as the retail franchise scales post-recapitalisation. PAT CAGR (FY23A-26A) ~30%, driven initially by credit-cost normalisation (rights issue + corporate clean-up) and more recently by book growth + provision write-backs.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - PNB HOUSING STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 board-outcome result PDFs, standalone P&L + Reg. 52(4) ratio disclosure in each [Data Extract Section 8]. Cross-validated: each quarter\'s prior-period comparator column matches the originally reported figure exactly (e.g. Q3FY26 Interest Income of 2,009.98 reappears identically as the Q3FY26 comparator in the Q4FY26 filing). No investor-presentation deck is available for this company (Quarterly PPT folder empty), unlike the Cholamandalam/Bajaj/Sundaram models - all quarterly colour here is from the SEBI board-outcome filings themselves.')

qd = {
 6:  ('Interest Income', [1968.26, 2007.97, 2009.98, 2042.36, 2127.54]),
 7:  ('Total Revenue from Operations', [2063.88, 2167.91, 2109.57, 2169.86, 2252.50]),
 8:  ('Finance Cost', [1234.69, 1267.34, 1253.13, 1246.37, 1339.03]),
 9:  ('Total Expenses', [1385.08, 1367.72, 1443.00, 1314.69, 1540.78]),
 10: ('Profit Before Tax', [685.53, 803.80, 668.75, 845.72, 714.59]),
 11: ('Profit After Tax', [531.73, 626.49, 520.96, 648.70, 554.50]),
 12: ('Net Worth (period-end)', [17466.60, 17970.63, 18516.18, 19225.80, 19797.69]),
 13: ('Gross NPA (%)', [0.0106, 0.0104, 0.0104, 0.0093, 0.0095]),
 14: ('Net NPA (%)', [0.0069, 0.0069, 0.0068, 0.0057, 0.0058]),
 15: ('Provision Coverage Ratio (%)', [0.3530, 0.3417, 0.3472, 0.3828, 0.3938]),
 16: ('CRAR (%, standalone)', [0.2968, 0.2980, 0.2946, 0.2726, 0.2826]),
 17: ('Debt-Equity Ratio (x)', [3.71, 3.62, 3.62, 3.70, 3.72]),
 18: ('Liquidity Coverage Ratio (%)', [2.2914, 1.9502, 1.9393, None, 1.4617]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (13, 14, 15, 16, 18):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 17:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
ws.column_dimensions['A'].width = 46
note(ws, 20, 'The quarterly shape shows PAT dipping in Q3FY26 (Rs 520.96 Cr, seasonally the weakest quarter both FY26 and evident in the Q1FY27 comparator pattern) before a strong Q4FY26 (Rs 648.70 Cr, GNPA improving 1.04% -> 0.93%, PCR jumping 34.72% -> 38.28%) then Q1FY27 PAT easing back to Rs 554.50 Cr even as CRAR and PCR both continued to IMPROVE sequentially - asset quality momentum has been the standout, with GNPA/NNPA/PCR all moving the right direction every quarter bar a small NNPA uptick in Q1FY27. CRAR bottomed at 27.26% in Q4FY26 (FY26A year-end, RWA growth catching up with retained-earnings capital build) and recovered to 28.26% in Q1FY27. LCR is comfortably above the 100% regulatory minimum throughout, though trending down from FY26A\'s 179.48% average.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'PNB HOUSING FINANCE - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 1176
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price (Rs 1,176, NSE, 4-Sep-2026) - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 20), 12: ('Total Operating Expenditure', 24),
         14: ('Impairment (Net)', 34), 15: ('Profit Before Tax', 38),
         16: ('Tax', 44), 17: ('Profit After Tax (PAT)', 47)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}17*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}31*10', 'formula')

section(ws, 19, 'Balance Sheet (Rs Mn)')
set_years(ws, 19, ALLC, YALL)
bsmap = {20: ('Equity Capital', 6), 21: ('Reserves & Other Equity', 7), 22: ('Net Worth', 8),
         23: ('Total Borrowings', 15), 24: ('Other Liabilities & Provisions', 16),
         25: ('Total Liabilities & Equity', 17),
         26: ('Investments', 21), 27: ('Advances (Net)', 20), 28: ('Fixed Assets', 22),
         29: ('Other Assets', 23), 30: ('Cash & Bank Balances', 24), 31: ('Total Assets', 25)}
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
label(ws, 59, 'Gross NPA (%)')
label(ws, 60, 'Net NPA (%)')
label(ws, 61, 'Provision Coverage Ratio, PCR (%)')
label(ws, 62, 'Total NPA Provision (Rs Mn)')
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
label(ws, 70, 'NTI / Average Total Assets (%) - cf. company-quoted NIM (on a smaller avg base)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}58", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}59", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}70', f'=IFERROR({c}11/(AVERAGE(BS!{p}31,BS!{c}31)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 72, 'Other Operating Indicators')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Cost to Net Total Income (%, = Total Opex / NTI)')
label(ws, 74, 'Interest Income / Total Income (%)')
label(ws, 75, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 76, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+PL!{c}26", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'={c}23/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}76', f'={c}31/{c}22', 'formula', numfmt=XRAT)

section(ws, 78, 'Capital Adequacy')
set_years(ws, 78, ALLC, YALL)
label(ws, 79, 'CRAR (%)')
label(ws, 80, 'Tier I (%)')
label(ws, 81, 'RWA / Total Assets (x)')
for c in ALLC:
    put(ws, f'{c}79', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=XRAT)

section(ws, 84, 'Valuation Table')
set_years(ws, 84, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 10)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (Rs)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net NPA) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (Rs)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}61', 'formula')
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
    put(ws, f'{c}96', f'=+PL!{c}55', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (Rs 1,176, NSE 4-Sep-2026 - not a filed source). Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield. Book Value per Share ties to the AR26 p67 Key Financial Ratios table (Rs 652 / 577 / 649 / 738 FY23A-26A). EPS ties as-reported (Rs 53.21* / 58.37 / 74.52 / 88.01; *FY23A restated for the FY24 rights issue).')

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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAE (row 112) ties reasonably to PNBHF\'s own reported ROE (9.98% -> 12.73% FY23A-26A), with small definitional gaps versus the company-quoted figures (which use a slightly different average-balance convention) - same caveat family as the companion models. FY23A (col B) is further understated - no FY22A opening balance, so the FY23A average uses closing only.')

section(ws, 116, 'Reference - Company Outlook & Strategic Priorities (AR2026 MD&A)')
label(ws, 117, 'Growth')
label(ws, 118, 'Asset Quality')
label(ws, 119, 'Funding & Capital')
label(ws, 120, 'Strategic Focus')
label(ws, 121, 'Industry Outlook')
ref = {
 117: 'Retail loan asset book targeted at Rs 1 lakh Cr by FY27-end (from Rs 86,946 Cr FY26A) with a higher contribution from Affordable & Emerging Markets. FY26A: AUM +13.09%, disbursements +21%, retail loan assets +16.23%.',
 118: 'GNPA 0.93% / NNPA 0.57% FY26A (from 1.08%/0.69% FY25A); corporate GNPA/NNPA Nil both years. Credit cost -45bps (net write-back) FY26A. Developer-finance restarted cautiously (Rs 401 Cr, Nil GNPA) - a book to watch as it scales.',
 119: 'CRAR 27.26% FY26A (down from 29.38% FY25A peak) vs 15% RBI minimum. Borrowing mix diversifying toward NHB refinance (14.36% FY26A, up from 5.7% FY23A). Deposit ratings upgraded to AAA by CARE (May-2026). No further equity raise since the Apr-2023 rights issue.',
 120: 'Five strategic pillars per AR26: (1) grow retail loan asset incl. high-yield Emerging Markets/Affordable, (2) grow affordable loan asset in Tier 2/3 cities, (3) best-in-class asset quality via underwriting/collections, (4) diversified borrowing mix at adequate capitalisation, (5) digital drive (STP, GenAI underwriting/credit-policy bots) for productivity + improve RoA/RoE.',
 121: 'AHFC industry AUM growth expected to MODERATE to ~20% by FY27 (from a higher recent trajectory) per AR26 Outlook, as underlying demand stays robust but the base compounds; PNBHF is targeting growth broadly in line with or above this on its now-99.5%-retail book.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 46
note(ws, 123, 'The FY27E-30E drivers in this model are calibrated to this AR26 Outlook commentary plus PNBHF\'s own FY23A-26A ratio history - no earnings-call transcript with explicit numeric guidance was available in the local source set for this company (unlike the Cholamandalam/Bajaj models), so the forecast leans more heavily on the Annual Report MD&A narrative and historical trend extrapolation. Model FY27E output (see Executive Summary): Loans growth ~16%, blended yield ~9.6%, credit cost ~15bps, Cost/Income ~23.5%, RoA ~2.5-2.7%, ROE ~13-14%, CRAR drifting to ~24-25%.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'PNB HOUSING FINANCE LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for PNB Housing Finance Ltd '
            '(NSE: PNBHOUSING / BSE: 540173; promoter Punjab National Bank, 28.15%), mirroring the structure and '
            'methodology of the companion Northern Arc Capital, Manappuram Finance, Sundaram Finance, Muthoot Finance, '
            'Bajaj Finance and Cholamandalam models. Built from the FY2023-FY2026 Annual Reports (standalone Ind-AS) '
            'and the Q1FY26-Q1FY27 quarterly board-outcome filings - all local source PDFs; no investor-presentation '
            'deck was available for this company (Quarterly PPT folder empty). See PNBHF_Financial_Data_Extract.md for '
            'full sourcing. PNBHF reports natively in Rs Crore (Ratios tab: Rs Million). STANDALONE = the lending HFC; '
            'CONSOLIDATED (which adds only a small captive DSA subsidiary + a CSR trust) is a memo only. FY27E-30E '
            'drivers are calibrated to the AR2026 MD&A Outlook + PNBHF\'s FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q1FY27 Result)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 44
guid = {
 7:  ('Business', 'NBFC-Housing Finance Company (RBI-regulated). 392 branches, 99.5%+ retail book (Prime / Emerging Markets / Affordable-Roshni). Corporate/wholesale book run down from Rs 3,802 Cr (FY23A) to Rs 401 Cr (FY26A); developer finance cautiously restarted FY26A.'),
 8:  ('Credit Rating', 'AA+ (Stable) from CRISIL/ICRA/CARE/India Ratings; deposit programme upgraded to AAA (Stable) by CARE, May-2026.'),
 9:  ('AUM', 'Total AUM Rs 90,921 Cr FY26A (+13.09% YoY); Total Loan Assets Rs 87,347 Cr (+15%). Management targets a Rs 1 lakh Cr retail loan book by FY27-end.'),
 10: ('Q1FY27 momentum', 'Standalone PAT Rs 554.50 Cr (vs Rs 531.73 Cr Q1FY26); CRAR improved sequentially to 28.26% (Q4FY26: 27.26%); GNPA 0.95% / NNPA 0.58% / PCR 39.38% - all near best-in-class HFC levels; new MD & CEO Ajai Kumar Shukla (signed the Q1FY27 filing).'),
 11: ('Asset Quality', 'GNPA 0.93% / NNPA 0.57% Mar-26 (down from 1.08%/0.69% Mar-25; peak 8.13% Mar-22). PCR 38.28% (Reg. 52(4)). Corporate NPA Nil both years. Credit cost NEGATIVE (-45bps FY26A) on strong recoveries from the legacy written-off pool.'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 2,291.24 Cr (+18.3% YoY); NIM 3.68%; RoA 2.66%; ROE 12.73%; Cost-to-Income 24.80% (RISING from 19.13% FY23A as branch network expands - a scale-investment phase, not a cost blow-out).'),
 13: ('Capital', 'Standalone CRAR 27.26% Mar-26 (Tier I 26.89%) vs 15% RBI minimum - down from the post-rights-issue peak of 29.38% (FY25A) as RWA growth outpaces retained-earnings capital build. No equity raise since the Apr-2023 Rs 2,494 Cr rights issue.'),
 14: ('Dividend', 'Rs 8/share FY26A (up from Rs 5 FY25A; Nil FY23A-24A during the post-rights-issue recapitalisation phase) - payout ~9% of PAT, a deliberate capital-retention stance.'),
 15: ('Group', 'Subsidiary PHFL Home Loans and Services Ltd (100%, captive DSA) + Pehel Foundation (CSR trust, not consolidated for profit). Consolidated PAT tracks standalone almost exactly (<2% difference) - modelled standalone only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 20), 20: ('PPOP (Rs Cr)', 'PL', 31),
          21: ('PAT (Rs Cr)', 'PL', 47),
          22: ('Net Worth (Rs Cr)', 'BS', 8), 23: ('Total Assets (Rs Cr)', 'BS', 25),
          24: ('Net Advances (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Total AUM (Rs Cr)')
label(ws, 26, 'ROAE / ROE (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NIM (%, NTI / avg total assets)')
label(ws, 29, 'Gross NPA (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [66617, 71243, 80397]):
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
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, AR26 Outlook reference block.'),
 35: ('Segment Profile', 'PNBHF discloses NO Ind AS 108 segments - Retail/Corporate + Prime/Emerging-Markets/Affordable mix (MD&A memo), blended-yield build and instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E).'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited/derived + FY27E-30E forecast; dividend & per-share blocks.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + borrowing-mix / rights-issue / market-reference memos.'),
 38: ('Disbursement-AUM', 'Standalone AUM build (on-book + off-book gap), franchise & volume metrics, product-mix split, annual history.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 PNBHF standalone quarterly trend, as company-disclosed (no investor-deck source available for this company).'),
 40: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; FY24A Ind-AS Stage 1/2/3 one-year snapshot; RBI/NHB divergence disclosure memo.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - FY23A/24A figures are audited; FY25A/26A absolute Tier I/II/RWA are DERIVED (percentages only disclosed) - flagged throughout.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited (FY25A/26A) or derived (FY23A/24A Interest Income & Finance Costs only - see PL tab note) standalone actuals; every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years. Every FY27E-FY30E driver is calibrated to the AR2026 MD&A Outlook and PNBHF\'s own FY23A-26A ratio history - each a flagged judgement on its own tab. KEY JUDGEMENT FLAGS: (1) No earnings-call transcript with numeric guidance was in the local source set (unlike the Cholamandalam/Bajaj models) and no investor-presentation deck exists for this company at all - the forecast leans on AR MD&A narrative + trend extrapolation, a materially thinner guidance base than the peer models. (2) FY23A/FY24A Interest Income and Finance Costs are DERIVED (Avg-Cost-of-Borrowing x average borrowings), not the Company\'s own isolated P&L line - a build convention, flagged wherever it recurs. (3) FY25A/FY26A Capital Adequacy Tier I/Tier II/RWA absolute Rs Cr figures are DERIVED (only percentages were disclosed in the extracted MD&A pages) via a Tier-I-approx-Net-Worth method that self-consistently reproduces the disclosed CRAR%/Tier II% - flagged, not audited. (4) Credit cost is currently NEGATIVE (net write-back from legacy recoveries, -45bps FY26A) - the forecast assumes this normalises to a modest positive credit cost as the recovery tailwind fades; if recoveries continue longer than modelled, FY27E-28E PAT would run ahead of this base case. (5) CRAR is on a multi-year DOWNTREND from its post-rights-issue peak (29.38% FY25A -> 27.26% FY26A) - the model continues this drift to ~24-25% by FY30E on a ~9% dividend payout; a fresh capital raise (equity or Tier II) is a plausible medium-term event NOT modelled. (6) The FY26A-restarted developer-finance book (Rs 401 Cr) is a qualitative watch-item given the Company\'s FY19-21 history of large corporate/wholesale NPAs - immaterial in size today but worth monitoring if it scales. (7) Consolidated is memo-only (<2% above standalone PAT). Open once in real Excel to confirm a clean recalculation before external use.')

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
