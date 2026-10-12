# -*- coding: utf-8 -*-
"""
Builds "Aavas Financiers - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance, India
Shelter Finance and Aadhar Housing Finance models (9 tabs: Executive Summary, Ratios,
Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy),
adapted to Aavas Financiers Ltd's actual STANDALONE disclosure set - an affordable /
low-income NBFC-HFC (RBI-regulated; RBI HFC Directions, 2025), single Ind AS 108
operating segment, Rajasthan-headquartered, ~62% self-employed borrowers, ATS ~Rs 10
lakh. Promoter CVC Capital Partners (via Aquilo Universe / Aquilo House Pte. Ltd.,
w.e.f. 30-Jun-2025, ~48.9%) - erstwhile joint promoters Kedaara Capital + Partners
Group exited 30-Jun-2025. IPO Oct-2018.

Real data: AAVAS_Financial_Data_Extract.md (this folder), sourced from the FY2022-FY2026
Annual Reports (standalone Ind-AS statements + RBI/NHB disclosure notes), the Q1FY26-
Q1FY27 investor PPTs and the Q1FY27 earnings-call summary - all local source PDFs.

Aavas reports natively in Rs LAKHS; every hardcode below is restated to Rs Crore
(= lakhs / 100). All tabs are Rs Crore EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
STANDALONE is the sole modelling basis (Aavas has no operating subsidiary; a dormant
sub, Aavas Finserv Ltd, was impaired to nil in FY23 and wound up).

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven);
FY22A opening balances also hardcoded for the FY23A averages.
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed
into Ratios!B3 is read back and carried forward automatically.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md for full sourcing):
 * Reports in Rs LAKHS -> /100.  FV Rs 10, no split/bonus ever, no equity raise since IPO.
 * DIVIDEND = NIL for every year FY21-FY26 (100% earnings retention) -> DPS 0 throughout.
 * NO exceptional items ever.  Single Ind AS 108 segment.
 * "Fees & commission expense" (Rs 6-10 Cr) folded into Other Expenses so opex is complete
   and PBT ties exactly to the reported line.
 * Model PPOP (statutory lines) ties EXACTLY to the company investor-deck PPOP (Rs 874.2 Cr FY26).
 * Direct-assignment: the statutory "Gain on derecognition" (Rs 267.3 Cr FY26) is GROSS upfront;
   the company deck nets a "reversal income" line against it (deck "net DA gain" Rs 86.1 Cr FY26).
   PL tab uses the statutory GROSS line; Quarterly tab uses the deck presentation.
 * Capital Adequacy: Aavas discloses only the CRAR / Tier I / Tier II PERCENTAGES -> the tab
   DERIVES the absolutes (Tier I = regulatory net worth; RWA = Tier I / Tier I %), reproducing
   the reported CRAR by construction (India Shelter / PNB Housing method).
 * FY27E-30E drivers calibrated to the Q1FY27-call guidance: AUM growth 17-18% (medium-term 20%),
   disbursement growth 22-23%, spread compression to sub-5% (company basis), RoA / RoE held STABLE
   via cost-to-income improvement + productivity doubling, credit cost within guided ranges,
   no equity raise.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Aavas Financiers - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 62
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

# FY22A opening constants (Rs Cr) used for FY23A averages / roll-forwards
FY22_LOAN   = 9053.42
FY22_DS     = 1709.46                     # Debt securities (NCD + ECB bonds + CP)
FY22_BO     = 6163.21 + 99.83 + 39.48     # Borrowings-other + Subordinated + Lease
FY22_BORTOT = FY22_DS + FY22_BO           # = 8011.98
FY22_TA     = 11020.38
FY22_NW     = 2808.64

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lakhs to Rs Crore (Aavas reports in Lakhs). '
            'FY25A/FY26A from AR2026 p256; FY23A/FY24A from AR2024 p234; FY22A (for averages) from AR2023 p194. '
            'Every revenue/expense LINE ITEM is a hardcoded audited figure; NII, NTI, PPOP, PBT, tax and PAT are '
            'computed and cross-checked against the reported subtotals (memo rows) - the tie is exact bar <=0.01 Cr '
            'of 2-dp restatement rounding. NO exceptional items in any year. "Fees & commission expense" (Rs 6-10 Cr) '
            'is folded into Other Expenses (row 29) so opex is complete and PBT ties. The statutory "Gain on '
            'derecognition" (row 16) is the GROSS direct-assignment upfront; the company deck nets a "reversal income" '
            'line against it (deck "net DA gain" Rs 86 Cr FY26 vs statutory Rs 267 Cr) - the deck presentation is on '
            'the Quarterly tab. Model PPOP (row 34) ties EXACTLY to the company-deck PPOP (memo row 35). '
            'FY27E-FY30E computes every subtotal live.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income (loans + bank deposits + G-sec + T-bills, amortised cost)')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fee & Commission Income (insurance commission + other fee income)')
label(ws, 14, 'Fee & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (MF treasury + derivative MTM)')
label(ws, 16, 'Gain on Derecognition (Direct-Assignment upfront, GROSS statutory line)')
label(ws, 17, 'Direct-Assignment Income Growth (%, YoY) - drives row 16')
label(ws, 18, 'Other Income')
label(ws, 19, 'Other Income (%, of PRIOR-period Total Assets) - drives row 18')
label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefits Expense')
label(ws, 28, 'Depreciation, Amortisation & Impairment')
label(ws, 29, 'Other Expenses (other expenses + fees & commission expense)')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'Memo: PPOP as presented in company investor deck')
label(ws, 36, 'PPOP Growth (%, YoY)')

label(ws, 38, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 39, 'Impairment Growth (%, YoY)')
label(ws, 40, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 42, 'Profit Before Tax (PBT = PPOP - Impairment)', bold=True)
label(ws, 43, 'PBT Growth (%, YoY)')
label(ws, 44, 'Memo: Profit Before Tax as reported (audited)')

section(ws, 45, 'Tax')
label(ws, 46, 'Current Tax')
label(ws, 47, 'Deferred Tax charge/(credit)')
label(ws, 48, 'Total Tax Expense', bold=True)
label(ws, 49, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 51, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 52, 'Memo: Profit After Tax as reported (audited)')
label(ws, 53, 'PAT Growth (%, YoY)')

section(ws, 55, 'Memo: Other Comprehensive Income')
label(ws, 56, 'Other Comprehensive Income (net of tax)')
label(ws, 57, 'Total Comprehensive Income', bold=True)

section(ws, 59, 'Dividend')
label(ws, 60, 'Dividend Per Share (Rs, FV Rs 10)')
label(ws, 61, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 62, 'Payout Ratio (%, of PAT)')

section(ws, 64, 'Per-Share Data (linked from BS)')
label(ws, 65, 'Period-end Shares Outstanding (Cr, FV Rs 10)')
label(ws, 66, 'EPS (Rs) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 67, 'EPS as reported - basic (Rs)')
label(ws, 68, 'Memo: EPS = PAT / period-end shares (all years)')

# ---- historical actuals (Rs Cr, audited standalone; B..E = FY23A..FY26A) ----
hist_ii    = [1388.19, 1734.65, 2017.68, 2279.78]
hist_fc    = [591.05, 828.36, 1007.47, 1094.84]
hist_fee   = [58.68, 86.72, 107.54, 112.97]
hist_fvtpl = [9.62, 16.58, 21.86, 23.39]
hist_da    = [151.82, 179.55, 207.44, 267.31]
hist_oi    = [1.84, 2.80, 3.91, 1.38]
hist_emp   = [300.59, 355.91, 377.76, 470.36]
hist_dep   = [28.72, 32.66, 36.45, 43.11]
hist_oe    = [128.37, 154.44, 177.02, 202.35]   # other expenses + fees & commission expense
hist_ppop_deck = [561.4, 648.9, 759.7, 874.2]   # company investor-deck PPOP (Rs mn 5614/6489/7597/8742)
hist_imp   = [12.42, 24.47, 27.12, 33.72]
hist_ct    = [104.10, 123.69, 143.16, 160.75]
hist_dt    = [14.82, 10.07, 15.32, 24.81]
hist_pbt_rep = [549.00, 624.45, 732.59, 840.44]
hist_pat   = [430.07, 490.69, 574.11, 654.88]
hist_oci   = [-1.79, 0.15, 0.24, 0.71]
hist_dps   = [0.0, 0.0, 0.0, 0.0]               # NIL dividend every year
hist_eps_rep = [54.44, 62.03, 72.54, 82.72]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_da):    put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop_deck): put(ws, f'{c}35', v, 'formula')
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}46', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}44', v, 'formula')   # memo: reported PBT
for c, v in zip(HIST, hist_pat):   put(ws, f'{c}52', v, 'formula')     # memo: reported PAT
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}56', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}60', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}67', v)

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
    put(ws, f'{c}48', f'={c}46+{c}47', 'formula', bold=True)
    put(ws, f'{c}49', f'=IFERROR({c}48/{c}42,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}57', f'={c}51+{c}56', 'formula', bold=True)
    put(ws, f'{c}61', f'={c}60*BS!{c}10', 'formula')
    put(ws, f'{c}62', f'=IFERROR({c}61/{c}51,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}68', f'={c}51/{c}65', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}30/{p}30-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}53', f'=IFERROR({c}51/{p}51-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/{p}16-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'=IFERROR({c}18/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

# headline EPS (row 66): reported basic for history, computed on period-end shares for the forecast
for c in HIST:
    put(ws, f'{c}66', f'=+{c}67', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}66', f'={c}51/{c}65', 'formula', bold=True)

note(ws, 70, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are '
             'driven by the Segment Profile tab\'s blended-yield build and two-instrument cost-of-funds build (Sections '
             '2 & 3 there), calibrated so model = audited to ~100% for FY23A-FY26A. Fee income and Direct-Assignment '
             'income grow off the assumption rows below. FVTPL gain held flat in absolute (small, volatile treasury / '
             'hedge-MTM line). Other income ~0.02% of prior assets (negligible). Opex is driven off a target '
             'Cost-to-NTI ratio (mgmt: hold RoE via cost-to-income improvement + productivity doubling). Credit cost '
             '(row 38) is driven off Asset Quality at the guided-normalised rate. Effective tax ~22.5-23.5% (below the '
             '25.17% statutory rate on the s.36(1)(viii) NHB special-reserve deduction). DIVIDEND = 0 every year - '
             'Aavas has NEVER paid one.')

section(ws, 72, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 73, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 74, 'Direct-Assignment (gross) Income Growth (%, YoY)')
label(ws, 75, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 76, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 77, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 78, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 79, 'Effective Tax Rate (%, of PBT)')
label(ws, 80, 'Dividend Per Share (Rs)')
fee_g    = [0.10, 0.10, 0.10, 0.10]
da_g     = [0.12, 0.12, 0.12, 0.12]
fv_abs   = [22.00, 22.00, 23.00, 23.00]
oi_r     = [0.0002, 0.0002, 0.0002, 0.0002]
cti_tgt  = [0.4400, 0.4250, 0.4100, 0.4000]
cc_rate  = [0.0020, 0.0020, 0.0022, 0.0022]
tax_rate = [0.2250, 0.2300, 0.2300, 0.2350]
dps_fcst = [0.00, 0.00, 0.00, 0.00]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(FCST, da_g):     put(ws, f'{c}74', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}75', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}80', v, numfmt=NUMFMT)
note(ws, 82, 'FY27E-30E drivers calibrated to Aavas\'s FY23A-26A ratio history and the Q1FY27 earnings-call guidance: '
             'AUM growth 17-18% FY27 (medium-term "sustainable 20%"), disbursement growth 22-23%, spread compression to '
             'BELOW 5% (company basis) on PLR cuts + a deliberate re-tilt to the lower-yielding Home Loan segment, but '
             'RoA / RoE held STABLE via cost-to-income improvement (Cost-to-NTI 45.0% FY26A -> 40.0% FY30E; mgmt targets '
             'doubling revenue per resource in ~2 years) and gentle balance-sheet re-levering. Credit cost held ~20-22 '
             'bps ("within guided ranges"; Q1FY27 ran ~27 bps seasonally). Fee income +10%/yr (FY26A only +5.0% off the '
             'FY25 base). Direct-assignment gross income +12%/yr (FY26A +28.9% - a volatile P&L line; co-lending '
             'discontinued from 01-Jan-2026). Tax 22.5%->23.5%. DPS Rs 0 - Aavas has NEVER declared a dividend; a nil '
             'payout is the single biggest reason net worth / CRAR compound so fast in the forecast.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lakhs to Rs Crore. FY25A/FY26A from AR2026 p255; FY23A/FY24A '
            'from AR2024 p233 (FY23A on the AR2024 restated presentation - Rs 1.22 Cr reclassed to Receivables); FY22A '
            'opening (for FY23A averages) from AR2023 p193. Every historical column ties EXACTLY to reported Total '
            'Assets. FY27E-FY30E: Cash & Cash Equivalents (row 24) is the deliberate balancing item - CHECK (row 30) = '
            'exactly 0.00 every forecast year. Aavas is NON-deposit-taking (no public deposits at all); funding is '
            'Debt Securities (NCD ~9% + ECB bond + CP) + Borrowings-other (bank term loans ~54% + NHB refinance ~10% + '
            'SIDBI + securitisation ~27% + lease liabilities; subordinated debt fully redeemed FY24, no perpetual debt).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus incl. NHB special reserve, securities premium)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (NCDs + ECB bond + Commercial Paper)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + NHB refinance + SIDBI + securitisation)')
label(ws, 13, 'Subordinated Liabilities (fully redeemed FY24)')
label(ws, 14, 'Lease Liabilities')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + other fin. liab. + provisions + tax + DTL + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [79.06, 79.14, 79.15, 79.28]
hist_oe_ = [3190.60, 3694.18, 4281.68, 4971.56]
hist_ds  = [1424.52, 1403.51, 1727.47, 2034.07]
hist_bo  = [8316.25, 10932.98, 12122.39, 13558.14]
hist_sub = [99.92, 0.00, 0.00, 0.00]
hist_lease = [46.59, 61.81, 68.61, 93.36]
hist_olp = [253.59, 347.84, 339.17, 476.09]      # = Total liabilities - (Debt sec + Borr-other + Sub + Lease); ties BS CHECK to 0
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_lease): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$52', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13+{c}14', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments (Govt securities + MF; SLR/LCR liquidity book)')
label(ws, 22, 'Fixed Assets (PPE + ROU + Intangibles + Intangibles-under-dev + CWIP)')
label(ws, 23, 'Other Assets (bank bal. other/term deposits + receivables + other fin. + tax + non-fin. + held-for-sale)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [11476.27, 14004.37, 16229.71, 18372.69]
hist_inv  = [123.08, 182.16, 230.02, 270.81]
hist_fa   = [98.74, 127.20, 144.11, 178.00]
hist_oa   = [1535.77, 2185.17, 2003.33, 2162.42]
hist_cash = [176.67, 20.56, 11.31, 228.57]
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
rep_ta = [13410.53, 16519.45, 18618.47, 21212.50]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Other Assets" '
             '(row 23) is dominated by BANK BALANCES OTHER THAN CASH (term deposits - Rs 1,614.7 Cr FY26A, ~8% of '
             'assets, an equity-funded liquidity cushion earning ~Rs 105 Cr of interest that sits inside the blended '
             'yield calibration) plus receivables, other financial assets, current-tax assets, other non-financial '
             'assets and assets-held-for-sale. "Other Liabilities & Provisions" (row 16) = trade payables + other '
             'financial liabilities + provisions + current-tax liab + deferred-tax liab + other non-financial liab '
             '(lease liabilities are shown on their own row 14, inside Total Borrowings). FY27E-30E: Cash & Cash '
             'Equivalents is the balancing plug; CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Borrowing Mix (%, of borrowings) - Jun-26 [Q1FY27 PPT p25] / Mar-22')
label(ws, 34, 'Bank Term Loans %')
label(ws, 35, 'Direct-Assignment-linked / Securitisation %')
label(ws, 36, 'NHB Refinance %')
label(ws, 37, 'NCD %')
label(ws, 38, 'CP & Cash Credit %')
put(ws, 'E34', 0.54, numfmt=PCTFMT); put(ws, 'E35', 0.27, numfmt=PCTFMT)
put(ws, 'E36', 0.10, numfmt=PCTFMT); put(ws, 'E37', 0.09, numfmt=PCTFMT)
put(ws, 'E38', 0.01, numfmt=PCTFMT)
put(ws, 'B34', 0.38, numfmt=PCTFMT); put(ws, 'B35', 0.22, numfmt=PCTFMT)
put(ws, 'B36', 0.18, numfmt=PCTFMT); put(ws, 'B37', 0.12, numfmt=PCTFMT)
put(ws, 'B38', 0.10, numfmt=PCTFMT)
note(ws, 39, 'Borrowing mix at Jun-26 [Q1FY27 PPT]: Bank Term Loans 54% : DA-linked / Securitisation 27% : NHB '
             'Refinance 10% : NCD 9% : CP & CC 1% (vs Mar-22: Banks 38 / DA 22 / NHB 18 / NCD 12 / CP+CC 10 - bank '
             'share up, NHB share down). ECB / rupee-denominated bond Rs 266.1 Cr (USD bond 8.00% due Mar-29, fully '
             'hedged). 35+ lenders; top-10 = 78.6% of borrowings; average tenor 130 months. Incremental borrowing rate '
             '7.74% Q1FY27; exit CoB 7.62%. The instrument cost-of-funds build (Segment Profile Section 3) works off '
             'the two-bucket Debt-Securities / Borrowings-other split on rows 11-14.')

section(ws, 41, 'Memo: Market Reference')
label(ws, 42, 'BSE / NSE Scrip Code')
label(ws, 43, 'FV per share (Rs)')
label(ws, 44, 'Promoter / Major Shareholder')
label(ws, 45, 'Regulator')
label(ws, 46, 'Credit Rating')
ws['E42'] = 'BSE 541988 / NSE AAVAS'; ws['E42'].font = f_input()
ws['E43'] = 'Rs 10'; ws['E43'].font = f_input()
ws['E44'] = 'CVC Capital Partners via Aquilo Universe / Aquilo House Pte. Ltd. - ~48.9% (Jun-2026; w.e.f. 30-Jun-2025)'; ws['E44'].font = f_input()
ws['E45'] = 'Reserve Bank of India (NBFC-HFC; RBI HFC Directions, 2025); NHB Reg. No. 04.0151.18'; ws['E45'].font = f_input()
ws['E46'] = 'CARE AA / ICRA AA (Positive, ICRA outlook upgraded Mar-26); CARE A1+ / ICRA A1+ short-term'; ws['E46'].font = f_input()
note(ws, 47, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model '
             'rebuilds); enter a live quote for P/E, P/BV, P/ABV and dividend yield. NO equity capital raised since '
             'the Oct-2018 IPO; FV Rs 10 throughout - NO split, NO bonus. NO dividend ever declared. Erstwhile joint '
             'promoters Kedaara Capital (Lake District Holdings Ltd) + Partners Group EXITED 30-Jun-2025; CVC Capital '
             'Partners now controls ~48.9% via Aquilo. Board substantially reconstituted; a new MD & CEO (Manu Yeshpal '
             'Singh) is in place SUBJECT TO RBI APPROVAL; Sandeep Tandon is Non-Executive Chairperson; interim CFO '
             '(Ghanshyam Gupta) and interim CRO.')

section(ws, 49, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 50, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 51, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Investments (% of Total Borrowings)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Growth Rate (% p.a., net capex + ROU additions less depreciation)')
label(ws, 57, 'Lease Liabilities Growth Rate (% p.a.)')
put(ws, 'B52', 10)
loan_g   = [0.17, 0.18, 0.19, 0.19]
bor_mult = [0.86, 0.88, 0.90, 0.92]
olp_pct  = [0.030, 0.030, 0.030, 0.030]
inv_pct  = [0.017, 0.017, 0.017, 0.017]
oa_pct   = [0.110, 0.105, 0.100, 0.100]
fa_g     = [0.12, 0.11, 0.10, 0.10]
lease_g  = [0.12, 0.11, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}51', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(FCST, lease_g):  put(ws, f'{c}57', v, numfmt=PCTFMT)
note(ws, 59, 'Net Advances growth 17%->19% (FY26A on-book +13.2%; company FY27 guidance AUM 17-18%, ramping toward the '
             '20% medium-term target; disbursement guided 22-23%). Borrowings/Net Advances multiple 0.86x->0.92x - a '
             'gentle re-levering (FY26A 0.854x; Gross D/E 3.12x) toward peer gearing as CRAR normalises from 44.6% (RBI '
             'HFC Directions permit up to 12x NOF). Even so CRAR only eases to ~38-40% and RoE holds ~13-14% - Aavas '
             'runs a very under-levered, high-CRAR, zero-dividend balance sheet. Other Liabilities ~3.0% of Net '
             'Advances (FY26A 3.10%). Investments ~1.7% of borrowings (FY26A 1.73%). Other Assets 11.0%->10.0% of Net '
             'Advances (FY26A 11.77% - the large term-deposit liquidity book normalises as the book compounds). Fixed '
             'Assets +10-12%/yr and Lease Liabilities +10-12%/yr (branch-network capex + lease ROU; 435 branches FY26A '
             '-> ~560 by FY30E). Cash & Cash Equivalents is the balancing plug. Equity share capital & share count '
             'held flat (NO equity raise, ESOP dilution not modelled).')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (Aavas reports ONE Ind AS 108 segment - "lending within India")')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Borrower Mix (%, MD&A / investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Home Loans - % of Gross AUM')
label(ws, 6, 'Non-Home (MSME / LAP) - % of Gross AUM')
label(ws, 7, 'Self-Employed borrowers - % of Gross AUM')
label(ws, 8, 'EWS / LIG customers - % of Gross AUM')
label(ws, 9, 'Average Ticket Size (Rs Lakh, on Gross AUM)')
label(ws, 10, 'Average LTV (%, at origination)')
hl_pct  = [0.70, 0.68, 0.67, 0.64]
lap_pct = [0.30, 0.32, 0.33, 0.36]
se_pct  = [0.63, 0.62, 0.60, 0.62]
ews_pct = [0.61, 0.58, 0.56, 0.54]
ats     = [9.0, 9.5, 9.8, 10.2]
ltv     = [0.55, 0.55, 0.55, 0.55]
for c, v in zip(HIST, hl_pct):  put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, lap_pct): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, se_pct):  put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, ews_pct): put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(HIST, ats):     put(ws, f'{c}9', v, numfmt=NUMFMT)
for c, v in zip(HIST, ltv):     put(ws, f'{c}10', v, numfmt=PCTFMT)
note(ws, 12, 'Aavas discloses NO Ind AS 108 segment P&L - "lending to borrowers within India" is the sole reportable '
             'segment (AR2026 note 34). Product mix is investor-deck portfolio detail: Home Loans ~64% : Non-home / '
             'MSME-LAP ~36% (Jun-26; HL share FELL FY22A-26A as LAP grew faster, but Q1FY27 strategy is a deliberate '
             're-tilt BACK to HL, +38% YoY). ~62% of AUM is self-employed / informal-income; average ticket size ~Rs 10 '
             'lakh; 83% of loans <= Rs 15 lakh; average LTV ~55% at origination; EWS/LIG ~54% of AUM. Rajasthan is '
             '~25% of AUM (home state). Because there is no segment P&L, the forecast (below) uses a single blended '
             'yield + two-instrument cost-of-funds build - the same method the PNB Housing / India Shelter / Aadhar '
             'models use for a single-segment lender.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
yld = [13.524, 13.616, 13.347, 13.177, 13.00, 12.80, 12.65, 12.55]
for c, v in zip(ALLC, yld):
    put(ws, f'{c}16', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}15', f'=AVERAGE({FY22_LOAN},BS!{c}20)', 'formula')
    else:
        put(ws, f'{c}15', f'=AVERAGE(BS!{p}20,BS!{c}20)', 'formula')
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula', bold=True)
    put(ws, f'{c}18', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}18,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 21, 'Aavas discloses a company-wide "portfolio yield" (contractual: 13.02% FY26A, 12.70% Q1FY27 exit) but no '
             'product-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so that '
             'yield x average book reproduces the audited Interest Income line (row 18) to ~100% by construction for '
             'FY23A-FY26A (row 19) - implied yields 13.52% / 13.62% / 13.35% / 13.18%. This runs ~30-50 bps above the '
             'company\'s "portfolio yield" because statutory Interest Income also includes ~Rs 105-125 Cr/yr of '
             'interest on the large bank-deposit liquidity book. FY27E-30E held 13.00%->12.55%: PLR cuts (25 bps '
             'cumulative since Mar-26) transmit through and the deliberate re-tilt to lower-yielding Home Loans pulls '
             'the blend down - spread guided to compress to sub-5% (company basis) while RoE is defended via '
             'cost-to-income. This Model Interest Income (row 17) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the '
             'audited hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities (NCD + ECB bond + CP) - period-end balance (Rs Cr)')
label(ws, 25, 'Borrowings-other (bank TL + NHB + SIDBI + securitisation + subordinated + lease) - period-end (Rs Cr)')
label(ws, 26, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 28, 'Cost of Funds - Debt Securities (%)')
label(ws, 29, 'Cost of Funds - Borrowings-other (%, blended bank + NHB + SIDBI + securitisation + lease)')
label(ws, 30, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 32, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 33, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 34, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 35, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 36, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'={c}24+{c}25', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [7.80, 7.90, 8.00, 8.00, 7.80, 7.70, 7.60, 7.55]
cof_bo = [6.3510, 7.3660, 7.6100, 7.3090, 7.25, 7.15, 7.10, 7.10]
for c, v in zip(ALLC, cof_ds): put(ws, f'{c}28', v / 100.0, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo): put(ws, f'{c}29', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    ds_prev = f'{FY22_DS}' if c == 'B' else f'{p}24'
    bo_prev = f'{FY22_BO}' if c == 'B' else f'{p}25'
    tot_prev = f'{FY22_BORTOT}' if c == 'B' else f'{p}26'
    put(ws, f'{c}30', f'=IFERROR({c}34/AVERAGE({tot_prev},{c}26),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'={c}28*AVERAGE({ds_prev},{c}24)', 'formula')
    put(ws, f'{c}33', f'={c}29*AVERAGE({bo_prev},{c}25)', 'formula')
    put(ws, f'{c}34', f'={c}32+{c}33', 'formula', bold=True)
    put(ws, f'{c}35', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}36', f'=IFERROR({c}34/{c}35,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 38, 'Aavas discloses a blended contractual "cost of borrowing" (8.02% FY26A, 7.62% Q1FY27 exit; incremental '
             '7.74% Q1FY27) but no audited per-instrument rate. Debt Securities (NCD + ECB bond + CP) are ~9% of '
             'borrowings; the DS rate is set at a plausible ~7.8-8.0% and the Borrowings-other rate (row 29) is '
             'BACK-SOLVED so that rate x AVERAGE(prior,current) balance reproduces the audited Finance Costs line (row '
             '35) to ~100% for FY23A-FY26A (row 36) - implied blended cost 6.60% / 7.43% / 7.66% / 7.40%. FY27E-30E: '
             'rates glide ~10-15 bps lower as the repo-easing cycle and PLR cuts transmit through; blended CoF eases '
             '~7.4% -> ~7.2%. This Total (row 34) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited '
             'hardcode. Finance costs include ~Rs 6 Cr/yr lease interest and ~Rs 16 Cr/yr securitised-pool interest.')

section(ws, 40, '4. Company-Disclosed Operating Parameters (%, reference only) [Q1FY27 PPT p20-p22 / p32 "ROE tree"]')
label(ws, 41, 'Portfolio Yield (company basis, contractual / period-end)')
label(ws, 42, 'Cost of Borrowing (company basis, contractual / period-end)')
label(ws, 43, 'Spread (company basis)')
label(ws, 44, 'Net Interest Margin (NIM = NTI / avg total assets, company basis)')
label(ws, 45, 'Cost to Income (company deck basis)')
label(ws, 46, 'Credit Cost (%, company basis)')
label(ws, 47, 'Return on Assets (PAT / avg total assets, company basis)')
label(ws, 48, 'Return on Equity (PAT / avg net worth, company basis)')
co_yld = [0.1282, 0.1313, 0.1308, 0.1302]
co_cob = [0.0740, 0.0785, 0.0807, 0.0802]
co_spr = [0.0542, 0.0528, 0.0501, 0.0500]
co_nim = [0.0828, 0.0791, 0.0764, 0.0793]
co_cti = [0.445, 0.452, 0.434, 0.447]
co_ccb = [0.0011, 0.0016, 0.0015, 0.0017]
co_roa = [0.0351, 0.0328, 0.0327, 0.0329]
co_roe = [0.1409, 0.1394, 0.1412, 0.1393]
for cc, v in zip(HIST, co_yld): put(ws, f'{cc}41', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cob): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_spr): put(ws, f'{cc}43', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_nim): put(ws, f'{cc}44', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cti): put(ws, f'{cc}45', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_ccb): put(ws, f'{cc}46', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}47', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}48', v, numfmt=PCTFMT)
note(ws, 50, 'Source: Q1FY27 PPT "Yield, Spread and Margin" / "Cost Efficiency & Return Ratios" / "ROE Tree" pages. '
             'Aavas quotes yield / cost / spread on a CONTRACTUAL / period-end basis, so they run below this tab\'s '
             'calibrated blended yield/CoF (Sections 2-3), which are back-solved to reproduce the P&L exactly. The '
             'crucial feature: RoE has been remarkably STABLE ~13.7-14.1% across FY22A-26A despite steady spread '
             'compression (~5.8% -> ~5.0%) - operating leverage (cost-to-income) and rising financial leverage '
             '(3.8x -> 4.2x avg assets/equity) have offset it. That is exactly the FY27 guidance: spread to sub-5% but '
             'RoA / RoE HELD via a further cost-to-income improvement and a doubling of revenue per resource. Company '
             'NIM/ATA 7.93% FY26A is struck on a small average-asset base and includes DA-upfront + FD interest - not '
             'comparable to the ~5% contractual spread.')

section(ws, 52, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 53, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 54, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 55, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    la = f'{FY22_LOAN}' if c == 'B' else f'BS!{p}20'
    bo = f'{FY22_BORTOT}' if c == 'B' else f'BS!{p}15'
    put(ws, f'{c}53', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}20),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'={c}53-{c}54', 'formula', numfmt=PCTFMT)

section(ws, 57, '6. Subsidiary Snapshot (memo - none)')
label(ws, 58, 'Aavas Finserv Ltd (dormant, wound up)')
ws['B58'] = ('The only subsidiary Aavas ever had - impaired to nil (OCI charge Rs 2.64 Cr in FY23) and wound up. '
             'Consolidated = standalone; no consolidated memo column. Aavas has NO operating subsidiary or associate.')
ws['B58'].font = f_input()
ws.column_dimensions['B'].width = 46
note(ws, 60, 'Unlike some companion models where "consolidated" bundles a real operating subsidiary, Aavas is a '
             'pure single-entity standalone lender. Standalone is the sole modelling basis.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}34", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}73)', 'formula')
    put(ws, f'{c}15', f'={c}75', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}74)', 'formula')
    put(ws, f'{c}18', f'={c}76*BS!{p}25', 'formula')
    put(ws, f'{c}30', f'={c}77*{c}23', 'formula', bold=True)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}35', f'={c}34', 'formula')
    put(ws, f'{c}38', f"={c}78*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}44', f'={c}42', 'formula')
    put(ws, f'{c}46', f'={c}79*{c}42', 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}51', f'={c}42-{c}48', 'formula', bold=True)
    put(ws, f'{c}52', f'={c}51', 'formula')
    put(ws, f'{c}56', 0, 'formula')
    put(ws, f'{c}60', f'={c}80', 'formula')

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}51-PL!{c}61', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}50)', 'formula')
    put(ws, f'{c}15', f'={c}51*{c}20', 'formula')
    put(ws, f'{c}11', f'={c}15*($E$11/$E$15)', 'formula')
    put(ws, f'{c}13', 0, 'formula')
    put(ws, f'{c}14', f'={p}14*(1+{c}57)', 'formula')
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

section(ws, 4, '1. Gross Advances, GNPA & NNPA (company-disclosed basis)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances - RBI NPA basis)')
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
gnpa = [0.0093, 0.0094, 0.0109, 0.0105, 0.0110, 0.0108, 0.0105, 0.0103]
pcr  = [0.269, 0.288, 0.324, 0.360, 0.360, 0.370, 0.380, 0.390]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0068, 0.0067, 0.0073, 0.0067]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA are Aavas\'s headline disclosure basis (90-dpd Stage 3 = RBI NPA - no divergence). GNPA on '
             'BS net Loans: FY23A 0.93% -> FY24A 0.94% -> FY25A 1.09% -> FY26A 1.05% (company "Gross Stage 3" chart '
             '0.92 / 0.94 / 1.08 / 1.05%; GNPA Rs Cr 106.7 / 131.9 / 176.3 / 193.8 from the AR NPA-movement note). '
             'The FY25A step-up was the sector-wide affordable-housing stress; FY26A eased. NNPA (Net Stage 3 / Net '
             'Advances) 0.68% / 0.67% / 0.73% / 0.67% FY23A-26A [AR2026 note 45.12]. PCR (Stage-3 ECL / Stage-3 gross) '
             'runs a structurally LOW ~27-36% - every Stage 3 loan is fully mortgage-secured (LTV ~55% at origination), '
             'so ECL only covers the post-realisation shortfall (do NOT "fix" this - it mirrors the India Shelter / '
             'Aadhar mortgage-collateral logic; contrast a bank\'s ~70% PCR). PCR has RISEN steadily (26.9% -> 36.0%). '
             'FY27E-30E: GNPA held ~1.05-1.10% (Q1FY27 own-book Stage-3 1.11%; 1+DPD 3.76%, improving); PCR built '
             '36% -> 39%.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}40', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances) has run a very low ~12-19 bps (company "credit '
             'cost" chart FY23A 0.11% -> FY26A 0.17%). Write-offs Rs 4.53 Cr FY25A / Rs 11.91 Cr FY26A - "lifetime '
             'write-off just 12 bps against Rs 425 bn lifetime disbursement" (Q1FY27 PPT). The FY27E-30E forecast '
             'holds 20-22 bps - Q1FY27 ran an elevated ~27 bps on seasonal stress but management guided asset quality '
             'to stay "within guided ranges"; the model keeps it slightly conservative given the geopolitical / '
             'monsoon watch commentary.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR2026 note 5(a) p278 - gross carrying ex loan-commitment ECL)')
label(ws, 23, 'Stage 1 (0-30 dpd) - Gross Carrying')
label(ws, 24, 'Stage 1 - ECL Provision')
label(ws, 25, 'Stage 2 (SICR / 31-90 dpd) - Gross Carrying')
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
s1g = [13750.74, 15919.90, 18071.71]
s1p = [31.58, 23.39, 36.45]
s2g = [206.59, 240.80, 236.87]
s2p = [15.25, 26.75, 23.55]
s3g = [131.86, 176.34, 193.76]
s3p = [37.99, 57.19, 69.65]
tg  = [14089.19, 16337.04, 18502.34]
tp  = [84.82, 107.33, 129.64]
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
note(ws, 36, 'Three-year Ind-AS 109 stage table from AR2026 note 5(a) p278 (gross carrying ex-EIR, ex the separately-'
             'disclosed loan-commitment ECL - Rs 1.63 Cr FY26A on Rs 752.5 Cr undrawn sanctions). Stage 2 is tiny and '
             'STABLE (~1.3-1.5% of the book - Rs 236.9 Cr FY26A). Stage 3 PCR a thin 28.8% / 32.4% / 36.0% FY24A-26A '
             '(rising). Total ECL cover 0.60% -> 0.66% -> 0.70% of gross carrying. Reference detail - the forecast '
             'stage build is driven off the GNPA%/PCR rows 6/9 above, not rolled forward from this table.')

section(ws, 38, '4. Movement of Gross & Net NPA (Rs Cr; AR2026 RBI Note 45.12 p336)')
label(ws, 39, 'Gross NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 40, 'Net NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 41, 'NPA provision - opening / additions / write-off & write-back / closing (FY26A)')
ws['B39'] = '176.34  /  88.57  /  71.14  /  193.76'; ws['B39'].font = f_input()
ws['B40'] = '119.15  /  53.60  /  48.63  /  124.11'; ws['B40'].font = f_input()
ws['B41'] = '57.19  /  34.97  /  22.51  /  69.65';   ws['B41'].font = f_input()
ws.column_dimensions['B'].width = 44
note(ws, 43, 'RBI Note 45.12 movement (Rs Cr, restated from Lakhs). FY26A gross-NPA additions Rs 88.57 Cr against '
             'reductions Rs 71.14 Cr (incl. write-offs Rs 11.91 Cr) took closing gross NPA to Rs 193.76 Cr. Net-NPA-to-'
             'net-advances 0.67% (FY25A 0.73%). Net NPA (Rs 124.11 Cr FY26A) ties exactly to Net Stage 3 (Stage-3 '
             'gross Rs 193.76 - Stage-3 ECL Rs 69.65). NO RBI/NHB asset-classification divergence for any year (note '
             '45.41). No gold / no loans-against-shares collateral. Restructured (COVID Resolution-Framework 2.0) '
             'residual negligible.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI HFC Directions) - ABSOLUTES DERIVED (only %s disclosed)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Tier I Capital ~ Regulatory Net Worth (Rs Cr) - derived')
label(ws, 6, 'Tier II Capital (Rs Cr) - derived (Tier II % x RWA)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [3245.13, 3731.50, 4308.82, 4996.56]
hist_t2 = [20.87, 19.61, 11.65, 0.00]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [0, 0, 0, 0]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}51-PL!{c}61', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Aavas discloses ONLY the CRAR / Tier I / Tier II PERCENTAGES (AR2026 note 45.2; AR2024 p297; AR2022 '
             'p243) - never an absolute Rs RWA or Tier-I figure (contrast Aadhar, fully disclosed). So this tab '
             'DERIVES the absolutes, mirroring the India Shelter / PNB Housing method: Tier I ~ regulatory net worth = '
             'total equity - intangible assets - intangibles-under-development. That formula reproduces the disclosed '
             '"Capital management" net-worth line EXACTLY for FY25A (Rs 4,308.82 Cr) and FY26A (Rs 4,996.56 Cr); '
             'FY23A/FY24A computed the same way (Rs 3,245.13 / 3,731.50 Cr). Tier II = reported Tier II % x derived RWA '
             '(a thin Rs 0-21 Cr; sub-debt was fully redeemed in FY24, no perpetual debt ever). FY27E-30E: Tier I '
             'rolls prior + PAT - Dividend (dividend = 0, so Tier I compounds at the full retained-earnings rate); '
             'Tier II held at 0.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr) - derived = Tier I / (reported Tier I %)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
label(ws, 18, 'Reported Tier I % (audited disclosure) - used to derive RWA')
rep_t1pct = [0.4666, 0.4376, 0.4438, 0.4456]
for c, v in zip(HIST, rep_t1pct): put(ws, f'{c}18', v, numfmt=PCTFMT)
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
for c in HIST:
    put(ws, f'{c}16', f'={c}5/{c}18', 'formula')
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.53, 0.54, 0.54, 0.55]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 19, 'Derived RWA (Rs Cr): FY23A ~6,954 / FY24A ~8,528 / FY25A ~9,709 / FY26A ~11,213 (= Tier I / reported '
             'Tier I %). Implied RWA / Total Assets ~0.50-0.53x - low because affordable individual home-loan risk '
             'weights are 35-50% and Aavas carries a very large equity-funded liquid-asset cushion (bank deposits '
             '~Rs 1,600 Cr). FY27E-30E holds ~0.53-0.55x, drifting up as the balance sheet gently re-levers.')

section(ws, 21, '3. Capital Adequacy Ratios')
label(ws, 22, 'Tier I (%)')
label(ws, 23, 'Tier II (%)')
label(ws, 24, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 25, 'RBI Minimum CRAR (%)')
label(ws, 26, 'CRAR - as reported (audited disclosure)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}5/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}6/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}22+{c}23', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
rep_crar = [0.4696, 0.4398, 0.4450, 0.4456]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}26', v, numfmt=PCTFMT)
note(ws, 27, 'Historical CRAR (46.96 / 43.98 / 44.50 / 44.56% FY23A-26A - row 26) is the audited disclosure; the '
             'modelled roll-forward (row 24) reproduces it EXACTLY by construction (Tier I is set to reg net worth and '
             'RWA is back-solved from the reported Tier I %). The FY22->FY24 decline (51.93% -> 43.98%) is book growth '
             '+ the FY24 sub-debt redemption; FY25A/FY26A broadly flat ~44.5% as ~18% RWA growth is matched by ~15% '
             'net-worth compounding (100% retention). Model CRAR drifts toward ~38-40% by FY30E as the balance sheet '
             're-levers (borrowings/advances 0.85x -> 0.92x) - still >2x the RBI 15% HFC minimum, so NO capital raise '
             'is required or modelled through FY30E (management confirmed on the Q1FY27 call: "significantly exceeding '
             'regulatory requirements").')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT / call]')
label(ws, 30, 'CRAR (%, Tier I + II)')
label(ws, 31, 'Net Worth - standalone (Rs Cr)')
label(ws, 32, 'Gross Debt / Equity (x)')
label(ws, 33, 'Total Liquidity (HQLA + undrawn sanctions, Rs Cr)')
put(ws, 'B30', 0.4466, numfmt=PCTFMT); put(ws, 'B31', 5220.0, numfmt=NUMFMT0)
put(ws, 'B32', 3.10, numfmt=XRAT); put(ws, 'B33', 2367.0, numfmt=NUMFMT0)
note(ws, 34, 'Reference only [Q1FY27 PPT / call]. CRAR 44.66% (Jun-26) vs 44.56% Mar-26 - up on retained Q1 profit. '
             'Net worth ~Rs 5,220 Cr. Borrowings Rs 20,700 Cr (+~15% YoY). Gross D/E 3.10x. Liquidity HQLA Rs 1,882 Cr '
             '+ undrawn sanctions Rs 485 Cr; positive ALM across all buckets. No equity raise contemplated.')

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
label(ws, 6, 'AUM-vs-BS gap (off-book assigned / co-lent pool; partner share + gross-vs-net) (Rs Cr)')
label(ws, 7, 'Gross AUM (incl. off-book & co-lending partner share)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 18372.69)
put(ws, 'B6', 5079.31)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.10, 0.09, 0.08, 0.08]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 18,372.69 Cr (BS Loans); the Rs 5,079 Cr "gap" reconciles to '
             'Aavas\'s disclosed Gross AUM of Rs 23,452 Cr (Q1FY27 PPT). This gap is the direct-assignment + co-lending '
             'off-book pool (assignment MRR 10%, co-lending MRR 20%; co-lending discontinued from 01-Jan-2026). '
             'FY27E-30E: on-book from the BS build; the gap modelled to keep growing 8-10% (slower than the book, as '
             'co-lending is wound down). This row 7 feeds the Executive Summary AUM line and the 17-18% AUM-growth '
             'guidance check.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
label(ws, 18, 'Active Loan Accounts (nos.)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb    = [6775, 8266, 9754, 11412, 13238]
disb_g  = [None, 0.22, 0.18, 0.17, 0.16]
branch  = [435, 475, 510, 540, 565]
emp     = [7000, 7800, 8500, 9200, 9800]
accts   = [265000, 305000, 350000, 400000, 455000]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, accts):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'FY26A actuals: disbursements Rs 6,775 Cr (+10.5% YoY), 435 branches across ~15 states (Rajasthan ~25% of '
             'AUM), ~7,000 employees (estimate - Q1FY27 = 7,706), ~2.65 lakh active loan accounts (Q1FY27 = 275,869). '
             'FY27E-30E: disbursements +22% FY27E (22-23% guidance) tapering to +16%; branch adds +40/35/30/25 per year '
             '(contiguous-expansion strategy, 435 -> ~565 by FY30E); employee productivity targeted to DOUBLE '
             '(revenue per resource Rs 8-10 lakh -> Rs 20-22 lakh in ~2 years) so headcount grows slower than AUM. '
             'Q1FY27 disbursement Rs 1,614 Cr (+41% YoY reported) carried a one-time recognition-change impact.')

section(ws, 23, '3. Memo: Annual History (Rs Cr) [Q1FY27 PPT p31 / AR MD&As]')
ws['B24'] = 'FY22A'; ws['C24'] = 'FY23A'; ws['D24'] = 'FY24A'; ws['E24'] = 'FY25A'; ws['F24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24', 'E24', 'F24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'Disbursements (Rs Cr)')
label(ws, 26, 'Gross AUM (Rs Cr)')
label(ws, 27, 'Branches (nos.)')
label(ws, 28, 'PAT - standalone (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [3602, 5025, 5582, 6123, 6775]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [11350, 14167, 17313, 20420, 23452]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [314, 346, 367, 397, 435]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [356.80, 430.07, 490.69, 574.11, 654.88]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
note(ws, 30, 'Gross AUM 4-yr CAGR (FY22A-26A) ~20% (Rs 11,350 -> 23,452 Cr). PAT CAGR ~16% (Rs 357 -> 655 Cr), driven '
             'by book growth against a compressing spread (~5.8% -> ~5.0%) partly offset by a falling cost-to-income '
             'and a very low ~15 bps credit cost. RoE has held remarkably flat ~13.7-14.1% throughout. FY22A-FY25A '
             'branch counts from the Q1FY27 PPT historical snapshot.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - AAVAS FINANCIERS (Rs Cr) - company investor-deck presentation basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor PPTs, "Profit & Loss Statement" pages [Data Extract Section 7]. The '
            'company P&L grouping here differs from the audited standalone PL tab - it GROSSES interest income and '
            'shows a separate negative "Reversal Income on Earlier Assigned Loans" line, whereas the statutory accounts '
            'net that reversal inside Interest Income; and "Net Total Income (NIM)" here = the deck sub-total. Carried '
            'as-disclosed for trend visibility. NO exceptional items in any quarter.')

qd = {
 6:  ('Interest Income on Loans (incl. processing fee)', [559.84, 577.29, 591.74, 612.06, 633.51]),
 7:  ('Interest Income on Fixed Deposits', [32.28, 30.93, 28.58, 28.31, 29.87]),
 8:  ('Upfronting Income on Fresh Assigned Loans', [47.49, 70.11, 66.94, 82.77, 59.52]),
 9:  ('Reversal Income on Earlier Assigned Loans', [-43.18, -44.59, -46.50, -46.98, -46.91]),
 10: ('Non-Interest Income', [31.50, 33.72, 33.85, 38.67, 33.10]),
 11: ('Interest Expense (incl. finance charges)', [-273.60, -278.47, -276.77, -276.30, -295.21]),
 12: ('Net Total Income (NIM, deck basis)', [354.34, 388.98, 397.85, 438.54, 413.89]),
 13: ('Operating Expenses', [163.95, 169.80, 170.68, 201.12, 180.99]),
 14: ('Pre-Provisioning Operating Profit', [190.39, 219.18, 227.17, 237.42, 232.90]),
 15: ('Credit Costs', [11.26, 7.96, 7.85, 6.65, 12.80]),
 16: ('Profit Before Tax', [179.13, 211.23, 219.32, 230.76, 220.10]),
 17: ('Tax Expense', [39.90, 47.29, 49.28, 49.09, 48.84]),
 18: ('Profit After Tax', [139.23, 163.93, 170.05, 181.67, 171.27]),
 19: ('Total Comprehensive Income', [139.23, 164.36, 170.33, 181.66, 171.27]),
 20: ('EPS - Diluted (Rs, non-annualised)', [17.5, 20.6, 21.3, 22.8, 21.5]),
 21: ('Gross Stage 3 (%)', [0.0111, 0.0119, 0.0122, 0.0105, 0.0111]),
 22: ('Net Stage 3 (%)', [0.0084, 0.0085, 0.0079, 0.0068, 0.0071]),
 23: ('PCR - Stage 3 (%)', [0.315, None, None, 0.3595, 0.3680]),
 24: ('1+DPD (%)', [0.0415, 0.0399, 0.0380, 0.0317, 0.0376]),
 25: ('Cost to Income (%)', [0.463, 0.437, 0.429, 0.459, 0.437]),
 26: ('NIM (%, deck)', [0.0748, 0.0771, 0.0764, 0.0793, 0.0770]),
 27: ('Spread (%, company)', [0.0520, 0.0523, 0.0511, 0.0520, 0.0506]),
 28: ('CRAR (%)', [None, None, None, 0.4456, 0.4466]),
 29: ('RoA (%, annualised)', [0.0340, 0.0343, 0.0350, 0.0360, 0.0319]),
 30: ('RoE (%, annualised)', [0.1256, 0.1334, None, None, 0.1334]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (21, 22, 23, 24, 25, 26, 27, 28, 29, 30):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 50
note(ws, 32, 'The quarterly shape: PAT compounded from Rs 139.2 Cr (Q1FY26) to Rs 171.3 Cr (Q1FY27), +23% YoY, on 18% '
             'NII growth and a sharp 254-bps YoY cost-to-income improvement to 43.7%. Spread compressed 5.20% -> 5.06% '
             '(company basis) after a cumulative 25 bps PLR cut since Mar-26; management guides FY27 full-year spread '
             'to sub-5%. Asset quality improved - 1+DPD 4.15% -> 3.76% YoY, Gross Stage 3 1.11% (flat YoY), NNPA 0.71%. '
             'RoA eased to 3.19% Q1FY27 (from 3.60% Q4FY26 - seasonal), RoE 13.34%. CRAR 44.66%.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'AAVAS FINANCIERS - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 1900
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab '
            'is in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of '
            'every ratio). CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is '
            'preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 30),
         14: ('Impairment (Net)', 38), 15: ('Profit Before Tax', 42),
         16: ('Tax', 48), 17: ('Profit After Tax (PAT)', 51)}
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
label(ws, 70, 'NTI / Average Total Assets (%) - cf. company-quoted NIM')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}53", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}54", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'={c}66-{c}67', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}69', f'=IFERROR({c}9/(BS!{c}27*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(BS!{c}25*10),"n/a")', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}69', f'=IFERROR({c}9/(AVERAGE(BS!{p}27,BS!{c}27)*10),"n/a")', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}70', f'=IFERROR({c}11/(AVERAGE(BS!{p}25,BS!{c}25)*10),"n/a")', 'formula', numfmt=PCTFMT)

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
    put(ws, f'{c}80', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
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
    put(ws, f'{c}87', f'=+PL!{c}66', 'formula')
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
    put(ws, f'{c}96', f'=+PL!{c}60', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (not a filed source). Enter a live quote for PE / P-BV / P-ABV / '
             'Dividend-Yield. EPS ties as-reported (Rs 54.44 / 62.03 / 72.54 / 82.72 FY23A-26A - FV Rs 10, no split). '
             'Book Value per Share FY26A = Rs 637 (net worth Rs 5,050.85 Cr / 7.928 Cr shares). ROAE ties to the '
             'company-reported RoE (14.1% -> 13.9% FY23A-26A). Dividend yield is 0% every year - Aavas has never paid '
             'a dividend.')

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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA ~3.3-3.5% and ROAE ~13.7-14.1% (FY23A-26A) - the '
              'ROE has been strikingly STABLE across the cycle despite a ~90 bps spread compression, because the '
              'balance sheet has re-levered (avg assets / avg equity 4.0x -> 4.2x) and cost-to-income has fallen. The '
              'forecast continues that mechanic: NIM compresses further (spread guided to sub-5%, company basis) but '
              'Cost-to-NTI improves 45% -> 40% and leverage edges up, so ROAE holds ~13-14%. FY23A (col B) uses '
              'closing balances only (no FY22A average base on this tab).')

section(ws, 116, 'Reference - FY27 Guidance & Strategy (Q1FY27 earnings call, 21-Jul-2026)')
label(ws, 117, 'Loan / AUM Growth')
label(ws, 118, 'Disbursement Growth')
label(ws, 119, 'Spread / Margin')
label(ws, 120, 'Returns')
label(ws, 121, 'Asset Quality')
label(ws, 122, 'Capital / Dividend')
ref = {
 117: 'FY27 AUM growth 17-18% (medium-term "sustainable 20%"). Q1FY27 AUM +15.4% YoY to Rs 23,931 Cr; monthly AUM '
      'addition +~50% YoY. Deliberate strategic re-tilt toward the Home Loan segment (Q1FY27 HL +38% YoY).',
 118: 'FY27 disbursement growth 22-23%. Q1FY27 disbursement Rs 1,614 Cr, +41% YoY (reported; carried a one-time '
      'recognition-change impact).',
 119: 'Spread to compress to BELOW 5% for FY27 (from 5.06% Q1FY27) on healthy competition + the HL re-tilt (lower '
      'yield) + 25 bps cumulative PLR cut since Mar-26. NIM Q1FY27 7.70% (+22 bps YoY). Cost of borrowing exit 7.62%, '
      'incremental 7.74%.',
 120: 'RoA and RoE outlook STABLE for FY27 DESPITE the spread compression - to be held via cost-to-income improvement, '
      'cost reduction, direct sourcing and a targeted DOUBLING of revenue per resource (Rs 8-10 lakh -> Rs 20-22 lakh) '
      'over ~2 years. Q1FY27 RoA 3.19%, RoE 13.34%.',
 121: 'Asset quality expected to stay "within guided ranges". Q1FY27 1+DPD 3.76% (-39 bps YoY), GNPA 1.11% (flat YoY), '
      'NNPA 0.71%. Repayment-rate uptick in early Q1 expected to normalise. Watch: Middle-East / fuel-linked stress on '
      'tours-travel-restaurant borrowers; monsoon.',
 122: 'CRAR 44.66% at Q1FY27 vs 15% RBI minimum - NO equity raise contemplated. Gross D/E 3.10x (RBI HFC permits 12x). '
      'NO dividend, NO buyback discussed - Aavas has NEVER paid a dividend. Positive ALM; liquidity Rs 1,882 Cr HQLA + '
      'Rs 485 Cr undrawn sanctions. Board reconstituted post CVC control (Jun-2025); new MD & CEO subject to RBI '
      'approval.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 48
note(ws, 124, 'The FY27E-30E drivers are calibrated to this Q1FY27 call guidance plus Aavas\'s FY23A-26A ratio history. '
              'Model FY27E output (see Executive Summary): Loans growth 17%, blended yield ~13.0%, implied spread ~5.7% '
              '(model basis) / ~4.8% (company contractual basis), credit cost ~20 bps, Cost/Income ~44%, RoA ~3.2%, '
              'RoE ~13.6%, EPS ~Rs 92; CRAR eases to ~43% (FY27E) and ~39% (FY30E). KEY JUDGEMENT: management\'s '
              '"spread down, returns flat" thesis is modelled by pairing a compressing NIM with a falling Cost-to-NTI '
              '(45% -> 40%) and gentle re-levering (borrowings/advances 0.85x -> 0.92x) - if the cost-to-income '
              'improvement disappoints, RoE would drift below 13%. Raising the borrowings/advances multiple (BS row 51) '
              'is the lever to test a faster lever-up scenario; a dividend initiation (PL row 80) is the lever to test '
              'a capital-return scenario.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'AAVAS FINANCIERS LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Aavas Financiers Ltd '
            '(NSE: AAVAS / BSE: 541988; promoter CVC Capital Partners via Aquilo Universe / Aquilo House Pte. Ltd. '
            '~48.9%, w.e.f. 30-Jun-2025), mirroring the structure and methodology of the companion Northern Arc, '
            'Manappuram, Sundaram Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance, India '
            'Shelter Finance and Aadhar Housing Finance models. Built from the FY2022-FY2026 Annual Reports (standalone '
            'Ind-AS + RBI/NHB disclosure notes), the Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings-call summary - '
            'all local source PDFs. See AAVAS_Financial_Data_Extract.md for full sourcing. Aavas reports natively in '
            'Rs LAKHS; every tab here is Rs Crore (Ratios tab: Rs Million) after a /100 restatement. STANDALONE is the '
            'sole basis (Aavas has no operating subsidiary). FY27E-30E drivers are calibrated to the Q1FY27-call '
            'guidance + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 PPT / call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'Affordable / low-income NBFC-Housing Finance Company (RBI-regulated). 435 branches (440 at Q1FY27) '
      'across ~15 states, 80%+ in Tier-3+ towns; Rajasthan-headquartered (~25% of AUM). Book ~64% Home Loans / ~36% '
      'MSME-LAP; ~62% self-employed / informal-income; ATS ~Rs 10 lakh; 83% of loans <= Rs 15 lakh; LTV ~55%; EWS/LIG '
      '~54% of AUM. Carved out of AU Financiers ("AU Housing Finance"); IPO Oct-2018.'),
 8:  ('Credit Rating', 'CARE AA / ICRA AA - ICRA outlook upgraded to Positive in Mar-26. CARE A1+ / ICRA A1+ '
      'short-term. Funding-cost-leadership ambition.'),
 9:  ('AUM', 'Gross AUM Rs 23,452 Cr FY26A (+14.8% YoY; incl. off-book assigned / co-lent pool ~Rs 5,079 Cr); on-book '
      'net advances Rs 18,373 Cr. FY22A-26A AUM CAGR ~20%. Q1FY27 AUM Rs 23,931 Cr (+15.4% YoY). Guidance: FY27 AUM '
      'growth 17-18%, medium-term "sustainable 20%".'),
 10: ('Q1FY27 momentum', 'PAT Rs 171.3 Cr (+23% YoY); AUM Rs 23,931 Cr (+15.4% YoY); disbursement Rs 1,614 Cr (+41% '
      'YoY reported, HL +38% YoY); NII +18% YoY; NIM 7.70% (+22 bps YoY); Cost-to-Income 43.7% (-254 bps YoY); CRAR '
      '44.66%; RoA 3.19%; RoE 13.34%; spread 5.06%. 1+DPD 3.76% (-39 bps YoY); GNPA 1.11%; NNPA 0.71%.'),
 11: ('Asset Quality', 'GNPA on book 1.05% FY26A (1.09% FY25A; 0.93% FY23A); NNPA / net advances 0.67% FY26A (0.73% '
      'FY25A). PCR - Stage 3 ~36.0%, RISING (26.9% FY23A - low by design, 100% mortgage-secured, LTV ~55%). Credit '
      'cost ~17 bps FY26A; lifetime write-off just 12 bps of Rs 425 bn lifetime disbursement. NO RBI/NHB divergence; '
      'no gold / no loans-against-shares.'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 654.88 Cr (+14.1% YoY); company NIM/ATA 7.93%; RoA 3.29%; RoE '
      '13.93%; Cost-to-Income 44.7%. Spread has compressed steadily (~5.8% FY22A -> ~5.0% FY26A) but RoE has held '
      'remarkably FLAT ~13.7-14.1% throughout - operating leverage + rising financial leverage have offset it.'),
 13: ('Capital', 'Standalone CRAR 44.56% Mar-26 (Tier I 44.56%; Tier II 0.00% - sub-debt redeemed FY24) vs 15% RBI '
      'minimum - down from 51.93% FY22A as RWA compounds on ~18% growth against 100% earnings retention but no top-up '
      '(no equity raised since the 2018 IPO). Very under-levered (Gross D/E 3.12x; RBI HFC permits 12x). NO equity '
      'raise contemplated.'),
 14: ('Dividend', 'NIL - Aavas has NEVER declared or paid a dividend (FY21A-26A), a deliberate 100% earnings-retention '
      'stance. Modelled DPS = 0 throughout FY27E-30E. A capital return is the single biggest un-modelled swing '
      'factor for CRAR / net worth.'),
 15: ('Group / Promoter', 'CVC Capital Partners via Aquilo Universe Pte. Ltd. (controlling) / Aquilo House Pte. Ltd. '
      '(holding) - ~48.9% at Jun-2026, w.e.f. 30-Jun-2025. Erstwhile joint promoters Kedaara Capital (Lake District '
      'Holdings) + Partners Group EXITED 30-Jun-2025. Board substantially reconstituted; new MD & CEO (Manu Yeshpal '
      'Singh) subject to RBI approval; interim CFO / CRO. NO operating subsidiary - standalone = the only basis.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 23), 20: ('PPOP (Rs Cr)', 'PL', 34),
          21: ('PAT (Rs Cr)', 'PL', 51),
          22: ('Net Worth (Rs Cr)', 'BS', 7), 23: ('Total Assets (Rs Cr)', 'BS', 25),
          24: ('Net Advances (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Gross AUM (Rs Cr)')
label(ws, 26, 'ROAE / RoE (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NTI / Average Total Assets (%)')
label(ws, 29, 'Gross Stage 3 / GNPA (%, own book)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [14167, 17313, 20420]):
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
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}87', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table '
      '(enter CMP), Du Pont, FY27 guidance reference block.'),
 35: ('Segment Profile', 'Aavas discloses ONE Ind AS 108 segment - product/borrower mix memo, blended-yield build and '
      'two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E), '
      'company operating-parameter table, subsidiary snapshot (none).'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited (every line hardcoded; computed-vs-reported memo rows) + '
      'FY27E-30E forecast. NO exceptional items. Dividend block = 0 every year. Per-share block. Model PPOP ties '
      'exactly to the company-deck PPOP.'),
 37: ('BS', 'Standalone balance sheet with Cash & Cash Equivalents as the balancing item (CHECK = 0.00 every forecast '
      'year) + borrowing-mix / market-reference memos. Ties line-for-line to reported Total Assets.'),
 38: ('Disbursement-AUM', 'Gross AUM build (on-book + off-book assigned/co-lent gap), franchise & volume metrics, '
      'annual history. Feeds the 17-18%-AUM-growth guidance check.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 Aavas quarterly trend, company investor-deck presentation basis (grosses interest '
      'income, shows a separate DA "reversal income" line - will not foot to the statutory PL tab).'),
 40: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; full FY24A-26A Ind-AS Stage 1/2/3 table; NPA movement memo.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - Aavas discloses ONLY the %s, so the absolutes '
      'are DERIVED (Tier I = reg net worth; RWA = Tier I / reported Tier I %). Model reproduces the reported CRAR by '
      'construction; forecast Tier I = prior + PAT (dividend = 0).'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every P&L '
             'line, restated from Rs Lakhs); every BS column ties to reported Total Assets to the rupee; BS CHECK = '
             '0.00 for all forecast years. Every FY27E-FY30E driver is calibrated to the explicit Q1FY27 guidance '
             '(AUM growth 17-18%, disbursement growth 22-23%, spread compression to sub-5% company basis, RoA / RoE '
             'held STABLE, credit cost within guided ranges, no equity raise) and Aavas\'s own FY23A-26A ratio '
             'history. KEY JUDGEMENT FLAGS: (1) DIVIDEND = 0 every forecast year - Aavas has never paid one; a payout '
             'initiation would slow net-worth / CRAR compounding. (2) The "spread down, returns flat" thesis is '
             'modelled by pairing a compressing NIM (yield 13.2% -> 12.6%) with a falling Cost-to-NTI (45% -> 40%) and '
             'gentle re-levering (borrowings/advances 0.85x -> 0.92x); if the cost-to-income improvement disappoints, '
             'RoE drifts below 13%. (3) The balance sheet is GENTLY re-levered - if CVC keeps the current very-low '
             'leverage, forecast RoE would be lower and CRAR higher. (4) The Direct-Assignment gross upfront (PL row '
             '16) is a volatile, policy-sensitive line (FY26A +28.9%; co-lending discontinued Jan-26) modelled at 12% '
             'growth - a real PAT swing factor. (5) FY26A employee count and FY22A-FY24A some franchise metrics are '
             'estimates (PPT snapshot starts FY21 for headline items only). (6) Capital adequacy absolutes are DERIVED '
             '(Aavas discloses only %s) - the model reproduces the reported CRAR by construction. (7) The '
             'investor-deck P&L (Quarterly tab) grosses interest income and nets the DA reversal - it will not foot to '
             'this model\'s statutory PL tab. Open once in real Excel to confirm a clean recalculation before external '
             'use.')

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
