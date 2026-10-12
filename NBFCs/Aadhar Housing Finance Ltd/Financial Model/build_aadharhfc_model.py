# -*- coding: utf-8 -*-
"""
Builds "Aadhar Housing Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance and
India Shelter Finance models (9 tabs: Executive Summary, Ratios, Segment Profile,
PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy), adapted to
Aadhar Housing Finance Ltd's actual STANDALONE disclosure set - the largest
affordable / low-income NBFC-HFC in India (RBI-regulated; RBI HFC Directions, 2025),
single Ind AS 108 operating segment ("Housing Finance business"), Blackstone-promoted
(BCP Asia II Holdco VII Pte. Ltd. 64.90%), IPO May-2024.

Real data: AADHARHFC_Financial_Data_Extract.md (this folder), sourced from the
FY2022-FY2026 Annual Reports (standalone Ind-AS statements + RBI/NHB disclosure notes),
the Q1FY26-Q1FY27 investor PPTs and the Q1FY27 earnings-call transcript - all local
source PDFs.

Aadhar reports natively in Rs LAKHS; every hardcode below is restated to Rs Crore
(= lakhs / 100). All tabs are Rs Crore EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
STANDALONE is the sole modelling basis (the one subsidiary, Aadhar Sales & Services
Pvt Ltd, is a small DSA sourcing arm - consol ~ standalone, memo only).

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven);
FY22A opening balances also hardcoded for the FY23A averages.
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed
into Ratios!B3 is read back and carried forward automatically.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md for full sourcing):
 * Reports in Rs LAKHS -> /100.  FV Rs 10, no split/bonus ever.
 * DIVIDEND = NIL for every year FY22-FY26 (100% retention, Blackstone-owned) -> DPS 0 throughout.
 * Exceptional items: FY23A Rs 25.00 Cr (one-time employee special bonus); FY26A Rs 15.92 Cr
   (Labour-Codes past-service cost, booked Q3FY26) - both below a PBT-before-exceptional subtotal.
 * Capital Adequacy: EVERY figure (RWA / Tier I / Tier II, Rs Cr) is DISCLOSED, not derived.
 * Single Ind AS 108 segment -> Segment Profile tab is a blended-yield build + two-instrument
   (Debt Securities / Borrowings-other) cost-of-funds build, calibrated to ~100% of the
   audited P&L for FY23A-FY26A.
 * FY27E-30E drivers calibrated to the Q1FY27-call medium-term guidance: ~20% AUM growth,
   ~20% PAT growth, 17-18% disbursement growth, spread >= 5.5%, credit cost settling ~23-25 bps,
   45-50 branch adds, RoA 4.3-4.4%, no equity raise.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Aadhar Housing Finance - Financial Model.xlsx"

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

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lakhs to Rs Crore (Aadhar reports in Lakhs). '
            'FY25A/FY26A from AR2026 p189; FY23A/FY24A from AR2024 p128; FY22A (for averages) from AR2023 p113. '
            'Every revenue/expense LINE ITEM is a hardcoded audited figure; PPOP, PBT-before-exceptional, PBT, tax '
            'and PAT are computed and cross-checked against the reported subtotals (memo rows) - the tie is exact '
            'bar <=0.01 Cr of 2-dp rounding. FY27E-FY30E computes every subtotal live. The investor-deck P&L is '
            'CONSOLIDATED and regroups DA-upfront + investment income into "Total Income" / nets finance cost into '
            '"Net interest margin"; its FY26 PAT of Rs 1,108 Cr (ex-Labour-Code) reconciles to the standalone '
            'reported Rs 1,095.49 Cr + the Rs 12.40 Cr net-of-tax exceptional.')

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
label(ws, 15, 'Net Gain on Fair Value Changes (FVTPL investments / treasury)')
label(ws, 16, 'Net Gain on Derecognition (Direct-Assignment / co-lending upfront)')
label(ws, 17, 'Direct-Assignment Income Growth (%, YoY) - drives row 16')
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
label(ws, 35, 'Memo: PPOP as presented in company deck / MD&A')
label(ws, 36, 'PPOP Growth (%, YoY)')

label(ws, 38, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 39, 'Impairment Growth (%, YoY)')
label(ws, 40, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 42, 'Profit Before Tax & Exceptional Item (PBT-bx = PPOP - Impairment)', bold=True)
label(ws, 43, 'PBT-before-exceptional Growth (%, YoY)')

section(ws, 45, 'Exceptional Items')
label(ws, 46, 'Exceptional Item (expense) - FY23A special bonus / FY26A Labour-Codes past-service cost')
label(ws, 47, 'Profit Before Tax (PBT = PBT-bx - Exceptional Item)', bold=True)
label(ws, 48, 'Memo: Profit Before Tax as reported (audited)')
label(ws, 49, 'PBT Growth (%, YoY)')

section(ws, 51, 'Tax')
label(ws, 52, 'Current Tax')
label(ws, 53, 'Deferred Tax charge/(credit)')
label(ws, 54, 'Total Tax Expense', bold=True)
label(ws, 55, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 57, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 58, 'Memo: Profit After Tax as reported (audited)')
label(ws, 59, 'PAT Growth (%, YoY)')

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

# ---- historical actuals (Rs Cr, audited standalone) ----
hist_ii    = [1776.28, 2269.33, 2718.99, 3243.90]
hist_fc    = [799.19, 986.69, 1173.77, 1364.39]
hist_fee   = [55.59, 111.16, 199.35, 210.75]
hist_fvtpl = [31.73, 22.14, 21.96, 15.97]
hist_da    = [130.43, 120.90, 167.05, 201.67]
hist_oi    = [0.24, 0.06, 1.27, 14.25]
hist_emp   = [279.09, 345.67, 407.18, 499.77]
hist_dep   = [16.49, 20.98, 25.24, 32.02]
hist_oe    = [129.74, 169.79, 271.55, 301.12]
hist_ppop_deck = [None, None, 1230.25, 1489.42]   # company deck PPOP (FY25/FY26 disclosed)
hist_imp   = [49.21, 41.23, 57.07, 67.58]
hist_excp  = [25.00, 0.00, 0.00, 15.92]
hist_ct    = [156.83, 217.98, 249.20, 308.07]
hist_dt    = [-5.86, -7.26, 12.50, 2.18]
hist_pbt_rep = [695.55, 959.23, 1173.81, 1405.74]
hist_pat   = [544.58, 748.51, 912.11, 1095.49]
hist_oci   = [-0.03, -0.10, -4.67, 4.66]
hist_dps   = [0.0, 0.0, 0.0, 0.0]                 # NIL dividend every year
hist_eps_rep = [13.80, 18.96, 21.44, 25.31]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_da):    put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop_deck):
    if v is not None: put(ws, f'{c}35', v, 'formula')
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_excp):  put(ws, f'{c}46', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}48', v, 'formula')   # memo: reported PBT
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}52', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_pat):   put(ws, f'{c}58', v, 'formula')     # memo: reported PAT
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}62', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}66', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}73', v)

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
    put(ws, f'{c}47', f'={c}42-{c}46', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}52+{c}53', 'formula', bold=True)
    put(ws, f'{c}55', f'=IFERROR({c}54/{c}47,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}57', f'={c}47-{c}54', 'formula', bold=True)
    put(ws, f'{c}63', f'={c}57+{c}62', 'formula', bold=True)
    put(ws, f'{c}67', f'={c}66*BS!{c}10', 'formula')
    put(ws, f'{c}68', f'=IFERROR({c}67/{c}57,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}74', f'={c}57/{c}71', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}30/{p}30-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', f'=IFERROR({c}47/{p}47-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}59', f'=IFERROR({c}57/{p}57-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/{p}16-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'=IFERROR({c}18/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

# headline EPS (row 72): reported basic for history, computed on period-end shares for the forecast
for c in HIST:
    put(ws, f'{c}72', f'=+{c}73', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}72', f'={c}57/{c}71', 'formula', bold=True)

note(ws, 75, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven '
             'by the Segment Profile tab\'s blended-yield build and two-instrument cost-of-funds build (Sections 2 & 3 '
             'there), calibrated so model = audited to ~99.9-100.1% for FY23A-FY26A. Fee income and Direct-Assignment '
             'income grow off assumption rows below. FVTPL gain held flat in absolute (small, volatile treasury line). '
             'Other income ~0.03% of prior assets (negligible; FY26A Rs 14.25 Cr was a one-off). Opex is driven off a '
             'target Cost-to-NTI ratio. Credit cost (row 38) is driven off Asset Quality at the guided-normalised rate. '
             'Exceptional item = 0 in the forecast. Effective tax ~22.5-23.0% (below the 25.17% statutory rate on the '
             's.36(1)(viii) NHB special-reserve deduction). DIVIDEND = 0 every year (Aadhar has never paid one).')

section(ws, 77, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 78, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 79, 'Direct-Assignment Income Growth (%, YoY)')
label(ws, 80, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 81, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 82, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 83, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 84, 'Effective Tax Rate (%, of PBT)')
label(ws, 85, 'Dividend Per Share (Rs)')
fee_g    = [0.12, 0.11, 0.10, 0.10]
da_g     = [0.14, 0.12, 0.12, 0.11]
fv_abs   = [18.00, 18.00, 19.00, 19.00]
oi_r     = [0.0003, 0.0003, 0.0003, 0.0003]
cti_tgt  = [0.3550, 0.3450, 0.3350, 0.3300]
cc_rate  = [0.0032, 0.0030, 0.0028, 0.0027]
tax_rate = [0.2250, 0.2250, 0.2300, 0.2300]
dps_fcst = [0.00, 0.00, 0.00, 0.00]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, da_g):     put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}80', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}85', v, numfmt=NUMFMT)
note(ws, 87, 'FY27E-30E drivers calibrated to Aadhar\'s FY23A-26A ratio history and the explicit Q1FY27 earnings-call '
             'medium-term guidance: ~20% AUM growth, ~20% PAT growth, 17-18% disbursement growth, spread >= 5.5% '
             'maintained, credit cost settling ~23-25 bps for the full year (Q1FY27 ran 40-45 bps), Cost-to-Income '
             'improving ~30-40 bps/yr, RoA 4.3-4.4%, no equity raise. Fee-income growth 12%->10% (FY26A only +5.7% off '
             'the big FY24/FY25 base build). Direct-Assignment upfront income 14%->11% (a volatile P&L line; FY26A '
             '+20.7%). Cost-to-NTI 35.5%->33.0% (FY26A deck 35.9%; ~Rs 14 Cr/qtr fresh-ESOP is a near-term headwind). '
             'Credit cost 32->27 bps (kept slightly above the ~24 bps management full-year expectation). Tax 22.5%->23.0% '
             '(FY26A 22.1%). DPS Rs 0 - Aadhar has NEVER paid a dividend (Blackstone-owned, 100% retention); a nil '
             'payout is the single biggest reason CRAR / net worth compound so fast in the forecast.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, restated from Rs Lakhs to Rs Crore. FY25A/FY26A from AR2026 p188; FY23A/FY24A '
            'from AR2024 p127; FY22A opening (for FY23A averages) from AR2023 p112. Every historical column ties EXACTLY '
            'to reported Total Assets. FY27E-FY30E: Cash & Cash Equivalents (row 24) is the deliberate balancing item - '
            'CHECK (row 30) = exactly 0.00 every forecast year. Aadhar is effectively NON-deposit-taking (Rs 0.46 Cr '
            'legacy public deposits) and carries only a small, shrinking subordinated-debt book (Rs 59.92 Cr FY26A) - '
            'funding is Debt Securities (NCDs ~17-19%) + Borrowings-other (bank term loans ~49-60% + NHB refinance '
            '~22-24% + ECB ~5-7% + assignment/co-lending).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (Non-Convertible Debentures)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + NHB refinance + ECB + assignment/co-lending)')
label(ws, 13, 'Deposits (legacy public deposits)')
label(ws, 14, 'Subordinated Liabilities')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + derivative liab + other fin. liab. + provisions + tax + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [394.76, 394.76, 431.38, 435.70]
hist_oe_ = [3300.81, 4051.25, 5936.58, 7098.90]
hist_ds  = [2542.13, 2738.83, 3388.82, 3619.17]
hist_bo  = [9542.73, 11160.02, 12873.29, 15064.23]
hist_dep_bs = [3.12, 1.18, 0.54, 0.46]
hist_sub = [65.47, 59.59, 59.77, 59.92]
hist_olp = [764.13, 680.08, 525.89, 1111.52]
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
label(ws, 21, 'Investments (Govt securities + NCDs + MF; SLR/LCR liquidity book)')
label(ws, 22, 'Fixed Assets (PPE + Right-of-Use assets + Intangibles)')
label(ws, 23, 'Other Assets (bank bal. other, derivative MTM, receivables, other fin., tax, other non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [13851.45, 16902.94, 20484.10, 24839.59]
hist_inv  = [458.25, 457.84, 508.85, 631.09]
hist_fa   = [63.32, 79.82, 91.87, 137.52]
hist_oa   = [1836.82, 1290.90, 1254.63, 1068.71]
hist_cash = [403.31, 354.21, 876.82, 712.99]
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
rep_ta = [16613.15, 19085.71, 23216.27, 27389.90]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Other Assets" '
             '(row 23) bundles Bank-balances-other-than-cash together with the derivative MTM asset (Rs 69.94 Cr FY26A - '
             'a fully-hedged USD-ECB cross-currency-swap + FX-forward mark), receivables, other financial assets, '
             'current-tax assets and other non-financial assets. FY26A "Other Liabilities" (row 16) is elevated at '
             'Rs 1,111.5 Cr (vs Rs 525.9 Cr FY25A) mainly on a jump in "other financial liabilities" (assignment / '
             'EIS-payable timing) - modelled to normalise to ~3.2-3.5% of net advances. FY27E-30E: Cash & Cash '
             'Equivalents is the balancing plug; CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Borrowing Mix (%, of borrowings) - Jun-26 [Q1FY27 PPT p21] / Mar-22')
label(ws, 34, 'Bank Term Loans %')
label(ws, 35, 'NHB Refinance %')
label(ws, 36, 'NCD %')
label(ws, 37, 'ECB % (USD ~95 mn, 100% hedged)')
label(ws, 38, 'Others %')
put(ws, 'E34', 0.49, numfmt=PCTFMT); put(ws, 'E35', 0.24, numfmt=PCTFMT)
put(ws, 'E36', 0.17, numfmt=PCTFMT); put(ws, 'E37', 0.07, numfmt=PCTFMT)
put(ws, 'E38', 0.03, numfmt=PCTFMT)
put(ws, 'B34', 0.60, numfmt=PCTFMT); put(ws, 'B35', 0.22, numfmt=PCTFMT)
put(ws, 'B36', 0.17, numfmt=PCTFMT); put(ws, 'B37', 0.00, numfmt=PCTFMT)
put(ws, 'B38', 0.01, numfmt=PCTFMT)
note(ws, 39, 'Borrowing mix at Jun-26 [Q1FY27 PPT]: Bank Term Loans 49% : NHB Refinance 24% : NCD 17% : ECB 7% : Others 3% '
             '(vs Mar-22: Banks 60 / NHB 22 / NCD 17 / Others 1 - NHB + ECB share has risen, bank share fallen). 43 lender '
             'relationships. Incremental borrowing rate 7.3% Q1FY27 (vs 8.1% Q1FY26); fresh NHB draw Q1FY27 Rs 746 Cr at '
             '6.9%. 78% of borrowings and 73% of assets floating-rate. The instrument cost-of-funds build (Segment Profile '
             'Section 3) works off the two-bucket Debt-Securities / Borrowings-other split on rows 11-14.')

section(ws, 41, 'Memo: Market Reference')
label(ws, 42, 'BSE / NSE Scrip Code')
label(ws, 43, 'FV per share (Rs)')
label(ws, 44, 'Promoter / Major Shareholder')
label(ws, 45, 'Regulator')
label(ws, 46, 'Credit Rating')
ws['E42'] = 'BSE 544176 / NSE AADHARHFC'; ws['E42'].font = f_input()
ws['E43'] = 'Rs 10'; ws['E43'].font = f_input()
ws['E44'] = 'Blackstone via BCP Asia II Holdco VII Pte. Ltd. - 64.90% (Mar-2026)'; ws['E44'].font = f_input()
ws['E45'] = 'Reserve Bank of India (NBFC-HFC; RBI HFC Directions, 2025); NHB Reg. 04.0168.18'; ws['E45'].font = f_input()
ws['E46'] = 'CARE AA+ (Stable, upgraded FY26) / ICRA AA (Positive) / IND AA (Positive); ICRA A1+ ST'; ws['E46'].font = f_input()
note(ws, 47, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); '
             'enter a live quote for P/E, P/BV, P/ABV and dividend yield. IPO May-2024: fresh issue ~Rs 1,000 Cr gross '
             '(3.662 Cr new shares -> equity capital +Rs 36.62 Cr, securities premium +Rs 1,006.34 Cr) + Rs 2,000 Cr OFS '
             'by Blackstone. FV Rs 10 throughout - NO split, NO bonus. NO dividend ever declared. MD & CEO: Rishi Anand '
             '(ex-ICICI Bank / GE Money); Exec Vice-Chairman: Deo Shankar Tripathi; Non-Exec Chairman: Raj Vikash Verma '
             '(ex-RBI / NHB); CFO: Rajesh Viswanathan (ex-Bajaj Finance).')

section(ws, 49, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 50, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 51, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Investments (% of Total Borrowings)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Growth Rate (% p.a., net capex + ROU additions less depreciation)')
put(ws, 'B52', 10)
loan_g   = [0.21, 0.19, 0.18, 0.17]
bor_mult = [0.81, 0.82, 0.83, 0.84]
olp_pct  = [0.035, 0.034, 0.033, 0.032]
inv_pct  = [0.035, 0.035, 0.035, 0.035]
oa_pct   = [0.045, 0.044, 0.043, 0.042]
fa_g     = [0.10, 0.09, 0.08, 0.08]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}51', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 58, 'Net Advances growth 21%->17% (FY26A on-book +21.3%; management FY27 guidance ~20% AUM growth, tapering off a '
             'larger base). Borrowings/Net Advances multiple held ~0.81x->0.84x - only a WHISKER of re-levering (FY26A '
             '0.755x; Gross D/E 2.51x). Aadhar\'s D/E FELL every year FY22A-26A (3.39x -> 2.51x) because equity compounds '
             'at the full retained-earnings rate (ZERO dividend) while the book barely geared up; the model lets D/E '
             'edge back up to ~3.0x by FY30E. Even so, CRAR only eases to ~37% and RoE holds ~15% with a mild downward '
             'drift - management\'s ~17% RoE target is NOT reachable on this no-dividend / modest-lever-up path; it would '
             'need a decisive lever-up (pulling CRAR toward ~25%) or a capital return (raise row-51 multiple to test). '
             'Other Liabilities ~3.2-3.5% of Net Advances (FY26A 4.47% - normalising from the assignment/'
             'EIS-payable spike). Investments ~3.5% of borrowings (FY26A 3.37%). Other Assets ~4.2-4.5% of Net Advances '
             '(FY26A 4.30%). Fixed Assets +8-10%/yr (branch capex + lease ROU; 626 branches FY26A, +45-50 guided/yr). '
             'Cash & Cash Equivalents is the balancing plug (~5-7% of assets - Aadhar runs a 267% LCR). Equity share '
             'capital & share count held flat (NO equity raise modelled).')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (Aadhar reports ONE Ind AS 108 segment - "Housing Finance business")')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Borrower Mix (%, MD&A / investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Home Loans - % of Gross AUM')
label(ws, 6, 'Non-Home / Loan Against Property (LAP) - % of Gross AUM')
label(ws, 7, 'Salaried borrowers - % of Gross AUM')
label(ws, 8, 'EWS / LIG customers - % of Gross AUM')
label(ws, 9, 'Average Ticket Size (Rs Lakh, on Gross AUM)')
label(ws, 10, 'Average LTV (%, on Gross AUM, outstanding basis)')
hl_pct  = [0.78, 0.75, 0.74, 0.73]
lap_pct = [0.22, 0.25, 0.26, 0.27]
sal_pct = [0.585, 0.57, 0.56, 0.55]
ews_pct = [0.76, 0.71, 0.66, 0.63]
ats     = [9.5, 10.0, 10.5, 10.9]
ltv     = [0.585, 0.59, 0.60, 0.60]
for c, v in zip(HIST, hl_pct):  put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, lap_pct): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, sal_pct): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, ews_pct): put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(HIST, ats):     put(ws, f'{c}9', v, numfmt=NUMFMT)
for c, v in zip(HIST, ltv):     put(ws, f'{c}10', v, numfmt=PCTFMT)
note(ws, 12, 'Aadhar discloses NO Ind AS 108 segment P&L - "Housing Finance business" is the sole reportable segment '
             '(AR2026 note 41). Product mix is investor-deck portfolio detail: Home Loans ~73% : Non-home / LAP ~27% '
             '(FY26A; LAP has grown faster - ~22% vs ~18% for home loans). ~55% of Gross AUM is salaried / documented-'
             'income (the rest self-employed / informal); average ticket size ~Rs 11 lakh; average LTV ~60%. EWS/LIG '
             'share of AUM has fallen every year (80%->63% FY22A-26A) as the book drifts modestly up-market. Because '
             'there is no segment P&L, the forecast (below) uses a single blended yield + two-instrument cost-of-funds '
             'build - the same method the PNB Housing / India Shelter models use for a single-segment lender.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
prevloan_fy22 = 11960.34
yld = [13.764, 14.758, 14.545, 14.315, 14.10, 13.90, 13.70, 13.50]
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
note(ws, 21, 'Aadhar discloses a company-wide "portfolio yield" (13.5% FY26A end-of-period, exit; 13.9% FY24A/FY25A '
             '[Q1FY27 PPT p7]) but no product-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES '
             '(BS Loans) so that yield x average book reproduces the audited Interest Income line (row 18) to ~100% by '
             'construction for FY23A-FY26A (row 19) - implied yields 13.76% / 14.76% / 14.55% / 14.32%. This runs '
             '~40-90 bps above the company\'s "portfolio yield" metric because the model works off the average net-of-'
             'EIR carrying book and the company figure is period-end and excludes amortised upfront. FY27E-30E held '
             '~14.1%->13.5%: gentle compression as the Feb-26 RPLR cut (15 bps) and further repo transmission feed '
             'through, partly offset by the up-market mix drift; spreads guided to stay >= 5.5%. This Model Interest '
             'Income (row 17) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities (NCDs) - period-end balance (Rs Cr)')
label(ws, 25, 'Borrowings-other (bank TL + NHB + ECB + deposits + subordinated) - period-end balance (Rs Cr)')
label(ws, 26, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 28, 'Cost of Funds - Debt Securities (NCDs) (%)')
label(ws, 29, 'Cost of Funds - Borrowings-other (%, blended bank + NHB + ECB + sub)')
label(ws, 30, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 32, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 33, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 34, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 35, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 36, 'Memo: Model / Audited ratio (%)')
prevds_fy22, prevbo_fy22 = 1764.29, 8910.30   # FY22 NCD ; FY22 (borr-other + deposits + subordinated)
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'={c}24+{c}25', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [8.40, 8.50, 8.60, 8.60, 8.50, 8.40, 8.30, 8.20]
cof_bo = [6.6768, 7.3180, 7.5371, 7.5775, 7.55, 7.45, 7.35, 7.25]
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
note(ws, 38, 'Aadhar discloses a blended "cost of borrowings" (7.7% FY26A end-of-period exit [Q1FY27 PPT p7]) and an '
             'incremental cost of 7.3% (Q1FY27), but no audited per-instrument rate. NCDs are ~17-19% of borrowings; the '
             'NCD rate here is set at a plausible ~8.4-8.6% and the Borrowings-other rate (row 29) is BACK-SOLVED so that '
             'rate x AVERAGE(prior,current) balance reproduces the audited Finance Costs line (row 35) to ~100.0% for '
             'FY23A-FY26A (row 36) - implied blended cost 7.00% / 7.56% / 7.75% / 7.78%. FY27E-30E: rates glide ~10 bps '
             'lower per year as the NHB-refinance share keeps rising (24% of borrowings at Jun-26, fresh draws at ~6.9%) '
             'and the repo-cut cycle feeds through; blended CoF eases ~7.7% -> ~7.4%. This Total (row 34) DRIVES PL!row7 '
             'for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 40, '4. Company-Disclosed Operating Parameters (%, reference only) [Q1FY27 PPT / AR2026 MD&A]')
label(ws, 41, 'Portfolio Yield (company basis, period-end / exit)')
label(ws, 42, 'Cost of Borrowings (company basis, period-end / exit)')
label(ws, 43, 'Spread (company basis)')
label(ws, 44, 'Net Interest Margin (NIM, company basis, on avg total assets)')
label(ws, 45, 'Cost to Income (company deck basis)')
label(ws, 46, 'Credit Cost (bps, company basis - on AUM)')
label(ws, 47, 'Return on Assets (PAT / avg total assets, company basis)')
label(ws, 48, 'Return on Equity (PAT / avg net worth, company basis)')
co_yld = [0.134, 0.139, 0.139, 0.135]
co_cob = [0.076, 0.080, 0.082, 0.077]
co_spr = [0.058, 0.059, 0.057, 0.058]
co_nim = [None, None, None, 0.092]
co_cti = [0.381, 0.375, 0.364, 0.359]
co_ccb = [None, None, None, 27.0]
co_roa = [0.036, 0.042, 0.043, 0.044]
co_roe = [0.165, 0.184, 0.169, 0.159]
for cc, v in zip(HIST, co_yld): put(ws, f'{cc}41', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cob): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_spr): put(ws, f'{cc}43', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_nim):
    if v is not None: put(ws, f'{cc}44', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cti): put(ws, f'{cc}45', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_ccb):
    if v is not None: put(ws, f'{cc}46', v, numfmt='#,##0.0')
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}47', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}48', v, numfmt=PCTFMT)
note(ws, 50, 'Source: Q1FY27 PPT "Stable Spreads" / "Strong Profitability" pages + AR2026 MD&A. Aadhar quotes yield / cost '
             '/ spread PERIOD-END (exit), so they run below this tab\'s calibrated blended yield/CoF (Sections 2-3), which '
             'are back-solved to reproduce the P&L exactly. Spread has been remarkably STABLE across the rate cycle '
             '(5.7-6.0% FY22A-26A) - management guides to >= 5.5% being sustained ("protect spreads rather than chase '
             'yields"). Cost-to-Income has FALLEN steadily (38.1% -> 35.9% FY23A-26A) on branch-vintage operating '
             'leverage. FY25A RoE (16.9%) and net worth include the IPO primary Rs 1,000 Cr; FY24A RoE 18.4% was the '
             'pre-IPO peak. Company NIM/ATA 9.2% is on a much smaller average-asset base than the ~5.8% spread metric '
             'and is not directly comparable.')

section(ws, 52, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 53, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 54, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 55, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    la = f'{prevloan_fy22}' if c == 'B' else f'BS!{p}20'
    bo = f'{prevds_fy22 + prevbo_fy22}' if c == 'B' else f'BS!{p}15'
    put(ws, f'{c}53', f'=IFERROR(PL!{c}5/AVERAGE({la},BS!{c}20),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'=IFERROR(PL!{c}7/AVERAGE({bo},BS!{c}15),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'={c}53-{c}54', 'formula', numfmt=PCTFMT)

section(ws, 57, '6. Subsidiary Snapshot (memo - consolidated ~ standalone)')
label(ws, 58, 'Aadhar Sales & Services Pvt Ltd (wholly-owned)')
ws['B58'] = ('DSA / lead-sourcing arm. FY26 total assets Rs 8.95 Cr, revenue Rs 55.45 Cr, PAT immaterial. '
             'The AR2026 CONSOLIDATED P&L differs from standalone only by small elimination entries + the '
             'sub\'s stub earnings. Standalone is the sole modelling basis; no consolidated memo column.')
ws['B58'].font = f_input()
ws.column_dimensions['B'].width = 42
note(ws, 60, 'Unlike some companion models where "consolidated" bundles a real operating subsidiary, Aadhar\'s single '
             'subsidiary is a small captive sourcing entity. The company\'s own investor deck is presented on a '
             'consolidated basis but is virtually identical to standalone. Standalone is the sole modelling basis.')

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
    put(ws, f'{c}16', f'={p}16*(1+{c}79)', 'formula')
    put(ws, f'{c}18', f'={c}81*BS!{p}25', 'formula')
    put(ws, f'{c}30', f'={c}82*{c}23', 'formula', bold=True)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    put(ws, f'{c}35', f'={c}34', 'formula')
    put(ws, f'{c}38', f"={c}83*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}42', f'={c}34-{c}38', 'formula', bold=True)
    put(ws, f'{c}46', 0, 'formula')
    put(ws, f'{c}47', f'={c}42-{c}46', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}47', 'formula')
    put(ws, f'{c}52', f'={c}84*{c}47', 'formula')
    put(ws, f'{c}53', 0, 'formula')
    put(ws, f'{c}57', f'={c}47-{c}54', 'formula', bold=True)
    put(ws, f'{c}58', f'={c}57', 'formula')
    put(ws, f'{c}62', 0, 'formula')
    put(ws, f'{c}66', f'={c}85', 'formula')

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}57-PL!{c}67', 'formula')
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

section(ws, 4, '1. Gross Advances, GNPA & NNPA (company-disclosed basis)')
label(ws, 5, 'Gross Advances (model base = BS Loans, net-of-ECL proxy per house convention)')
label(ws, 6, 'Gross Stage 3 / GNPA (%, of Gross Advances - own-book basis)')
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
gnpa = [0.0115, 0.0111, 0.0109, 0.0111, 0.0120, 0.0115, 0.0112, 0.0110]
pcr  = [0.400, 0.413, 0.345, 0.357, 0.350, 0.360, 0.370, 0.380]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0070, 0.0065, 0.0071, 0.0071]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA are Aadhar\'s headline disclosure basis (90-dpd Stage 3 = RBI NPA). Company GNPA-on-AUM %: '
             'FY23A 1.16% -> FY24A 1.08% -> FY25A 1.05% -> FY26A 1.08% [Q1FY27 PPT p8]; GNPA on OWN BOOK (used here, '
             'off BS Loans) FY24A 1.08% / FY25A 1.08% / FY26A ~1.11% (RBI Note-60.37 movement basis: gross NPA Rs 186.90 '
             '-> 222.84 -> 274.83 Cr). NNPA (Net Stage 3 / Net Advances) 0.71% FY25A and 0.71% FY26A [AR2026 note 60.37]. '
             'PCR (Stage-3 ECL / Stage-3 gross) runs a structurally LOW ~34-41% - every Stage 3 loan is fully secured by '
             'residential mortgage (LTV ~60%), so ECL only covers the post-realisation shortfall (do NOT "fix" this - it '
             'mirrors the India Shelter / mortgage-collateral logic; contrast a bank\'s ~70% PCR). FY27E-30E: GNPA rises '
             'to 1.20% FY27E (Q1FY27 own-book Stage-3b stepped to 1.31% on seasonal self-employed stress; management '
             'expects normalisation) then eases to ~1.10% by FY30E; PCR built 35% -> 38%.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}40', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances) has run ~25-35 bps (FY23A ~38 bps -> FY26A ~30 bps; '
             'company "credit cost on AUM" 27 bps FY26A). Write-offs Rs 24.99 Cr FY25A / Rs 30.70 Cr FY26A (net of '
             'recoveries Rs 8.63 Cr); FY26A also booked a Rs 10.05 Cr recovery on the last legacy developer-loan '
             'write-off (developer book now nil). The FY27E-30E forecast holds 27-32 bps - Q1FY27 ran an elevated '
             '40-45 bps on seasonal self-employed stress but management guided the FULL-YEAR P&L charge to settle at '
             '~23-25 bps; the model keeps it slightly conservative at ~27-32 bps given the "watchful of the operating '
             'environment" commentary (geopolitical / monsoon).')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR2026 note 39 p237-240 - gross carrying incl. loan-commitment ECL)')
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
s1g = [16305.37, 19677.39, 24099.42]
s1p = [53.84, 59.43, 85.96]
s2g = [618.88, 826.90, 755.61]
s2p = [77.24, 106.81, 106.26]
s3g = [186.90, 222.84, 274.83]
s3p = [77.13, 76.79, 98.05]
tg  = [17111.15, 20727.13, 25129.86]
tp  = [208.21, 243.03, 290.27]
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
note(ws, 36, 'Three-year Ind-AS 109 stage table from AR2026 note 39 p237-240 (gross carrying ex-EIR; Stage 1 ECL / '
             'gross includes the loan-commitment ECL - Rs 5.30 Cr FY26A). Stage 2 stepped down FY26A (Rs 826.90 -> '
             '755.61 Cr; 4.0% -> 3.0% of the book; Q1FY27 3.3%, -40 bps YoY) - an improving leading indicator. Stage 3 '
             'PCR a thin 41.3% / 34.5% / 35.7% FY24A-26A. Stage 1 ECL includes a ~Rs 85 Cr management overlay carried '
             'since the macro-stress build. Total ECL cover 1.22% -> 1.17% -> 1.16% of gross. Reference detail - the '
             'forecast stage build is driven off the GNPA%/PCR rows 6/9 above, not rolled forward from this table.')

section(ws, 38, '4. Movement of Gross & Net NPA (Rs Cr; AR2026 RBI Note 60.37 p256)')
label(ws, 39, 'Gross NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 40, 'Net NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 41, 'NPA provision - opening / additions / write-off & write-back / closing (FY26A)')
ws['B39'] = '222.84  /  157.98  /  105.99  /  274.83'; ws['B39'].font = f_input()
ws['B40'] = '146.05  /  112.49  /  81.76  /  176.78';  ws['B40'].font = f_input()
ws['B41'] = '76.79  /  45.49  /  24.23  /  98.05';     ws['B41'].font = f_input()
ws.column_dimensions['B'].width = 42
note(ws, 43, 'RBI Note 60.37 movement (Rs Cr, restated from Lakhs). FY26A gross-NPA additions Rs 157.98 Cr against '
             'reductions Rs 105.99 Cr (incl. write-offs) took the closing gross NPA to Rs 274.83 Cr. Net-NPA-to-net-'
             'advances 0.71% (FY25A 0.71%). Restructured book negligible (COVID Resolution-Framework pool ~Rs 169.6 Cr '
             '/ 0.6% of book, Stage-2, 10% provision). NO RBI/NHB asset-classification divergence disclosed for any '
             'year (AR2026 note 60.27). No gold / share collateral.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI HFC Directions) - ALL FIGURES DISCLOSED')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base')
label(ws, 5, 'Net Owned Funds / Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [3474.17, 4067.60, 5789.83, 6819.97]
hist_t2 = [88.94, 77.84, 71.43, 85.96]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [5, 5, 5, 5]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}57-PL!{c}67', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Aadhar discloses the FULL Rs-Cr capital-adequacy build for every year (AR2026 note 40 p243; AR2024 note '
             'p169-170; AR2023 note p156) - NOTHING is derived here (contrast India Shelter / PNB Housing). Net Owned '
             'Funds (Tier I) Rs 3,474 / 4,068 / 5,790 / 6,820 Cr FY23A-26A. Tier II is a thin ECL-on-standard-assets + '
             'residual sub-debt residual (Rs 71-89 Cr) - Tier-II sub-debt raised Rs 36 / 24 / 12 / Nil Cr FY23A-26A; '
             'no perpetual debt ever. FY27E-30E: Tier I rolls prior + PAT - Dividend (dividend = 0, so Tier I compounds '
             'at the full retained-earnings rate); Tier II a token Rs 5 Cr/yr.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [8339.13, 10779.36, 13138.85, 16251.57]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.60, 0.61, 0.62, 0.63]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'Disclosed RWA (Rs Cr): FY23A 8,339 / FY24A 10,779 / FY25A 13,139 / FY26A 16,252. Implied RWA / Total '
             'Assets ~0.50x (FY23A) rising to ~0.59x (FY26A) - low because affordable-housing risk weights are as low '
             'as 35-50% (small-ticket individual home loans) and the book still carries a large equity-funded cash / '
             'investment cushion. FY27E-30E holds ~0.60-0.63x, drifting up as the balance sheet gently re-levers.')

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
rep_crar = [0.4273, 0.3846, 0.4461, 0.4249]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (42.73 / 38.46 / 44.61 / 42.49% FY23A-26A - row 25) is the audited disclosure; the modelled '
             'roll-forward (row 23) reproduces it EXACTLY off the disclosed Tier I / Tier II / RWA (Tier I% x RWA + '
             'Tier II% x RWA = CRAR). The FY24A dip (42.73% -> 38.46%) is RWA +29% on fast pre-IPO book growth; the '
             'FY25A rebuild (-> 44.61%) is the May-2024 IPO fresh issue (~Rs 1,000 Cr). Direction since is DOWN (44.61% '
             '-> 42.49% FY26A) as RWA compounds on ~20% growth against 100% earnings retention but no top-up. Model CRAR '
             'keeps drifting toward ~33-35% by FY30E as the balance sheet re-levers - still >2x the RBI 15% HFC minimum, '
             'so NO capital raise is required or modelled through FY30E (management confirmed on the Q1FY27 call).')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone) [Q1FY27 PPT / call]')
label(ws, 29, 'CRAR - Tier I (%)')
label(ws, 30, 'CRAR - Tier II (%)')
label(ws, 31, 'Net Worth - standalone (Rs Cr)')
label(ws, 32, 'Gross Debt / Equity (x)')
label(ws, 33, 'Total Liquidity (cash + undrawn sanctions, Rs Cr)')
put(ws, 'B29', 0.429, numfmt=PCTFMT); put(ws, 'B30', 0.005, numfmt=PCTFMT)
put(ws, 'B31', 7900.0, numfmt=NUMFMT0); put(ws, 'B32', 2.53, numfmt=XRAT)
put(ws, 'B33', 3362.0, numfmt=NUMFMT0)
note(ws, 34, 'Reference only [Q1FY27 PPT / call]. CRAR Tier I 42.9% + Tier II 0.5% = 43.4% (vs 42.5% Mar-26) - ticked up '
             'on retained Q1 profit. Net worth ~Rs 7,900 Cr (INR 79 bn). Borrowings Rs 20,000 Cr (+19% YoY). Liquidity '
             'buffer Rs 2,371 Cr + undrawn sanctions Rs 991 Cr; positive ALM across all buckets. No equity raise '
             'contemplated.')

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
put(ws, 'B5', 24839.59)
put(ws, 'B6', 5731.41)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.16, 0.15, 0.14, 0.13]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 24,839.59 Cr (BS Loans); the Rs 5,731 Cr "gap" reconciles to Aadhar\'s '
             'disclosed Gross AUM of Rs 30,571 Cr [AR2026 note 42c: AUM Rs 30,571 Cr vs "Own Book" ex-EIR Rs 24,926 Cr]. '
             'This gap is the direct-assignment + co-lending off-book pool (assignment MRR 10%, co-lending MRR 20%, 100% '
             'housing loans). FY27E-30E: on-book from the BS build; the gap modelled to keep growing 12% -> 10% (broadly '
             'with the book). This row 7 feeds the Executive Summary AUM line and the 20% AUM growth guidance check.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
label(ws, 18, 'Live Loan Accounts (nos.)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb    = [9556, 11276, 13193, 15436, 17906]
disb_g  = [None, 0.18, 0.17, 0.17, 0.16]
branch  = [626, 674, 724, 774, 819]
emp     = [5600, 6300, 7000, 7750, 8500]
accts   = [336000, 400000, 472000, 553000, 641000]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, accts):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'FY26A actuals: disbursements Rs 9,556 Cr (+16.7% YoY), 626 branches (640 incl. offices) across 22 states / '
             '552 districts, ~5,600 employees, ~336,000 live accounts. FY27E-30E: disbursements +18% FY27E tapering to '
             '+16% (17-18% FY27 guidance; supports the ~20% AUM build); branch adds +48/50/50/45 per year (~45-50 FY27 '
             'guidance, sustained); AUM/branch keeps climbing on branch-vintage operating leverage. Q1FY27 disbursement '
             'recognition switched from cheque handover to cheque realisation - a one-time Rs ~320 Cr timing shift, no '
             'P&L impact (cheque-handover Q1FY27 disbursement was Rs 2,359 Cr, +19% YoY).')

section(ws, 23, '3. Memo: Annual History (Rs Cr) [Data Extract Section 3]')
ws['B24'] = 'FY22A'; ws['C24'] = 'FY23A'; ws['D24'] = 'FY24A'; ws['E24'] = 'FY25A'; ws['F24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24', 'E24', 'F24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'Disbursements (Rs Cr)')
label(ws, 26, 'Gross AUM (Rs Cr)')
label(ws, 27, 'Branches (nos.)')
label(ws, 28, 'PAT - standalone (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [4800, 5903, 7072, 8192, 9556]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [14300, 17223, 21121, 25531, 30571]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [340, 471, 490, 580, 626]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [444.65, 544.58, 748.51, 912.11, 1095.49]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
note(ws, 30, 'Gross AUM 4-yr CAGR (FY22A-26A) ~21% (Rs ~14,300 -> 30,571 Cr); crossed Rs 30,000 Cr at FY26 end. PAT CAGR '
             '~25% (Rs 445 -> 1,095 Cr), driven by book growth + a rock-steady ~5.8% spread + falling cost-to-income + a '
             'low ~30 bps credit cost. FY22A AUM/disbursement and FY22A-FY24A branch counts are approximate (PPT product '
             'charts start FY23; milestone slide gives FY25 "580", FY26 "626") - flagged as estimates.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - AADHAR HOUSING FINANCE (Rs Cr) - company investor-deck presentation basis')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor PPTs, "Consolidated Profit & Loss Statement" pages [Data Extract Section 7]. '
            'The company P&L grouping here (consolidated presentation basis; "Net interest margin" = Total Income - '
            'Finance costs, i.e. incl. DA-upfront + investment income) differs from the audited standalone P&L on the PL '
            'tab - it is carried as-disclosed for trend visibility. Q3FY26 carried the Rs 15.9 Cr Labour-Code exceptional '
            '(past-service cost): reported PAT Rs 281.2 Cr, ex-impact Rs 293.6 Cr. Q4FY26 / Q1FY27 opex includes a '
            '~Rs 13.5-14.0 Cr/qtr fresh-ESOP charge (Jan-26 grant).')

qd = {
 6:  ('Interest on Loans', [731.4, 771.4, 807.7, 830.0, 858.0]),
 7:  ('Other Interest & Investment Income', [33.5, 32.0, 29.2, 24.9, 34.6]),
 8:  ('Non-Interest Income', [53.9, 51.7, 52.3, 67.1, 54.7]),
 9:  ('Net Gain on Direct Assignment (upfront)', [32.5, 44.1, 54.6, 70.5, 49.9]),
 10: ('Total Income', [851.3, 899.3, 943.8, 992.5, 997.2]),
 11: ('Finance Cost', [331.9, 341.6, 347.5, 343.3, 376.4]),
 12: ('Net Interest Margin (NII, deck basis)', [519.4, 557.6, 596.3, 649.2, 620.8]),
 13: ('Operating Expenses', [187.5, 201.7, 203.1, 240.8, 225.5]),
 14: ('Pre-Provisioning Operating Profit', [331.9, 355.9, 393.2, 408.4, 395.3]),
 15: ('Credit Cost', [26.7, 13.2, 17.5, 10.2, 31.7]),
 16: ('Profit Before Tax & Exceptional', [305.2, 342.7, 375.7, 398.3, 363.6]),
 17: ('Exceptional Item', [None, None, 15.9, None, None]),
 18: ('Profit Before Tax', [305.2, 342.7, 359.8, 398.3, 363.6]),
 19: ('Tax Expense', [67.9, 76.3, 78.6, 87.3, 81.3]),
 20: ('Profit After Tax', [237.3, 266.5, 281.2, 310.9, 282.4]),
 21: ('PAT ex-Exceptional', [237.3, 266.5, 293.6, 310.9, 282.4]),
 22: ('EPS - Diluted (Rs)', [5.4, 6.0, 6.4, 7.0, 6.4]),
 23: ('GNPA - own book (%)', [0.0140, None, 0.0142, 0.0106, 0.0131]),
 24: ('NNPA - on AUM (%)', [0.009, 0.009, 0.010, 0.009, 0.009]),
 25: ('PCR - Stage 3 (%)', [0.325, None, 0.324, 0.357, 0.341]),
 26: ('Cost to Income (%)', [0.361, 0.362, 0.341, 0.371, 0.363]),
 27: ('CRAR (%, Tier I + II)', [None, None, None, 0.425, 0.434]),
 28: ('RoE (%, annualised)', [0.147, 0.157, 0.165, 0.171, 0.147]),
 29: ('RoA (%, annualised)', [0.040, 0.043, 0.046, 0.048, 0.040]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (23, 24, 25, 26, 27, 28, 29):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 48
note(ws, 31, 'The quarterly shape: PAT has compounded (Rs 237.3 -> 282.4 Cr Q1FY26 -> Q1FY27, +19% YoY) on steady ~20% '
             'NII growth and a stable ~5.8% spread. Asset quality is the watch item - own-book Stage 3 stepped from '
             '1.06% (Mar-26) to 1.31% (Jun-26) on seasonal self-employed stress; Stage 2 improved 40 bps YoY to 3.3%; '
             'collection efficiency held 99%. Credit cost jumped to Rs 31.7 Cr in Q1FY27 (40-45 bps annualised) but '
             'management expects the full-year P&L charge to settle ~23-25 bps. CRAR eased to 43.4% (Jun-26).')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'AADHAR HOUSING FINANCE - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 500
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
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 30),
         14: ('Impairment (Net)', 38), 15: ('Profit Before Tax', 47),
         16: ('Tax', 54), 17: ('Profit After Tax (PAT)', 57)}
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
label(ws, 70, 'NTI / Average Total Assets (%) - cf. company-quoted NIM (on a smaller base)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}53", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}54", 'formula', numfmt=PCTFMT)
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
             'Dividend-Yield. EPS ties as-reported (Rs 13.80 / 18.96 / 21.44 / 25.31 FY23A-26A - FV Rs 10, no split). '
             'Book Value per Share FY26A = Rs 172.9 (net worth Rs 7,534.60 Cr / 43.570 Cr shares). ROAE ties to the '
             'company-reported RoE (16.5% -> 15.9% FY23A-26A; FY25A includes the IPO primary Rs 1,000 Cr). Dividend '
             'yield is 0% every year - Aadhar has never paid a dividend.')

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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA of ~3.6-4.4% and ROAE of ~16-18% (FY23A-26A) are strong '
              'for a lender - a ~5.8% spread on a ~14% gross yield, a falling cost-to-income, a low ~30 bps credit cost '
              'AND (unusually) a still-lowly-levered balance sheet (leverage ~3.6x, D/E 2.5x - Blackstone has not let it '
              'gear up and the May-2024 IPO added equity). As the book gently re-levers over the forecast (leverage ~3.6x '
              '-> ~4.1x) ROAE holds ~15% with a mild downward drift (~15.7% -> ~15.2%) while ROAA eases from ~4.3% to '
              '~3.7% (an increasingly cash-heavy, equity-funded balance sheet - Aadhar runs a 267% LCR and pays no '
              'dividend). FY23A (col B) uses closing balances only (no FY22A average base on this tab). PBT margin here '
              'is on the PBT-BEFORE-exceptional basis.')

section(ws, 116, 'Reference - FY27 Guidance & Strategy (Q1FY27 earnings call, 31-Jul-2026)')
label(ws, 117, 'Loan / AUM Growth')
label(ws, 118, 'Profit Growth')
label(ws, 119, 'Spread')
label(ws, 120, 'Credit Cost')
label(ws, 121, 'Distribution')
label(ws, 122, 'Capital')
ref = {
 117: 'Medium-term guidance ~20% AUM growth ("we are firm and stick with our medium-term guidance of 20% AUM growth"). '
      'FY26A Gross AUM +19.7% to Rs 30,571 Cr; Q1FY27 +18% YoY to Rs 31,364 Cr. Disbursement growth 17-18% full year, '
      '>20% for the next 3 quarters.',
 118: '~20% PAT growth medium-term. Q1FY27 PAT Rs 282.4 Cr, +19% YoY. RoA steady-state 4.3-4.4%; RoE target ~17% '
      '"a couple of years down the line" (implies gentle re-levering from the current ~2.5x D/E).',
 119: 'Spread >= 5.5% maintained ("we would be as a company with a spread of 5.5% upward"); Q1FY27 book spread 5.8%. '
      'Portfolio yield exit 13.5%, cost of borrowings exit 7.7% (incremental 7.3%) at Jun-26. Strategy: protect spread, '
      'not chase yield. NHB share 24% and rising (fresh draws ~6.9%). 78% of borrowings floating.',
 120: 'Q1FY27 credit cost elevated at 40-45 bps on seasonal self-employed stress; FULL-YEAR P&L charge expected to '
      'settle ~23-25 bps. PCR - Stage 3 stable ~34-36%. GNPA (own book) 1.31% Q1FY27; Stage 2 3.3% (-40 bps YoY).',
 121: '~45-50 branch additions in FY27 (626 -> ~670-675), back-loaded to Q2-Q3 (only 5 in Q4FY26, 2 in Q1FY27). Cost-'
      'to-Income to keep improving ~30-40 bps/yr (ex-ESOP run-rate ~33-34%). AI institutionalised across origination, '
      'underwriting, surveillance, collections, retention (6-layer architecture).',
 122: 'CRAR 43.4% at Q1FY27 (Tier I 42.9% + Tier II 0.5%) vs 15% RBI minimum - NO equity raise contemplated. Gross '
      'D/E 2.5x. Positive ALM across all buckets; liquidity Rs 2,371 Cr + undrawn sanctions Rs 991 Cr. NIL dividend.',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 48
note(ws, 124, 'The FY27E-30E drivers are calibrated to this Q1FY27 call guidance plus Aadhar\'s FY23A-26A ratio history. '
              'Model FY27E output (see Executive Summary): Loans growth 21%, blended yield ~14.1%, implied spread ~6.4% '
              '(model basis) / ~5.5-5.8% (company end-of-period basis), credit cost ~32 bps, Cost/Income ~35.5%, RoA '
              '~4.2%, RoE ~15.6%, EPS ~Rs 29.4; CRAR eases to ~40% (FY27E) and ~37% (FY30E). TWO deliberate reads worth '
              'noting: (1) model FY27E PAT growth ~17% sits below the ~20% guide - a conservatism (credit-cost '
              'normalisation from an elevated Q1 + fresh-ESOP drag). (2) On the modelled no-dividend / modest-lever-up '
              'path, RoE holds ~15% with a mild downward drift (~15.6% FY27E -> ~15.2% FY30E) and CRAR only eases to '
              '~37% - the ~17% RoE target management flags for "a couple of years out" needs a decisive lever-up (CRAR '
              'toward ~25%) or a capital return, neither of which is modelled. Raising the borrowings/advances multiple '
              'in the BS assumptions (row 51) is the single lever to test that scenario.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'AADHAR HOUSING FINANCE LTD - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Aadhar Housing Finance Ltd '
            '(NSE: AADHARHFC / BSE: 544176; promoter Blackstone via BCP Asia II Holdco VII Pte. Ltd. 64.90%), mirroring '
            'the structure and methodology of the companion Northern Arc, Manappuram, Sundaram Finance, Muthoot Finance, '
            'Bajaj Finance, Cholamandalam, PNB Housing Finance and India Shelter Finance models. Built from the '
            'FY2022-FY2026 Annual Reports (standalone Ind-AS + RBI/NHB disclosure notes), the Q1FY26-Q1FY27 investor '
            'PPTs and the Q1FY27 earnings-call transcript - all local source PDFs. See AADHARHFC_Financial_Data_Extract.md '
            'for full sourcing. Aadhar reports natively in Rs LAKHS; every tab here is Rs Crore (Ratios tab: Rs Million) '
            'after a /100 restatement. STANDALONE is the sole basis (the one subsidiary is a small DSA sourcing arm). '
            'FY27E-30E drivers are calibrated to the Q1FY27-call medium-term guidance + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 PPT / call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'India\'s largest affordable / low-income NBFC-Housing Finance Company (RBI-regulated). 626 branches '
      '(640 incl. offices) across 22 states / 552 districts - the most geographically diversified affordable HFC (no '
      'single state > 15% of AUM). Book ~73% Home Loans / ~27% LAP; ~55% salaried / documented-income; ATS ~Rs 11 lakh; '
      'LTV ~60%; EWS/LIG 63% of AUM. Founded 2010 (as pre-merger AHFPL); merged into DHFL Vysya 2017; Blackstone '
      'acquired Jun-2019; IPO May-2024.'),
 8:  ('Credit Rating', 'CARE AA+ (Stable) - upgraded in FY26 from CARE AA. ICRA AA (Positive), India Ratings IND AA '
      '(Positive); ICRA A1+ short-term. A multi-notch upgrade path since the Blackstone acquisition.'),
 9:  ('AUM', 'Gross AUM Rs 30,571 Cr FY26A (+19.7% YoY; incl. off-book assigned / co-lent pool ~Rs 5,731 Cr); on-book '
      'net advances Rs 24,840 Cr. FY22A-26A AUM CAGR ~21%. Q1FY27 AUM Rs 31,364 Cr (+18% YoY). Management guides ~20% '
      'medium-term AUM growth.'),
 10: ('Q1FY27 momentum', 'PAT Rs 282.4 Cr (+19% YoY); AUM Rs 31,364 Cr (+18% YoY); disbursement Rs 2,036 Cr on the new '
      'cheque-realisation basis (Rs 2,359 Cr / +19% on the old cheque-handover basis - a one-time recognition change, no '
      'P&L impact); CRAR 43.4%; RoE 14.7%; RoA 4.0%; book spread 5.8%. GNPA (own book) 1.31%; Stage 2 3.3% (-40 bps YoY); '
      'collection efficiency 99%.'),
 11: ('Asset Quality', 'GNPA on AUM 1.08% FY26A (1.05% FY25A; 1.16% FY23A); NNPA / net advances 0.71% FY26A and FY25A. '
      'PCR - Stage 3 ~35.7% (low by design - 100% residential-mortgage-secured, LTV ~60%). Credit cost ~27 bps on AUM '
      'FY26A. Negligible restructured book; NO RBI/NHB divergence; no gold / share collateral.'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 1,095.49 Cr (Rs 1,108 Cr ex-Labour-Code exceptional, +21.6% YoY); '
      'company NIM/ATA 9.2%; RoA 4.4%; RoE 15.9%; Cost-to-Income 35.9% (has fallen every year from 38.1% FY23A on branch-'
      'vintage operating leverage). Spread 5.8% - remarkably stable across the rate cycle (5.7-6.0% FY22A-26A).'),
 13: ('Capital', 'Standalone CRAR 42.49% Mar-26 (Tier I 41.96%) vs 15% RBI minimum - down from the post-IPO 44.61% '
      '(FY25A) as RWA compounds on ~20% growth against 100% earnings retention but no top-up (FY24A dipped to 38.46% on '
      'fast pre-IPO growth). NO equity raise contemplated - CRAR still ~33-35% at FY30E on this model even after gentle '
      're-levering.'),
 14: ('Dividend', 'NIL - Aadhar has NEVER declared or paid a dividend (FY22A-26A), a deliberate 100% earnings-retention '
      'stance under Blackstone ownership. Modelled DPS = 0 throughout FY27E-30E. This is the single biggest reason net '
      'worth and CRAR compound so fast in the forecast.'),
 15: ('Group / Promoter', 'Blackstone (US$1.3 trn AUM) via BCP Asia II Holdco VII Pte. Ltd. - 64.90% at Mar-2026 (was '
      '75.2% pre-IPO; sold ~Rs 2,000 Cr via the May-2024 OFS). One wholly-owned subsidiary, Aadhar Sales & Services Pvt '
      'Ltd - a small captive DSA sourcing arm (FY26 assets Rs 8.95 Cr). Consolidated ~ standalone. Modelled standalone.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 23), 20: ('PPOP (Rs Cr)', 'PL', 34),
          21: ('PAT (Rs Cr)', 'PL', 57),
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
for c, v in zip(['B', 'C', 'D'], [17223, 21121, 25531]):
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
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table '
      '(enter CMP), Du Pont, FY27 guidance reference block.'),
 35: ('Segment Profile', 'Aadhar discloses ONE Ind AS 108 segment ("Housing Finance business") - product/borrower mix '
      'memo, blended-yield build and two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / '
      'Finance Costs for FY27E-30E), company operating-parameter table, subsidiary snapshot.'),
 36: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited (every line hardcoded; computed-vs-reported memo rows) + '
      'FY27E-30E forecast. Exceptional-item block (FY23A special bonus / FY26A Labour-Codes). Dividend block = 0 every '
      'year. Per-share block.'),
 37: ('BS', 'Standalone balance sheet with Cash & Cash Equivalents as the balancing item (CHECK = 0.00 every forecast '
      'year) + borrowing-mix / IPO / market-reference memos. Ties line-for-line to reported Total Assets.'),
 38: ('Disbursement-AUM', 'Gross AUM build (on-book + off-book assigned/co-lent gap), franchise & volume metrics, '
      'annual history. Feeds the 20%-AUM-growth guidance check.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 Aadhar quarterly trend, company investor-deck (consolidated presentation) basis.'),
 40: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; full FY24A-26A Ind-AS Stage 1/2/3 table; NPA movement memo.'),
 41: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - EVERY historical figure is DISCLOSED (Rs Cr), '
      'nothing derived. Model reproduces the reported CRAR exactly; forecast Tier I = prior + PAT (dividend = 0).'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every P&L '
             'line, restated from Rs Lakhs); every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 '
             'for all forecast years. Every FY27E-FY30E driver is calibrated to the explicit Q1FY27 medium-term guidance '
             '(~20% AUM growth, ~20% PAT growth, 17-18% disbursement growth, spread >= 5.5%, credit cost settling '
             '~23-25 bps, 45-50 branch adds, RoA 4.3-4.4%) and Aadhar\'s own FY23A-26A ratio history. KEY JUDGEMENT '
             'FLAGS: (1) DIVIDEND = 0 every forecast year - Aadhar has never paid one; if a payout were initiated, net '
             'worth / Tier I / CRAR would compound more slowly. (2) The balance sheet is GENTLY re-levered in the '
             'forecast (borrowings/advances 0.755x -> 0.86x, leverage ~3.6x -> ~4.2x) - a modelling judgement consistent '
             'with the ~17% RoE target; if Blackstone keeps the current low-leverage structure, forecast RoE would be '
             '~100-150 bps lower and CRAR higher. (3) Credit cost - Q1FY27 ran an elevated 40-45 bps on seasonal '
             'self-employed stress; the model holds 27-32 bps (above the ~24 bps management full-year expectation) as a '
             'conservatism - a worse outturn hits FY27E-28E PAT. (4) The Direct-Assignment upfront gain (PL row 16) is a '
             'volatile, policy-sensitive line (FY26A +20.7%) modelled at 11-14% growth - a real PAT swing factor. '
             '(5) FY22A AUM/disbursement and FY22A-FY24A branch counts are approximate (PPT product charts start FY23). '
             '(6) The investor-deck P&L is CONSOLIDATED and regroups DA-upfront / investment income - it will not foot '
             'exactly to this model\'s standalone PL tab. (7) Capital adequacy is fully DISCLOSED (not derived) - the '
             'model reproduces the reported CRAR by construction. Open once in real Excel to confirm a clean '
             'recalculation before external use.')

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
