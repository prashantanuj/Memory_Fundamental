# -*- coding: utf-8 -*-
"""
Builds "Jio Credit - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing, India Shelter,
Aadhar Housing, Aptus, Aavas and Five-Star models (9 tabs: Executive Summary, Ratios,
Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy),
adapted to Jio Credit Limited (JCL) - a wholly-owned NBFC-ML subsidiary of Jio Financial
Services Limited (JFSL), formerly Jio Finance Limited, formerly Reliance Retail Finance
Limited. Non-deposit-taking, digital-first lender (retail: home loans / LAP / loan
against securities; corporate/wholesale: working capital, term loans, supply-chain
finance, factoring; SME launched FY26). JCL has NO subsidiary of its own, so standalone
IS the whole entity (like Five-Star / Aavas / CreditAccess Grameen).

Real data: JCL_Financial_Data_Extract.md (this folder), sourced from the AR FY2024-25
(filed as "Jio Finance Limited") and AR FY2025-26 (filed as "Jio Credit Limited")
Annual Reports - all local source PDFs. Figures reported natively in Rs Crore already
(no lakh/million restatement needed). All tabs are Rs Crore EXCEPT 'Ratios' which is
Rs Million (= Cr x 10).

KEY DEVIATIONS FROM THE HOUSE TEMPLATE (see the data-extract .md for full sourcing):
 * ONLY 3 ACTUAL YEARS (FY24A-FY26A), not the usual 4 (FY23A-FY26A). Through FY23 and
   most of FY24 the entity was a dormant investment-holding shell (as Reliance Retail
   Finance Limited) with negligible lending (FY24A closing gross loans just Rs 173 Cr
   vs Rs 2,923 Cr of investments) - FY23 predates the 2023 JFSL demerger and isn't
   disclosed in either AR. Columns here: B=FY24A, C=FY25A, D=FY26A (3 actuals),
   E=FY27E, F=FY28E, G=FY29E, H=FY30E (4 forecast) - 7 columns, not 8.
 * FY24A is a "skeleton" pre-operational year (real NBFC lending only started FY25 and
   hyper-scaled FY26, +155% loan-book growth) - do NOT read FY24A margins/ratios as a
   steady-state base.
 * AR26's FY25 comparative RESTATES the FY25 P&L split between Interest Income and Net
   FV Gain vs what AR25 itself reported (Rs 56.54 Cr moved into Interest Income; Total
   Income unchanged). This model uses the AR26-restated FY25 figures throughout for
   comparability with FY26.
 * NO SUBSIDIARY of JCL's own -> standalone == the whole entity, no consolidation
   question for JCL (JCL itself IS a subsidiary of JFSL, but that is upstream, not
   downstream, consolidation).
 * UNLISTED EQUITY (100% held by JFSL) - the Ratios tab valuation table (P/E, P/BV etc)
   does not apply; CMP is marked N/A rather than a manual quote. JCL DOES have listed
   NCDs/CP (AAA/A1+ rated) but no traded equity price.
 * NO QUARTERLY DISCLOSURE - unlike the portfolio's listed NBFCs, JCL is not separately
   listed and files no quarterly investor deck / result presentation of its own (its
   numbers only surface inside JFSL's consolidated quarterly filings). The Quarterly
   tab is retained for structural consistency but marked "not disclosed" rather than
   fabricated.
 * ASSET QUALITY IS ECONOMICALLY NOT MEANINGFUL YET - the book is 1-2 years old and
   unseasoned; GNPA of 0.0019%/0.025% (FY25A/FY26A) reflects vintage, not underwriting
   quality. Ind-AS Stage 1/2/3 disclosed FY25A/FY26A only (FY24A left blank - book too
   immaterial, no stage table disclosed that year).
 * CAPITAL ADEQUACY fully disclosed (Tier I, Tier II, RWA, CRAR absolutes) FY25A/FY26A
   only - not disclosed for FY24A (negligible risk-weighted lending assets that year).
   CRAR nearly halved FY25A->FY26A (43.26% -> 25.91%) purely on RWA growth outpacing
   the FY26 rights issue - THE central forecast tension (see Capital Adequacy tab).
 * NO MANAGEMENT GUIDANCE EXISTS (JCL is unlisted, no analyst-day targets) - every
   FY27E-FY30E assumption here is a HOUSE ESTIMATE built off the 2-year actual trend
   and RBI capital-adequacy mechanics, flagged as such throughout (not sourced from
   company guidance, unlike the rest of this NBFC portfolio).
 * CENTRAL FORECAST CALL: loan-book hypergrowth tapers (155% FY26A -> 70%/45%/32%/25%
   FY27E-30E) while JFSL is modelled to keep making annual equity infusions into JCL
   (consistent with the FY25 Rs 1,000 Cr and FY26 Rs 1,999.88 Cr rights issues actually
   observed) sized to hold CRAR in a ~20-24% band, comfortably above the RBI 15%
   minimum, rather than letting it crash as the loan book scales. Reducing/removing
   the modelled equity infusions (BS Assumptions block) is the key scenario lever.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Jio Credit - Financial Model.xlsx"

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

HIST = ['B', 'C', 'D']                   # FY24A FY25A FY26A  (only 3 actual years - see header note)
FCST = ['E', 'F', 'G', 'H']              # FY27E..FY30E
ALLC = HIST + FCST
YH = ['FY24A', 'FY25A', 'FY26A']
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
note(ws, 2, 'Standalone audited Ind-AS, as reported in Rs Crore (no unit restatement needed). FY24A from AR FY24-25 p.50 '
            '(entity then named Jio Finance Limited); FY25A/FY26A from AR FY25-26 p.56 - FY25A here is the AR26-RESTATED '
            'figure (Rs 56.54 Cr reclassified from "Net gain on FV changes" into "Interest income" vs AR25\'s own FY25 '
            'presentation; Total Income unchanged - see Data Extract Section 3). FY24A is a pre-operational "skeleton" year '
            '(negligible loan book, PAT inflated by a one-off-sized FV gain) - do not extrapolate its margins. NO exceptional '
            'items disclosed any year. Single Ind AS 108 segment ("Financing" only, AR26 Note C.17) - no segment P&L exists.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees & Commission Income')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes (treasury / G-Sec MTM)')
label(ws, 16, 'Other Operating Income')
label(ws, 17, 'Other Income')
label(ws, 18, 'Other Income (%, of PRIOR-period Total Assets) - drives row 17')

label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')

section(ws, 26, '3. Operating Expenses')
label(ws, 27, 'Employee Benefit Expense')
label(ws, 28, 'Depreciation & Amortisation')
label(ws, 29, 'Other Expenses')
label(ws, 30, 'Total Operating Expenditure', bold=True)
label(ws, 31, 'Operating Expenditure Growth (%, YoY)')
label(ws, 32, 'Cost to Net Total Income (%) = Opex / NTI')

label(ws, 34, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 35, 'Memo: PPOP as reported (Board\'s Report "Pre-provisioning operating profit")')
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
label(ws, 60, 'Dividend Per Share (Rs, FV Rs 10) - NIL every year, 100% retention (Sec 45-IC statutory transfer instead)')
label(ws, 61, 'Equity Dividend for the Year (Rs Cr)')
label(ws, 62, 'Payout Ratio (%, of PAT)')

section(ws, 64, 'Per-Share Data (linked from BS)')
label(ws, 65, 'Period-end Shares Outstanding (Cr, FV Rs 10)')
label(ws, 66, 'EPS (Rs) - reported basic (FY24A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 67, 'EPS as reported - basic & diluted (Rs, not annualised)')
label(ws, 68, 'Memo: EPS = PAT / period-end shares (all years)')

# ---- historical actuals (Rs Cr, audited standalone; B..D = FY24A..FY26A) ----
hist_ii    = [46.50, 254.60, 1468.76]
hist_fc    = [0.00, 39.76, 844.25]
hist_fee   = [0.02, 0.25, 23.75]
hist_fvtpl = [220.54, 101.49, 2.06]
hist_oopi  = [0.00, 0.04, 0.11]
hist_oi    = [0.18, 2.00, 1.93]
hist_emp   = [36.62, 83.13, 187.38]
hist_dep   = [0.00, 0.00, 2.43]
hist_oe    = [22.75, 50.38, 96.35]
hist_ppop_rep = [207.87, 185.11, 366.20]   # Board's Report "Pre-provisioning operating profit"
hist_imp   = [2.04, 40.18, 66.11]
hist_ct    = [48.44, 53.94, 81.66]
hist_dt    = [4.71, -17.32, -5.52]
hist_pbt_rep = [205.83, 144.93, 300.09]
hist_pat   = [152.68, 108.31, 223.95]
hist_oci   = [0.01, -0.05, 0.91]
hist_dps   = [0.0, 0.0, 0.0]
hist_eps_rep = [22.41, 15.84, 25.27]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_oopi):  put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_ppop_rep): put(ws, f'{c}35', v, 'formula')
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}46', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}44', v, 'formula')
for c, v in zip(HIST, hist_pat):   put(ws, f'{c}52', v, 'formula')
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}56', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}60', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}67', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}13+{c}15+{c}16+{c}17', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}30', f'={c}27+{c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'={c}23-{c}30', 'formula', bold=True)
    if c == 'B':
        put(ws, f'{c}40', f"=IFERROR({c}38/'Asset Quality'!{c}5,\"n/m\")", 'formula', numfmt=PCTFMT)
    else:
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
    if c != 'B':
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

for c in ['C', 'D']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}66', f'=+{c}67', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}66', f'={c}51/{c}65', 'formula', bold=True)

note(ws, 70, 'Every FY27E-FY30E line is individually driven (HOUSE ESTIMATES - JCL is unlisted, no management guidance '
             'exists; see Data Extract Section 12). Interest Income (row 5) and Finance Costs (row 7) are driven by the '
             'Segment Profile tab\'s blended-yield build and two-instrument cost-of-funds build, back-solved to reproduce '
             'the audited FY25A/FY26A figures (FY24A calibration is flagged not-meaningful - ramp-up distortion). Fee '
             'income grows off row 73 (scaling fast off a tiny base). FVTPL gain held roughly flat in absolute (small, '
             'volatile G-Sec/treasury MTM line - do not extrapolate FY24A\'s outsized Rs 220.54 Cr one-off). Other income '
             '~0.15-0.20% of prior assets. Opex is driven off a target Cost-to-NTI ratio, easing from FY26A\'s 43.9% as '
             'operating leverage builds. Credit cost (row 38) rises from FY26A\'s near-zero, unseasoned-book run rate '
             '(~0.3% of avg loans) toward a more mature ~0.4-0.6% as the book ages past its first delinquency cycle - still '
             'low, reflecting the secured retail + prime/wholesale corporate mix. Effective tax ~25% (statutory rate, no '
             'material adjustments observed FY25A-26A). NIL dividend continues (100% retention funds growth + Sec 45-IC).')

section(ws, 72, 'Assumptions - P&L Drivers (FY2027E-30E, HOUSE ESTIMATES)')
label(ws, 73, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 74, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 75, 'Other Operating Income (Rs Cr, absolute)')
label(ws, 76, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 77, 'Target Cost to Net Total Income (%) - drives Total Operating Expenditure')
label(ws, 78, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 79, 'Effective Tax Rate (%, of PBT)')
label(ws, 80, 'Dividend Per Share (Rs) - modelled NIL throughout')
fee_g    = [0.60, 0.45, 0.35, 0.30]
fv_abs   = [3.00, 3.50, 4.00, 4.50]
oopi_abs = [0.20, 0.30, 0.40, 0.50]
oi_r     = [0.0010, 0.0009, 0.0008, 0.0008]
cti_tgt  = [0.4000, 0.3600, 0.3300, 0.3100]
cc_rate  = [0.0040, 0.0050, 0.0055, 0.0060]
tax_rate = [0.2500, 0.2500, 0.2500, 0.2500]
dps_fcst = [0.0, 0.0, 0.0, 0.0]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}74', v, numfmt=NUMFMT)
for c, v in zip(FCST, oopi_abs): put(ws, f'{c}75', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, cti_tgt):  put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}80', v, numfmt=NUMFMT)
note(ws, 82, 'NO COMPANY GUIDANCE EXISTS for these drivers (JCL unlisted) - calibrated purely off the FY24A-26A trend and '
             'RBI capital mechanics. Fee income growth tapers 60%->30%/yr off a small base (Rs 23.75 Cr FY26A) as cross-sell '
             '(insurance distribution, factoring) scales. FV gain held near-flat in absolute (Rs 3-4.5 Cr) - a much smaller, '
             'steady-state treasury line than the outsized FY24A/FY25A figures which reflected an investment-heavy, '
             'pre-lending balance sheet. Cost-to-NTI eases 43.9% (FY26A) -> 40%/36%/33%/31% as the branch/employee base '
             '(1,003 staff, 22 branches Mar-26) scales into a much larger loan book (classic new-lender operating leverage). '
             'Credit cost rises from a near-zero unseasoned-book run rate toward 0.60% by FY30E as the book ages through '
             'its first full delinquency cycle - still low given the secured-retail + prime/wholesale-corporate mix. Tax '
             '25.0%. Dividend stays NIL (100% retention, consistent with FY24A-26A and the Sec 45-IC statutory-reserve '
             'requirement).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, as reported in Rs Crore. FY24A from AR FY24-25 p.48; FY25A/FY26A from AR FY25-26 '
            'p.54 (FY25A restated split of non-financial liabilities vs AR25\'s own figures - total unchanged at Rs 21.70 '
            'Cr; see Data Extract Section 3). Every historical column ties EXACTLY to reported Total Assets (Rs 3,853.13 / '
            '11,105.33 / 29,580.46 Cr FY24A-26A). FY27E-FY30E: Cash & Bank (row 24) is the deliberate balancing item - '
            'CHECK (row 30) = exactly 0.00 every forecast year. JCL is NON-deposit-taking; funding is Debt Securities (NCD '
            '+ CP) + Borrowings-other (bank loans + TREPS, and related-party/JFSL-group loans in FY25A only). Equity '
            'capital (row 5) increases each forecast year on a MODELLED continued JFSL rights-issue programme (see '
            'Assumptions block) - JFSL funded JCL via a Rs 1,000.24 Cr rights issue in FY25 and a Rs 1,999.88 Cr rights '
            'issue in FY26; this model assumes that pattern of parent support continues and scales with the loan book, to '
            'keep CRAR in a sustainable band rather than let it crash as the book hyper-scales (see Capital Adequacy tab).')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 10)')
label(ws, 6, 'Other Equity (Reserves & Surplus incl. securities premium, statutory reserve, retained earnings)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (Non-Convertible Debentures + Commercial Paper)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank loans + TREPS + related-party loans)')
label(ws, 13, 'Subordinated Liabilities (none disclosed any year)')
label(ws, 14, 'Memo only: Derivative Financial Instruments (interest-rate swap MTM; nil FY24A/FY25A) - NOT part of row 15, folded into row 16')
label(ws, 15, 'Total Borrowings (= Debt Securities + Borrowings-other + Subordinated; excludes derivatives)', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + other fin. liab. incl. derivatives + provisions + other non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [68.12, 85.50, 119.07]
hist_oe_ = [3761.87, 4852.99, 7044.15]
hist_ds  = [0.00, 983.23, 5959.20]
hist_bo  = [0.00, 4986.77, 15809.16]
hist_sub = [0.00, 0.00, 0.00]
hist_der = [0.00, 0.00, 30.58]        # memo only (Note 3) - folded into Other Liabilities below, NOT into Total Borrowings
hist_olp = [23.14, 196.84, 648.88]    # = reported Total Liabilities - (Debt securities + Borrowings-other), incl. derivatives
for c, v in zip(HIST, hist_esc): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_oe_): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_ds):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_bo):  put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_sub): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}14', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}9', f'={c}5/$B$54', 'formula')
    put(ws, f'{c}10', f'={c}9', 'formula')
    put(ws, f'{c}15', f'={c}11+{c}12+{c}13', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}7+{c}15+{c}16', 'formula', bold=True)

section(ws, 19, 'Assets')
label(ws, 20, 'Loans (Net Advances, net of ECL)')
label(ws, 21, 'Investments (G-Sec / SDL, TREPS collateral, mutual funds)')
label(ws, 22, 'Fixed Assets (PP&E + Intangibles)')
label(ws, 23, 'Other Assets (bank bal. other than cash + other fin. + current-tax + DTA + other non-fin.)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [173.31, 10053.12, 25710.80]
hist_inv  = [2922.54, 640.61, 3027.38]
hist_fa   = [0.00, 0.07, 19.81]
hist_oa   = [10.48, 142.89, 432.89]      # = other fin. assets + current-tax + DTA + other non-fin. (+ bank-bal-other for FY25A/26A)
hist_cash = [746.80, 268.64, 389.58]     # FY24A = cash 4.59 + bank-bal-other 742.21 (combined; FY25A/26A cash only, bank-bal-other moved into row 23)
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
rep_ta = [3853.13, 11105.33, 29580.46]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY24A-26A column ties to reported Total Assets to the rupee (Data Extract Section 4). "Fixed Assets" '
             '(row 22) = PP&E + intangible assets (near-zero through FY25A - the branch/office build-out is a FY26A story, '
             'Rs 17.40 + 2.41 Cr). "Other Assets" (row 23) = bank balances other than cash (largely fixed deposits) + '
             'other financial assets + current-tax assets + DTA + other non-financial assets. "Cash & Cash Equivalents" '
             'FY24A (row 24) combines cash (Rs 4.59 Cr) with bank balances other than cash (Rs 742.21 Cr, then still a '
             'treasury-heavy pre-lending balance sheet) for presentational consistency with the later years\' cash-plug '
             'convention. FY27E-30E: Cash & Bank is the deliberate balancing plug; CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Funding Mix (%, of total liabilities) [AR FY25-26 Note "Liquidity" AA, p.109]')
label(ws, 34, 'Commercial Paper %')
label(ws, 35, 'Non-Convertible Debentures %')
label(ws, 36, 'Loans from Related Party (JFSL group) %')
label(ws, 37, 'Loans from Banks %')
label(ws, 38, 'TREPS (against G-Secs) %')
put(ws, 'C34', 0.1594, numfmt=PCTFMT); put(ws, 'C35', 0.0000, numfmt=PCTFMT)
put(ws, 'C36', 0.3243, numfmt=PCTFMT); put(ws, 'C37', 0.3969, numfmt=PCTFMT); put(ws, 'C38', 0.0000, numfmt=PCTFMT)
put(ws, 'D34', 0.0829, numfmt=PCTFMT); put(ws, 'D35', 0.1829, numfmt=PCTFMT)
put(ws, 'D36', 0.0000, numfmt=PCTFMT); put(ws, 'D37', 0.6945, numfmt=PCTFMT); put(ws, 'D38', 0.0107, numfmt=PCTFMT)
note(ws, 40, 'FY26A saw a clean shift away from cheap related-party (JFSL) funding entirely toward market instruments - '
             'consistent with the AAA/A1+ ratings obtained during the year and a Rs 5,625 Cr CP issuance programme plus '
             'five NCD tranches totalling Rs 4,030 Cr (Board\'s Report p.32). Top-10 borrowings = 80.2% of total borrowings '
             'FY26A (100% FY25A, when there were only 6 significant counterparties).')

section(ws, 42, 'Memo: Corporate / Market Reference')
label(ws, 43, 'Equity Listing Status')
label(ws, 44, 'FV per share (Rs)')
label(ws, 45, 'Shareholding')
label(ws, 46, 'Regulator / Classification')
label(ws, 47, 'Credit Rating')
ws['E43'] = 'UNLISTED equity (100% held by Jio Financial Services Ltd and its nominees). Listed NCDs (BSE/NSE) and Commercial Paper.'; ws['E43'].font = f_input()
ws['E44'] = 'Rs 10 (no split)'; ws['E44'].font = f_input()
ws['E45'] = '100% Jio Financial Services Limited (JFSL) and its nominees, throughout FY24A-FY26A'; ws['E45'].font = f_input()
ws['E46'] = 'Reserve Bank of India - NBFC-ML (Middle Layer), Systemically Important Non-Deposit taking (Reg. N-13.01338). Also holds a Factoring COR and an IRDAI corporate-agent (composite) registration.'; ws['E46'].font = f_input()
ws['E47'] = 'Bank facilities / NCDs: CARE AAA / CRISIL AAA. Commercial Paper: CARE A1+ / CRISIL A1+.'; ws['E47'].font = f_input()
note(ws, 48, 'JCL equity is UNLISTED (100% JFSL-owned) - the Ratios tab valuation table (P/E, P/BV etc.) does not apply '
             'and is marked N/A rather than carrying a manual CMP. NIL dividend every year (100% retention) - see PL tab.')

section(ws, 50, 'Assumptions - Balance Sheet Drivers (FY2027E-30E, HOUSE ESTIMATES)')
label(ws, 51, 'Net Advances (Loans) Growth Rate (%, YoY) - hypergrowth taper')
label(ws, 52, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Face Value (Rs)')
label(ws, 55, 'Investments (% of Total Borrowings)')
label(ws, 56, 'Other Assets (% of Net Advances)')
label(ws, 57, 'Fixed Assets Growth Rate (% p.a.)')
label(ws, 58, 'Modelled Fresh Equity Infusion from JFSL (Rs Cr, absolute - Equity Share Capital + Securities Premium combined into Other Equity)')
put(ws, 'B54', 10)
loan_g   = [0.70, 0.45, 0.32, 0.25]
bor_mult = [0.88, 0.90, 0.91, 0.92]
olp_pct  = [0.020, 0.019, 0.018, 0.018]
inv_pct  = [0.13, 0.125, 0.12, 0.115]
oa_pct   = [0.006, 0.006, 0.005, 0.005]
fa_g     = [0.60, 0.40, 0.30, 0.25]
equity_inf = [3000, 3500, 4000, 4500]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}52', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(FCST, equity_inf): put(ws, f'{c}58', v, numfmt=NUMFMT0)
note(ws, 60, 'HOUSE ESTIMATES - no company guidance exists. Loan growth tapers from FY26A\'s +155.7% toward 70%/45%/32%/25% '
             'FY27E-30E - still very aggressive vs the ~14-16% NBFC-sector medium-term growth cited in JCL\'s own MD&A, '
             'reflecting the Jio-brand/digital-distribution runway, but decelerating as the base compounds. Borrowings / '
             'Net Advances multiple 0.88x -> 0.92x (FY26A 0.847x) - funding continues to scale roughly in line with the '
             'book. Other Liabilities ~1.8-2.0% of Net Advances (FY26A 2.52%, easing as the derivative-MTM / accrued-'
             'expense base normalises relative to the much larger book). Investments 13% -> 11.5% of borrowings (FY26A '
             '13.9%) - the G-Sec/TREPS liquidity buffer stays roughly proportional to the funding base. Fixed Assets +60% '
             '-> +25%/yr off a tiny FY26A base (Rs 19.81 Cr) as the branch network (22 branches Mar-26) keeps expanding. '
             'Cash & Bank is the balancing plug. MODELLED FRESH EQUITY (row 58, added to Other Equity) of Rs 3,000/3,500/'
             '4,000/4,500 Cr/yr - scaling up from the FY26A Rs 1,999.88 Cr rights issue, consistent with the observed '
             'annual-rights-issue pattern - is the mechanism that keeps CRAR in a sustainable ~20-24% band rather than '
             'crashing as RWA outgrows retained-earnings alone (see Capital Adequacy tab). THIS IS THE KEY SCENARIO LEVER: '
             'remove or shrink row 58 to test a scenario where JFSL does NOT keep recapitalising JCL at this pace.')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (JCL reports ONE Ind AS 108 segment - "Financing" in India only)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product Mix (%, MD&A disclosure, non-GAAP; only FY26A disclosed)')
label(ws, 5, 'Retail Lending - % of Gross Portfolio (home loans, LAP, loan against securities, near-prime mortgages)')
label(ws, 6, 'Corporate / Wholesale Lending - % of Gross Portfolio (working capital, term loans, supply-chain finance, SME from FY26)')
put(ws, 'D5', 0.56, numfmt=PCTFMT)
put(ws, 'D6', 0.44, numfmt=PCTFMT)
note(ws, 8, 'JCL discloses NO Ind AS 108 segment P&L - "the Company is primarily engaged in the business of \'Financing\' '
            'in India only... no separate reportable segments" (AR FY25-26 Note C.17). The 56%:44% Retail:Corporate '
            'portfolio split is disclosed only for FY26A (AR26 MD&A p.11); no comparable split is disclosed for FY24A/'
            'FY25A. Because there is no segment P&L, the forecast below uses a single blended-yield + two-instrument '
            'cost-of-funds build - the same method the PNB Housing / India Shelter / Aadhar / Aavas / Five-Star models '
            'use for a single-segment lender.')

section(ws, 10, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 11, 'Average Net Advances (Rs Cr)')
label(ws, 12, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 13, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 14, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 15, 'Memo: Model / Audited ratio (%)')
yld = [26.83, 4.98, 8.21, 9.00, 9.30, 9.50, 9.70]
for c, v in zip(ALLC, yld):
    put(ws, f'{c}12', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        put(ws, f'{c}11', f'=+BS!{c}20', 'formula')
    else:
        put(ws, f'{c}11', f'=AVERAGE(BS!{p}20,BS!{c}20)', 'formula')
    put(ws, f'{c}13', f'={c}12*{c}11', 'formula', bold=True)
    put(ws, f'{c}14', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}15', f'=IFERROR({c}13/{c}14,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 17, 'JCL discloses NO portfolio-yield metric (unlisted, no investor deck). The blended yield here is BACK-SOLVED '
             'so yield x average book reproduces audited Interest Income (row 14) exactly for FY24A-FY26A (row 15 = '
             '100%). FY24A (26.83%, on CLOSING balance only - no FY23 opening figure exists) and FY25A (4.98%) are '
             'FLAGGED NOT MEANINGFUL - both are ramp-up-distortion artefacts of a loan book that was near-zero for most '
             'of the year and ballooned only near year-end (FY24A closing loans Rs 173 Cr; FY25A closing loans Rs 10,053 '
             'Cr against an opening balance of just Rs 173 Cr). FY26A\'s 8.21% (on a much more stable Rs 10,053 -> 25,711 '
             'Cr average base) is the first economically meaningful reading. FY27E-30E: HOUSE ESTIMATE rising 9.00% -> '
             '9.70% as the SME and near-prime mortgage verticals (launched FY26) scale and lift the blended mix yield, '
             'partially offset by continued wholesale/prime-retail dilution. This Model Interest Income (row 13) DRIVES '
             'PL!row5 for FY27E-30E; FY24A-26A PL keeps the audited hardcode.')

section(ws, 19, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 20, 'Debt Securities (NCD + CP) - period-end balance (Rs Cr)')
label(ws, 21, 'Borrowings-other (bank loans + TREPS + related-party) - period-end (Rs Cr)')
label(ws, 22, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 24, 'Cost of Funds - Debt Securities (%)')
label(ws, 25, 'Cost of Funds - Borrowings-other (%, blended) - back-solved')
label(ws, 26, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 28, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 29, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 30, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 31, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 32, 'Memo: Model / Audited ratio (%)')
for c in ALLC:
    put(ws, f'{c}20', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}21', f'=BS!{c}12+BS!{c}13', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}22', f'={c}20+{c}21', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [0.00, 7.20, 6.50, 6.60, 6.70, 6.80, 6.90]
cof_bo = [0.00, 0.00, 6.09, 6.50, 6.70, 6.80, 6.90]
for c, v in zip(ALLC, cof_ds): put(ws, f'{c}24', v / 100.0, numfmt=PCTFMT)
for c, v in zip(ALLC, cof_bo): put(ws, f'{c}25', v / 100.0, numfmt=PCTFMT)
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        ds_prev = bo_prev = tot_prev = None
    put(ws, f'{c}26', f'=IFERROR({c}30/{c}22,"n/a")', 'formula', numfmt=PCTFMT)
    if c == 'B':
        put(ws, f'{c}28', 0, 'formula')
        put(ws, f'{c}29', 0, 'formula')
    else:
        put(ws, f'{c}28', f'={c}24*AVERAGE({p}20,{c}20)', 'formula')
        put(ws, f'{c}29', f'={c}25*AVERAGE({p}21,{c}21)', 'formula')
    put(ws, f'{c}30', f'={c}28+{c}29', 'formula', bold=True)
    put(ws, f'{c}31', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}31,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 34, 'JCL had NO borrowings at all in FY24A (funded entirely by equity) and drew its first borrowings only in '
             'FY25A (closing Rs 5,970 Cr, average base still tiny) - so a back-solved FY25A Borrowings-other rate is not '
             'meaningful; row 25 is left at 0% for FY25A and the FY25A Finance Cost of Rs 39.76 Cr is not decomposed by '
             'instrument. FY26A is the first year with a meaningful two-instrument split: NCD/CP rate ~7.2% (row 24, set '
             'near the AAA/A1+ market level) and Borrowings-other rate BACK-SOLVED at 6.09% so that the blend reproduces '
             'audited Finance Costs (row 32 = 100% by construction for FY26A). FY27E-30E: HOUSE ESTIMATE, rates drifting '
             'up modestly (6.5% -> 6.9%) as JCL exhausts its cheapest early bank-relationship pricing and scales further '
             'into NCD/CP market issuance - still very low given the AAA/A1+ ratings. This Total (row 30) DRIVES PL!row7 '
             'for FY27E-30E; FY24A-26A PL keeps the audited hardcode.')

section(ws, 36, '4. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 37, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 38, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 39, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    if c == 'B':
        la = f'BS!{c}20'; bo = f'BS!{c}15'
    else:
        la = f'AVERAGE(BS!{p}20,BS!{c}20)'; bo = f'AVERAGE(BS!{p}15,BS!{c}15)'
    put(ws, f'{c}37', f'=IFERROR(PL!{c}5/{la},"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR(PL!{c}7/{bo},"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}37-{c}38,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 41, '5. Company-Disclosed Operating Parameters (%, reference only) [Board\'s Report / MD&A]')
label(ws, 42, 'Return on Assets (RoA, company basis)')
label(ws, 43, 'Return on Equity (RoE, company basis)')
co_roa = [0.0407, 0.022, 0.013]
co_roe = [0.0407, 0.027, 0.042]
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}43', v, numfmt=PCTFMT)
note(ws, 45, 'Source: Board\'s Report (AR25 p.28, AR26 p.31). FY24A RoA/RoE of 4.07% sit on the pre-operational shell base '
             '(tiny denominator, one-off-sized FV gain) and are NOT a meaningful steady-state read. RoA fell to 1.3% FY26A '
             'even as RoE rose to 4.2% - the loan book (and balance sheet) scaled faster than PAT, a classic new-lender '
             'build-out signature; both remain far below a mature NBFC\'s typical 2-3% RoA / 12-18% RoE, consistent with '
             'JCL still being 1-2 years into its lending build-out. See PL/BS/Ratios tabs for the model\'s own computed '
             'RoA/RoE (which will differ slightly from these company-quoted figures depending on average-base convention).')

section(ws, 47, '6. Subsidiary Snapshot (memo - JCL has none)')
label(ws, 48, 'Consolidation status')
ws['B48'] = ('JCL has NO subsidiary, associate or joint venture of its own (Board\'s Report AR26 p.33 - "The Company does '
             'not have any subsidiary nor joint venture or any associates"). Standalone == the whole entity for JCL. Note: '
             'JCL ITSELF is a wholly-owned subsidiary of Jio Financial Services Limited (JFSL) - that is upstream '
             'consolidation into JFSL\'s own group accounts, a separate question from this tab, which only concerns '
             'whether JCL has downstream subsidiaries of its own (it does not).')
ws['B48'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 50, 'Like Five-Star / Aavas / CreditAccess Grameen, JCL is a pure single-entity standalone lender from its own '
             'vantage point. Standalone is the sole modelling basis for THIS model. A separate, later model is planned '
             'for Jio Financial Services Limited on a CONSOLIDATED basis (JFSL is a holding company; JCL is one of '
             'several operating subsidiaries bundled into that consolidated balance sheet).')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}13", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}30", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}73)', 'formula')
    put(ws, f'{c}15', f'={c}74', 'formula')
    put(ws, f'{c}16', f'={c}75', 'formula')
    put(ws, f'{c}17', f'={c}76*BS!{p}25', 'formula')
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
    put(ws, f'{c}18', f'=IFERROR({c}17/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}51-PL!{c}61+{c}58', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}51)', 'formula')
    put(ws, f'{c}15', f'={c}52*{c}20', 'formula')
    put(ws, f'{c}11', 0, 'formula')
    put(ws, f'{c}13', 0, 'formula')
    put(ws, f'{c}14', 0, 'formula')
    put(ws, f'{c}12', f'={c}15-{c}11-{c}13', 'formula')
    put(ws, f'{c}16', f'={c}53*{c}20', 'formula')
    put(ws, f'{c}21', f'={c}55*{c}15', 'formula')
    put(ws, f'{c}22', f'={p}22*(1+{c}57)', 'formula')
    put(ws, f'{c}23', f'={c}56*{c}20', 'formula')
    put(ws, f'{c}24', f'={c}17-{c}20-{c}21-{c}22-{c}23', 'formula')

note_row_fix = wb['BS']
# Debt-Securities split for forecast years: keep 100% in Borrowings-other bucket by default
# (row 20/21 on Segment Profile still reconcile off BS rows 11-14 regardless of the split chosen).

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'GNPA/PCR here are ECONOMICALLY NOT MEANINGFUL for FY24A-FY26A - the book is 1-2 years old and unseasoned; a '
            'near-zero GNPA reflects vintage, not underwriting quality (Data Extract Section 9). FY27E-30E GNPA/PCR are '
            'HOUSE ESTIMATES of how a young secured NBFC book typically seasons, NOT a company forecast.')

section(ws, 4, '1. Gross Advances, GNPA & NNPA (RBI "Comparison IRACP vs Ind AS 109" note, AR26 pp.108-109)')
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
gnpa_CD = [0.0000188, 0.0002502]   # FY25A, FY26A (as disclosed: 0.19/10093.78 ; 6.46/25816.92)
pcr_CD  = [0.9474, 0.3297]
put(ws, 'C6', gnpa_CD[0], numfmt='0.0000%'); put(ws, 'D6', gnpa_CD[1], numfmt='0.0000%')
put(ws, 'C9', pcr_CD[0], numfmt=PCTFMT); put(ws, 'D9', pcr_CD[1], numfmt=PCTFMT)
gnpa_fcst = [0.10, 0.25, 0.45, 0.65]
pcr_fcst  = [0.35, 0.40, 0.42, 0.45]
for c, v in zip(FCST, gnpa_fcst): put(ws, f'{c}6', v / 100.0, numfmt=PCTFMT)
for c, v in zip(FCST, pcr_fcst):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa_CD = [0.0000009, 0.0001686]
put(ws, 'C7', nnpa_CD[0], numfmt='0.0000%'); put(ws, 'D7', nnpa_CD[1], numfmt='0.0000%')
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'FY24A (column B) left BLANK - no Ind-AS Stage / IRACP comparison table is disclosed for FY24A (loan book '
             'then just Rs 173 Cr, immaterial). FY25A GNPA 0.0019% (Rs 0.19 Cr Stage-3 / Rs 10,093.78 Cr gross) and FY26A '
             '0.025% (Rs 6.46 Cr / Rs 25,816.92 Cr) - both figures are DISCLOSED, not estimated, but are best read as '
             '"the book has not seasoned yet", not as an asset-quality signal. PCR swung 94.7% -> 33.0% purely because the '
             'tiny FY25A Stage-3 base (Rs 0.19 Cr) makes the ratio noisy, not because provisioning policy changed. FY27E-'
             '30E: HOUSE ESTIMATE - GNPA rises 0.10% -> 0.65% as the book passes through its first 90+dpd cycles (still '
             'very low for a secured-retail + prime/wholesale-corporate mix; contrast Five-Star\'s ~3.4% unsecured/micro-'
             'LAP book), PCR rebuilt 35% -> 45% as the provisioning policy matures with a larger, more diverse book.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}40', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances): FY24A n/m (closing-balance-only base, tiny denominator '
             '- Rs 2.04 Cr impairment against Rs 173 Cr closing loans); FY25A ~0.79% (Rs 40.18 Cr / avg Rs 5,113 Cr, still '
             'ramp-up-distorted); FY26A ~0.37% (Rs 66.11 Cr / avg Rs 17,882 Cr - the first economically meaningful reading, '
             'reflecting the unseasoned-book effect noted above, not steady-state credit quality). FY27E-30E HOUSE '
             'ESTIMATE rises 0.40% -> 0.60% as the book seasons.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail (Rs Cr; AR26 "Comparison IRACP vs Ind AS 109" note, pp.108-109)')
label(ws, 23, 'Stage 1 - Gross Carrying')
label(ws, 24, 'Stage 1 - Loss Allowance')
label(ws, 25, 'Stage 2 - Gross Carrying')
label(ws, 26, 'Stage 2 - Loss Allowance')
label(ws, 27, 'Stage 3 (90+ dpd / NPA) - Gross Carrying')
label(ws, 28, 'Stage 3 - Loss Allowance')
label(ws, 29, 'Total on-book - Gross Carrying')
label(ws, 30, 'Total on-book - Loss Allowance')
label(ws, 31, 'Coverage - Stage 1 (%)')
label(ws, 32, 'Coverage - Stage 2 (%)')
label(ws, 33, 'Coverage - Stage 3 (%)')
label(ws, 34, 'Total Loss Allowance / Gross Carrying (%)')
stg_cols = ['C', 'D']   # FY25A FY26A
s1g = [10089.81, 25762.15]
s1p = [40.37, 97.07]
s2g = [3.78, 48.31]
s2p = [0.11, 6.92]
s3g = [0.19, 6.46]
s3p = [0.18, 2.13]
tg  = [10093.78, 25816.92]
tp  = [40.66, 106.12]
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
note(ws, 36, 'FY24A left blank - no stage table disclosed that year (book immaterial). Stage 2 (early-warning) already '
             'Rs 48.31 Cr FY26A (0.19% of gross book, up from 0.04% FY25A) - worth watching as the leading indicator even '
             'though headline GNPA looks pristine. Total loss allowance / gross carrying (row 34) 0.40% FY25A -> 0.41% '
             'FY26A - broadly flat, consistent with a still-unseasoned, largely Stage-1 book.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI, NBFC-ML) - ABSOLUTES FULLY DISCLOSED FY25A/FY26A')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'FY24A left blank - capital adequacy is not disclosed that year (negligible risk-weighted lending assets). '
            'CRAR nearly halved FY25A->FY26A (43.26% -> 25.91%) purely on RWA growth (+143.5%) outpacing the FY26 rights '
            'issue - THE central forecast tension for this model (see note below).')

section(ws, 4, '1. Capital Base (Note 34 "Capital Management", AR26 p.87)')
label(ws, 5, 'Tier I Capital (Rs Cr) - as disclosed')
label(ws, 6, 'Tier II Capital (Rs Cr) - as disclosed')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [None, 4918.97, 7136.48]
hist_t2 = [None, 40.37, 97.21]
for c, v in zip(HIST, hist_t1):
    if v is not None: put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2):
    if v is not None: put(ws, f'{c}6', v)
for c in ['C', 'D']:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Fresh Equity Infusion from JFSL (Rs Cr) [= BS row 58]')
label(ws, 10, 'Modelled Annual Tier II Increment (Rs Cr)')
for c in FCST:
    put(ws, f'{c}9', f'=+BS!{c}58', 'formula', numfmt=NUMFMT0)
t2_inc = [20, 25, 30, 35]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}10', v, numfmt=NUMFMT0)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}51-PL!{c}61+{c}9', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}10', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
note(ws, 12, 'Tier I Rs 4,918.97 Cr FY25A / Rs 7,136.48 Cr FY26A (as disclosed - close to but not identical to accounting '
             'net worth, per usual regulatory-vs-accounting differences). Tier II negligible (Rs 40.37 / 97.21 Cr - '
             'general provisions, no subordinated debt issued). FY27E-30E: Tier I rolls prior + PAT - Dividend (nil) + '
             'the MODELLED FRESH EQUITY INFUSION carried from BS row 58 (Rs 3,000/3,500/4,000/4,500 Cr/yr) - see BS tab '
             'note for the rationale (JFSL funded JCL via rights issues of Rs 1,000 Cr FY25 and Rs 1,999.88 Cr FY26; this '
             'model assumes that pattern continues and scales with the loan book). Tier II modelled as a small, growing '
             'general-provision increment.')

section(ws, 14, '2. Risk Weighted Assets')
label(ws, 15, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 16, 'RWA / Net Advances Multiplier (x) - forecast input')
label(ws, 17, 'Risk Weighted Assets (Rs Cr) - as disclosed (hist.) / driven (fcst)')
label(ws, 18, 'RWA / Total Assets (%, memo)')
rep_rwa = [None, 11464.34, 27922.12]
for c, v in zip(HIST, rep_rwa):
    if v is not None: put(ws, f'{c}17', v)
for c in ALLC:
    put(ws, f'{c}15', f'=+BS!{c}25', 'formula')
    put(ws, f'{c}18', f'=IFERROR({c}17/{c}15,"n/a")', 'formula', numfmt=PCTFMT)
rwa_mult = [1.08, 1.07, 1.06, 1.05]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}16', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}17', f'={c}16*BS!{c}20', 'formula')
note(ws, 20, 'Disclosed RWA (Rs Cr): FY25A 11,464.34 (113.6% of Net Advances - some wholesale/corporate exposure and '
             'off-balance-sheet commitments carry >100% risk weight even on a young book); FY26A 27,922.12 (108.6% of Net '
             'Advances, easing slightly as the retail-secured mix grows). FY27E-30E HOUSE ESTIMATE: RWA/Net-Advances '
             'multiplier eases 1.08x -> 1.05x as the book seasons and the mix shifts modestly toward lower-risk-weight '
             'secured retail.')

section(ws, 22, '3. Capital Adequacy Ratios')
label(ws, 23, 'Tier I (%)')
label(ws, 24, 'Tier II (%)')
label(ws, 25, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 26, 'RBI Minimum CRAR (%)')
label(ws, 27, 'CRAR - as reported (audited disclosure)')
for c in ALLC:
    put(ws, f'{c}25', 0.15, 'input', numfmt=PCTFMT)
for c in ['C', 'D'] + FCST:
    put(ws, f'{c}23', f'={c}5/{c}17', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}6/{c}17', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'={c}23+{c}24', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}26', 0.15, 'input', numfmt=PCTFMT)
rep_crar = [0.4326, 0.2591]
put(ws, 'C27', rep_crar[0], numfmt=PCTFMT); put(ws, 'D27', rep_crar[1], numfmt=PCTFMT)
note(ws, 28, 'Historical CRAR (43.26% FY25A / 25.91% FY26A - row 27, audited) is reproduced by row 25 to the basis point '
             '(Tier I/II and RWA both disclosed). The FY25A->FY26A fall is purely RWA growth (+143.5%) outpacing net-worth '
             'compounding despite the Rs 1,999.88 Cr FY26 rights issue - THE central forecast tension. FY27E-30E: with the '
             'MODELLED continued equity infusions from JFSL (BS row 58 / row 9 above), CRAR stabilises in a ~20-24% band, '
             'comfortably above the RBI 15% minimum, rather than crashing as the book keeps hyper-scaling. REMOVE OR SHRINK '
             'THE MODELLED EQUITY INFUSION (BS row 58) TO STRESS-TEST a scenario where JFSL does not keep recapitalising '
             'JCL at this pace - CRAR would fall well below 15% within 2-3 years on the modelled loan growth alone, which '
             'is precisely why continued parent support is built into the base case here.')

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

section(ws, 4, '1. Gross AUM / Loan Book Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (= loss allowance on loans; no material off-book/DA book disclosed) (Rs Cr)')
label(ws, 7, 'Gross AUM (= gross on-book loan portfolio, ex-allowance)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 25710.80)
put(ws, 'B6', 106.12)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.70, 0.45, 0.32, 0.25]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 25,710.80 Cr (BS Loans, = AUM Rs 25,711 Cr per AR26 MD&A p.7 to the '
             'crore); the Rs 106.12 Cr "gap" is the Ind-AS 109 loss allowance on loans (Asset Quality tab row 30) - JCL '
             'reconciles AUM to gross on-book loans, i.e. AUM == gross on-book loans (no material direct-assignment / '
             'off-book book disclosed). FY27E-30E: on-book from the BS build; the gap grows with loss-allowance coverage. '
             'Row 7 feeds the Executive Summary AUM line.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone, as disclosed / modelled)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
disb    = [29995, 48000, 66000, 84000, 100000]
disb_g  = [1.16, 0.60, 0.375, 0.273, 0.190]
branch  = [22, 35, 50, 65, 80]
emp     = [1003, 1600, 2300, 3000, 3700]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
note(ws, 21, 'FY26A disbursements "nearly Rs 30,000 crore (Rs 29,995 crore)", +116% YoY (AR26 MD&A p.7) - the FY25A '
             'comparator (~Rs 13,886 Cr) is NOT separately disclosed and is only back-solvable from the +116% growth '
             'figure (Data Extract Section 11). 22 branches / 1,003 employees as at Mar-2026 (Board\'s Report p.36) - the '
             'MD&A separately cites "24 offices across 18 cities", not reconciled in the AR itself. FY27E-30E: HOUSE '
             'ESTIMATE - disbursement growth tapers 60% -> 19%/yr in line with the modelled loan-book deceleration; '
             'branch count and headcount scale roughly 1.5-1.6x/yr through FY28E then more moderately, reflecting a '
             'digital-first, branch-light distribution model (JCL relies heavily on the JioFinance app / Jio-brand '
             'digital channel rather than a dense branch network, unlike the affordable-housing/micro-LAP peers in this '
             'portfolio).')

section(ws, 23, '3. Memo: Annual History (Rs Cr)')
ws['B24'] = 'FY24A'; ws['C24'] = 'FY25A'; ws['D24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'AUM (Rs Cr, as disclosed)')
label(ws, 26, 'PAT - standalone (Rs Cr)')
label(ws, 27, 'CRAR (%)')
for cc, v in zip(['B', 'C', 'D'], [173, 10053, 25711]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D'], [152.68, 108.31, 223.95]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['C', 'D'], [0.4326, 0.2591]): put(ws, f'{cc}27', v, numfmt=PCTFMT)
note(ws, 29, 'AUM CAGR FY24A-FY26A = +285% (from a near-zero base - the entity only began real lending in FY25). PAT grew '
             'more slowly than AUM (+47% over the two years, with a FY24A->FY25A DIP as opex build-out outran the still-'
             'small book) - classic new-lender J-curve. This memo is for trend visibility only; the 2-year window is too '
             'short for a meaningful CAGR read.')

###############################################################################
# Quarterly sheet
###############################################################################
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - JIO CREDIT LIMITED')
note(ws, 3, 'NOT DISCLOSED. Unlike the portfolio\'s listed NBFCs, Jio Credit Limited is UNLISTED (100% JFSL-owned) and '
            'files no quarterly investor deck or result presentation of its own - it reports only annually (Annual '
            'Report). Its financials surface quarterly only as a line inside Jio Financial Services Limited\'s own '
            'CONSOLIDATED quarterly results, which are not a standalone JCL disclosure and cannot be reliably decomposed '
            'back to JCL alone (JFSL consolidates several operating subsidiaries - Jio Credit, Jio Payments Bank, Jio '
            'Insurance Broking, Jio Leasing, plus a BlackRock joint-venture asset-management business). This tab is kept '
            'for structural consistency with the rest of the NBFC portfolio\'s models but intentionally carries no '
            'fabricated quarterly split. A true quarterly view of Jio Credit\'s own numbers may become available once the '
            'planned CONSOLIDATED Jio Financial Services Limited model (see Segment Profile tab, Section 6) is built and '
            'JFSL\'s own quarterly segment disclosures are reviewed.')
ws.column_dimensions['A'].width = 90

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'JIO CREDIT LIMITED - RATIO ANALYSIS (STANDALONE)')
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
ws['B3'] = 'N/A - unlisted equity'; ws['B3'].font = f_input()
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is '
            'in Rs Crore. Percentages, x-ratios and per-share (Rs) values are unaffected. JCL EQUITY IS UNLISTED (100% '
            'held by Jio Financial Services Ltd) - there is no traded price, so the valuation table below (P/E, P/BV etc.) '
            'is marked N/A rather than carrying a manual CMP; EPS / BVPS / RoE / RoA / Du Pont remain meaningful and are '
            'shown as usual.')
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
label(ws, 10, 'Non-Interest & Other Income')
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
    for c in FCST + ['C', 'D']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 46, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 46, ALLC, YALL)
for r in [22, 23, 27, 31]:
    put(ws, f'A{r + 25}', ws[f'A{r}'].value); ws[f'A{r + 25}'].font = f_formula()
    for c in FCST + ['C', 'D']:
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
    put(ws, f'{c}59', f"=+'Asset Quality'!{c}6", 'formula', numfmt='0.0000%')
    put(ws, f'{c}60', f"=+'Asset Quality'!{c}7", 'formula', numfmt='0.0000%')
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
    put(ws, f'{c}66', f"=+'Segment Profile'!{c}37", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Segment Profile'!{c}38", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'=IFERROR({c}66-{c}67,"n/a")', 'formula', numfmt=PCTFMT)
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
label(ws, 75, 'Non-Interest Income / Net Total Income (%)')
label(ws, 76, 'Debt-Equity Ratio (x) = Total Borrowings / Net Worth')
label(ws, 77, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}73', f"=+PL!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}7/({c}7+{c}10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR({c}10/{c}11,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'={c}23/{c}22', 'formula', numfmt=XRAT)
    put(ws, f'{c}77', f'={c}31/{c}22', 'formula', numfmt=XRAT)

section(ws, 79, 'Capital Adequacy')
set_years(ws, 79, ALLC, YALL)
label(ws, 80, 'CRAR (%)')
label(ws, 81, 'Tier I (%)')
label(ws, 82, 'RWA / Net Advances (x)')
for c in ['C', 'D'] + FCST:
    put(ws, f'{c}80', f"=+'Capital Adequacy'!{c}25", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f"=+'Capital Adequacy'!{c}18", 'formula', numfmt=XRAT)

section(ws, 84, 'Per-Share Data (no market price - JCL equity is unlisted)')
set_years(ws, 84, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 10)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('Book Value per Share (Rs)', 89),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 90),
               ('ROAA (%) = PAT / Average Total Assets', 91), ('ROAE (%) = PAT / Average Net Worth', 92),
               ('Dividend Per Share (Rs)', 93)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}66', 'formula')
    put(ws, f'{c}88', f'=IFERROR({c}87/{p}87-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'={c}22/{c}86', 'formula')
    put(ws, f'{c}90', f"=({c}22-'Asset Quality'!{c}11*10)/{c}86", 'formula')
    if c == 'B':
        put(ws, f'{c}91', f'={c}17/{c}31', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}92', f'={c}17/{c}22', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}91', f'={c}17/AVERAGE({p}31,{c}31)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}92', f'={c}17/AVERAGE({p}22,{c}22)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}93', f'=+PL!{c}60', 'formula')
note(ws, 95, 'No P/E, P/BV or dividend-yield table - JCL equity is unlisted (100% JFSL-owned), so there is no market price '
             'to value against. EPS ties as-reported basic (Rs 22.41 / 15.84 / 25.27 FY24A-26A - FV Rs 10, no split). Book '
             'Value per Share FY26A = Rs 601.6 (net worth Rs 7,163.22 Cr / 11.907 Cr shares). Dividend Per Share is NIL '
             'every year (100% retention).')

section(ws, 97, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 97, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 98), ('Less: Cost of Funds (Finance Costs)', 99),
               ('Net Interest Margin', 100), ('Add: Non-Interest & Other Income', 101),
               ('Less: Operating Expenses', 102), ('Less: Impairment / Credit Cost', 103),
               ('PBT Margin', 104), ('Less: Tax', 105),
               ('ROAA', 106), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 107),
               ('ROAE (%) = ROAA x Leverage', 108)]:
    label(ws, r, lab, bold=(r == 108))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}31,{c}31)' if c != 'B' else f'{c}31'
    basenw = f'AVERAGE({p}22,{c}22)' if c != 'B' else f'{c}22'
    put(ws, f'{c}98', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}99', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}100', f'={c}98-{c}99', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}101', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}102', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}104', f'={c}100+{c}101-{c}102-{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}105', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}106', f'={c}104-{c}105', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}107', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}108', f'={c}106*{c}107', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 110, 'FY24A (col B) uses closing balances only (no FY23 opening figure exists - see Data Extract Section 2). '
              'ROAA / ROAE here are computed on averages and will differ modestly from the company-quoted RoA/RoE figures '
              'on the Segment Profile tab (different average-base conventions). The FY27E-30E story: ROAA stays LOW '
              '(~1-2%) as the balance sheet keeps outgrowing PAT even as margins improve, while the MODELLED continued '
              'JFSL equity infusions hold leverage (and hence ROAE) from spiralling - this is a young, still-subsidised '
              'lender, not yet a steady-state, self-funding NBFC.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'JIO CREDIT LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Jio Credit Limited (JCL) - a wholly-owned NBFC-ML '
            'subsidiary of Jio Financial Services Limited (JFSL), formerly Jio Finance Limited, formerly Reliance Retail '
            'Finance Limited - mirroring the structure and methodology of the companion NBFC models in this portfolio '
            '(Northern Arc, Manappuram, Five-Star, Aavas etc.), ADAPTED for JCL\'s much shorter and thinner disclosure '
            'history. Built from the AR FY2024-25 and AR FY2025-26 Annual Reports (standalone Ind-AS + RBI disclosure '
            'notes) - all local source PDFs. See JCL_Financial_Data_Extract.md for full sourcing. STANDALONE is the SOLE '
            'basis for JCL itself (no subsidiary of its own). UNLIKE THE REST OF THIS PORTFOLIO: only 3 actual years exist '
            '(FY24A-FY26A, not FY23A-FY26A); JCL is UNLISTED so there is no market price and NO management guidance to '
            'anchor the forecast - every FY27E-FY30E driver here is a HOUSE ESTIMATE. This is the FIRST of a planned '
            'two-part build: a subsequent, separate model is planned for Jio Financial Services Limited (JFSL) itself on '
            'a CONSOLIDATED basis, per the user\'s instruction, since JFSL is a holding company whose standalone accounts '
            'would show little more than investments in subsidiaries (JCL being the principal lending operation).')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR FY2024-25 / AR FY2025-26)')
ws['B6'] = 'Current Status (FY26A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 48
guid = {
 7:  ('Business', 'Non-deposit-taking NBFC-ML (RBI Reg. N-13.01338), 100% subsidiary of Jio Financial Services Limited '
      '(JFSL). Digital-first, "JioFinance app"-distributed lender: Retail (home loans, loan against property, loan '
      'against securities/mutual funds/shares, near-prime mortgages) + Corporate/Wholesale (working capital, term loans, '
      'supply-chain finance, factoring) + SME (launched FY26). 22 branches across 18 cities, 1,003 employees (Mar-26). '
      'Incorporated 2000 (as Tex-Style Synthetics Pvt Ltd); renamed through Reliance Power Ventures / Reliance Retail '
      'Ventures / Reliance Retail Finance / Jio Finance / Jio Credit as the entity changed hands and purpose.'),
 8:  ('Credit Rating', 'Bank facilities / NCDs: CARE AAA / CRISIL AAA. Commercial Paper: CARE A1+ / CRISIL A1+ - a AAA '
      'balance sheet from inception, reflecting the JFSL/Jio parentage rather than JCL\'s own (very short) track record.'),
 9:  ('AUM & Growth', 'AUM Rs 25,711 Cr FY26A, +155% YoY (Rs 10,053 Cr FY25A; Rs 173 Cr FY24A - real lending only began '
      'FY25). Disbursements ~Rs 29,995 Cr FY26A, +116% YoY. This is HYPERGROWTH off a near-zero base, not a mature '
      'lender\'s steady-state expansion - do not extrapolate the FY26A growth rate.'),
 10: ('Profitability (FY26A)', 'Standalone PAT Rs 223.95 Cr (+106.7% YoY; FY25A PAT of Rs 108.31 Cr was itself a DIP vs '
      'FY24A\'s Rs 152.68 Cr, as opex build-out outran the still-small book - a classic new-lender J-curve). RoA just '
      '1.3% FY26A (2.2% FY25A); RoE 4.2% FY26A (2.7% FY25A) - both far below a mature NBFC, consistent with JCL being '
      'only 1-2 years into its real lending build-out.'),
 11: ('Asset Quality', 'GNPA 0.025% FY26A (0.0019% FY25A) - ECONOMICALLY NOT MEANINGFUL YET: the book is unseasoned, so '
      'a near-zero GNPA reflects vintage, not underwriting quality. Credit cost (impairment / avg loans) ~0.37% FY26A. '
      'No gold-loan exposure. Stage 2 (early-warning) already Rs 48.31 Cr FY26A - worth watching.'),
 12: ('Capital', 'CRAR 25.91% Mar-26 (Tier I 25.56%, Tier II 0.35%) vs 15% RBI minimum - nearly HALVED from 43.26% '
      'Mar-25 purely on RWA growth (+143.5%) outpacing the FY26 rights issue. JFSL has funded JCL via annual rights '
      'issues (Rs 1,000.24 Cr FY25, Rs 1,999.88 Cr FY26); this model ASSUMES that pattern continues at a scaled-up pace '
      '(Rs 3,000-4,500 Cr/yr FY27E-30E) to hold CRAR in a sustainable ~20-24% band - see Capital Adequacy tab for the '
      'stress-test framing if that support is withdrawn or reduced.'),
 13: ('Dividend', 'NIL every year (100% retention; Sec 45-IC statutory-reserve transfers instead) - modelled to continue '
      'NIL throughout FY27E-30E, consistent with a young, growth-funding-hungry, wholly-owned subsidiary.'),
 14: ('Group / Ownership', '100% owned by Jio Financial Services Limited (JFSL) and its nominees throughout. NO '
      'subsidiary, associate or JV of JCL\'s own - standalone == the whole entity for JCL. EQUITY IS UNLISTED (JCL has '
      'listed NCDs/CP only, no traded equity price).'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 16, "2. This Model's Output Summary (live-linked)")
set_years(ws, 17, ALLC, YALL)
outmap = {18: ('Net Total Income (Rs Cr)', 'PL', 23), 19: ('PPOP (Rs Cr)', 'PL', 34),
          20: ('PAT (Rs Cr)', 'PL', 51),
          21: ('Net Worth (Rs Cr)', 'BS', 7), 22: ('Total Assets (Rs Cr)', 'BS', 25),
          23: ('Net Advances (Rs Cr)', 'BS', 20)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 24, 'Gross AUM (Rs Cr)')
label(ws, 25, 'ROAE / RoE (%)')
label(ws, 26, 'ROAA / RoA (%, on avg total assets)')
label(ws, 27, 'Gross Stage 3 / GNPA (%)')
label(ws, 28, 'CRAR (%)')
label(ws, 29, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
put(ws, 'B24', 173, numfmt=NUMFMT0)
put(ws, 'C24', 10053, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'D':
        put(ws, f'{c}24', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}24', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}25', f'=+Ratios!{c}92', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=+Ratios!{c}91', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f"=+'Asset Quality'!{c}6", 'formula', numfmt='0.0000%')
    if c in ['C', 'D'] + FCST:
        put(ws, f'{c}28', f"=+'Capital Adequacy'!{c}25", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=+Ratios!{c}87', 'formula', bold=True)

section(ws, 31, '3. Tab Map')
tabmap = {
 32: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, per-share data (no '
      'market price - unlisted), Du Pont.'),
 33: ('Segment Profile', 'JCL reports ONE Ind AS 108 segment - product-mix memo (56%:44% Retail:Corporate, FY26A only), '
      'blended-yield build and two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance '
      'Costs for FY27E-30E), subsidiary snapshot (none).'),
 34: ('PL', 'Full standalone Ind-AS P&L, FY24A-26A audited (every line hardcoded) + FY27E-30E forecast. NO exceptional '
      'items. FY25A uses the AR26-RESTATED split vs AR25\'s own presentation.'),
 35: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + '
      'funding-mix / market-reference memos. Ties line-for-line to reported Total Assets. Carries the MODELLED JFSL '
      'equity-infusion assumption that keeps CRAR sustainable.'),
 36: ('Disbursement-AUM', 'Gross AUM build (= gross on-book loans), franchise & volume metrics, 3-year annual history.'),
 37: ('Quarterly', 'NOT DISCLOSED - JCL is unlisted and files no quarterly deck of its own; tab kept for structural '
      'consistency only.'),
 38: ('Asset Quality', 'GNPA/NNPA/PCR build off BS Loans; FY25A-26A Ind-AS Stage 1/2/3 table. Flagged as economically not '
      'meaningful yet - book is unseasoned.'),
 39: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR - FULLY DISCLOSED absolutes FY25A/FY26A. Model reproduces the '
      'reported CRAR to the bp; forecast carries a MODELLED continued JFSL equity-infusion programme to hold CRAR '
      '~20-24% - the central forecast tension and the key scenario lever.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:H{r}'); ws.row_dimensions[r].height = 30

note(ws, 42, 'Model built from local source PDFs only (2 Annual Reports - JCL has no investor decks, earnings calls or '
             'quarterly filings of its own). FY24A-FY26A are hardcoded audited standalone actuals; every BS column ties '
             'to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years; the Capital Adequacy tab '
             'reproduces the reported CRAR to the basis point for FY25A/FY26A. KEY JUDGEMENT FLAGS: (1) ONLY 3 ACTUAL '
             'YEARS exist and FY24A is a pre-operational skeleton - treat all FY24A ratios with caution. (2) NO COMPANY '
             'GUIDANCE EXISTS (unlisted) - every FY27E-FY30E driver (loan growth taper, yield, cost of funds, credit '
             'cost, RWA multiplier) is a house estimate calibrated off just 2-3 data points; treat this forecast as more '
             'judgment-driven than the rest of the NBFC portfolio. (3) THE CENTRAL FORECAST CALL is the MODELLED '
             'continued JFSL equity infusion (BS row 58, Rs 3,000-4,500 Cr/yr) that holds CRAR ~20-24% - without it, CRAR '
             'falls below the RBI 15% minimum within 2-3 years on the modelled loan growth alone; reducing/removing row '
             '58 is the primary scenario lever. (4) GNPA/PCR are not yet a meaningful signal - the book has not seasoned '
             'through a full delinquency cycle. (5) JCL equity is UNLISTED - no P/E, P/BV or market-cap read is possible. '
             '(6) This is Part 1 of a planned two-part build; Part 2 will model Jio Financial Services Limited (JFSL) '
             'itself on a CONSOLIDATED basis. Open once in real Excel to confirm a clean recalculation before external use.')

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
