# -*- coding: utf-8 -*-
"""
Builds "Aptus Value Housing Finance - Financial Model.xlsx"

Mirrors the structure/mechanics of the companion Northern Arc, Manappuram, Sundaram
Finance, Muthoot Finance, Bajaj Finance, Cholamandalam, PNB Housing Finance, India
Shelter Finance and Aadhar Housing Finance models (9 tabs: Executive Summary, Ratios,
Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy).

COMPANY-SPECIFIC DEVIATION FROM THE HOUSE STANDALONE DEFAULT:
  This model is built CONSOLIDATED-primary.  Aptus is "one company, two businesses" -
  the listed NBFC-HFC parent PLUS its 100% NBFC subsidiary Aptus Finance India Pvt Ltd
  (business loans / LAP to the self-employed).  The sub is ~29% of consolidated PAT and
  ~28% of the loan book, and every piece of company guidance / every investor deck /
  the whole Q1FY27 earnings call is presented consolidated.  Standalone (HFC parent) is
  carried as a MEMO block on the PL and BS tabs.

Real data: APTUS_Financial_Data_Extract.md (this folder), sourced from the FY2022-FY2026
Annual Reports (consolidated + standalone Ind-AS statements and RBI/NHB disclosure notes),
the Q1FY26-Q1FY27 quarterly RESULT PDFs (the PPT decks are image-only) and the Q1FY27
earnings-call transcript - all local source PDFs.

Aptus reports natively in Rs LAKHS; every hardcode below is restated to Rs Crore
(= lakhs / 100).  All tabs are Rs Crore EXCEPT 'Ratios' which is Rs Million (= Cr x 10).

FY23A-FY26A audited consolidated actuals (hardcoded) + FY27E-FY30E forecast (driven);
FY22A opening balances also hardcoded for the FY23A averages.  The script rebuilds the
ENTIRE workbook from scratch on every run; a live CMP typed into Ratios!B3 is read back
and carried forward automatically.

KEY COMPANY-SPECIFIC POINTS (see the data-extract .md for full sourcing):
 * Reports in Rs LAKHS -> /100.  FV Rs 2 (no split / bonus in the FY22-FY26 window).
 * CONSOLIDATED is the modelling basis (deviation); standalone is a memo.
 * NO exceptional items in any year -> the PL tab has no exceptional-item row.  FY26
   employee cost carries a ~Rs 5-6 Cr one-time New-Labour-Codes gratuity plan-amendment
   inside "Employee benefits expense" (not broken out).
 * NO deposits, NO subordinated / perpetual debt ever -> two funding buckets only
   (Debt Securities / Borrowings-other = bank TL + NHB refinance + securitisation/DA).
 * Single Ind AS 108 segment -> Segment Profile tab = one blended-yield build + two-
   instrument cost-of-funds build, calibrated to ~100% of the audited P&L for FY23A-26A.
 * Direct-Assignment upfront gain ("Net gain on derecognition", PL row 16) is a huge
   volatile swing line: Rs 0 -> 0 -> 0 -> 16.3 -> 172.4 Cr FY22A-26A; guided to normalise
   from a ~23% off-book margin toward 12-15% -> modelled near-flat then +5-10%/yr.
 * PCR (Stage-3 ECL / Stage-3 gross) a structurally LOW ~25% - 100% mortgage-secured,
   low origination LTV (do NOT "fix" - mirrors India Shelter / Muthoot-gold logic).
 * FY26/Q1FY27 asset-quality uptick is the NBFC sub (Q1FY27 credit cost: HFC 0.24%,
   NBFC 1.4%); management calls it a Jun-26 month-end timing miss that reversed in July.
 * Aggressive write-off at 500+ DPD -> effective tax rate only ~20% (write-offs are
   tax-deductible; credit cost is mostly write-off, not incremental provision).
 * Capital Adequacy = REGULATORY (HFC-parent) basis - the only CRAR Aptus discloses;
   CRAR ~71% (>4x the 15% RBI minimum).  RWA derived for FY23A/FY24A, disclosed FY25A/26A.
   NO equity raised since the Aug-2021 IPO; none modelled (CRAR eases 71% -> ~61% FY30E).
 * FY27E-30E drivers calibrated to the Q1FY27-call guidance: 22-24% AUM growth, gross
   spread ~9%, NIM ~13%, opex/AUM 2.6-2.8%, credit cost 0.5% +/- 10 bps, RoE >20%,
   60-70 branch adds, effective tax ~20%.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Aptus Value Housing Finance - Financial Model.xlsx"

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
set_title(ws, 'PROFIT & LOSS ACCOUNT - CONSOLIDATED, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Consolidated audited Ind-AS, restated from Rs Lakhs to Rs Crore (Aptus reports in Lakhs). FY25A/FY26A from '
            'AR2026 p280; FY23A/FY24A from AR2024 p231 (FY23A shown AS RESTATED in AR2024 - Other income and Impairment '
            'each grossed up ~Rs 4.6 Cr vs the AR2023 presentation; PBT/PAT unchanged); FY22A (for averages) from AR2023 '
            'p214. Every revenue/expense LINE ITEM is a hardcoded audited figure; PPOP, PBT, tax and PAT are computed and '
            'cross-checked against the reported subtotals (memo rows) - tie exact bar <=0.01 Cr of 2-dp rounding. Aptus is '
            '"one company, two businesses": the listed NBFC-HFC parent + its 100% NBFC sub Aptus Finance India Pvt Ltd. '
            'CONSOLIDATED is the modelling basis (deviation from the house standalone default); STANDALONE is the memo '
            'block in Section 9. NO exceptional items in any year. The investor-deck "Net Income Margin" (FY26 Rs 1,597 Cr) '
            '= Total Income - Finance costs (incl. DA-upfront + FV + other income) and equals this tab\'s Net Total Income.')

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
label(ws, 15, 'Net Gain on Fair Value Changes (FVTPL / treasury)')
label(ws, 16, 'Net Gain on Derecognition (Direct-Assignment / securitisation upfront)')
label(ws, 17, 'Direct-Assignment Income Growth (%, YoY) - drives row 16')
label(ws, 18, 'Other Income')
label(ws, 19, 'Other Income (%, of PRIOR-period Total Assets) - drives row 18')
label(ws, 20, 'Total Non-Interest & Other Income', bold=True)
label(ws, 21, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 23, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 24, 'Net Total Income Growth (%, YoY)')
label(ws, 25, 'Memo: NTI as presented in company deck ("Net Income Margin")')

section(ws, 27, '3. Operating Expenses')
label(ws, 28, 'Employee Benefits Expense')
label(ws, 29, 'Depreciation & Amortisation')
label(ws, 30, 'Other Expenses')
label(ws, 31, 'Total Operating Expenditure', bold=True)
label(ws, 32, 'Operating Expenditure Growth (%, YoY)')
label(ws, 33, 'Cost to Net Total Income (%) = Opex / NTI')
label(ws, 34, 'Memo: Operating Expenditure / Average Gross Advances (%) - "Opex to AUM"')

label(ws, 36, 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', bold=True)
label(ws, 37, 'Memo: PPOP as presented in company deck / MD&A')
label(ws, 38, 'PPOP Growth (%, YoY)')

label(ws, 40, 'Impairment on Financial Instruments (Net; credit cost)')
label(ws, 41, 'Impairment Growth (%, YoY)')
label(ws, 42, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 44, 'Profit Before Tax (PBT = PPOP - Impairment)', bold=True)
label(ws, 45, 'Memo: Profit Before Tax as reported (audited)')
label(ws, 46, 'PBT Growth (%, YoY)')

section(ws, 48, 'Tax')
label(ws, 49, 'Current Tax')
label(ws, 50, 'Deferred Tax charge/(credit)')
label(ws, 51, 'Total Tax Expense', bold=True)
label(ws, 52, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 54, 'Profit After Tax (PAT = PBT - Tax)', bold=True)
label(ws, 55, 'Memo: Profit After Tax as reported (audited)')
label(ws, 56, 'PAT Growth (%, YoY)')

section(ws, 58, 'Memo: Other Comprehensive Income')
label(ws, 59, 'Other Comprehensive Income (net of tax)')
label(ws, 60, 'Total Comprehensive Income', bold=True)

section(ws, 62, 'Dividend')
label(ws, 63, 'Dividend Per Share (Rs, FV Rs 2)')
label(ws, 64, 'Equity Dividend for the Year (Rs Cr, = DPS x period-end shares)')
label(ws, 65, 'Payout Ratio (%, of consolidated PAT)')

section(ws, 67, 'Per-Share Data (linked from BS)')
label(ws, 68, 'Period-end Shares Outstanding (Cr, FV Rs 2)')
label(ws, 69, 'EPS (Rs) - reported basic (FY23A-26A) / PAT / period-end shares (FY27E+)', bold=True)
label(ws, 70, 'EPS as reported - basic (Rs)')
label(ws, 71, 'Memo: EPS = PAT / period-end shares (all years)')

# ---- historical actuals (Rs Cr, audited consolidated) ----
hist_ii    = [1058.40, 1319.86, 1669.58, 1943.80]
hist_fc    = [275.91, 387.86, 540.51, 648.45]
hist_fee   = [26.46, 41.14, 56.85, 58.65]
hist_fvtpl = [8.49, 4.17, 7.67, 17.36]
hist_da    = [0.00, 0.00, 16.31, 172.44]
hist_oi    = [40.28, 51.67, 47.99, 53.24]
hist_emp   = [121.31, 148.92, 177.06, 230.48]
hist_dep   = [7.21, 9.31, 12.06, 13.28]
hist_oe    = [36.72, 48.43, 65.61, 80.61]
hist_nti_deck = [None, None, 1258.0, 1597.0]      # company deck "Net Income Margin"
hist_ppop_deck = [None, None, 975.0, 1211.0]      # company deck PPOP
hist_imp   = [38.76, 29.17, 28.32, 61.51]
hist_ct    = [147.73, 186.98, 220.25, 246.32]
hist_dt    = [2.98, -5.72, 3.34, 21.90]
hist_pbt_rep = [653.72, 793.16, 974.84, 1211.16]
hist_pat   = [503.01, 611.90, 751.25, 942.94]
hist_oci   = [-0.12, 0.06, -0.01, -0.03]
hist_dps   = [2.00, 4.00, 4.50, 4.50]
hist_eps_rep = [10.11, 12.27, 15.04, 18.84]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fvtpl): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_da):    put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_oi):    put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_nti_deck):
    if v is not None: put(ws, f'{c}25', v, 'formula')
for c, v in zip(HIST, hist_ppop_deck):
    if v is not None: put(ws, f'{c}37', v, 'formula')
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}40', v)
for c, v in zip(HIST, hist_pbt_rep): put(ws, f'{c}45', v, 'formula')
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}49', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}50', v)
for c, v in zip(HIST, hist_pat):   put(ws, f'{c}55', v, 'formula')
for c, v in zip(HIST, hist_oci):   put(ws, f'{c}59', v)
for c, v in zip(HIST, hist_dps):   put(ws, f'{c}63', v)
for c, v in zip(HIST, hist_eps_rep): put(ws, f'{c}70', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}20', f'={c}13+{c}15+{c}16+{c}18', 'formula', bold=True)
    put(ws, f'{c}23', f'={c}9+{c}20', 'formula', bold=True)
    put(ws, f'{c}31', f'={c}28+{c}29+{c}30', 'formula', bold=True)
    put(ws, f'{c}33', f'=IFERROR({c}31/{c}23,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f"=IFERROR({c}31/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'={c}23-{c}31', 'formula', bold=True)
    put(ws, f'{c}42', f"=IFERROR({c}40/AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5),\"n/m\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'={c}36-{c}40', 'formula', bold=True)
    put(ws, f'{c}51', f'={c}49+{c}50', 'formula', bold=True)
    put(ws, f'{c}52', f'=IFERROR({c}51/{c}44,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f'={c}44-{c}51', 'formula', bold=True)
    put(ws, f'{c}60', f'={c}54+{c}59', 'formula', bold=True)
    put(ws, f'{c}64', f'={c}63*BS!{c}10', 'formula')
    put(ws, f'{c}65', f'=IFERROR({c}64/{c}54,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'=+BS!{c}10', 'formula')
    put(ws, f'{c}71', f'={c}54/{c}68', 'formula')
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}21', f'=IFERROR({c}20/{p}20-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'=IFERROR({c}23/{p}23-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}31/{p}31-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR({c}36/{p}36-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f'=IFERROR({c}40/{p}40-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}46', f'=IFERROR({c}44/{p}44-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=IFERROR({c}54/{p}54-1,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', f'=IFERROR({c}16/{p}16-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}19', f'=IFERROR({c}18/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

for c in HIST:
    put(ws, f'{c}69', f'=+{c}70', 'formula', bold=True)
for c in FCST:
    put(ws, f'{c}69', f'={c}54/{c}68', 'formula', bold=True)

note(ws, 72, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven '
             'by the Segment Profile tab blended-yield build and two-instrument cost-of-funds build (Sections 2 & 3 there), '
             'calibrated so model = audited to ~99.9-100.1% for FY23A-FY26A. Fee income grows off an assumption row. '
             'FVTPL gain held ~flat in absolute (small, volatile treasury line). Direct-Assignment upfront income (row 16) '
             'is modelled NEAR-FLAT then +5-10%/yr - a ~957% jump FY25A->FY26A (Rs 16.3 -> 172.4 Cr) whose off-book margin '
             'management guides DOWN from ~23% toward 12-15% (Q1FY27 call); a real PAT swing factor. Other income ~0.38-0.40% '
             'of prior assets. Opex is driven off a target Opex / Average Gross Advances ("opex to AUM") of ~2.6-2.7% (the '
             'guided range) - NOT off Cost-to-NTI, because the volatile DA line distorts NTI. Credit cost (row 40) is driven '
             'off Asset Quality at the guided 0.5% +/- 10 bps. Effective tax ~20.5-21.5% (well below the 25.17% statutory '
             'rate - Aptus writes off aggressively at 500+ DPD and write-offs are tax-deductible; "this will continue" per '
             'the Q1FY27 call). DPS Rs 5.00 -> 6.50 (FY26A Rs 4.50; two interim dividends).')

section(ws, 74, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 75, 'Fee & Commission Income Growth (%, YoY)')
label(ws, 76, 'Direct-Assignment Income Growth (%, YoY)')
label(ws, 77, 'Net Gain on Fair Value Changes (Rs Cr, absolute)')
label(ws, 78, 'Other Income (%, of PRIOR-period Total Assets)')
label(ws, 79, 'Target Opex / Average Gross Advances (%) - drives Total Operating Expenditure')
label(ws, 80, 'Credit Cost (%, of Average Gross Advances)')
label(ws, 81, 'Effective Tax Rate (%, of PBT)')
label(ws, 82, 'Dividend Per Share (Rs)')
fee_g    = [0.12, 0.12, 0.11, 0.11]
da_g     = [-0.05, 0.05, 0.10, 0.10]
fv_abs   = [12.00, 12.00, 13.00, 13.00]
oi_r     = [0.0040, 0.0040, 0.0038, 0.0038]
opex_tgt = [0.0270, 0.0268, 0.0265, 0.0262]
cc_rate  = [0.0055, 0.0052, 0.0050, 0.0048]
tax_rate = [0.2050, 0.2100, 0.2150, 0.2150]
dps_fcst = [5.00, 5.50, 6.00, 6.50]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, da_g):     put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}77', v, numfmt=NUMFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, opex_tgt): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}82', v, numfmt=NUMFMT)
note(ws, 84, 'FY27E-30E drivers calibrated to Aptus FY23A-26A ratio history + the explicit Q1FY27 earnings-call FY27 '
             'guidance: 22-24% AUM growth, gross spread ~9%, NIM ~13%, opex/AUM 2.6-2.8% (Q1 2.7%), credit cost 0.5% '
             '+/- 10 bps for FY27 (Q1 ~0.6%; HFC 0.24% / NBFC 1.4%), effective tax ~20%, 60-70 branch adds, RoA ~7.8-7.9%, '
             'RoE >20%. Fee income +12/11% (FY26A only +3.2% off a big FY24/25 build base). Direct-Assignment income -5% '
             'FY27E then +5-10% - the off-book margin normalises ~23% -> 12-15% while the pool grows ~20%. FVTPL held '
             '~Rs 12-13 Cr (FY26A Rs 17.4 Cr). Opex/AUM 2.70% -> 2.62%. Credit cost 55 -> 48 bps (slightly above the '
             '~50 bps guide given the NBFC book is running hotter). Tax 20.5% -> 21.5% (FY26A 22.1%; Q4FY26/Q1FY27 ran '
             '~20% on the aggressive-write-off tax shield). DPS Rs 5.00 -> 6.50 = payout ~26-30% of CONSOLIDATED PAT '
             '(FY26A Rs 4.50 = 23.9% consol / 32.5% standalone) - a modest step-up; Aptus generates far more capital than '
             'it can deploy at 22-24% growth (CRAR ~71%).')

section(ws, 86, 'Section 9 - Memo: STANDALONE (HFC parent) vs CONSOLIDATED')
label(ws, 87, 'Standalone Total Income (Rs Cr)')
label(ws, 88, 'Standalone Profit Before Tax (Rs Cr)')
label(ws, 89, 'Standalone Profit After Tax (Rs Cr)')
label(ws, 90, 'Standalone Net Advances / Loans (Rs Cr)')
label(ws, 91, 'Standalone Net Worth (Rs Cr)')
label(ws, 92, 'Standalone EPS - basic (Rs)')
label(ws, 93, 'Memo: Subsidiary (Aptus Finance India) PAT = Consol PAT - Standalone PAT (approx)')
sa_ti  = [963.87, 1122.65, 1330.96, 1564.15]
sa_pbt = [547.03, 616.72, 737.20, 864.61]
sa_pat = [424.59, 480.62, 575.44, 692.87]
sa_ln  = [5928.27, 6894.69, 8065.42, 8635.53]
sa_nw  = [3110.64, 3407.95, 3780.87, 4274.11]
sa_eps = [8.53, 9.64, 11.52, 13.86]
for c, v in zip(HIST, sa_ti):  put(ws, f'{c}87', v)
for c, v in zip(HIST, sa_pbt): put(ws, f'{c}88', v)
for c, v in zip(HIST, sa_pat): put(ws, f'{c}89', v)
for c, v in zip(HIST, sa_ln):  put(ws, f'{c}90', v)
for c, v in zip(HIST, sa_nw):  put(ws, f'{c}91', v)
for c, v in zip(HIST, sa_eps): put(ws, f'{c}92', v)
for c in HIST:
    put(ws, f'{c}93', f'={c}55-{c}89', 'formula')
note(ws, 95, 'Standalone (HFC parent) audited Ind-AS: FY25A/FY26A AR2026 p181/p180; FY23A/FY24A AR2024 p144/p145. The '
             'subsidiary Aptus Finance India Pvt Ltd (100%, NBFC-ICC, acquired 18-Sep-2015) does the business-loan / LAP '
             'lending that cannot sit inside the HFC under the NHB principal-business criterion. FY26 (AOC-1, AR2026 p349): '
             'sub total assets Rs 3,793.90 Cr, turnover Rs 730.69 Cr, PAT Rs 275.34 Cr, net worth Rs 942.69 Cr - i.e. '
             '~29% of consolidated PAT and ~28% of the loan book. Row 93 (Consol PAT - Standalone PAT) approximates the '
             'sub contribution NET of consolidation eliminations (parent-to-sub loan interest Rs 23.2 Cr, guarantee '
             'commission Rs 0.8 Cr, sub-to-parent dividend) - it reads Rs ~250 Cr for FY26A vs the sub stand-alone Rs 275.3 '
             'Cr. Management will disclose HFC and NBFC separately in the investor deck "from September 2026" (Q1FY27 call).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - CONSOLIDATED (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Consolidated audited Ind-AS, restated from Rs Lakhs to Rs Crore. FY25A/FY26A from AR2026 p279; FY23A/FY24A '
            'from AR2024 p230; FY22A opening (for FY23A averages) from AR2023 p213. Every historical column ties EXACTLY to '
            'reported Total Assets. FY27E-FY30E: Cash & Cash Equivalents (row 24) is the deliberate balancing item - CHECK '
            '(row 30) = exactly 0.00 every forecast year. Aptus is NON-deposit-taking and has NEVER carried subordinated / '
            'perpetual debt - funding is Debt Securities (NCDs ~16-17%) + Borrowings-other (bank TL ~57-60% + NHB refinance '
            '~8-9% + securitisation / direct assignment ~18%). Lease liabilities (Rs 30 Cr FY26A) sit in Other Liabilities. '
            'Total Borrowings / Net Advances was only 0.66x at FY26A (CRAR ~71%) - Aptus is deeply under-levered.')

section(ws, 4, 'Liabilities & Equity')
label(ws, 5, 'Equity Share Capital (FV Rs 2)')
label(ws, 6, 'Other Equity (Reserves & Surplus)')
label(ws, 7, 'Net Worth (accounting)', bold=True)
label(ws, 9, 'Period-end Shares Outstanding (Cr, = Equity Share Capital / FV) - drives BVPS/EPS')
label(ws, 10, 'Period-end Shares Outstanding (Cr) [alias for PL link]')
label(ws, 11, 'Debt Securities (Non-Convertible Debentures)')
label(ws, 12, 'Borrowings Other than Debt Securities (bank TL + NHB refinance + securitisation/DA)')
label(ws, 13, 'Deposits (nil - non-deposit-taking)')
label(ws, 14, 'Subordinated Liabilities (nil - none ever)')
label(ws, 15, 'Total Borrowings', bold=True)
label(ws, 16, 'Other Liabilities & Provisions (trade payables + lease liab + other fin liab + tax + provisions + non-fin.)')
label(ws, 17, 'Total Liabilities & Equity', bold=True)
hist_esc = [99.61, 99.78, 99.96, 100.15]
hist_oe_ = [3239.73, 3668.14, 4216.69, 4959.89]
hist_ds  = [390.05, 289.46, 1292.29, 1350.49]
hist_bo  = [3396.01, 4895.54, 5554.55, 6523.18]
hist_dep_bs = [0.0, 0.0, 0.0, 0.0]
hist_sub = [0.0, 0.0, 0.0, 0.0]
hist_olp = [50.89, 51.70, 79.91, 113.95]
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
label(ws, 21, 'Investments (liquidity book: Govt securities + mutual funds + subsidiary elimination-adj.)')
label(ws, 22, 'Fixed Assets (PPE + Right-of-Use assets + Intangibles)')
label(ws, 23, 'Other Assets (bank bal other, other fin, current tax, DTA, other non-fin, assets held for sale)')
label(ws, 24, 'Cash & Cash Equivalents (balancing item)')
label(ws, 25, 'Total Assets', bold=True)
hist_loan = [6592.31, 8528.37, 10630.27, 11929.52]
hist_inv  = [51.47, 51.47, 52.92, 240.15]
hist_fa   = [15.27, 21.92, 34.70, 39.31]
hist_oa   = [70.45, 66.72, 222.94, 275.36]
hist_cash = [446.79, 336.13, 302.59, 563.32]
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
rep_ta = [7176.28, 9004.61, 11243.41, 13047.66]
for c, v in zip(HIST, rep_ta): put(ws, f'{c}28', v, 'formula')
for c in ALLC:
    put(ws, f'{c}27', f'={c}20+{c}21', 'formula')
    put(ws, f'{c}30', f'={c}25-{c}17', 'check', numfmt=NUMFMT0)
note(ws, 31, 'Each FY23A-26A column ties to reported Total Assets to the rupee (Data Extract Section 1). "Other Assets" '
             '(row 23) bundles bank-balances-other-than-cash, other financial assets, current-tax assets, deferred-tax '
             'assets, other non-financial assets AND assets-held-for-sale (repossessed properties: Rs 41.2 Cr FY26A). '
             '"Fixed Assets" (row 22) = PPE + Right-of-Use + Intangibles. FY25A jump in Debt Securities (Rs 289 -> 1,292 Cr) '
             'is a large NCD programme launch subscribed by mutual funds (ICICI Pru, Nippon, Axis). FY26A "Other Assets" '
             'is elevated (Rs 275 Cr) on a jump in "other financial assets" (assignment / EIS receivable timing). '
             'FY27E-30E: Cash & Cash Equivalents is the balancing plug; CHECK = 0.00 every year.')

section(ws, 33, 'Memo: Borrowing Mix (%, consolidated) - Jun-26 [Q1FY27 call] / Mar-26 [AR2026 p60]')
label(ws, 34, 'Bank Term Loans %')
label(ws, 35, 'NHB Refinance %')
label(ws, 36, 'NCD %')
label(ws, 37, 'Securitisation / Direct Assignment %')
put(ws, 'E34', 0.57, numfmt=PCTFMT); put(ws, 'E35', 0.09, numfmt=PCTFMT)
put(ws, 'E36', 0.16, numfmt=PCTFMT); put(ws, 'E37', 0.18, numfmt=PCTFMT)
put(ws, 'B34', 0.60, numfmt=PCTFMT); put(ws, 'B35', 0.08, numfmt=PCTFMT)
put(ws, 'B36', 0.14, numfmt=PCTFMT); put(ws, 'B37', 0.18, numfmt=PCTFMT)
note(ws, 38, 'Borrowing mix at Jun-26 [Q1FY27 call]: Banks 60% : Securitisation/DA 18% : NCD 14% : NHB ~8%. At Mar-26 '
             '[AR2026 p60]: Banks 57 : Securitisation/DA 18 : NCD 16 : NHB 9. Incremental cost of borrowing 8.0% (Q1FY27); '
             'fresh NHB refinance applied for Rs 500 Cr at effective ~7.9%; undrawn bank sanctions 7.9-8.1% (HFC) / '
             '8.1-8.25% (NBFC). 66% of borrowings floating (35% repo-linked, 31% MCLR-linked), 34% fixed - a +100 bps repo '
             'move is a ~6 bps NIM hit. Total liquidity Jun-26 Rs 1,933 Cr incl. Rs 1,257 Cr un-availed sanctions. The '
             'instrument cost-of-funds build (Segment Profile Section 3) works off the two-bucket Debt-Securities / '
             'Borrowings-other split on rows 11-12.')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'BSE / NSE Scrip Code')
label(ws, 42, 'FV per share (Rs)')
label(ws, 43, 'Promoter / Major Shareholder')
label(ws, 44, 'Regulator')
label(ws, 45, 'Credit Rating')
ws['E41'] = 'BSE 543335 / NSE APTUS'; ws['E41'].font = f_input()
ws['E42'] = 'Rs 2'; ws['E42'].font = f_input()
ws['E43'] = 'M. Anandan (Executive Chairman, ex-Cholamandalam) + promoter group - 23.9% (Mar-2026)'; ws['E43'].font = f_input()
ws['E44'] = 'Reserve Bank of India (NBFC-HFC; RBI HFC Directions, 2025); NHB-registered; non-deposit-taking'; ws['E44'].font = f_input()
ws['E45'] = 'ICRA AA (Stable) / CARE AA (Stable) - both upgraded from AA- in FY26'; ws['E45'].font = f_input()
note(ws, 46, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); '
             'enter a live quote for P/E, P/BV, P/ABV and dividend yield. IPO Aug-2021 (FY22). FV Rs 2 throughout the '
             'FY22-FY26 window - NO split, NO bonus. NO equity capital raised since the IPO - net-worth growth is 100% '
             'internally generated. Executive Chairman: M. Anandan; MD: P. Balaji; Exec Director & CBO: C.T. Manoharan; '
             'CFO: Sanjay Mittal. One subsidiary: Aptus Finance India Pvt Ltd (100%).')

section(ws, 48, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 49, 'Net Advances (Loans) Growth Rate (%, YoY)')
label(ws, 50, 'Total Borrowings / Net Advances Multiple (x)')
label(ws, 51, 'Face Value alias (used by rows 9-10) - do not edit here, edit B52')
label(ws, 52, 'Face Value (Rs)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Investments (% of Total Borrowings)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Growth Rate (% p.a., branch capex + ROU additions less depreciation)')
put(ws, 'B52', 2)
loan_g   = [0.22, 0.21, 0.20, 0.19]
bor_mult = [0.66, 0.68, 0.70, 0.72]
olp_pct  = [0.010, 0.010, 0.010, 0.010]
inv_pct  = [0.030, 0.030, 0.030, 0.030]
oa_pct   = [0.024, 0.024, 0.023, 0.023]
fa_g     = [0.15, 0.13, 0.12, 0.11]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}50', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 58, 'Net Advances growth 22% -> 19% (FY26A on-book +12.2% - held back by heavy direct-assignment; management '
             'guides 22-24% AUM growth for FY27 and Q1FY27 on-book grew ~20%). Borrowings/Net Advances multiple RE-LEVERS '
             'gently 0.66x -> 0.72x (FY26A 0.66x; the balance sheet is grossly under-geared - HFCs may borrow up to 12x '
             'NOF). On this path model CRAR eases only to ~61% by FY30E and RoE holds ~19-20% (roughly in line with the >20% '
             'management target, drifting down ~50-60 bps over the horizon as equity compounds at a ~75% retention rate '
             'faster than the book gears up). To sustain a clean >20% RoE needs a decisive lever-up (pulling CRAR toward '
             '~25%) or a bigger payout - raise row 50 or the DPS assumptions on the PL tab. Other Liabilities ~1.0% of '
             'Net Advances (FY26A 0.96%). Investments ~3.0% of '
             'borrowings (FY26A 3.05%). Other Assets ~2.3-2.4% of Net Advances (FY26A 2.31%). Fixed Assets +11-15%/yr '
             '(branch capex + lease ROU; 339 branches FY26A, +60-70 guided FY27). Cash & Cash Equivalents is the balancing '
             'plug (~4-5% of assets). Equity share capital & share count held flat (NO equity raise modelled).')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'YIELD & FUNDING PROFILE (Aptus reports ONE Ind AS 108 segment - consolidated)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Product & Borrower Mix (%, MD&A / investor-deck disclosure, non-GAAP MIS)')
label(ws, 5, 'Housing Loans - % of consolidated Gross Advances')
label(ws, 6, 'Non-Housing / LAP / Business Loans - % of consolidated Gross Advances')
label(ws, 7, 'Self-employed borrowers - % of customers')
label(ws, 8, 'HFC parent - % of consolidated Gross Advances')
label(ws, 9, 'NBFC subsidiary - % of consolidated Gross Advances')
label(ws, 10, 'Average LTV at origination (%)')
hl_pct  = [0.56, 0.53, 0.52, 0.50]
nh_pct  = [0.44, 0.47, 0.48, 0.50]
se_pct  = [0.80, 0.80, 0.80, 0.80]
hfc_pct = [0.79, 0.77, 0.76, 0.72]
nbf_pct = [0.21, 0.23, 0.24, 0.28]
ltv     = [0.40, 0.40, 0.40, 0.40]
for c, v in zip(HIST, hl_pct):  put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, nh_pct):  put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(HIST, se_pct):  put(ws, f'{c}7', v, numfmt=PCTFMT)
for c, v in zip(HIST, hfc_pct): put(ws, f'{c}8', v, numfmt=PCTFMT)
for c, v in zip(HIST, nbf_pct): put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(HIST, ltv):     put(ws, f'{c}10', v, numfmt=PCTFMT)
note(ws, 12, 'Aptus discloses NO Ind AS 108 segment P&L - a single business segment (AR2026 note 32/41). Consolidated '
             'loan mix Housing : Non-housing/LAP ~50 : 50 at FY26A (AR2026 p333 concentration table: Housing Rs 6,059 Cr, '
             'LAP Rs 5,995 Cr) - the LAP/non-housing half is the HFC parent LAP (~Rs 2,667 Cr) PLUS the ENTIRE NBFC '
             'subsidiary book (~Rs 3,328 Cr). ~80% of customers are self-employed / informal-income (the source of Aptus '
             'pricing power). HFC parent is ~72-79% of the consolidated book; the NBFC sub has grown faster (FY26 book '
             '+29% vs HFC +18%; Q1FY27 NBFC +24% vs HFC +20%). Origination LTV well below 50%. Because there is no segment '
             'P&L, the forecast uses a single blended yield + two-instrument cost-of-funds build (below).')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
prevloan_fy22 = 5078.75
yld = [18.1382, 17.4577, 17.4290, 17.2324, 17.00, 16.80, 16.60, 16.40]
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
note(ws, 21, 'Aptus discloses a company-wide "yield on advances" (17.2% FY26A, 17.4% FY25A [AR2026 p21]) but no product- '
             'or entity-level yield. The blended yield here is calibrated on AVERAGE NET ADVANCES (BS Loans) so yield x '
             'average book reproduces the audited Interest Income line (row 18) to ~100% by construction for FY23A-FY26A '
             '(row 19) - implied yields 18.14% / 17.46% / 17.43% / 17.23%. FY23A implied yield runs ~110 bps above the '
             'company metric because the FY23A average book is small and the model uses the net-of-EIR carrying book. '
             'FY27E-30E held 17.0% -> 16.4%: gentle compression as management "rationalises pricing of certain lending '
             'segments" (Q1FY27 call) partly offset by rising average ticket size and the AA-rating cost-of-funds relief; '
             'spread guided ~9%. This Model Interest Income (row 17) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the '
             'audited hardcode.')

section(ws, 23, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'Debt Securities (NCDs) - period-end balance (Rs Cr)')
label(ws, 25, 'Borrowings-other (bank TL + NHB + securitisation/DA) - period-end balance (Rs Cr)')
label(ws, 26, 'Total Borrowings (check, = BS row 15)', bold=True)
label(ws, 28, 'Cost of Funds - Debt Securities (NCDs) (%)')
label(ws, 29, 'Cost of Funds - Borrowings-other (%, blended bank + NHB + securitisation)')
label(ws, 30, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 32, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 33, 'Interest Expense - Borrowings-other (Rs Cr)')
label(ws, 34, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 35, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 36, 'Memo: Model / Audited ratio (%)')
prevds_fy22, prevbo_fy22 = 410.25, 2310.38
for c in ALLC:
    put(ws, f'{c}24', f'=+BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}25', f'=BS!{c}12+BS!{c}13+BS!{c}14', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'={c}24+{c}25', 'formula', numfmt=NUMFMT0, bold=True)
cof_ds = [8.70, 8.80, 8.90, 8.80, 8.60, 8.45, 8.35, 8.25]
cof_bo = [8.4503, 8.6345, 8.9975, 8.8123, 8.55, 8.40, 8.30, 8.20]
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
note(ws, 38, 'Aptus discloses a blended "cost of borrowings" (8.3% FY26A exit; 8.0% incremental Q1FY27 [AR2026 p21 / call]) '
             'but no audited per-instrument rate. NCDs are ~14-17% of borrowings; the NCD rate here is set at a plausible '
             '~8.7-8.9% and the Borrowings-other rate (row 29) is BACK-SOLVED so rate x AVERAGE(prior,current) balance '
             'reproduces the audited Finance Costs line (row 35) to ~100.0% for FY23A-FY26A (row 36) - implied blended cost '
             '8.48% / 8.65% / 8.98% / 8.81%. FY27E-30E: rates glide ~10-20 bps lower per year as the AA-rating upgrade '
             'feeds through, fresh NHB refinance is drawn at ~7.9% and the repo-cut cycle transmits; blended CoF eases '
             '~8.8% -> ~8.3%. This Total (row 34) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 40, '4. Company-Disclosed Operating Parameters (%, reference only) [AR2026 p21 / Q1FY27 call]')
label(ws, 41, 'Yield on Advances (company basis)')
label(ws, 42, 'Cost of Borrowings (company basis)')
label(ws, 43, 'Net Interest Spread (company basis)')
label(ws, 44, 'NIM to Average Assets (company basis)')
label(ws, 45, 'Opex to Assets / AUM (company basis)')
label(ws, 46, 'Credit Cost (%, company basis)')
label(ws, 47, 'Return on Assets (PAT / avg total assets, company basis)')
label(ws, 48, 'Return on Equity (PAT / avg net worth, company basis)')
co_yld = [0.170, 0.173, 0.174, 0.172]
co_cob = [0.081, 0.086, 0.087, 0.083]
co_spr = [0.089, 0.087, 0.087, 0.089]
co_nim = [0.139, 0.134, 0.130, 0.133]
co_opx = [0.0275, 0.0270, 0.0270, 0.0270]
co_ccb = [0.0068, 0.0038, 0.0028, 0.0050]
co_roa = [0.0844, 0.0800, 0.0770, 0.0790]
co_roe = [0.1634, 0.1725, 0.1880, 0.2010]
for cc, v in zip(HIST, co_yld): put(ws, f'{cc}41', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_cob): put(ws, f'{cc}42', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_spr): put(ws, f'{cc}43', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_nim): put(ws, f'{cc}44', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_opx): put(ws, f'{cc}45', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_ccb): put(ws, f'{cc}46', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roa): put(ws, f'{cc}47', v, numfmt=PCTFMT)
for cc, v in zip(HIST, co_roe): put(ws, f'{cc}48', v, numfmt=PCTFMT)
note(ws, 50, 'Source: AR2026 p21 "Financial Highlights" (6-year yield/CoB/spread/NIM) + Q1FY27 call. Spread has been '
             'remarkably STABLE across the rate cycle (8.7-9.2% FY22A-26A) - 80% self-employed customers are less '
             'rate-sensitive, giving Aptus pricing power salaried-segment lenders lack; management guides ~9% sustained. '
             'NIM to assets ~13% (guided). RoE has RISEN every year (14.5% -> 20.1% FY22A-26A) on operating leverage, '
             'falling opex/AUM and improving credit metrics until FY26 - management targets >20%. Credit cost jumped '
             'FY26A (0.28% -> 0.50%) on the NBFC book; Q1FY27 ~0.6% (HFC 0.24%, NBFC 1.4%).')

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

section(ws, 57, '6. Subsidiary Snapshot (Aptus Finance India Pvt Ltd - 100%, NBFC-ICC) [AOC-1, AR2026 p349]')
label(ws, 58, 'FY26A key figures (Rs Cr)')
ws['B58'] = ('Total assets Rs 3,793.90 Cr; net worth Rs 942.69 Cr (share capital Rs 100.80 + reserves Rs 841.89); '
             'turnover Rs 730.69 Cr; PBT Rs 371.84 Cr; PAT Rs 275.34 Cr; NIL dividend. Acquired 18-Sep-2015. Does the '
             'business-loan / LAP lending that cannot sit in the HFC under the NHB principal-business criterion. '
             '~29% of consolidated PAT, ~28% of the consolidated loan book. This is why the model is built CONSOLIDATED.')
ws['B58'].font = f_input()
ws.column_dimensions['B'].width = 46
note(ws, 60, 'Unlike the companion India Shelter (dormant sub) and Aadhar (tiny DSA arm) models, Aptus\'s subsidiary is a '
             'real operating NBFC. Consolidated is the sole modelling basis; standalone (HFC parent) is the memo block on '
             'the PL tab Section 9. Intra-group eliminations on consolidation: parent-to-sub loan (Rs 120 Cr o/s FY26A) + '
             'interest (Rs 23.2 Cr) + guarantee commission (Rs 0.8 Cr) + any sub-to-parent dividend.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}34", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}75)', 'formula')
    put(ws, f'{c}15', f'={c}77', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}76)', 'formula')
    put(ws, f'{c}18', f'={c}78*BS!{p}25', 'formula')
    put(ws, f'{c}25', f'={c}23', 'formula')
    put(ws, f'{c}31', f"={c}79*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula', bold=True)
    put(ws, f'{c}36', f'={c}23-{c}31', 'formula', bold=True)
    put(ws, f'{c}37', f'={c}36', 'formula')
    put(ws, f'{c}40', f"={c}80*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}44', f'={c}36-{c}40', 'formula', bold=True)
    put(ws, f'{c}45', f'={c}44', 'formula')
    put(ws, f'{c}49', f'={c}81*{c}44', 'formula')
    put(ws, f'{c}50', 0, 'formula')
    put(ws, f'{c}54', f'={c}44-{c}51', 'formula', bold=True)
    put(ws, f'{c}55', f'={c}54', 'formula')
    put(ws, f'{c}59', 0, 'formula')
    put(ws, f'{c}63', f'={c}82', 'formula')

###############################################################################
# BS forecast formulas
###############################################################################
ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5', 'formula')
    put(ws, f'{c}6', f'={p}6+PL!{c}54-PL!{c}64', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}49)', 'formula')
    put(ws, f'{c}15', f'={c}50*{c}20', 'formula')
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
set_title(ws, 'ASSET QUALITY & PROVISIONING - CONSOLIDATED (Rs Cr)')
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
    put(ws, f'{c}5', f'=+BS!{c}20', 'formula')
    put(ws, f'{c}8', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}9*{c}8', 'formula')
    put(ws, f'{c}11', f'={c}8-{c}10', 'formula')
    put(ws, f'{c}12', f'=IFERROR({c}11/({c}5-{c}10),"n/a")', 'formula', numfmt=PCTFMT)
gnpa = [0.01167, 0.01073, 0.01210, 0.01581, 0.0165, 0.0150, 0.0140, 0.0135]
pcr  = [0.256, 0.257, 0.257, 0.254, 0.255, 0.260, 0.265, 0.270]
for c, v in zip(ALLC, gnpa): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, pcr):  put(ws, f'{c}9', v, numfmt=PCTFMT)
nnpa = [0.0086, 0.0080, 0.0090, 0.0115]
for c, v in zip(HIST, nnpa): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}7', f'={c}12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'GNPA / NNPA are the company headline disclosure (90-dpd Stage 3 = RBI NPA), CONSOLIDATED. Company GNPA%: '
             'FY22A 1.19 -> FY23A 1.15 -> FY24A 1.07 -> FY25A 1.19 -> FY26A 1.52% [AR2026 p9]; on the AR2026 gross-carrying '
             'concentration table the own-book ratio is 1.16 / 1.06 / 1.20 / 1.57% FY23A-26A (used here off BS Loans). '
             'NNPA (Net Stage 3 / net advances) 0.80 / ~0.90 / 1.15% FY24A-26A. PCR (Stage-3 ECL / Stage-3 gross) runs a '
             'structurally LOW ~25% - every Stage 3 loan is fully secured by residential/commercial mortgage at a low '
             'origination LTV, so ECL only covers the post-realisation shortfall (do NOT "fix" this - it mirrors the India '
             'Shelter / Muthoot-gold collateral logic; contrast a bank\'s ~70% PCR). The FY26A step-up is the NBFC '
             'subsidiary (Q1FY27 credit cost: HFC 0.24% vs NBFC 1.4%). FY27E: GNPA 1.65% (Q1FY27 was 1.70% consolidated, '
             '30+ DPD 6.87% - management calls it a Jun-26 month-end timing miss that reversed in July) then eases to '
             '~1.35% by FY30E; PCR built 25.5% -> 27.0%.')

section(ws, 16, '2. Credit Cost (cross-reference to PL)')
label(ws, 17, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 18, 'Credit Cost (bps)')
for c in ALLC:
    put(ws, f'{c}17', f'=+PL!{c}42', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'={c}17*10000', 'formula', numfmt='#,##0.0')
note(ws, 20, 'Credit cost (P&L impairment / average gross advances) ran ~30-70 bps FY23A-25A then 55 bps FY26A on the NBFC '
             'book. Aptus writes off AGGRESSIVELY at 500+ DPD (~530) - credit cost is mostly write-off, not incremental '
             'provision, which is why the effective tax rate is only ~20% (write-offs are tax-deductible). FY27E-30E holds '
             '48-55 bps - Q1FY27 ran ~60 bps but management guided the full-year P&L charge to 0.5% +/- 10 bps; the model '
             'keeps it slightly conservative given the NBFC collection commentary.')

section(ws, 22, '3. Ind-AS Stage 1/2/3 Detail - CONSOLIDATED (Rs Cr; AR2026 p333-334 / AR2024 p233 - gross carrying)')
label(ws, 23, 'Stage 1 (0-30 dpd) - Gross Carrying')
label(ws, 24, 'Stage 1 - ECL Provision')
label(ws, 25, 'Stage 2 (31-90 dpd) - Gross Carrying')
label(ws, 26, 'Stage 2 - ECL Provision')
label(ws, 27, 'Stage 3 (90+ dpd) - Gross Carrying')
label(ws, 28, 'Stage 3 - ECL Provision')
label(ws, 29, 'Total on-book - Gross Carrying')
label(ws, 30, 'Total on-book - ECL Provision')
label(ws, 31, 'PCR - Stage 1 (%)')
label(ws, 32, 'PCR - Stage 2 (%)')
label(ws, 33, 'PCR - Stage 3 (%)')
label(ws, 34, 'Total ECL / Gross Carrying (%)')
stg_cols = ['B', 'C', 'D', 'E']   # FY23A FY24A FY25A FY26A
s1g = [6268.19, 8092.79, 10092.38, 11251.94]
s1p = [37.26, 37.68, 45.51, 32.66]
s2g = [317.97, 429.69, 509.78, 613.76]
s2p = [13.81, 24.46, 21.94, 44.31]
s3g = [76.94, 91.56, 128.65, 188.66]
s3p = [19.73, 23.53, 33.08, 47.88]
tg  = [6663.10, 8614.04, 10730.81, 12054.36]
tp  = [70.79, 85.67, 100.54, 124.84]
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
note(ws, 36, 'Four-year consolidated Ind-AS 109 stage table (gross carrying by DPD bucket; AR2026 p334 past-due analysis '
             'and AR2024 p233). Stage 2 (31-90 dpd) stepped UP FY26A (Rs 510 -> 614 Cr; Q1FY27 30+ DPD 6.87% vs 6.21% '
             'Mar-26) - the NBFC book. Stage 1 ECL was DRAWN DOWN (0.45% -> 0.29% of Stage 1) as repayment behaviour '
             'improved per the ECL model, while Stage 2 coverage was raised (Q1FY27 call). Stage 3 PCR a thin ~25-26% '
             'throughout - 100% mortgage-secured. Total ECL cover 1.06% -> 0.99% -> 0.94% -> 1.04% of gross. Reference '
             'detail - the forecast stage build is driven off the GNPA%/PCR rows 6/9 above, not rolled forward from here.')

section(ws, 38, '4. Movement of NPA - STANDALONE (HFC parent) memo (Rs Cr; AR2026 note 46.23 / AR2024 note 46.23)')
label(ws, 39, 'Gross NPA - opening / additions / reductions / closing (FY26A)')
label(ws, 40, 'Net NPA - closing (FY24A / FY25A / FY26A)')
label(ws, 41, 'NPA provision - closing (FY24A / FY25A / FY26A)')
ws['B39'] = '92.18  /  110.71  /  (90.37)  /  112.51'; ws['B39'].font = f_input()
ws['B40'] = '53.50  /  68.81  /  83.74'; ws['B40'].font = f_input()
ws['B41'] = '18.63  /  23.37  /  28.77'; ws['B41'].font = f_input()
ws.column_dimensions['B'].width = 46
note(ws, 43, 'Consolidated NPA movement is not separately tabulated in the source PDFs; the STANDALONE (HFC parent) '
             'movement is shown as a memo (AR2026 note 46.23, restated from Lakhs). Standalone gross NPA Rs 60.6 -> 72.1 '
             '-> 92.2 -> 112.5 Cr FY23A-26A; net-NPA-to-net-advances 0.76 / 0.78 / 0.88 / 0.96%. Standalone Stage-3 PCR '
             '~25.6% (FY26A Rs 28.77 / 112.51 Cr). NO RBI/NHB asset-classification divergence disclosed for any year; '
             'negligible restructured book; no gold / share collateral. Consolidated GNPA runs above standalone because '
             'the NBFC subsidiary book carries a higher NPA (Q1FY27: HFC ~0.9% vs consolidated 1.7%).')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - REGULATORY (HFC-parent basis; the only CRAR Aptus discloses)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (Rs Cr)')
label(ws, 5, 'Net Owned Funds / Tier I Capital')
label(ws, 6, 'Tier II Capital')
label(ws, 7, 'Total Capital', bold=True)
hist_t1 = [2956.71, 3258.38, 3600.24, 4113.26]
hist_t2 = [30.23, 26.47, 11.88, 0.00]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment (Rs Cr)')
t2_inc = [1, 1, 1, 1]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}54-PL!{c}64', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'REGULATORY (HFC-parent) capital adequacy - the ONLY CRAR Aptus discloses; the AR2026 standalone RBI note '
             '(p229) and the consolidated section (p328) carry IDENTICAL figures because RBI CRAR for an HFC is a '
             'standalone-regulatory computation. FY23A/FY24A from AR2024 note 46.2 (p107); FY25A/FY26A from AR2026 note '
             '35.1 (p229). Tier I (NOF) Rs 2,957 / 3,258 / 3,600 / 4,113 Cr FY23A-26A. Tier II is only eligible '
             'standard-asset ECL (Rs 0-30 Cr) - NO subordinated / perpetual debt ever. FY27E-30E: Tier I rolls prior + '
             'CONSOLIDATED PAT - Dividend (a MILD OVERSTATEMENT vs parent-only NOF, since ~29% of PAT is earned in the '
             'sub and does not lift parent NOF until up-streamed - flagged; immaterial at a ~71% starting CRAR). Tier II '
             'a token Rs 1 Cr/yr.')

section(ws, 13, '2. Risk Weighted Assets (Rs Cr)')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS - consolidated)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [3860.10, 4498.08, 5065.31, 5790.26]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}25', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.47, 0.48, 0.49, 0.50]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'RWA FY23A/FY24A is DERIVED (= Total capital / CRAR); FY25A/FY26A RWA is DISCLOSED (Rs 5,06,531 / 5,79,026 '
             'lakh = Rs 5,065 / 5,790 Cr, AR2026 p229). Implied RWA / consolidated Total Assets ~0.44-0.54x FY23A-26A - '
             'low because (a) affordable-housing risk weights are 35-50%, (b) the balance sheet carries a large '
             'equity-funded cash / investment cushion, and (c) the denominator here is CONSOLIDATED assets while the RWA '
             'is the HFC-parent regulatory number. FY27E-30E holds ~0.47-0.50x, drifting up as the balance sheet gently '
             're-levers.')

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
rep_crar = [0.7738, 0.7303, 0.7131, 0.7104]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (77.38 / 73.03 / 71.31 / 71.04% FY23A-26A - row 25) is the audited disclosure; the modelled '
             'roll-forward (row 23) reproduces it EXACTLY off the disclosed Tier I / Tier II / RWA. The downtrend is RWA '
             'compounding on ~20-25% book growth against ~75% earnings retention but NO equity top-up since the Aug-2021 '
             'IPO. Model CRAR keeps easing toward ~61% by FY30E as the balance sheet gently re-levers (borrowings/'
             'advances 0.66x -> 0.72x) - still ~3x the RBI 15% HFC minimum, so NO capital raise is required or modelled '
             '(management confirmed "22-24% AUM growth for FY27 without near-term equity raising", AR2026 p22 + call). '
             'CRAR ~71% = >4x the RBI minimum.')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026, consolidated) [Q1FY27 result / call]')
label(ws, 29, 'CRAR (%, approx, regulatory)')
label(ws, 30, 'Gross Debt / Equity (x)')
label(ws, 31, 'Net Worth - consolidated (Rs Cr)')
label(ws, 32, 'Total Liquidity (cash + un-availed bank sanctions, Rs Cr)')
label(ws, 33, 'Un-availed bank sanctions (Rs Cr)')
put(ws, 'B29', 0.71, numfmt=PCTFMT); put(ws, 'B30', 1.60, numfmt=XRAT)
put(ws, 'B31', 5321.0, numfmt=NUMFMT0); put(ws, 'B32', 1933.0, numfmt=NUMFMT0)
put(ws, 'B33', 1257.0, numfmt=NUMFMT0)
note(ws, 34, 'Reference only [Q1FY27 result + call]. CRAR ~71% (regulatory, HFC parent). Consolidated net worth ~Rs 5,321 '
             'Cr (FY26A Rs 5,060 Cr + Q1FY27 PAT Rs 261 Cr). Gross D/E ~1.6x - Aptus is grossly under-levered; management: '
             '"we are not leveraged ... we can wait and bring the lenders at our terms". Total liquidity Rs 1,933 Cr incl. '
             'Rs 1,257 Cr un-availed bank sanctions (HFC 7.9-8.1%, NBFC 8.1-8.25%); positive ALM across all buckets. '
             'No equity raise contemplated.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'CONSOLIDATED AUM BUILD (Rs Cr) + FRANCHISE METRICS')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Gross AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (off-book direct-assignment / securitisation pool) (Rs Cr)')
label(ws, 7, 'Gross AUM (incl. off-book assigned / securitised pool)', bold=True)
label(ws, 8, 'Average Gross AUM (Rs Cr)')
label(ws, 9, 'Gross AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 11929.52)
put(ws, 'B6', 1177.48)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.18, 0.15, 0.13, 0.12]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}20', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 11,929.52 Cr (BS Loans); the Rs 1,177 Cr "gap" reconciles to Aptus\'s '
             'disclosed consolidated Gross AUM of Rs 13,107 Cr [AR2026 p8]. The gap is the off-book direct-assignment / '
             'securitisation pool (Q1FY27: AUM Rs 13,648 - on-book Rs 12,691 = Rs 957 Cr gap; also reduced by ECL '
             'provision + unrecognised processing fees). FY27E-30E: on-book from the BS build; the off-book gap modelled '
             '+18% FY27E easing to +12% (direct assignment stays a core funding tool but its upfront margin normalises '
             '~23% -> 12-15%), so Gross AUM compounds ~21-22% - in the guided 22-24% band. Row 7 feeds the Executive '
             'Summary AUM line and the 22-24% AUM-growth guidance check.')

section(ws, 13, '2. Franchise & Volume Metrics (consolidated, as disclosed)')
label(ws, 14, 'Disbursements (Rs Cr)')
label(ws, 15, 'Disbursements Growth (%, YoY)')
label(ws, 16, 'Branch Network (nos.)')
label(ws, 17, 'Employees (nos.)')
label(ws, 18, 'Customers (nos.)')
label(ws, 19, 'Gross AUM / Branch (Rs Cr)')
disb    = [4009, 4810, 5676, 6584, 7571]
disb_g  = [None, 0.20, 0.18, 0.16, 0.15]
branch  = [339, 399, 449, 494, 534]
emp     = [3807, 4400, 5000, 5550, 6050]
custs   = [187889, 223000, 262000, 304000, 350000]
for c, v in zip(DA_ALL, disb):   put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, disb_g):
    if v is not None: put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(DA_ALL, branch): put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, emp):    put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, custs):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}19', f'={c}7/{c}16', 'formula', numfmt=NUMFMT)
note(ws, 21, 'FY26A actuals [AR2026 p8]: disbursements Rs 4,009 Cr (+11% YoY), 339 branches across 6 states + 1 UT (TN 92, '
             'AP 124, Telangana 68, Karnataka 36, Maharashtra & Odisha 19 new), 3,807 employees, ~1,87,889 customers. '
             'FY27E-30E: disbursements +20% FY27E (Q1FY27 +36% YoY, July +25%; supports the 22-24% AUM build) tapering to '
             '+15%; branch adds +60/50/45/40 per year (60-70 guided FY27, 33 already added in Q1). Aptus exited the '
             'sub-Rs 7 lakh ticket from ~Jul-2025 - a like-for-like drag on disbursement growth that washes out by FY27. '
             '1,000 connectors across 333 branches contribute ~8% of disbursement.')

section(ws, 23, '3. Memo: Annual History (consolidated, Rs Cr) [Data Extract Section 4]')
ws['B24'] = 'FY22A'; ws['C24'] = 'FY23A'; ws['D24'] = 'FY24A'; ws['E24'] = 'FY25A'; ws['F24'] = 'FY26A'
for cc in ['B24', 'C24', 'D24', 'E24', 'F24']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 25, 'Disbursements (Rs Cr)')
label(ws, 26, 'Gross AUM (Rs Cr)')
label(ws, 27, 'Branches (nos.)')
label(ws, 28, 'PAT - consolidated (Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [1641, 2395, 3127, 3604, 4009]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [5180, 6738, 8722, 10865, 13107]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [208, 231, 262, 300, 339]): put(ws, f'{cc}27', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [370.14, 503.01, 611.90, 751.25, 942.94]): put(ws, f'{cc}28', v, numfmt=NUMFMT0)
note(ws, 30, 'Gross AUM 4-yr CAGR (FY22A-26A) ~26% (Rs 5,180 -> 13,107 Cr); crossed Rs 13,000 Cr at FY26 end. PAT CAGR '
             '~26% (Rs 370 -> 943 Cr), driven by book growth + a rock-steady ~9% spread + falling opex/AUM + (until FY26) '
             'a low credit cost. FY20-FY21 AUM Rs 3,183 / 4,068 Cr; disbursements Rs 1,280 / 1,298 Cr; branches 175 / 190 '
             '(AR2024 p37).')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - APTUS (CONSOLIDATED, Rs Cr) - from the quarterly RESULT PDFs')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 quarterly RESULT PDFs (the PPT decks are image-only). Q2FY26 / Q3FY26 impairment is '
            'DERIVED (Total expenses less the four disclosed expense lines). Consolidated basis. FV Rs 2. Q3FY26 employee '
            'cost carries the one-time New-Labour-Codes gratuity plan-amendment (~Rs 5-6 Cr) inside "Employee benefits '
            'expense" - not broken out. Effective tax fell to ~20% from Q4FY26 on the aggressive-write-off tax shield.')

qd = {
 6:  ('Interest Income', [469.53, 472.71, 488.48, 513.07, 529.16]),
 7:  ('Fee & Commission Income', [13.48, 15.13, 14.89, 15.14, 16.48]),
 8:  ('Net Gain on FV Changes + Other Income', [15.56, None, None, 21.34, 16.02]),
 9:  ('Net Gain on Derecognition (DA upfront)', [43.56, None, None, 31.57, 49.00]),
 10: ('Total Income', [530.14, 553.69, 568.53, 593.12, 610.65]),
 11: ('Finance Cost', [160.43, 165.01, 162.49, 160.51, 169.68]),
 12: ('Net Total Income (NII, deck "Net Income Margin" basis)', [369.71, 388.68, 406.04, 432.61, 440.97]),
 13: ('Operating Expenses', [73.58, 76.32, 85.35, 89.12, 90.40]),
 14: ('Pre-Provisioning Operating Profit', [296.13, 312.36, 320.69, 343.49, 350.57]),
 15: ('Credit Cost (impairment)', [10.59, 18.09, 16.90, 15.93, 21.49]),
 16: ('Profit Before Tax', [285.55, 294.26, 303.78, 327.56, 329.09]),
 17: ('Tax Expense', [66.30, 67.71, 67.59, 66.61, 68.15]),
 18: ('Profit After Tax', [219.25, 226.55, 236.19, 260.95, 260.94]),
 19: ('EPS - Basic (Rs)', [4.39, 4.54, 4.72, 5.22, 5.21]),
 20: ('GNPA - consolidated (%)', [0.0149, None, None, 0.0152, 0.0170]),
 21: ('30+ DPD (%)', [None, None, None, 0.0621, 0.0687]),
 22: ('CRAR (%, regulatory)', [None, None, None, 0.7104, 0.71]),
 23: ('Gross Spread (%)', [None, None, None, 0.089, 0.090]),
 24: ('RoA (%, annualised)', [None, None, None, 0.079, 0.078]),
 25: ('RoE (%, annualised)', [None, None, None, 0.201, 0.204]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        if r in (20, 21, 22, 23, 24, 25):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT)
ws.column_dimensions['A'].width = 52
note(ws, 27, 'The quarterly shape: PAT compounded Rs 219.3 -> 260.9 Cr Q1FY26 -> Q1FY27 (+19% YoY) on ~20% NII growth and '
             'a stable ~9% spread (CoB down to 8%). Q1FY27 AUM Rs 13,648 Cr (+21% YoY), disbursements Rs 1,053 Cr (+36% '
             'YoY), 372 branches. Asset quality is the watch item - consolidated GNPA stepped 1.52% -> 1.70% and 30+ DPD '
             '6.21% -> 6.87% (Mar-26 -> Jun-26) on the NBFC book; management calls it a Jun-26 month-end timing miss that '
             'reversed in July (HFC collection efficiency ~99.5%, NBFC ~97.5%). Q2FY26/Q3FY26 rows 8-9 not split in the '
             'result PDF (shown in row 12 aggregate).')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'APTUS VALUE HOUSING FINANCE - RATIO ANALYSIS (CONSOLIDATED)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 320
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
         11: ('Net Total Income', 23), 12: ('Total Operating Expenditure', 31),
         14: ('Impairment (Net)', 40), 15: ('Profit Before Tax', 44),
         16: ('Tax', 51), 17: ('Profit After Tax (PAT)', 54)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income (incl. Direct-Assignment upfront)')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}20*10', 'formula')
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
label(ws, 70, 'NTI / Average Total Assets (%) - cf. company-quoted NIM to assets')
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
    put(ws, f'{c}73', f"=+PL!{c}33", 'formula', numfmt=PCTFMT)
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
for lab, r in [('Net Profit (Rs Mn)', 85), ('Shares in Issue (Mn, FV Rs 2)', 86), ('EPS (Rs)', 87),
               ('EPS Growth (%)', 88), ('PE (x)', 89), ('Book Value per Share (Rs)', 90), ('P/BV (x)', 91),
               ('Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', 92), ('P/ABV (x)', 93),
               ('ROAA (%) = PAT / Average Total Assets', 94), ('ROAE (%) = PAT / Average Net Worth', 95),
               ('Dividend Per Share (Rs)', 96), ('Dividend Yield (%)', 97)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}85', f'={c}17', 'formula')
    put(ws, f'{c}86', f'=+BS!{c}10*10', 'formula')
    put(ws, f'{c}87', f'=+PL!{c}69', 'formula')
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
    put(ws, f'{c}96', f'=+PL!{c}63', 'formula')
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),{c}96/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 99, 'CMP (B3) is a manual reference price (not a filed source). Enter a live quote for PE / P-BV / P-ABV / '
             'Dividend-Yield. EPS ties as-reported CONSOLIDATED basic (Rs 10.11 / 12.27 / 15.04 / 18.84 FY23A-26A - FV '
             'Rs 2, no split). Book Value per Share FY26A = Rs 101.1 (net worth Rs 5,060.04 Cr / 50.07 Cr shares). ROAE '
             'ties to the company-reported RoE (16.3% -> 20.1% FY23A-26A). Dividend yield uses the model DPS (FY26A '
             'Rs 4.50).')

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
note(ws, 114, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA of ~7.7-8.4% (FY23A-26A) is exceptional for a lender - '
              'a ~9% spread on a ~17% gross yield, a ~2.7% opex/AUM, a low (until FY26) credit cost AND (unusually) a '
              'still-grossly-under-levered balance sheet (leverage ~2.5-2.6x, D/E ~1.6x). As the book gently re-levers '
              'over the forecast (leverage ~2.6x -> ~3.0x) ROAA eases toward ~6.6% while ROAE holds ~19-20% - roughly in '
              'line with the >20% management target, drifting down ~50-60 bps as equity compounds at a ~75% retention '
              'rate faster than the book gears up. FY23A (col B) uses closing balances only (no FY22A average base here).')

section(ws, 116, 'Reference - FY27 Guidance & Strategy (Q1FY27 earnings call, 01-Aug-2026)')
label(ws, 117, 'AUM Growth')
label(ws, 118, 'Spread / NIM')
label(ws, 119, 'Operating Cost')
label(ws, 120, 'Credit Cost')
label(ws, 121, 'Distribution')
label(ws, 122, 'Capital / Profitability')
ref = {
 117: 'Medium-term guidance 22-24% AUM growth ("we are confident of delivering 22% to 24% AUM growth"). FY26A Gross AUM '
      '+21% to Rs 13,107 Cr; Q1FY27 +21% YoY to Rs 13,648 Cr. Disbursements +36% YoY Q1FY27; July +25% YoY. HFC book +20% '
      'Q1FY27, NBFC book +24%.',
 118: 'Gross spread ~9% maintained ("we expect the gross spread to remain at 9%"); NIM to assets ~13%. Yield moderation '
      '(pricing rationalisation on select ticket sizes) fully offset by lower CoB (8.0% Q1FY27 vs 8.3% FY26A exit). '
      '66% of borrowings floating; a +100 bps repo move is only a ~6 bps NIM hit.',
 119: 'Opex to AUM 2.6-2.8% (Q1FY27 2.7%; guided range held despite 33 branch adds and higher IT spend). "We have '
      'consistently delivered 2.7% opex ... we are very frugal."',
 120: 'Credit cost 0.5% +/- 10 bps for FY27 (Q1FY27 ~0.6%; HFC 0.24%, NBFC 1.4%). PCR - Stage 3 stable ~25%. Consolidated '
      'GNPA 1.70% Q1FY27, 30+ DPD 6.87% - attributed to a Jun-26 month-end timing miss in the NBFC that reversed in July. '
      'Aggressive write-off at 500+ DPD.',
 121: '60-70 branch additions in FY27 (339 -> ~400; 33 added in Q1, ~23 more in Q2, rest in Q3), incl. new states '
      'Maharashtra & Odisha. 1,000 connectors across 333 branches (~8% of disbursement). Average ticket size +>=Rs 1 lakh '
      'YoY. Evaluating NEW lending products - in the NBFC entity only (won\'t touch the HFC principal-business criterion / '
      'ROA / ROE).',
 122: 'CRAR ~71% at Q1FY27 vs 15% RBI minimum - NO near-term equity raise ("22-24% AUM growth guidance for FY27 without '
      'near-term equity raising", AR2026 p22). Gross D/E ~1.6x - "we are not leveraged". RoA ~7.8%, RoE ~20.4% Q1FY27 - '
      'management targets RoE >20%. Effective tax ~20% ("this will continue" - aggressive-write-off shield).',
}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 52
note(ws, 124, 'The FY27E-30E drivers are calibrated to this Q1FY27 call guidance plus Aptus\'s FY23A-26A ratio history. '
              'Model FY27E output (see Executive Summary): net-advances growth 22%, blended yield ~17.0%, implied spread '
              '~8.7% (model basis) / ~9% (company basis), credit cost ~55 bps, opex/AUM ~2.7%, RoA ~7.6%, RoE ~19.8%, '
              'EPS ~Rs 21.7; CRAR eases to ~67% (FY27E) and ~61% (FY30E). TWO deliberate reads: (1) model RoE ~19-20% is '
              'roughly in line with the >20% management target but drifts DOWN ~50-60 bps over the horizon - Aptus '
              'generates far more capital than it can deploy at 22-24% growth and the model only re-levers gently '
              '(borrowings/advances 0.66x -> 0.72x); to sustain a clean >20% RoE needs a decisive lever-up (CRAR toward '
              '~25%) or a much bigger payout - raise BS!row50 or the PL DPS assumptions to test. '
              '(2) The Direct-Assignment upfront gain (PL row 16) is a huge volatile swing line (Rs 16 -> 172 Cr FY25A-26A) '
              'modelled near-flat as the ~23% off-book margin normalises to 12-15% - a real PAT sensitivity. Open once in '
              'real Excel to confirm a clean recalculation before external use.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'APTUS VALUE HOUSING FINANCE - CONSOLIDATED FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built CONSOLIDATED financial model for Aptus Value Housing Finance India Ltd '
            '(NSE: APTUS / BSE: 543335; Executive Chairman & promoter M. Anandan + group 23.9%), mirroring the structure '
            'and methodology of the companion Northern Arc, Manappuram, Sundaram, Muthoot, Bajaj Finance, Cholamandalam, '
            'PNB Housing, India Shelter and Aadhar Housing models. DEVIATION FROM THE HOUSE STANDALONE DEFAULT: Aptus is '
            '"one company, two businesses" - the listed NBFC-HFC parent PLUS its 100% NBFC subsidiary Aptus Finance India '
            'Pvt Ltd (business loans / LAP), ~29% of consolidated PAT and ~28% of the loan book, and ALL company guidance '
            'is consolidated - so the model is built CONSOLIDATED-primary with standalone as a memo. Built from the '
            'FY2022-FY2026 Annual Reports (consolidated + standalone Ind-AS + RBI/NHB notes), the Q1FY26-Q1FY27 quarterly '
            'RESULT PDFs (the PPT decks are image-only) and the Q1FY27 earnings-call transcript - all local source PDFs. '
            'See APTUS_Financial_Data_Extract.md for full sourcing. Aptus reports in Rs LAKHS; every tab here is Rs Crore '
            '(Ratios tab: Rs Million) after a /100 restatement. FY27E-30E drivers calibrated to the Q1FY27-call FY27 '
            'guidance + FY23A-26A ratio history.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q1FY27 call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 52
guid = {
 7:  ('Business', 'Chennai-based affordable NBFC-HFC (incorporated 2009, IPO Aug-2021) serving self-employed, low-income, '
      'first-time homebuyers in semi-urban / rural south India. "One company, two businesses": the HFC parent (home loans '
      '+ quasi-home / LAP) + 100% NBFC subsidiary Aptus Finance India (business loans / LAP - ~28% of the consolidated '
      'book). 339 branches across 6 states + 1 UT (TN / AP / Telangana / Karnataka + new Maharashtra & Odisha). ~80% of '
      'customers self-employed; consolidated book ~50% housing / ~50% non-housing; origination LTV <50%.'),
 8:  ('Credit Rating', 'ICRA AA (Stable) and CARE AA (Stable) - BOTH upgraded from AA- in FY26 (a historic milestone). '
      'The upgrade cut the incremental cost of borrowing and flowed straight into spread.'),
 9:  ('AUM', 'Consolidated Gross AUM Rs 13,107 Cr FY26A (+21% YoY; incl. ~Rs 1,177 Cr off-book assigned / securitised '
      'pool); on-book net advances Rs 11,929.52 Cr. FY22A-26A AUM CAGR ~26%. Q1FY27 AUM Rs 13,648 Cr (+21% YoY). '
      'Management guides 22-24% medium-term AUM growth.'),
 10: ('Q1FY27 momentum', 'PAT Rs 261 Cr (+19% YoY); AUM Rs 13,648 Cr (+21% YoY); disbursements Rs 1,053 Cr (+36% YoY; '
      'July +25%); 372 branches (+33 in Q1); gross spread 9%; CoB 8%; NIM 13%; opex/AUM 2.7%; RoA 7.8%; RoE 20.4%. '
      'Consolidated GNPA 1.70% (Mar-26 1.52%); 30+ DPD 6.87% (Mar-26 6.21%) - a Jun-26 NBFC month-end timing miss that '
      'reversed in July (HFC collection efficiency ~99.5%, NBFC ~97.5%).'),
 11: ('Asset Quality', 'Consolidated GNPA 1.52% FY26A (1.19% FY25A; 1.07% FY24A); NNPA 1.15% FY26A. PCR - Stage 3 ~25% '
      '(low BY DESIGN - 100% residential/commercial-mortgage-secured, low origination LTV). The FY26 uptick is the NBFC '
      'sub (Q1FY27 credit cost HFC 0.24% vs NBFC 1.4%). Aggressive write-off at 500+ DPD; NO RBI/NHB divergence; no '
      'restructured book; no gold / share collateral.'),
 12: ('Profitability (FY26A)', 'Consolidated PAT Rs 942.94 Cr (+26% YoY; standalone Rs 692.87 Cr + sub Rs 275.34 Cr - '
      'eliminations); deck "Net Income Margin" Rs 1,597 Cr; PPOP Rs 1,211 Cr; RoA 7.9%; RoE 20.1%; opex/AUM ~2.7%. '
      'Gross spread 8.9% - stable across the rate cycle (8.7-9.2% FY22A-26A) on 80% self-employed pricing power. '
      'RoE has RISEN every year (14.5% -> 20.1% FY22A-26A).'),
 13: ('Capital', 'Regulatory CRAR (HFC parent) 71.04% Mar-26 (Tier I 71.04%) vs 15% RBI minimum - >4x. Down from 77.4% '
      'FY23A as RWA compounds on ~20-25% growth against ~75% retention but NO equity raise since the Aug-2021 IPO. '
      'Gross D/E ~1.6x - Aptus is grossly under-levered. NO raise contemplated - CRAR still ~61% at FY30E on this model '
      'even after gentle re-levering.'),
 14: ('Dividend', 'DPS Rs 0 / 2.00 / 4.00 / 4.50 / 4.50 FY22A-26A (FY26 = two interim dividends, no final). Payout on '
      'CONSOLIDATED PAT ~24-33%. NHB Act s.29C requires >=20% of net profit to Special Reserve before any dividend. '
      'Modelled DPS Rs 5.00 -> 6.50 (payout ~26-30%). Aptus generates far more capital than it can deploy.'),
 15: ('Group / Promoter', 'Executive Chairman & founder M. Anandan (ex-Cholamandalam) + promoter group hold 23.9% '
      '(Mar-2026). One 100% subsidiary: Aptus Finance India Pvt Ltd (NBFC-ICC, acquired 18-Sep-2015; FY26 PAT Rs 275 Cr, '
      'net worth Rs 943 Cr). Management will disclose HFC and NBFC separately in the investor deck "from September 2026".'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Net Total Income (Rs Cr)', 'PL', 23), 20: ('PPOP (Rs Cr)', 'PL', 36),
          21: ('PAT (Rs Cr)', 'PL', 54),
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
label(ws, 29, 'Gross Stage 3 / GNPA (%)')
label(ws, 30, 'CRAR (%, regulatory)')
label(ws, 31, 'EPS (Rs)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [6738, 8722, 10865]):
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
 35: ('Segment Profile', 'Aptus reports ONE Ind AS 108 segment - product/entity mix memo, blended-yield build and '
      'two-instrument cost-of-funds build (the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E), '
      'company operating-parameter table, subsidiary (Aptus Finance India) snapshot.'),
 36: ('PL', 'Full CONSOLIDATED Ind-AS P&L, FY23A-26A audited (every line hardcoded; computed-vs-reported memo rows) + '
      'FY27E-30E forecast. No exceptional items. Dividend block. Per-share block. Section 9 = STANDALONE (HFC parent) '
      'vs consolidated memo.'),
 37: ('BS', 'CONSOLIDATED balance sheet with Cash & Cash Equivalents as the balancing item (CHECK = 0.00 every forecast '
      'year) + borrowing-mix / market-reference memos. Ties line-for-line to reported Total Assets.'),
 38: ('Disbursement-AUM', 'Consolidated Gross AUM build (on-book + off-book assigned/securitised gap), franchise & '
      'volume metrics, annual history. Feeds the 22-24%-AUM-growth guidance check.'),
 39: ('Quarterly', 'Q1FY26-Q1FY27 consolidated quarterly trend, from the quarterly RESULT PDFs (PPT decks are '
      'image-only).'),
 40: ('Asset Quality', 'Consolidated GNPA/NNPA/PCR build off BS Loans; full FY23A-26A consolidated Ind-AS Stage 1/2/3 '
      'table; standalone NPA-movement memo.'),
 41: ('Capital Adequacy', 'REGULATORY (HFC-parent) Tier I / Tier II / RWA / CRAR roll-forward - the only CRAR Aptus '
      'discloses. RWA derived FY23A/FY24A, disclosed FY25A/FY26A. Model reproduces the reported CRAR; forecast Tier I = '
      'prior + consolidated PAT - Dividend (mild overstatement, flagged).'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited CONSOLIDATED actuals (every P&L '
             'line, restated from Rs Lakhs); every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 '
             'for all forecast years. Every FY27E-FY30E driver is calibrated to the explicit Q1FY27 FY27 guidance '
             '(22-24% AUM growth, gross spread ~9%, NIM ~13%, opex/AUM 2.6-2.8%, credit cost 0.5% +/- 10 bps, RoE >20%, '
             '60-70 branch adds, effective tax ~20%) and Aptus\'s own FY23A-26A ratio history. KEY JUDGEMENT FLAGS: '
             '(1) CONSOLIDATED basis (deviation from the house standalone default) - the NBFC subsidiary is ~29% of PAT '
             'and cannot be relegated to a memo; standalone is Section 9 of the PL tab. (2) The balance sheet is GENTLY '
             're-levered in the forecast (borrowings/advances 0.66x -> 0.72x, leverage ~2.6x -> ~3.0x) - a modelling '
             'judgement; even so model RoE holds ~19-20% (roughly in line with the >20% target) but drifts DOWN ~50-60 bps '
             'and model CRAR only eases to ~61% by FY30E, because Aptus generates far more capital than it can deploy at '
             '22-24% growth. To sustain a clean >20% RoE needs a decisive lever-up (CRAR toward ~25%) or a bigger payout - '
             'raise BS!row50 or the PL DPS assumptions. (3) Credit cost - Q1FY27 ran '
             '~60 bps on NBFC seasonal stress; the model holds 48-55 bps. A worse NBFC outturn hits FY27E-28E PAT. '
             '(4) The Direct-Assignment upfront gain (PL row 16) is a HUGE volatile swing line (Rs 0 -> 16 -> 172 Cr '
             'FY24A-26A) modelled near-flat as its ~23% off-book margin normalises to 12-15% (guided) - a real PAT swing '
             'factor. (5) Capital adequacy is REGULATORY (HFC-parent) basis - the only CRAR Aptus discloses; the forecast '
             'rolls Tier I with CONSOLIDATED PAT, a mild overstatement (flagged, immaterial at ~71% CRAR). (6) FY20A-FY22A '
             'operational history (branches, AUM) is from AR2024 charts and is approximate. Open once in real Excel to '
             'confirm a clean recalculation before external use.')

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
