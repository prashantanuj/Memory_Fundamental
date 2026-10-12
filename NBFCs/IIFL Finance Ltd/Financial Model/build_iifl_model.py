# -*- coding: utf-8 -*-
"""
Builds "IIFL Finance - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc Capital,
Manappuram Finance, Sundaram Finance, Muthoot Finance and Mahindra & Mahindra
Financial Services models (9 tabs: Executive Summary, Ratios, Segment Profile,
PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy), adapted
to IIFL Finance Ltd's actual STANDALONE disclosure set - a gold-loan-dominated
NBFC (~91-93% gold by AUM) with a small secured-MSME/LAP book, a run-off
digital/personal book and legacy CRE / capital-market lines.

Primary basis = STANDALONE (per the model owner's instruction - strict
house-pattern consistency). The two large lending subsidiaries - IIFL Home
Finance Ltd (~98.7%) and IIFL Samasta Finance Ltd (microfinance, ~99%) - and
the consolidated group are MEMO ONLY (full 3-entity + product-vertical build on
the Segment Profile / Disbursement-AUM tabs).

THE standalone story = the RBI gold-loan embargo (04-Mar-2024 to 19-Sep-2024):
gold AUM collapsed then rebuilt; FY25A was a reported LOSS (incl. a Rs 586.50 Cr
one-off Security-Receipts provision).

Real data: IIFL_Financial_Data_Extract.md (this folder). All figures are native
Rs Crore.  FY23A-FY26A audited standalone Ind-AS + FY27E-FY30E forecast.
Rs Crore on every tab EXCEPT 'Ratios' which is Rs Million (= Cr x 10).

The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP
typed into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "IIFL Finance - Financial Model.xlsx"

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
note(ws, 2, 'IIFL Finance Ltd STANDALONE audited Ind-AS (reports natively in Rs Crore). Line SEQUENCE follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT pre-exceptional -> Exceptional -> PBT -> Tax -> PAT). FY23A-FY26A hardcoded audited actuals [AR24 p.279 (report p.257) for FY23/FY24; AR26 p.245 (report p.309) for FY25/FY26]; FY27E-FY30E every sub-line individually driven. NON-INTEREST & OTHER INCOME here bundles: Fees & commission income + Net gain/(loss) on derecognition of financial instruments (the INTEREST STRIP on loan assignment - highly volatile & embargo-sensitive: FY23A +348.06 / FY24A -166.77 / FY25A -379.12 / FY26A +735.41) + Net gain/(loss) on fair value changes (FY23A +91.82 / FY24A -226.16 / FY25A +126.70 / FY26A -20.25) + Dividend income from subsidiaries (Rs 121.98 Cr FY26A) + Other income. EXCEPTIONAL ITEM: FY25A only, Rs (586.50) Cr = a 100% provision on Security Receipts held via an ARC (originating from AIF investments restructured to comply with the RBI 19-Dec-2023 AIF circular) [AR26 Note 35 p.364]. THE standalone context is the RBI gold-loan embargo 04-Mar-2024 -> 19-Sep-2024 [AR24 Note 42 p.327]: gold AUM Rs 24,693 Cr (Q4FY24) -> Rs 10,797 Cr (Q2FY25) -> Rs 52,581 Cr (FY26A); FY25A was a reported loss.')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs (incl. lease-liability interest & other borrowing cost)')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees & Commission Income')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain / (Loss) on Derecognition (assignment interest strip)')
label(ws, 16, 'Assignment-Strip Growth (%, YoY) - drives row 15')
label(ws, 17, 'Net Gain / (Loss) on Fair Value Changes (net)')
label(ws, 18, 'Net FV Changes Growth (%, YoY) - drives row 17')
label(ws, 19, 'Dividend Income (from subsidiaries)')
label(ws, 20, 'Dividend Income Growth (%, YoY) - drives row 19')
label(ws, 21, 'Other Income (misc.)')
label(ws, 22, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 21')
label(ws, 23, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 24, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 26, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 27, 'Net Revenue Growth (%, YoY)')

section(ws, 29, '3. Operating Expenses')
label(ws, 30, 'Employee Benefits Expense')
label(ws, 31, 'Other Expenses (admin, IT, branch, valuation, collection, marketing)')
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
label(ws, 47, 'Exceptional Items (FY25A: Security-Receipts 100% provision)')
label(ws, 48, 'Profit Before Tax (PBT)', bold=True)
label(ws, 49, 'PBT Growth (%, YoY)')

section(ws, 51, 'Tax')
label(ws, 52, 'Current Tax')
label(ws, 53, 'Deferred Tax')
label(ws, 54, 'Current Tax - earlier years')
label(ws, 55, 'Total Tax Expense', bold=True)
label(ws, 56, 'Effective Tax Rate (%)')

label(ws, 58, 'Profit After Tax (PAT)', bold=True)
label(ws, 59, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr, audited) ----
hist_ii    = [3468.42, 4348.34, 3777.80, 6438.86]
hist_fc    = [1455.96, 1717.21, 1848.72, 3273.29]
hist_fee   = [62.73, 124.07, 159.48, 151.69]
hist_derec = [348.06, -166.77, -379.12, 735.41]
hist_fv    = [91.82, -226.16, 126.70, -20.25]
hist_div   = [87.58, 132.02, 2.19, 121.98]
hist_oth   = [30.08, 45.00, 13.99, 19.17]
hist_emp   = [672.38, 723.29, 759.73, 1076.06]
hist_oe    = [507.33, 572.41, 463.38, 722.69]
hist_dep   = [124.77, 134.90, 136.98, 163.14]
hist_imp   = [285.53, 378.71, 456.50, 705.59]
hist_exc   = [0.0, 0.0, -586.50, 0.0]
hist_ct    = [117.53, 188.91, 77.39, 243.28]
hist_dt    = [119.70, -41.45, -218.59, 105.89]
hist_pt    = [0.0, -2.26, 0.0, 3.40]
for c, v in zip(HIST, hist_ii):    put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):    put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee):   put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_derec): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_fv):    put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_div):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_oth):   put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_emp):   put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_oe):    put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_dep):   put(ws, f'{c}32', v)
for c, v in zip(HIST, hist_imp):   put(ws, f'{c}41', v)
for c, v in zip(HIST, hist_exc):   put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_ct):    put(ws, f'{c}52', v)
for c, v in zip(HIST, hist_dt):    put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_pt):    put(ws, f'{c}54', v)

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
    put(ws, f'{c}36', f'=IFERROR({c}33/AVERAGE(BS!{p}21,BS!{c}21),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}56', f'=IFERROR({c}55/{c}48,"n/m")', 'formula', numfmt=PCTFMT)

for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/{p}19-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 61, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield and instrument cost-of-funds builds (Sections 2 & 3 there) - the LIVE drivers. Rows 14/16/18/20/22 (cols C-E) show the historical IMPLIED rate as a computed OUTPUT (col B blank - no FY22A base in this model). NO exceptional items are forecast. Effective tax rate FY26A 23.41% (dividend + s.80JJAA shields; FY25A n/m - loss) - forecast held at 25.0% (~ the 25.17% statutory rate). ASSIGNMENT-STRIP income (row 15) is deliberately modelled at a modest +growth off the elevated FY26A base (Rs 735 Cr, as gold assignment resumed post-embargo) - a key swing factor; a sharp gold-price move or a fresh regulatory restriction on assignment would break it.')

section(ws, 63, 'Memo: Audited Gross Totals')
label(ws, 64, 'Total Revenue from Operations (memo, audited Ind-AS)')
label(ws, 65, 'Total Income (memo, audited Ind-AS)')
hist_trevops = [4058.61, 4604.43, 4066.17, 7447.94]
hist_totinc  = [4088.69, 4649.43, 4080.16, 7467.11]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}64', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}65', v)
for c in FCST:
    put(ws, f'{c}64', f'={c}5+{c}13+{c}15+{c}17+{c}19', 'formula')
    put(ws, f'{c}65', f'={c}64+{c}21', 'formula')
note(ws, 66, 'Rows 64/65 are the audited Ind-AS "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). For FY27E-30E they are rebuilt from the driven sub-lines. The Ratios tab uses row 65 (= Interest Income + all Non-Interest & Other Income).')

section(ws, 68, 'Dividend Data (FY2023A-26A audited)')
label(ws, 69, 'Dividend per Share (Rs, on Rs 2 FV)')
label(ws, 70, 'Dividend Rate (%, of face value)')
label(ws, 71, 'Equity Dividend for the Year - declared (Rs Cr) = DPS x period-end shares')
label(ws, 72, 'Payout Ratio (%, of PAT)')
hist_dps = [4.00, 4.00, 0.00, 4.00]
for c, v in zip(HIST, hist_dps): put(ws, f'{c}69', v)
dps_fcst = [4.00, 4.50, 5.00, 5.50]
for c, v in zip(FCST, dps_fcst): put(ws, f'{c}69', v)
for c in ALLC:
    put(ws, f'{c}70', f'={c}69/2', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}71', f'={c}69*BS!{c}7', 'formula')
    put(ws, f'{c}72', f'=IFERROR({c}71/{c}58,"n/m")', 'formula', numfmt=PCTFMT)
note(ws, 73, 'Dividend per share on Rs 2 FV: FY23A Rs 4.00 / FY24A Rs 4.00 (interim, treated as final) / FY25A Rs NIL (loss year) / FY26A Rs 4.00 [AR26 Note 25(iii) p.354; AR24 Note 26(iii) p.296]. FY27E-30E modelled with a modest step-up (Rs 4.00 -> Rs 5.50) as PAT recovers - ~13-18% payout, in line with IIFL\'s historically low payout.')

section(ws, 75, 'Per-Share Data (linked from BS)')
label(ws, 76, 'Shares Outstanding - period-end (Cr, Rs 2 FV)')
label(ws, 77, 'Weighted-Avg Shares for EPS (Cr) - reported')
label(ws, 78, 'EPS on Weighted-Avg Shares (Rs) - reported basis')
label(ws, 79, 'EPS on Period-End Shares (Rs) - model convention')
hist_wavg = [37.9599, 38.0800, 41.7786, 42.5054]
for c, v in zip(HIST, hist_wavg): put(ws, f'{c}77', v)
for c in FCST:
    put(ws, f'{c}77', f'=BS!{c}7', 'formula')
for c in ALLC:
    put(ws, f'{c}76', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}78', f'={c}58/{c}77', 'formula')
    put(ws, f'{c}79', f'={c}58/{c}76', 'formula')
note(ws, 80, 'Reported basic EPS FY23A-26A: Rs 21.20 / 15.35 / (9.80) / 27.14 [AR26 Note 37 p.365; AR24 Note 37]. Row 78 (PAT / weighted-avg shares) reproduces the reported figure (FY23A/FY24A weighted-avg approximated from the reported EPS and PAT). Row 79 (PAT / period-end shares) is the model convention used elsewhere. The FY25 rights issue (4,23,94,270 shares at Rs 300, Rs 1,271.83 Cr, allotted 17-May-2024) lifted the count 38.15 Cr -> 42.45 Cr; FY26 change is ESOP only. FY27E-30E: no further issuance modelled (a PROPOSED equity raise is a flagged upside - see Capital Adequacy).')

section(ws, 82, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 83, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 84, 'Depreciation / Amortisation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 85, 'Total Opex Envelope = Employee+Other+Dep (%, of PRIOR-period Total Assets)')
label(ws, 86, 'Credit Cost / Impairment (%, of Average Gross Advances)')
label(ws, 87, 'Effective Tax Rate (%, of PBT)')
label(ws, 88, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 89, 'Assignment-Strip Income Growth (%, YoY)')
label(ws, 90, 'Net FV Changes (Rs Cr, absolute - modelled flat ~0)')
label(ws, 91, 'Dividend Income Growth (%, YoY)')
label(ws, 92, 'Other Income (%, of PRIOR-period Total Assets)')
emp_rate  = [0.0230, 0.0220, 0.0210, 0.0205]
dep_rate  = [0.125, 0.120, 0.115, 0.110]
env_rate  = [0.0430, 0.0410, 0.0395, 0.0385]
cc_rate   = [0.0160, 0.0140, 0.0130, 0.0120]
tax_rate  = [0.2500, 0.2500, 0.2500, 0.2500]
fee_g     = [0.12, 0.12, 0.11, 0.10]
strip_g   = [0.10, 0.10, 0.08, 0.08]
fv_abs    = [0.0, 0.0, 0.0, 0.0]
div_g     = [0.00, 0.03, 0.03, 0.03]
oth_r     = [0.0005, 0.0005, 0.0005, 0.0005]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, env_rate): put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}87', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g):    put(ws, f'{c}88', v, numfmt=PCTFMT)
for c, v in zip(FCST, strip_g):  put(ws, f'{c}89', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_abs):   put(ws, f'{c}90', v)
for c, v in zip(FCST, div_g):    put(ws, f'{c}91', v, numfmt=PCTFMT)
for c, v in zip(FCST, oth_r):    put(ws, f'{c}92', v, numfmt=PCTFMT)
note(ws, 94, 'All FY27E-30E drivers are MODELLED, calibrated to IIFL standalone\'s own FY23A-26A ratio history plus the Q1FY27 earnings call (22-Jul-2026). (1) Opex envelope 4.30% -> 3.85% of prior assets: standalone opex/avg-AUM was ~5% FY26A, management guides ~3.3-3.4% (consol) easing on AI operating leverage + gold scale, partly offset by 500 new branches - modelled easing but staying above the consol figure (standalone is a branch-heavy gold operation). (2) Credit cost 1.6% -> 1.2% of average gross advances: FY26A ~1.9% of on-book EAD; consol guidance 1.5-1.7% (FY27) falling to 1.0-1.2% (FY28-29) as the micro-LAP problem book (in HFC, not standalone) is worked down; gold is fully collateralised so standalone credit cost is structurally low; the digital/PL run-off removes the tail. (3) Tax 25.0%. (4) Assignment-strip income +8-10%/yr off the elevated Rs 735 Cr FY26A base - a KEY swing factor (was Rs -379 Cr in FY25A during the embargo). (5) Net FV changes modelled at ~0 (it has been small and two-signed). (6) Dividend income from subsidiaries held ~flat at the Rs 122 Cr FY26A level (lumpy upstreaming).')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'IIFL Finance Ltd STANDALONE audited Ind-AS, summarised to model lines. FY23A-FY26A hardcoded [AR24 p.278 (report p.256) for FY23/FY24; AR26 p.244 (report p.308) for FY25/FY26]; each historical column ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 24) = exactly 0.00 every forecast year. IIFL Finance is NOT a deposit-taking NBFC - all funding is wholesale Borrowings (Debt Securities + Bank/FI Borrowings + Subordinated Liabilities incl. the Rs 600 Cr FY26 Perpetual Debt). "Other Liabilities & Provisions" = Total Liabilities minus Total Debt (bundles the lease liability, trade & other payables, the large "payable on account of assignment/securitisation" line (Rs 2,466 Cr Mar-26), other financial liabilities, current-tax liability, provisions and other non-financial liabilities). "Fixed Assets" folds in Investment Property (Rs 868.70 Cr Mar-26 - a Mumbai office building bought FY25 for Rs 575 Cr). "Loans" is the audited on-book net carrying amount (amortised cost + FVTOCI); the group also runs a large OFF-book book (assignment + co-lending) shown on the Disbursement-AUM tab.')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital (FV Rs 2)')
label(ws, 7, 'Shares Outstanding (Cr, Rs 2 FV)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Bank/FI Borrowings + Subordinated Liabilities)')
label(ws, 12, 'Other Liabilities & Provisions (incl. lease liability & assignment payable)')
label(ws, 13, 'Total Liabilities & Equity', bold=True)
hist_esc  = [76.09, 76.31, 84.90, 85.06]
hist_sh   = [38.0430, 38.1548, 42.4517, 42.5290]
hist_oeq  = [5038.82, 5519.60, 6422.20, 7475.65]
hist_bor  = [17380.49, 20010.90, 24524.16, 38740.00]
hist_othl = [1588.42, 1981.32, 1083.28, 3333.50]
for c, v in zip(HIST, hist_esc):  put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh):   put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oeq):  put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_bor):  put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_othl): put(ws, f'{c}12', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}9+{c}11+{c}12', 'formula', bold=True)

section(ws, 15, 'Assets')
label(ws, 16, 'Loans (Net Advances, on-book)')
label(ws, 17, 'Investments (subsidiaries at cost + treasury/liquidity book)')
label(ws, 18, 'Fixed Assets (PP&E + CWIP + ROU + Investment Property + Intangibles)')
label(ws, 19, 'Other Assets (deriv. + receivables + other fin. + current/deferred-tax + other non-fin.)')
label(ws, 20, 'Cash & Bank Balances (balancing item)')
label(ws, 21, 'Total Assets', bold=True)
hist_loan = [14685.83, 18426.84, 22866.99, 38135.72]
hist_inv  = [3779.69, 5156.58, 5457.57, 5844.41]
hist_fa   = [800.07, 846.15, 1366.55, 1391.69]
hist_oa   = [1647.29, 1328.06, 1062.82, 2339.41]
hist_cash = [3170.94, 1830.50, 1360.61, 1922.98]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_inv):  put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fa):   put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_oa):   put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}20', v)
for c in ALLC:
    put(ws, f'{c}21', f'=SUM({c}16:{c}20)', 'formula', bold=True)
label(ws, 22, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 23, 'Total Debt (Rs Cr) = Borrowings')
label(ws, 24, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}16+{c}17', 'formula')
    put(ws, f'{c}23', f'={c}11', 'formula')
    put(ws, f'{c}24', f'={c}21-{c}13', 'check', numfmt=NUMFMT0)
note(ws, 25, 'Summary lines aggregate the audited sub-items. Borrowings (row 11) = Debt securities (NCDs) + Borrowings other than debt securities (bank term loans + refinance + securitisation-associated liability + ECB / foreign-currency bonds incl. the FY27 US$500 mn social bond) + Subordinated liabilities (incl. the Rs 600 Cr 9.90% Perpetual Debt raised FY26). Each FY23A-26A column ties to reported Total Assets to the rupee (CHECK = 0.00). FY27E-30E: Cash & Bank is the balancing plug and stays ~3-5% of assets across the forecast.')

section(ws, 27, 'Memo: Funding Mix by Instrument (%, of Borrowings) - FY26A (Mar-26)')
label(ws, 28, 'NCDs / Debentures %')
label(ws, 29, 'Bank Term Loans %')
label(ws, 30, 'Securitisation-associated / Refinance %')
label(ws, 31, 'Foreign-Currency Borrowings ($ bond + ECB) %')
label(ws, 32, 'Subordinated + Perpetual Debt %')
put(ws, 'E28', 0.40, numfmt=PCTFMT); put(ws, 'E29', 0.29, numfmt=PCTFMT)
put(ws, 'E30', 0.12, numfmt=PCTFMT); put(ws, 'E31', 0.09, numfmt=PCTFMT)
put(ws, 'E32', 0.10, numfmt=PCTFMT)
note(ws, 33, 'Approx Mar-26 standalone funding split [Q1FY27 PPT p.25 "Borrowing mix"; AR26 BS Note 19-21]: Debentures ~40%, Term Loans ~29%, Securitisation & others ~21% (split here ~12% securitisation-associated / ~9% foreign-currency), Sub + Perpetual ~10%. A per-year instrument split is not in the local sources - held at the FY26A mix on the Segment Profile tab (the live Finance-Cost driver).')

section(ws, 35, 'Memo: Credit Ratings (Q1FY27)')
label(ws, 36, 'Domestic Long-Term')
label(ws, 37, 'International')
ws['E36'] = 'CRISIL AA/Stable ; ICRA AA/Stable ; CARE AA/Stable (long-term NCD / bank facilities)'
ws['E37'] = "Moody's Ba3 issuer / (P)Ba3 GMTN - assigned Q1FY27, outlook Stable"
for r in (36, 37): ws[f'E{r}'].font = f_input()
note(ws, 38, 'Domestic long-term ratings around "AA" (the gold-loan embargo drove a temporary CRISIL / ICRA downgrade watch in FY24, since restored to Stable). Moody\'s assigned a maiden Ba3 issuer rating (stable) in Q1FY27 alongside the US$500 mn social-bond issuance. FIH Mauritius (Fairfax) holds ~15.2%; promoter (Nirmal Jain family) ~24.9%.')

section(ws, 40, 'Memo: Market Reference')
label(ws, 41, 'CMP (Rs)')
label(ws, 42, 'BSE / NSE Scrip Code')
put(ws, 'E41', 'n/a - not in filings (enter in Ratios!B3)', numfmt='General'); ws['E41'].font = f_input()
ws['E42'] = 'BSE 532636 / NSE IIFL'; ws['E42'].font = f_input()
note(ws, 43, 'No CMP is carried in any source filing. The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV, dividend yield.')

section(ws, 45, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 46, 'Net Advances Growth Rate (%, YoY)')
label(ws, 47, 'Total Debt (Borrowings) / Net Advances Multiple (x)')
label(ws, 48, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 49, 'Investments (% of Total Debt)')
label(ws, 50, 'Other Assets (% of Net Advances)')
label(ws, 51, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 53, 'Face Value (Rs)')
put(ws, 'B53', 2)
loan_g   = [0.22, 0.18, 0.16, 0.15]
debt_mlt = [1.02, 1.03, 1.04, 1.05]
othl_pct = [0.075, 0.072, 0.070, 0.068]
inv_pct  = [0.14, 0.13, 0.12, 0.12]
oa_pct   = [0.060, 0.058, 0.056, 0.055]
fa_g     = [0.08, 0.08, 0.07, 0.07]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}46', v, numfmt=PCTFMT)
for c, v in zip(FCST, debt_mlt): put(ws, f'{c}47', v, numfmt=XRAT)
for c, v in zip(FCST, othl_pct): put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}51', v, numfmt=PCTFMT)
note(ws, 55, 'Net Advances growth: FY26A on-book Loans +67% (embargo-recovery base effect; standalone AUM +109%). Q1FY27 standalone AUM +10% QoQ. Consol guidance ~25% FY27 then ~20% CAGR (FY28-29). Modelled 22% (FY27E) tapering to 15% as the base normalises and CAPITAL binds (no raise modelled). Total-Debt / Net-Advances multiple ~1.02-1.05x (FY26A 1.02x - IIFL funds a large share of growth OFF balance sheet via assignment / co-lending, so on-book debt tracks on-book loans closely); implied D/E rises from 5.1x (FY26A) toward ~5.7x. Investments ~12-14% of debt (subsidiary stakes at cost ~Rs 2,160 Cr + liquidity book). Other Liabilities / Other Assets anchored to recent ratios of Net Advances. Fixed Assets +7-8%/yr capex net of depreciation. Cash & Bank is the balancing plug and stays ~3-5% of assets.')

for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$53', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}58-PL!{c}71', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}46)', 'formula')
    put(ws, f'{c}11', f'={c}47*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}48*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}49*{c}11', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}51)-PL!{c}32', 'formula')
    put(ws, f'{c}19', f'={c}50*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'LENDING-BOOK YIELD & FUNDING PROFILE + 3-ENTITY GROUP BUILD (IIFL reports ONE reportable segment - "financing/loans" - under Ind AS 108; product & entity detail is company MIS / investor deck)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Standalone AUM Composition by Product (company MIS / investor deck, % of standalone AUM)')
label(ws, 5, 'Gold Loans %')
label(ws, 6, 'MSME (Secured LAP + Unsecured + Supply-Chain) %')
label(ws, 7, 'Personal / Digital Loans (run-off, discontinued) %')
label(ws, 8, 'Commercial Real Estate (run-off) %')
label(ws, 9, 'Capital Market %')
seg = {
 5: [0.811, 0.798, 0.764, 0.913],
 6: [0.060, 0.125, 0.199, 0.077],
 7: [0.039, 0.030, 0.009, 0.001],
 8: [0.074, 0.036, 0.006, 0.003],
 9: [0.017, 0.011, 0.022, 0.007],
}
for r, vals in seg.items():
    for c, v in zip(HIST, vals):
        put(ws, f'{c}{r}', v, numfmt=PCTFMT)
for c in FCST:
    for r in range(5, 10):
        put(ws, f'{c}{r}', f'=$E{r}', 'formula', numfmt=PCTFMT)
label(ws, 10, 'Standalone AUM (Rs Cr, period-end, memo)')
sa_aum = [25573.46, 29250.05, 27508.36, 57604.24]
for c, v in zip(HIST, sa_aum): put(ws, f'{c}10', v, numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}10', f"=+'Disbursement-AUM'!{ {'F':'C','G':'D','H':'E','I':'F'}[c] }7", 'formula', numfmt=NUMFMT0)
note(ws, 12, 'Standalone product mix as a % of standalone AUM [Q1FY27 PPT p.30 "AUM mix"; Databook \'Loan growth\']: Gold ~80% pre-embargo -> 76% FY25A (book halved during the ban) -> 91% FY26A -> 93% Q1FY27A (gold rebuilt fastest). MSME (secured LAP + a small unsecured & supply-chain tail) ~4-20% (peaked FY25A when gold was suppressed). Personal / digital loans and legacy CRE are in deliberate RUN-OFF (personal Rs 988 Cr FY23A -> Rs 25 Cr Q1FY27A; CRE Rs 1,887 Cr -> Rs 169 Cr); unsecured lending formally DISCONTINUED (Q1FY27 call). Capital Market ~1-2%. Held at the FY26A mix for the forecast (gold-dominant). AUM (row 10) links to the Disbursement-AUM tab for FY27E onward.')

section(ws, 14, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 15, 'Average Net Advances (Rs Cr)')
label(ws, 16, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 17, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 18, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 19, 'Memo: Model / Audited ratio (%)')
yld = [0.26264, 0.18297, 0.21110, 0.1830, 0.1810, 0.1790, 0.1770]   # C..I
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}16', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}15', f'=AVERAGE(BS!{p}16,BS!{c}16)', 'formula')
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula', bold=True)
    put(ws, f'{c}18', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}19', f'=IFERROR({c}17/{c}18,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 21, 'The blended yield on AVERAGE on-book net advances is calibrated so that yield x average book reproduces audited Interest Income for FY24A-FY26A (row 19 = 100.0% - the tie). The IMPLIED historical yields are NOISY - ~26% FY24A, ~18% FY25A, ~21% FY26A - because (a) the RBI embargo shrank the on-book book sharply in H2 FY24 / H1 FY25 while interest income ran on the full-year average and the off-book strip, and (b) interest income also carries interest on the liquidity / investment book. IIFL\'s company-reported STANDALONE portfolio yield is a cleaner ~18-19% (FY24A 19.3% / FY25A 18.1% / FY26A 18.1% / Q1FY27A 18.5% [Q1FY27 PPT p.30]). FY27E-30E therefore use a NORMALISED ~18.3% easing to ~17.7% (gold yields +40-50 bp on the new RBI income-assessment framework, offset by large-NBFC competition). This Model Interest Income (row 17) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode. Col B blank - no FY22A average base.')

section(ws, 23, '3. Funding by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 24, 'NCDs / Debentures - average balance (Rs Cr)')
label(ws, 25, 'Bank Term Loans - average balance')
label(ws, 26, 'Securitisation-associated / Refinance - average balance')
label(ws, 27, 'Foreign-Currency Borrowings - average balance')
label(ws, 28, 'Subordinated + Perpetual Debt - average balance')
label(ws, 29, 'Total Average Debt (check)', bold=True)
label(ws, 31, 'Cost of Funds - NCDs (%)')
label(ws, 32, 'Cost of Funds - Bank Term Loans (%)')
label(ws, 33, 'Cost of Funds - Securitisation / Refinance (%)')
label(ws, 34, 'Cost of Funds - Foreign-Currency (%, all-in incl. hedge)')
label(ws, 35, 'Cost of Funds - Subordinated + Perpetual (%)')
label(ws, 36, 'Blended Cost of Funds (%, memo, weighted by mix)')
label(ws, 38, 'Interest Expense - NCDs (Rs Cr)')
label(ws, 39, 'Interest Expense - Bank Term Loans (Rs Cr)')
label(ws, 40, 'Interest Expense - Securitisation / Refinance (Rs Cr)')
label(ws, 41, 'Interest Expense - Foreign-Currency (Rs Cr)')
label(ws, 42, 'Interest Expense - Subordinated + Perpetual (Rs Cr)')
label(ws, 43, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 44, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 45, 'Memo: Model / Audited ratio (%)')
label(ws, 47, '4. Instrument Mix (%, of Total Debt) - held at FY26A split')
label(ws, 48, 'NCDs / Debentures %')
label(ws, 49, 'Bank Term Loans %')
label(ws, 50, 'Securitisation-associated / Refinance %')
label(ws, 51, 'Foreign-Currency Borrowings %')
label(ws, 52, 'Subordinated + Perpetual Debt %')
mix = {48: 0.40, 49: 0.29, 50: 0.12, 51: 0.09, 52: 0.10}
for r, v in mix.items():
    for c in HIST + FCST:
        put(ws, f'{c}{r}', v if c == 'E' else (f'=$E{r}'), 'input' if c == 'E' else 'formula', numfmt=PCTFMT)
# calibrated blended CoF rates by instrument (modelled; ordered by seniority)
cof_ncd = [0.0925, 0.0835, 0.1040, 0.0930, 0.0910, 0.0895, 0.0885]
cof_bk  = [0.0895, 0.0806, 0.1010, 0.0910, 0.0895, 0.0880, 0.0870]
cof_sec = [0.0886, 0.0797, 0.1000, 0.0900, 0.0885, 0.0870, 0.0860]
cof_fcy = [0.0925, 0.0845, 0.1050, 0.0940, 0.0925, 0.0915, 0.0905]
cof_sub = [0.0994, 0.0902, 0.1120, 0.1020, 0.1000, 0.0985, 0.0975]
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ncd): put(ws, f'{c}31', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_bk):  put(ws, f'{c}32', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_sec): put(ws, f'{c}33', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_fcy): put(ws, f'{c}34', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_sub): put(ws, f'{c}35', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}24', f'={c}48*AVERAGE(BS!{p}23,BS!{c}23)', 'formula')
    put(ws, f'{c}25', f'={c}49*AVERAGE(BS!{p}23,BS!{c}23)', 'formula')
    put(ws, f'{c}26', f'={c}50*AVERAGE(BS!{p}23,BS!{c}23)', 'formula')
    put(ws, f'{c}27', f'={c}51*AVERAGE(BS!{p}23,BS!{c}23)', 'formula')
    put(ws, f'{c}28', f'={c}52*AVERAGE(BS!{p}23,BS!{c}23)', 'formula')
    put(ws, f'{c}29', f'=SUM({c}24:{c}28)', 'formula', bold=True)
    put(ws, f'{c}36', f'={c}31*{c}48+{c}32*{c}49+{c}33*{c}50+{c}34*{c}51+{c}35*{c}52', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'={c}31*{c}24', 'formula')
    put(ws, f'{c}39', f'={c}32*{c}25', 'formula')
    put(ws, f'{c}40', f'={c}33*{c}26', 'formula')
    put(ws, f'{c}41', f'={c}34*{c}27', 'formula')
    put(ws, f'{c}42', f'={c}35*{c}28', 'formula')
    put(ws, f'{c}43', f'=SUM({c}38:{c}42)', 'formula', bold=True)
    put(ws, f'{c}44', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}45', f'=IFERROR({c}43/{c}44,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 54, 'IIFL discloses interest expense in total, not a per-instrument RATE, and does not publish a per-year standalone instrument split. The instrument mix (rows 48-52) is held at the approximate FY26A split [Q1FY27 PPT p.25]. Per-instrument rates (rows 31-35) are MODELLED - calibrated so rate x AVERAGE(prior,current) total debt reproduces audited Finance Costs for FY24A-FY26A (row 45 ties to within ~1%). The IMPLIED blended cost of funds is noisy - ~9.2% FY24A, ~8.3% FY25A, ~10.3% FY26A (the FY26A figure is inflated by a depressed average balance as the book doubled in H2). IIFL\'s company-reported STANDALONE cost of borrowing is a cleaner ~8.2-9.4% (Q1FY27A ~9.05-9.4%, -33 bp YoY [Q1FY27 PPT p.30 / call]). FY27E-30E use a NORMALISED blended ~9.2% easing to ~8.8% (FCNR liquidity easing, partly offset by the US$500 mn social bond). This Total (row 43) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode. Finance costs also carry lease-liability interest (~Rs 81 Cr FY26A) + other borrowing cost (~Rs 147 Cr), folded into this build.')

section(ws, 56, '5. Company-Disclosed Standalone Yield / Cost / Spread (%, reference)')
label(ws, 57, 'Portfolio Yield (%)')
label(ws, 58, 'Cost of Borrowing (%)')
label(ws, 59, 'Spread (%)')
label(ws, 60, 'Net Gearing (x)')
co = {
 57: [0.178, 0.193, 0.181, 0.181],
 58: [0.101, 0.082, 0.088, 0.093],
 59: [0.077, 0.111, 0.093, 0.088],
 60: [3.0, 3.4, 3.6, 4.3],
}
for r, vals in co.items():
    for c, v in zip(HIST, vals):
        put(ws, f'{c}{r}', v, numfmt=(XRAT if r == 60 else PCTFMT))
note(ws, 62, 'Source: Q1FY27 PPT p.30 (standalone "Interest Spread" + "Net gearing" charts) + Databook \'Biz update (Entity-wise)\'. FY24A yield 19.3% is the embargo-year spike (short-tenor gold ran off at contract rate while the book shrank). Spread widened to ~11% FY24A then normalised to ~9% FY26A / Q1FY27A. Net gearing rose 3.0x -> 4.3x FY23A-26A (Q1FY27A ~4.5x) as the book re-levered post-embargo. Reference only - not linked downstream.')

section(ws, 64, '6. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 65, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 66, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Debt)')
label(ws, 67, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}65', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}16,BS!{c}16),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}23,BS!{c}23),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f'={c}65-{c}66', 'formula', numfmt=PCTFMT)

section(ws, 69, '7. THREE-ENTITY GROUP BUILD (memo - the standalone model is the primary basis)')
ws['B70'] = 'FY23A'; ws['C70'] = 'FY24A'; ws['D70'] = 'FY25A'; ws['E70'] = 'FY26A'; ws['F70'] = 'Q1FY27A'
for cc in ['B70', 'C70', 'D70', 'E70', 'F70']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 71, 'IIFL Finance STANDALONE - AUM (Rs Cr)')
label(ws, 72, 'IIFL Finance STANDALONE - PAT (Rs Cr)')
label(ws, 73, 'IIFL Finance STANDALONE - GNPA (%, company-reported)')
label(ws, 74, 'IIFL Finance STANDALONE - CRAR (%)')
label(ws, 76, 'IIFL HOME FINANCE (~98.7%) - AUM (Rs Cr)')
label(ws, 77, 'IIFL HOME FINANCE - PAT (Rs Cr)')
label(ws, 78, 'IIFL HOME FINANCE - GNPA (%)')
label(ws, 79, 'IIFL HOME FINANCE - CRAR (%)')
label(ws, 80, 'IIFL HOME FINANCE - Home Loan / MSME-LAP / Const. Fin. yield (%)')
label(ws, 82, 'IIFL SAMASTA FINANCE (microfinance, ~99%) - AUM (Rs Cr)')
label(ws, 83, 'IIFL SAMASTA FINANCE - PAT pre-NCI (Rs Cr)')
label(ws, 84, 'IIFL SAMASTA FINANCE - GNPA (%)')
label(ws, 85, 'IIFL SAMASTA FINANCE - CRAR (%)')
label(ws, 87, 'CONSOLIDATED GROUP - AUM (Rs Cr)')
label(ws, 88, 'CONSOLIDATED GROUP - PAT post-NCI / owners (Rs Cr)')
label(ws, 89, 'CONSOLIDATED GROUP - Net Worth (owners, Rs Cr)')
label(ws, 90, 'CONSOLIDATED GROUP - GNPA / NNPA (%)')
label(ws, 91, 'CONSOLIDATED GROUP - CRAR (computed, %)')
label(ws, 92, 'CONSOLIDATED GROUP - ROA / ROE (%)')
ent = {
 71: [25573, 29250, 27508, 57604, 63170],
 72: [805.49, 584.78, -409.57, 1153.52, 467.10],
 76: [28512, 35499, 39732, 40075, 41540],
 77: [768.12, 1016.55, 976.50, 763.39, 185.51],
 82: [10552, 14211, 11101, 10501, 10813],
 83: [128.18, 503.05, 20.39, 21.30, 61.21],
 87: [64638, 78960, 78341, 108180, 115523],
 88: [1500.29, 1763.54, 378.77, 1660.80, 675.07],
 89: [8992.06, 10636.99, 12412.19, 13919.96, 14623.19],
}
for r, vals in ent.items():
    for c, v in zip(['B', 'C', 'D', 'E', 'F'], vals):
        put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
txt = {
 73: '~1.9 / ~3.3 / ~1.9 / ~1.6 / 1.3',
 74: '20.4 / 18.9 / 18.5 / 17.8 / 17.1',
 78: '~2.1 / ~1.5 / ~1.5 / 1.2 / 1.46',
 79: '47.3 / 42.8 / 47.2 / 41.7 / 41.7',
 80: 'HL 10.50 ; MSME-LAP 15.76 ; Const. Fin. 15.07 (Q1FY27A)',
 84: '~2 / ~2 / ~5 / ~4 / 3.3',
 85: '17 / 24 / 32 / 27 / 24.9',
 90: 'GNPA ~2.2 / ~2.3 / ~1.8 / 1.5 / 1.6  ;  NNPA ~1.1 / ~1.1 / ~1.1 / 0.7 / 0.8',
 91: 'n/a / n/a / n/a / ~25.3 / 24.3',
 92: 'ROA ~3.3 / ~3.4 / ~0.9 / ~3.7 / 3.1  ;  ROE ~20.6 / ~19.9 / ~3.4 / ~18.4 / 19.5',
}
for r, v in txt.items():
    ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 30
note(ws, 94, 'Standalone IIFL Finance is ~53% of consolidated AUM (Rs 57,604 Cr of Rs 1,08,180 Cr FY26A) and ~69% of consolidated owners\' PAT (Rs 1,153.52 Cr of Rs 1,660.80 Cr). IIFL Home Finance (Rs 40,075 Cr AUM, Rs 763.39 Cr PAT FY26A, CRAR 41.7% - very well capitalised) is the material subsidiary; its FY25 profit dipped on the MFI-adjacent micro-LAP stress. IIFL Samasta (microfinance, Rs 10,501 Cr AUM) was crushed by the FY25-FY26 MFI-sector downcycle (PAT Rs 503 Cr FY24A -> Rs 20 Cr FY25A) and is recovering. Management is open to a partial stake sale / strategic divestment of the microfinance business to release parent capital (Q1FY27 call). Sources: [Databook \'PnL-Home Finance\', \'PnL-Samasta\', \'PnL-Consol\', \'Capital Position\', \'Biz update (Entity-wise)\'; AR26 consol P&L p.373 / BS p.372; Q1FY27 PPT p.9-40]. Consolidated is a MEMO ONLY - this model is built STANDALONE.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}17", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}43", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}88)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}89)', 'formula')
    put(ws, f'{c}17', f'={c}90', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}91)', 'formula')
    put(ws, f'{c}21', f'={c}92*BS!{p}21', 'formula')
    put(ws, f'{c}30', f'={c}83*BS!{p}21', 'formula')
    put(ws, f'{c}32', f'={c}84*BS!{p}18', 'formula')
    put(ws, f'{c}31', f'={c}85*BS!{p}21-{c}30-{c}32', 'formula')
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
    put(ws, f'{c}5', f'=+BS!{c}16', 'formula')
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.01234, 0.03545, 0.01853, 0.01123, 0.01100, 0.01050, 0.01000, 0.00950]
s2 = [0.04709, 0.06187, 0.02510, 0.01957, 0.01900, 0.01850, 0.01800, 0.01750]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Stage % anchored to the audited on-book Exposure-At-Default stage split [AR26 Note 38A.6 "Credit grading details" p.369 (Mar-26 S1 36,816.73 / S2 746.21 / S3 428.12); AR24 Note 38A.3 EAD reconciliation p.311 (Mar-24 closing S1 16,049 / S2 1,140 / S3 653.22; Mar-23 S1 13,175 / S2 691.64 / S3 181.32)]. Stage 3 EAD principal FY23A-26A Rs 181.32 / 653.22 / 423.67 / 428.12 Cr; applied to the model base (BS Net Advances) the implied Gross Stage 3 is 1.23% / 3.55% / 1.85% / 1.12%. FY24A is the RBI-embargo spike (the non-gold digital / MSME book carried elevated NPAs while gold - near-zero NPA - was suppressed). Company-reported standalone GNPA (memo, row 45): ~1.9% / ~3.3% / ~1.9% / ~1.6% / 1.3% (Q1FY27A). GNPA is structurally LOW (gold is ~91-93% of the book, fully collateralised). FY27E-30E: Stage 3 modelled easing 1.12% -> 0.95% as the digital / personal run-off completes and gold stays dominant; Stage 2 easing 1.96% -> 1.75%.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.02710, 0.01274, 0.00593, 0.00538]
cov2 = [0.02668, 0.03872, 0.06993, 0.02996]
cov3 = [0.50539, 0.49025, 0.63687, 0.48594]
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
note(ws, 24, 'Coverage ratios from the audited loss-allowance-by-stage note (principal + "others") [AR26 Note 38A.3 p.367; AR24 Note 38A.3 p.310]: total ECL allowance Rs 484.25 / 576.35 / 439.60 / 429.39 Cr FY23A-26A; Stage-3 coverage (PCR) 50.5% / 49.0% / 63.7% / 48.6%. PCR ROSE in FY25A (heavier provisioning through the embargo) then normalised. Stage 2 coverage 2.7-7.0%. Applied to the model base (BS Net Advances) the bottom-up Total ECL reproduces the audited allowance to within ~2-4%. FY26A had a negligible Rs 0.22 Cr management overlay (FY24A Rs 108.80 Cr). Held flat at the FY26A level for FY27E-30E.')

section(ws, 26, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 27, 'GNPA (Rs Cr)')
label(ws, 28, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 29, 'GNPA (%, of Gross Advances)')
label(ws, 30, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Stage 3 ECL / GNPA')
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
    put(ws, f'{c}35', 564.56 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}36', f'={c}22', 'formula')
    put(ws, f'{c}37', f'=+PL!{c}41', 'formula')
    put(ws, f'{c}38', f'=({c}36-{c}35)-{c}37', 'check', numfmt=NUMFMT0)
note(ws, 39, 'The gap (row 38) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge INCLUDING write-offs (contractual amount o/s, net of recovery: FY23A Rs 355.15 Cr / FY24A Rs 279.32 Cr / FY25A Rs 604.34 Cr / FY26A Rs 715.10 Cr [AR26 Note 38A.4 p.369; AR24 Note 38A.4 p.311]), while (Closing - Opening ECL) is only the loan-ECL stock movement. FY23A opening ECL Rs 564.56 Cr = the audited FY22-end allowance (Rs 509.40 principal + Rs 55.16 others) [AR24 Note 38A.3]. Kept as an independent cross-check only - same convention as the reference models.')

section(ws, 41, '5. Credit Cost')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}37/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)
label(ws, 41, 'Credit Cost (%, PL Impairment / Average Gross Advances) - feeds PL row 43')
label(ws, 42, 'Credit Cost (%, PL Impairment / Average Total Assets) - company basis')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}42', f'=IFERROR({c}37/AVERAGE(BS!{p}21,BS!{c}21),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 44, '6. Memo: Write-offs & Company-Reported Asset Quality')
label(ws, 45, 'Bad Debts Written Off (contractual amt o/s, net of recovery) (Rs Cr)')
label(ws, 46, 'Write-off (%, of Gross Advances)')
label(ws, 47, 'Company-reported Standalone GNPA (%)')
label(ws, 48, 'Company-reported Standalone NNPA (%)')
label(ws, 49, 'Company-reported Standalone PCR / Stage-3 coverage (%)')
wo = [355.15, 279.32, 604.34, 715.10]
for c, v in zip(HIST, wo): put(ws, f'{c}45', v)
for c in ALLC:
    put(ws, f'{c}46', f'=IFERROR({c}45/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
co_gnpa = [0.019, 0.033, 0.019, 0.016]
co_nnpa = [None, 0.013, 0.007, 0.007]
co_pcr  = [0.505, 0.490, 0.637, 0.486]
for c, v in zip(HIST, co_gnpa): put(ws, f'{c}47', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_nnpa):
    if v is not None: put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_pcr): put(ws, f'{c}49', v, numfmt=PCTFMT)
note(ws, 51, 'Company-reported standalone GNPA/NNPA [Q1FY27 PPT p.24; Databook \'Biz update (Entity-wise)\']: FY26A GNPA ~1.6% / NNPA ~0.7%; Q1FY27A GNPA 1.3% / NNPA 0.6%. Write-offs run high relative to the modest NPA stock (Rs 715 Cr FY26A vs Rs 428 Cr Stage-3) - IIFL writes off / assigns the digital & personal book aggressively. The forecast holds a ~1.2-1.6% credit cost (of avg gross advances) - INSIDE the consol guidance of 1.5-1.7% (FY27) falling to 1.0-1.2% (FY28-29); the standalone gold book alone would run well below 1%.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI, NBFC)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (real audited actuals, FY23A-26A)')
label(ws, 5, 'Tier I Capital / Net Owned Funds (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [2442.31, 3046.46, 4073.71, 4885.26]
hist_t2 = [1432.39, 1524.54, 1390.18, 2233.77]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Retained-Earnings Flow-Through to Tier I (%, of PAT - Dividend)')
label(ws, 10, 'Modelled Annual Tier II Increment (Rs Cr)')
t1_flow = [0.88, 0.88, 0.88, 0.88]
t2_inc  = [100, 150, 150, 200]
for c, v in zip(FCST, t1_flow): put(ws, f'{c}9', v, numfmt=PCTFMT)
for c, v in zip(FCST, t2_inc):  put(ws, f'{c}10', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+{c}9*(PL!{c}58-PL!{c}71)', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}10', 'formula')
note(ws, 12, 'Source: [Databook \'Capital Position\' - IIFL Finance Standalone block], reconciled to the audited statutory CRAR percentages [AR24 Note 41(xii) p.327: FY24 18.85% (T1 12.56%), FY23 20.38% (T1 12.85%); AR26 Note 41(xii) p.384 + Note 48(i) p.398: FY26 17.84% (T1 12.24%), FY25 18.48% (T1 13.78%)]. Tier I FY23A-26A Rs 2,442 / 3,046 / 4,074 / 4,885 Cr; Tier II Rs 1,432 / 1,525 / 1,390 / 2,234 Cr. FY26A includes Rs 600 Cr of 9.90% Perpetual Debt (PDI) counted in Tier I (12.28% of Tier I); sub-debt as Tier II Rs 3,017 Cr. FY27E-30E: Tier I rolls forward as prior + ~88% of (PAT - Dividend) - the haircut reflects intangibles + the >10%-of-owned-fund investment in subsidiaries (IIFL HFC + Samasta, carried at cost) being deducted from Net Owned Funds; Tier II with modest sub-debt / PDI additions. **NO equity raise is modelled** - see Section 4.')

section(ws, 14, '2. Risk Weighted Assets')
label(ws, 15, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 16, 'RWA / Total Assets Multiplier (x)')
label(ws, 17, 'Risk Weighted Assets (Rs Cr)')
label(ws, 18, 'RWA / Total Assets (%, memo)')
hist_rwa = [19010.97, 24250.50, 29562.44, 39911.44]
for c in ALLC:
    put(ws, f'{c}15', f'=+BS!{c}21', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}17', v)
for c in ALLC:
    put(ws, f'{c}18', f'={c}17/{c}15', 'formula', numfmt=PCTFMT)
rwa_mult = [0.84, 0.84, 0.85, 0.85]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}16', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}17', f'={c}16*{c}15', 'formula')
note(ws, 19, 'RWA / Total Assets: FY23A 78.9% -> FY24A 87.9% -> FY25A 92.1% -> FY26A 80.4%. Gold loans are largely 100%-risk-weighted; the FY26A dip reflects a larger cash / liquidity buffer + the Rs 869 Cr investment property + subsidiary investments (deducted from capital, not risk-weighted). FY27E-30E held at ~0.84-0.85x (a re-leveraging book with a normalised liquidity buffer).')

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
    put(ws, f'{c}26', f'=BS!{c}23/BS!{c}9', 'formula', numfmt=XRAT)
note(ws, 27, 'Historical CRAR (20.38% / 18.85% / 18.48% / 17.84% FY23A-26A) and Tier I (12.85% / 12.56% / 13.78% / 12.24%) tie to the audited disclosure. The decline FY23A-26A reflects a re-leveraging book with limited internal capital generation (FY25A was a loss). FY27E-30E: with NO further equity raise, at the modelled ~15-22% book growth the strong earnings recovery (~88% retained) roughly HOLDS CRAR at ~16.7-17.1% and keeps Tier I thin at ~12-13.5%. The capital constraint still bites because (a) management guides FASTER growth (consol ~25% FY27, ~20% CAGR) than modelled here, (b) equity injected into the subsidiaries (IIFL HFC / Samasta, carried at cost) is deducted from Net Owned Funds, and (c) a dividend step-up erodes the retention rate - which is why **management has flagged parent CRAR as "at the edge" (Q1FY27 call) and the Board has approved an enabling resolution for a PROPOSED equity raise** (QIP / partial sale of the microfinance subsidiary / perpetual & sub debt / co-lending capital relief). A raise is NOT in this base case - it is the key model risk / upside (it would fund materially faster growth than modelled). D/E holds ~5.2-5.3x.')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'Tier I (%)')
label(ws, 32, 'Tier I Capital / NOF (Rs Cr)')
label(ws, 33, 'Total Risk Weighted Assets (Rs Cr)')
put(ws, 'B30', 0.1707, numfmt=PCTFMT); put(ws, 'B31', 0.1224, numfmt=PCTFMT)
put(ws, 'B32', 5239.99); put(ws, 'B33', 42820.03)
note(ws, 34, 'Reference only [Databook \'Capital Position\'; Q1FY27 PPT p.24 "CRAR 17.1%"]. Tier I NOF Rs 5,239.99 Cr, Tier II Rs 2,069.24 Cr, Total Rs 7,309.23 Cr, RWA Rs 42,820.03 Cr -> CRAR 17.07%. Consolidated computed CRAR was 24.3% (IIFL HFC 41.7%, IIFL Samasta 24.9%) - the subsidiaries are well capitalised; the CONSTRAINT is at the parent.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'STANDALONE AUM BUILD & DISBURSEMENTS + 3-ENTITY / CONSOLIDATED MEMO (Rs Cr)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Standalone AUM Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'Off-Book AUM (assignment + co-lending + securitisation retained) (Rs Cr)')
label(ws, 7, 'Standalone AUM (Rs Cr)', bold=True)
label(ws, 8, 'Average AUM (Rs Cr)')
label(ws, 9, 'AUM Growth (%, YoY)')
label(ws, 10, 'Off-Book Share of AUM (%)')
put(ws, 'B5', 38135.72)
put(ws, 'B6', 19468.52)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
off_share = [0.36, 0.35, 0.34, 0.33]
for c, v in zip(DA_FCST, off_share): put(ws, f'{c}10', v, numfmt=PCTFMT)
put(ws, 'B10', '=B6/B7', 'formula', numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}16', 'formula')
    put(ws, f'{c}7', f'={c}5/(1-{c}10)', 'formula', bold=True)
    put(ws, f'{c}6', f'={c}7-{c}5', 'formula')
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
put(ws, 'B8', '=B7', 'formula')
put(ws, 'B9', '', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5 (FY26A): On-Book Net Advances Rs 38,135.72 Cr (BS Loans). B6 (FY26A): Off-book Rs ~19,469 Cr = standalone AUM Rs 57,604 Cr (company-reported [Databook \'Loan growth\']) minus on-book. Off-book (loan assignment / direct-assignment + co-lending / co-origination + securitisation-retained) is a CORE part of the IIFL model - ~37% of standalone AUM at Q1FY27 [Q1FY27 PPT p.22], driving the assignment-strip income in the P&L and keeping RWA / CRAR light. FY27E-30E: on-book from the BS build; off-book share held ~33-36% (management targets a 35-40% consol off-book mix). This row 7 feeds Segment Profile row 10.')

section(ws, 13, '2. Disbursements (Rs Cr)')
label(ws, 14, 'Gross Disbursements (standalone, ~gold)')
label(ws, 15, 'Disbursement Growth (%, YoY)')
label(ws, 16, 'Disbursement / Average AUM (%, memo)')
put(ws, 'B14', 87175.0)
dis_g = [0.15, 0.16, 0.15, 0.14]
for c, v in zip(DA_FCST, dis_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}14', f'={p}14*(1+{c}15)', 'formula')
for c in DA_ALL:
    put(ws, f'{c}16', f'=IFERROR({c}14/{c}8,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 17, 'FY26A standalone gold disbursements Rs ~87,175 Cr (sum of quarterly Q1-Q4FY26 Rs 14,074 + 18,088 + 24,519 + 25,484 Cr [Databook \'Biz update\']) - gold disbursements run at a high multiple of AUM given the short 6-24 month tenor. Q1FY27A Rs 19,082 Cr. FY27E-30E grown ~14-16%/yr broadly in line with AUM. (Embargo quarters for reference: Q4FY24 Rs 8,264 Cr -> Q1FY25 Rs 0 -> Q2FY25 Rs 1,299 Cr.)')

section(ws, 19, '3. Memo: Annual History (Rs Cr)')
ws['B20'] = 'FY23A'; ws['C20'] = 'FY24A'; ws['D20'] = 'FY25A'; ws['E20'] = 'FY26A'; ws['F20'] = 'Q1FY27A'
for cc in ['B20', 'C20', 'D20', 'E20', 'F20']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 21, 'Standalone AUM (Rs Cr)')
label(ws, 22, 'On-Book Net Advances / BS Loans (Rs Cr)')
label(ws, 23, 'Gold Loan AUM (Rs Cr)')
label(ws, 24, 'Standalone Off-Book AUM (Rs Cr)')
label(ws, 25, 'Gold Branches')
label(ws, 26, 'Gold Tonnage (MT)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [25573, 29250, 27508, 57604, 63170]): put(ws, f'{cc}21', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [14686, 18427, 22867, 38136, 39854]): put(ws, f'{cc}22', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [20733, 23354, 21022, 52581, 58406]): put(ws, f'{cc}23', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [None, None, None, 19469, 23316]):
    if v is not None: put(ws, f'{cc}24', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [2653, 2752, 2833, 2887, 3049]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [59.2, 59.56, 41.33, 61.68, 64.31]): put(ws, f'{cc}26', v)
note(ws, 27, 'Standalone AUM CAGR FY23A-26A ~31% (distorted by the embargo: FY25A -6% then FY26A +109%). Gold tonnage fell 59.6 MT (FY24) -> 41.3 MT (FY25, embargo) -> 61.7 MT (FY26). Sources: [Databook \'Loan growth\', \'Biz update\', \'Biz update (Entity-wise)\'; Q1FY27 PPT p.27, p.32].')

section(ws, 29, '4. Memo: Consolidated & Entity AUM (Rs Cr)')
ws['B30'] = 'FY23A'; ws['C30'] = 'FY24A'; ws['D30'] = 'FY25A'; ws['E30'] = 'FY26A'; ws['F30'] = 'Q1FY27A'
for cc in ['B30', 'C30', 'D30', 'E30', 'F30']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 31, 'IIFL Finance Standalone AUM')
label(ws, 32, 'IIFL Home Finance AUM')
label(ws, 33, 'IIFL Samasta Finance AUM')
label(ws, 34, 'Consolidated Group AUM')
label(ws, 35, 'Consolidated Off-Book AUM')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [25573, 29250, 27508, 57604, 63170]): put(ws, f'{cc}31', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [28512, 35499, 39732, 40075, 41540]): put(ws, f'{cc}32', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [10552, 14211, 11101, 10501, 10813]): put(ws, f'{cc}33', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [64638, 78960, 78341, 108180, 115523]): put(ws, f'{cc}34', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [None, None, None, 38088, 40531]):
    if v is not None: put(ws, f'{cc}35', v, numfmt=NUMFMT0)
note(ws, 36, 'Consolidated group AUM Rs 1,08,180 Cr FY26A (+38%) / Rs 1,15,523 Cr Q1FY27A. Standalone is ~53% of it. IIFL Home Finance (~98.7%) is a stable ~Rs 40,000 Cr book; IIFL Samasta (~99%, microfinance) shrank Rs 14,211 Cr (FY24) -> Rs 10,501 Cr (FY26) through the MFI downcycle. Management FY27 guidance: consol AUM ~+25%; IIFL HFC +17-18%. Consolidated is a MEMO - this model is STANDALONE.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'FY26A']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 databook (\'PnL-Stand\') + Q1FY27 PPT p.23-24, p.28. P&L lines as-reported by the company (deck groups the assignment interest strip into "Income from off-book"). FY26A = audited full year. Q4FY26 PBT Rs 641.3 Cr includes Rs 121.98 Cr subsidiary dividend income.')

qd = {
 6:  ('Interest Income', [1248.56, 1490.63, 1722.22, 1977.44, 2261.52, 6438.86]),
 7:  ('Interest Expense', [701.42, 758.40, 828.56, 984.91, 1036.76, 3273.29]),
 8:  ('Net Interest Income', [547.14, 732.23, 893.66, 992.53, 1224.76, 3165.57]),
 9:  ('Total Income (deck basis)', [768.88, 995.16, 1127.97, 1301.80, 1307.79, 4193.82]),
 10: ('Total Operating Expenses', [423.29, 513.58, 529.34, 495.69, 497.58, 1961.89]),
 11: ('Pre-Provisioning Operating Profit (pre-FV)', [345.59, 481.58, 598.63, 806.11, 810.21, 2231.93]),
 12: ('Loan Losses & Provisions (Credit Cost)', [182.50, 211.60, 168.47, 143.01, 153.98, 705.59]),
 13: ('Net Gain / (Loss) on Fair Value Changes', [15.26, 13.55, -27.26, -21.80, -51.34, -20.25]),
 14: ('Profit Before Tax', [178.35, 283.53, 402.90, 641.30, 604.88, 1506.09]),
 15: ('Profit After Tax', [132.77, 210.72, 301.11, 508.90, 467.10, 1153.52]),
 16: ('EPS (Rs, not annualised)', [3.13, 4.96, 7.08, 11.97, 10.98, 27.14]),
 17: ('Standalone AUM (period-end)', [33605, 40450, 49027, 57604, 63170, 57604]),
 18: ('BS Loans (net, period-end)', [24846, 27714, 32307, 37120, 39854, 37120]),
 19: ('Gross NPA (%, company-reported)', [0.023, None, None, 0.016, 0.013, 0.016]),
 20: ('Net NPA (%, company-reported)', [0.011, None, None, 0.007, 0.006, 0.007]),
 21: ('CRAR (%)', [None, None, None, 0.1784, 0.1707, 0.1784]),
 22: ('Tier I (%)', [None, None, None, 0.1224, 0.1224, 0.1224]),
 23: ('ROA (%, annualised)', [0.023, None, None, None, 0.037, 0.028]),
 24: ('ROE (%, annualised)', [0.111, None, None, 0.176, 0.246, 0.167]),
 25: ('Net Gearing / D-E (x)', [None, None, None, 4.3, 4.5, 4.3]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (19, 20, 21, 22, 23, 24):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 25:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        elif r in (17, 18):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
        else:
            put(ws, f'{c}{r}', v)
ws.column_dimensions['A'].width = 46
note(ws, 27, 'The FY26 quarterly shape: PAT climbed every quarter (Rs 133 -> 211 -> 301 -> 509 Cr) as the gold book rebuilt post-embargo, NIM expanded and the assignment strip turned strongly positive. Q1FY27 PAT Rs 467 Cr (+252% YoY) at a ~3.7% RoA / 24.6% RoE (standalone). Standalone AUM +10% QoQ. GNPA well contained at 1.3%. Blank cells = the company did not disclose that metric for the interim quarter.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'IIFL FINANCE LIMITED - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 500
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected. '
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
         24: ('Borrowings', 11), 25: ('Other Liabilities & Provisions', 12),
         26: ('Total Liabilities & Equity', 13), 27: ('Investments', 17), 28: ('Advances (Net)', 16),
         29: ('Fixed Assets', 18), 30: ('Other Assets', 19), 31: ('Cash & Bank Balances', 20), 32: ('Total Assets', 21)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 26, 32)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 26, 32)))

section(ws, 35, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 35, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 29, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 48, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 48, ALLC, YALL)
for r in [21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32]:
    put(ws, f'A{r + 29}', ws[f'A{r}'].value); ws[f'A{r + 29}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 63, 'Asset Quality')
set_years(ws, 63, ALLC, YALL)
label(ws, 64, 'Gross Stage 3 / GNPA (%)')
label(ws, 65, 'Net Stage 3 / NNPA (%)')
label(ws, 66, 'Provision Coverage Ratio, PCR - Stage 3 (%)')
label(ws, 67, 'Credit Provisions incl. write-offs (Rs Mn)')
label(ws, 68, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 69, 'Credit Cost (%, of avg Total Assets)')
label(ws, 70, 'Bad-Debt Write-off (%, of Gross Advances)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}37*10", 'formula')
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f"=+'Asset Quality'!{c}42", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}70', f"=+'Asset Quality'!{c}46", 'formula', numfmt=PCTFMT)

section(ws, 72, 'Yields / Costs / Margins')
set_years(ws, 72, ALLC, YALL)
label(ws, 73, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 74, 'Cost of Funds (%, = Finance Costs / Avg Total Debt)')
label(ws, 75, 'Spread (%) = Yield - Cost of Funds')
label(ws, 76, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 77, 'NIM incl. Other Income (%) = Net Revenue / Average Total Assets')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}65", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f"=+'Segment Profile'!{c}66", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'={c}73-{c}74', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'=IFERROR(PL!{c}9/(AVERAGE(BS!{p}22,BS!{c}22)),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}77', f'=IFERROR(PL!{c}26/(AVERAGE(BS!{p}21,BS!{c}21)),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 79, 'Other Operating Indicators')
set_years(ws, 79, ALLC, YALL)
label(ws, 80, 'Cost to Income Ratio (%, model = Total Opex / Net Revenue)')
label(ws, 81, 'Interest Income / Total Income (%)')
label(ws, 82, 'Non-Interest & Other Income / Total Income (%)')
label(ws, 83, 'Debt-Equity Ratio (x) = Total Debt / Net Worth')
label(ws, 84, 'Leverage (x) = Total Assets / Net Worth')
label(ws, 85, 'Off-Book AUM / Standalone AUM (%)')
for c in ALLC:
    put(ws, f'{c}80', f"=+PL!{c}35", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f'=IFERROR({c}7/{c}11,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'=IFERROR({c}10/{c}11,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}83', f'={c}24/{c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}84', f'={c}32/{c}23', 'formula', numfmt=XRAT)
put(ws, 'E85', "=+'Disbursement-AUM'!B10", 'formula', numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}85', f"=+'Disbursement-AUM'!{ {'F':'C','G':'D','H':'E','I':'F'}[c] }10", 'formula', numfmt=PCTFMT)

section(ws, 87, 'Capital Adequacy')
set_years(ws, 87, ALLC, YALL)
label(ws, 88, 'CRAR (%)')
label(ws, 89, 'Tier I (%)')
label(ws, 90, 'RWA / Total Assets (%)')
for c in ALLC:
    put(ws, f'{c}88', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f"=+'Capital Adequacy'!{c}22", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}90', f"=+'Capital Adequacy'!{c}18", 'formula', numfmt=PCTFMT)

section(ws, 93, 'Valuation Table')
set_years(ws, 93, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 94), ('Shares in Issue (Mn)', 95), ('EPS (Rs, weighted-avg basis)', 96),
               ('EPS Growth (%)', 97), ('PE (x)', 98), ('Book Value per Share (Rs)', 99), ('P/BV (x)', 100),
               ('Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares', 101), ('P/ABV (x)', 102),
               ('ROAA (%) = PAT / Average Total Assets', 103), ('ROAE (%) = PAT / Average Net Worth', 104),
               ('Dividend Per Share (Rs)', 105), ('Dividend Yield (%)', 106)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}94', f'={c}17', 'formula')
    put(ws, f'{c}95', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}96', f'=+PL!{c}78', 'formula')
    put(ws, f'{c}97', f'=IFERROR({c}96/{p}96-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}98', f'=IF(ISNUMBER($B$3),$B$3/{c}96,"n.m.")', 'formula')
    put(ws, f'{c}99', f'={c}23/({c}21/2)', 'formula')
    put(ws, f'{c}100', f'=IF(ISNUMBER($B$3),$B$3/{c}99,"n.m.")', 'formula')
    put(ws, f'{c}101', f"=({c}23-'Asset Quality'!{c}28*10)/({c}21/2)", 'formula')
    put(ws, f'{c}102', f'=IF(ISNUMBER($B$3),$B$3/{c}101,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}103', f'={c}17/{c}32', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}104', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}103', f'={c}17/AVERAGE({p}32,{c}32)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}104', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}105', f'=+PL!{c}69', 'formula')
    put(ws, f'{c}106', f'=IF(ISNUMBER($B$3),{c}105/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 107, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield. Shares in issue (row 95) are period-end (Equity Capital / Rs 2 FV); EPS (row 96) is on the reported weighted-average count so it ties to filed basic EPS FY23A-26A (21.20 / 15.35 / (9.80) / 27.14). FY25A ratios that divide by PAT are n.m. (loss year). FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods.')

section(ws, 109, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 109, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 110), ('Less: Cost of Funds (Finance Costs)', 111),
               ('Net Interest Margin', 112), ('Add: Non-Interest & Other Income', 113),
               ('Less: Operating Expenses', 114), ('Less: Impairment / Credit Cost', 115),
               ('Less: Exceptional Items', 116), ('PBT Margin', 117), ('Less: Tax', 118),
               ('ROAA', 119), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 120),
               ('ROAE (%) = ROAA x Leverage', 121)]:
    label(ws, r, lab, bold=(r == 121))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}32,{c}32)' if c != 'B' else f'{c}32'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}110', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'={c}110-{c}111', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'=-PL!{c}47*10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={c}112+{c}113-{c}114-{c}115-{c}116', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}118', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}119', f'={c}117-{c}118', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}120', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}121', f'={c}119*{c}120', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 123, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. ROAA (row 119) reconciles to the Valuation-Table ROAA (row 103). Exceptional items (row 116) are a separate Du Pont line - FY25A only (the Rs 586.50 Cr SR provision, ~2% of average assets - the swing that drove the FY25A loss). IIFL\'s company-reported STANDALONE RoA / RoE (Segment Profile Section 5 area / Q1FY27 PPT) sits a touch above this model\'s (company computes on a slightly narrower asset base): FY26A ~3.7% RoA / ~16.7% RoE; Q1FY27A ~3.7% / ~24.6%.')

section(ws, 125, 'Reference - Management Commentary & Guidance (Q1FY27 Earnings Call, 22-Jul-2026)')
label(ws, 126, 'AUM / Growth')
label(ws, 127, 'Margins / NIM')
label(ws, 128, 'Cost of Funds')
label(ws, 129, 'Credit Cost / Asset Quality')
label(ws, 130, 'Opex')
label(ws, 131, 'Profitability (ROA / ROE)')
label(ws, 132, 'Capital')
label(ws, 133, 'Structure / Strategy')
ref = {126: 'Consolidated FY27 target ~25% AUM growth; 3-yr plan (FY28-29) ~20% AUM CAGR. Q1FY27 consol AUM +38% YoY / +7% QoQ to Rs 1,15,523 Cr; standalone +10% QoQ. Gold the primary engine (Rs 58,406 Cr, +114% YoY). IIFL HFC guided +17-18% AUM / >30% disbursement FY27. Microfinance (Samasta) ~3-4% QoQ.',
       127: 'Overall margins expected broadly STABLE. Gold-loan margins stable despite large-NBFC entrants (focus on small-ticket where rates are fair). Gold yields +40-50 bp in the quarter (new originations at higher rates under the new RBI income-assessment framework). HFC onboarding NIM +68-70 bp over two quarters, though portfolio yield falls as higher-yield micro-LAP runs off.',
       128: 'Cost of borrowing 9.13% (consol), -3 bp QoQ, -33 bp YoY. US$500 mn social-bond issuance slightly raised the fully-hedged cost; FCNR liquidity expected to ease domestic rates. Enhanced liquidity buffer carried (a drag on loan income).',
       129: 'Consol credit cost guided 1.5-1.7% FY27, then a SHARP decline to 1.0-1.2% (FY28-29) as the micro-LAP portfolio (in HFC) is addressed. Q1FY27 consol GNPA 1.6% / NNPA 0.8% / PCR 94%. Standalone GNPA 1.3% (gold ~0.61%).',
       130: 'Consol opex/AUM guided ~3.3-3.4%, marginal decline possible from AI + operating leverage despite 500 new branches this year. Fixed costs grew only ~2% QoQ. Project PACE (AI): 15-25% people productivity, 8-20% opex, 10-40% loss prevention over 2-3 yrs (wide, "black box").',
       131: 'Consol FY27 targets: ROA 3.1-3.3%, ROE 16-20% ("equity raise amount will have impact"). 3-yr plan: ROA 3.6-3.8%, ROE 18-20%. ROA bridge: +50-60 bp post-tax (40-50 bp credit cost, 20-30 bp opex + NIM). Q1FY27 consol ROA 3.1% / ROE 19.5%; standalone ROA ~3.7% / ROE 24.6%.',
       132: 'PARENT (standalone) CRAR is "AT THE EDGE" - Board approved an enabling resolution for fresh equity. Options: QIP; secondary sale / strategic divestment of the microfinance business (Samasta - "recovered, suitable time"); co-lending capital relief; perpetual debt (Tier-I up to 50% of equity). Prefers to raise at reasonable valuations; "not desperate." FY26 Rs 600 Cr PDI already used. Off-book mix guided 35-40%.',
       133: 'Standalone: unsecured lending (unsecured BL + personal loans) DISCONTINUED; no new products besides secured MSME LAP. Gold co-lending re-established under RBI CLM-1 (5 partners, Rs 4,000 Cr fresh lines). HFC: prime lending fully stopped (no margin). Moody\'s Ba3 (stable) assigned Q1FY27. Outstanding income-tax demand Rs 475 Cr (appeal filed).'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 32
note(ws, 135, 'IIFL gives mostly CONSOLIDATED guidance (AUM growth zone, credit-cost range, ROA / ROE path). This STANDALONE model\'s FY27E-30E drivers are calibrated to IIFL standalone\'s own FY23A-26A history plus this commentary; each is flagged as a modelled judgement on its own tab. This model\'s own FY27E output (see Executive Summary): standalone Net Advances growth ~22%, blended yield ~18.3%, NIM ~7-8%, RoA ~2.7-2.9% (avg total assets), ROE ~17-19%, CRAR broadly held ~17% (Tier I thin ~12-13%) with no equity raise at the modelled ~15-22% growth - a continuation of the post-embargo recovery. A PROPOSED equity raise (not modelled) is the key upside / assumption risk - it would fund the faster growth management targets.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'IIFL FINANCE LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built STANDALONE financial model for IIFL Finance Limited '
            '(NSE: IIFL / BSE: 532636), mirroring the structure and methodology of the companion Northern Arc Capital, '
            'Manappuram Finance, Muthoot Finance and Mahindra & Mahindra Financial Services models. Built 06-Sep-2026 from the FY2024 & FY2026 '
            'Integrated Annual Reports (standalone Ind-AS), the company Q1FY27 databook, the Q1FY27 investor presentation, and the '
            'Q1FY27 earnings-call summary - all local source files. See IIFL_Financial_Data_Extract.md for full sourcing. '
            'All figures are native Rs Crore (Ratios tab: Rs Million). STANDALONE = the gold-loan-dominated NBFC; the IIFL Home Finance and IIFL Samasta subsidiaries and the consolidated group are a MEMO only (Segment Profile Section 7).')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q1FY27 PPT + Q1FY27 Call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 40
guid = {
 7:  ('Business', 'Gold-loan-dominated retail NBFC (~91-93% of standalone AUM is gold), plus a small secured-MSME/LAP book and legacy CRE / capital-market lines; a digital / personal book in run-off (unsecured lending discontinued). ~3,000+ gold branches, ~23 lakh customers, 64 MT gold. Single Ind AS 108 reportable segment.'),
 8:  ('The FY24-FY25 shock', 'RBI barred new gold-loan business & assignment 04-Mar-2024 -> lifted 19-Sep-2024 (LTV / cash-limit / assaying breaches). Standalone gold AUM Rs 24,693 Cr (Q4FY24) -> Rs 10,797 Cr (Q2FY25) -> Rs 52,581 Cr (FY26A). FY25A = a reported LOSS of Rs (409.57) Cr (incl. a Rs (586.50) Cr Security-Receipts provision).'),
 9:  ('Loan Book / AUM', 'Standalone BS Loans (net) Rs 38,136 Cr FY26A (+67%); standalone AUM Rs 57,604 Cr (+109%; Q1FY27A Rs 63,170 Cr, +10% QoQ). Off-book ~37% of AUM (assignment + co-lending). Consolidated group AUM Rs 1,08,180 Cr FY26A / Rs 1,15,523 Cr Q1FY27A (+38% YoY).'),
 10: ('Q1FY27 momentum', 'Standalone PAT Rs 467 Cr (+252% YoY), RoA ~3.7%, RoE ~24.6%, GNPA 1.3%. Consolidated PAT (pre-NCI) Rs 713 Cr (+160% YoY), RoE 19.5%, GNPA 1.6% / PCR 94%. Moody\'s Ba3 (stable) assigned; US$500 mn social bond issued.'),
 11: ('Asset Quality', 'Standalone GNPA ~1.6% FY26A / 1.3% Q1FY27A (gold GNPA ~0.61%); Net ~0.7% / 0.6%. Structurally low - gold is fully collateralised. FY24A spiked to ~3.3% (the non-gold book carried the embargo stress). Stage-3 PCR ~49% (rose to ~64% through FY25A).'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 1,153.52 Cr (vs a Rs 409.57 Cr loss FY25A); RoA ~3.7%; RoE ~16.7%; portfolio yield ~18.1%; cost of borrowing ~9.3%; spread ~9%; opex/avg-AUM ~4.9%. The FY26A P&L carries a Rs 735 Cr assignment interest-strip gain (embargo-recovery swing from Rs -379 Cr FY25A).'),
 13: ('Capital', 'Standalone CRAR 17.84% Mar-26 (Tier I 12.24%) vs 15% minimum; D/E 5.12x. Rs 600 Cr Perpetual Debt raised FY26 (in Tier I). Management: parent CRAR "AT THE EDGE" - Board enabling resolution for a PROPOSED equity raise (QIP / microfinance stake sale / debt). NOT modelled -> at the modelled growth pace CRAR holds ~17% but Tier I stays thin ~12-13%; a raise would fund the faster (25%+) growth management targets.'),
 14: ('Dividend', 'Rs 4.00/share FY26A (also FY23A & FY24A); NIL FY25A (loss). ~15% payout. Modest step-up modelled (Rs 4.00 -> Rs 5.50) as PAT compounds.'),
 15: ('Group / Structure', 'Subsidiaries (memo): IIFL Home Finance (~98.7%, Rs 40,075 Cr AUM, Rs 763 Cr PAT FY26A, CRAR 41.7%), IIFL Samasta microfinance (~99%, Rs 10,501 Cr AUM, MFI-downcycle hit). Management open to a partial sale / demerger of microfinance to release parent capital. Modelled STANDALONE only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 65), 20: ('PPOP (Rs Cr)', 'PL', 38), 21: ('PAT (Rs Cr)', 'PL', 58),
          22: ('Net Worth (Rs Cr)', 'BS', 9), 23: ('Total Assets (Rs Cr)', 'BS', 21), 24: ('Net Advances (Rs Cr)', 'BS', 16)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Standalone AUM (Rs Cr)')
label(ws, 26, 'ROAE / RoNW (%)')
label(ws, 27, 'ROAA / RoA (%, on avg total assets)')
label(ws, 28, 'NIM incl. Other Income (%, of avg total assets)')
label(ws, 29, 'Gross Stage 3 / GNPA (%)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'Debt / Equity (x)')
label(ws, 32, 'EPS (Rs, weighted-avg basis)', bold=True)
for c, v in zip(['B', 'C', 'D'], [25573, 29250, 27508]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}26', f'=+Ratios!{c}104', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}77', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}24", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f"=+'Capital Adequacy'!{c}26", 'formula', numfmt=XRAT)
    put(ws, f'{c}32', f'=+Ratios!{c}96', 'formula', bold=True)

section(ws, 34, '3. Tab Map')
tabmap = {
 35: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, management-commentary block.'),
 36: ('Segment Profile', 'Standalone product-mix memo (single Ind AS 108 segment), blended-yield build and instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E; company yield/spread tree; and the 3-ENTITY GROUP BUILD (Gold-standalone / IIFL Home Finance / IIFL Samasta / Consolidated) memo.'),
 37: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; assignment interest-strip & FV lines; FY25A exceptional; dividend & per-share blocks.'),
 38: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year); all-wholesale funding (no deposits); funding-mix / credit-rating memos.'),
 39: ('Disbursement-AUM', 'Standalone AUM build (on-book + off-book assignment/co-lending), gold disbursements, annual history, Q1FY27 reference, and the consolidated / entity AUM memo.'),
 40: ('Quarterly', 'Q1FY26-Q1FY27 (+ FY26 full year) company-disclosed standalone quarterly trend - the post-embargo recovery quarter by quarter.'),
 41: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 build anchored to the audited EAD "credit grading" note; GNPA/NNPA/PCR; write-off memo; company-reported cross-check; bottom-up-vs-PL reconciliation.'),
 42: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR / D-E roll-forward - anchored to 4 years of real audited disclosures (Databook + AR); Rs 600 Cr Perpetual Debt; the "capital at the edge" flag and forecast drift with NO equity raise modelled.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source files only. FY23A-FY26A are hardcoded audited STANDALONE actuals (every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years; historical PAT / EPS / CRAR / Tier I / GNPA / total-ECL tie to the filings). Every FY27E-FY30E driver is either (a) calibrated to IIFL standalone\'s own FY23A-26A ratio history or (b) a clearly-flagged modelled judgement (IIFL gives mostly CONSOLIDATED guidance). KEY JUDGEMENT FLAGS: (1) STANDALONE-ONLY basis understates the franchise - consol AUM is ~2x standalone; IIFL Home Finance (Rs 40,075 Cr AUM, Rs 763 Cr PAT) and IIFL Samasta are memo-only (Segment Profile Section 7). (2) The RBI gold embargo (Mar-Sep 2024) makes FY24A-FY25A a broken series - FY25A is a reported loss; growth rates off FY25A/FY26A are optically huge; the forecast normalises to ~15-22%. (3) The FY25A Rs 586.50 Cr exceptional (Security-Receipts 100% provision) is non-recurring - excluded from the forecast. (4) ASSIGNMENT interest-strip income (P&L: Rs 735 Cr FY26A vs Rs -379 Cr FY25A) is highly volatile & embargo-sensitive - modelled as a normalised growth line, a key swing factor. (5) CAPITAL is the binding constraint - standalone CRAR 17.84% (Tier I 12.24%) FY26A, "at the edge" per management, Rs 600 Cr PDI already used; the base case models NO raise -> at the modelled ~15-22% growth CRAR holds ~17% but Tier I stays thin (~12-13%); management targets FASTER (25%+) growth and a QIP / microfinance stake sale is on the table to fund it. (6) Dividend income from subsidiaries (Rs 121.98 Cr FY26A, in the standalone P&L) is lumpy - held flat. (7) Consolidated is memo-only. Open once in real Excel to confirm a clean recalculation before external use.')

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
